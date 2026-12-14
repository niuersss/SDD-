# -*- coding: utf-8 -*-
"""生成后确定性自检：先跑脚本，再决定要不要抽页看图。

用法：
    py -3.13 selfcheck.py "输出.docx"
    py -3.13 selfcheck.py "输出.docx" --pdf "输出.pdf"
    py -3.13 selfcheck.py --pdf "输出.pdf"          # 只有 PDF（版心按 A4 默认）

检查项（docx）：
- 批注引用                 正文 commentReference 是否为 0
- 目录域 / 更新标记        TOC 是否存在；updateFields 是否已清（已更新过目录）
- 正文中文字体             Normal.eastAsia 是否为楷体
- 图片超版心               inline shape 宽度 > 17.25cm
- 表格表头重复 / 行不跨页  tblHeader / cantSplit

检查项（pdf，需 pymupdf）：
- 正文字体                 是否出现 KaiTi / Consolas
- 目录域错误               “错误！未定义书签”
- 末页孤行                 最后一页文字 < 20 字符
- 图片超版心               PDF 内图片宽度 > 版心
- 分页留白（重点）         某页底部空白 > 5cm 且下一页顶部是图片时，
                           按图片宽高比反算“最大可用宽度”；图宽已在档位内
                           （全屏 15.5~16cm / 窗口 10~11cm）时只提示接受留白

分页建议示例：
    [WARN] 分页留白        第13页底部空 7.6cm，第14页顶部图片宽 12.5cm
                           建议改 11.0cm（按实测反算，只改这一次）
只做机械判断；分页观感、图文对应仍需抽页看图。
"""
import argparse
import json
import sys
import threading
from pathlib import Path

RESULTS = []  # (level, item, detail)
ICO = {'PASS': '[PASS]', 'WARN': '[WARN]', 'FAIL': '[FAIL]', 'SKIP': '[SKIP]'}
PT_PER_CM = 28.3465
_CHECK_LOCK = threading.Lock()  # 并发任务各自跑自检时，避免共享 RESULTS 串台


def add(level, item, detail=''):
    RESULTS.append((level, item, detail))


def run_checks(path):
    """在锁内独立跑一次自检，返回本次结果，不受其它线程影响。"""
    with _CHECK_LOCK:
        global RESULTS
        RESULTS = []
        check_docx(path)
        return list(RESULTS)


def check_docx(path):
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(str(path))

    # 批注残留：正文有 commentReference 才算真残留（模板 comments.xml 常留空壳）
    try:
        refs = doc.element.xml.count('commentReference')
        names = [str(p.partname) for p in doc.part.package.iter_parts()]
        has_part = any(n.endswith('/comments.xml') for n in names)
        if refs:
            add('WARN', '批注残留', '正文仍有 %d 处批注引用，需清理' % refs)
        elif has_part:
            add('PASS', '批注残留', '无正文批注引用（comments.xml 为模板空壳，可忽略）')
        else:
            add('PASS', '批注残留', '无')
    except Exception as exc:
        add('SKIP', '批注残留', str(exc))

    # 目录域
    xml = doc.element.xml
    add('PASS' if 'TOC' in xml else 'WARN', '目录域',
        '存在 TOC 域' if 'TOC' in xml else '未找到 TOC 域')

    # 目录更新标记：updateFields=true 表示首次打开会提示更新（交付前应已跑 update_fields.ps1）
    try:
        settings = doc.settings.element.xml
        if 'updateFields' in settings:
            add('WARN', '目录更新标记', 'updateFields=true：首次打开会提示更新域，先跑 update_fields.ps1')
        else:
            add('PASS', '目录更新标记', '无 updateFields：目录页码已保存，不会提示更新')
    except Exception as exc:
        add('SKIP', '目录更新标记', str(exc))

    # 正文字体（Word 可能存 "楷体" 或 "KaiTi"）
    try:
        normal = doc.styles['Normal']
        rpr = normal.element.find(qn('w:rPr'))
        rf = rpr.find(qn('w:rFonts')) if rpr is not None else None
        ea = rf.get(qn('w:eastAsia')) if rf is not None else None
        ok = bool(ea) and ('楷体' in ea or 'kaiti' in ea.lower())
        add('PASS' if ok else 'WARN', '正文中文字体',
            'Normal.eastAsia=%s' % (ea or '未设置'))
    except Exception as exc:
        add('SKIP', '正文中文字体', str(exc))

    # 图片宽度
    try:
        over = []
        for i, sh in enumerate(doc.inline_shapes, 1):
            try:
                if sh.width and sh.width.cm > 17.25:
                    over.append('第%d张 %.1fcm' % (i, sh.width.cm))
            except Exception:
                pass
        add('WARN' if over else 'PASS', '图片超版心',
            '；'.join(over) if over else '%d 张图片均在版心内' % len(doc.inline_shapes))
    except Exception as exc:
        add('SKIP', '图片超版心', str(exc))

    # 表格：表头重复 + 行不跨页（跳过封面的“部门/发布日期”两张模板表）
    no_header, no_split = 0, 0
    for t in doc.tables:
        if not t.rows:
            continue
        first = t.rows[0].cells[0].text.strip() if t.rows[0].cells else ''
        if first in ('部门', '发布日期'):
            continue
        if t.rows[0]._tr.find(qn('w:trPr')) is not None:
            if t.rows[0]._tr.trPr.find(qn('w:tblHeader')) is None:
                no_header += 1
        else:
            no_header += 1
        for row in t.rows:
            trPr = row._tr.find(qn('w:trPr'))
            if trPr is None or trPr.find(qn('w:cantSplit')) is None:
                no_split += 1
                break
    add('PASS' if no_header == 0 else 'WARN', '表头跨页重复',
        '全部表格已设置' if no_header == 0 else '%d 张表未设置 tblHeader' % no_header)
    add('PASS' if no_split == 0 else 'WARN', '表格行不跨页',
        '全部行已设置 cantSplit' if no_split == 0 else '%d 张表存在可跨页行' % no_split)

    return doc


def _margins_pt(doc):
    """返回 (页宽, 页高, 上, 下, 左, 右) 磅值；无 docx 时按 A4 默认。

    模板有两节：封面 3.17cm、正文 1.91cm 边距，必须取最后一节（正文）才对。
    """
    if doc is not None:
        sec = doc.sections[-1]
        return (sec.page_width.pt, sec.page_height.pt, sec.top_margin.pt,
                sec.bottom_margin.pt, sec.left_margin.pt, sec.right_margin.pt)
    return 595.0, 842.0, 72.0, 72.0, 72.0, 72.0


def check_pdf(path, doc=None, content=None):
    try:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz  # 旧版 pymupdf
    except ImportError:
        add('SKIP', 'PDF 检查', '未安装 pymupdf（pip install pymupdf）')
        return

    # 2.2/7.2 图按 content 的宽度识别，避免建议“缩图”
    diagram_widths = set()
    if content:
        if content.get('diagram_width_pt'):
            try:
                diagram_widths.add(round(float(content['diagram_width_pt']) / PT_PER_CM, 1))
            except (TypeError, ValueError):
                pass
        if any(content.get(k) for k in ('high_level_flow_vsdx', 'high_level_flow_img',
                                        'arch_vsdx', 'arch_img')):
            diagram_widths.add(17.2)

    _, page_h, top, bottom, left, right = _margins_pt(doc)
    usable_bottom = page_h - bottom
    usable_width_cm = (595.0 - left - right) / PT_PER_CM if doc is None \
        else (doc.sections[-1].page_width.pt - left - right) / PT_PER_CM

    with fitz.open(str(path)) as pdf:
        add('PASS', 'PDF 页数', '%d 页' % pdf.page_count)

        fonts = {}
        for page in pdf:
            for block in page.get_text('dict').get('blocks', []):
                for line in block.get('lines', []):
                    for span in line.get('spans', []):
                        f = span.get('font') or ''
                        fonts[f] = fonts.get(f, 0) + len(span.get('text') or '')
        top_fonts = sorted(fonts.items(), key=lambda x: -x[1])[:5]
        has_kai = any('KaiTi' in f or '楷体' in f for f in fonts)
        add('PASS' if has_kai else 'WARN', 'PDF 正文字体',
            '；'.join('%s %d字' % (f, n) for f, n in top_fonts))

        text = '\n'.join(p.get_text() for p in pdf)
        bad = [m for m in ('错误！未定义书签', 'Error! Bookmark not defined') if m in text]
        add('FAIL' if bad else 'PASS', '目录引用错误',
            '发现: %s' % '、'.join(bad) if bad else '无')

        last = pdf[pdf.page_count - 1].get_text().strip() if pdf.page_count else ''
        add('WARN' if len(last) < 20 else 'PASS', '末页孤行',
            '末页仅 %d 字符: %s' % (len(last), last[:30]) if len(last) < 20 else '末页 %d 字符' % len(last))

        over = []
        for page in pdf:
            for info in page.get_image_info():
                bbox = info.get('bbox') or ()
                if len(bbox) == 4 and (bbox[2] - bbox[0]) > usable_width_cm * PT_PER_CM + 12:
                    over.append('%d页 %.0fpt' % (page.number + 1, bbox[2] - bbox[0]))
        add('WARN' if over else 'PASS', 'PDF 图片超版心',
            '；'.join(over[:5]) if over else '未发现')

        # 分页留白：上一页底部大段空白 + 下一页顶部是大图 -> 反算最大宽度
        hits, soft = [], []
        for idx in range(pdf.page_count - 1):
            page = pdf[idx]
            blocks = page.get_text('blocks')
            text_bottoms = [b[3] for b in blocks
                            if len(b) >= 7 and b[6] == 0 and b[4].strip()
                            and b[1] >= top - 30 and b[3] <= usable_bottom + 2]
            if not text_bottoms:
                continue
            last_bottom = max(text_bottoms)
            blank_pt = usable_bottom - last_bottom
            if blank_pt < 5 * PT_PER_CM:
                continue

            nxt = pdf[idx + 1]
            # 图片用 get_image_info() 拿位置（get_text("blocks") 对 Form XObject 内的图不可靠）
            imgs = []
            for info in nxt.get_image_info():
                bbox = info.get('bbox') or ()
                if len(bbox) != 4:
                    continue
                w_pt, h_pt = bbox[2] - bbox[0], bbox[3] - bbox[1]
                # 排除页眉 logo 与小图标：宽度 >=150pt 且落在正文区顶部
                if w_pt >= 150 and h_pt > 0 and bbox[1] < top + 120 and bbox[3] > top + 30:
                    imgs.append((bbox, int(info.get('width') or 0)))
            if not imgs:
                continue
            img, px_w = min(imgs, key=lambda x: x[0][1])
            w_pt, h_pt = img[2] - img[0], img[3] - img[1]
            if w_pt < 150 or h_pt <= 0:
                continue
            ratio = h_pt / w_pt
            cur_cm = w_pt / PT_PER_CM
            # 疑似 2.2/7.2 流程图：按 SKILL 不缩图，直接跳过
            if cur_cm >= 16.5 or any(abs(cur_cm - dw) <= 0.8 for dw in diagram_widths):
                continue
            suggest = min((blank_pt - 6) / ratio / PT_PER_CM, usable_width_cm)
            suggest = int(suggest * 2) / 2.0  # 向下取 0.5cm
            if suggest >= cur_cm - 0.5:
                continue
            # 图宽已在 build 前按档位定死（全屏 15.5~16cm、对话框 10~11cm），
            # 档位内的图不因分页缩图——缩了既违反定宽规则又看不清，只提示接受留白。
            floor = 11.0 if px_w >= 800 else 9.0 if px_w >= 400 else 6.0
            tier_ok = ((px_w >= 800 and cur_cm >= 15.0)
                       or (400 <= px_w < 800 and cur_cm >= 9.5)
                       or px_w < 400)
            if tier_ok:
                soft.append((page.number + 1, blank_pt / PT_PER_CM, cur_cm, suggest, 0))
            elif suggest < floor:
                soft.append((page.number + 1, blank_pt / PT_PER_CM, cur_cm, suggest, floor))
            else:
                hits.append((page.number + 1, blank_pt / PT_PER_CM, cur_cm, suggest))

        parts = []
        if hits:
            parts.append('；'.join(
                '第%d页底部空 %.1fcm，下页顶部图片宽 %.1fcm → 建议改 %.1fcm'
                % (pg, blank, cur, sug) for pg, blank, cur, sug in hits[:3]))
        if soft:
            parts.append('；'.join(
                ('第%d页底部空 %.1fcm，下页顶图 %.1fcm（图宽已在档位内，建议接受留白或把图移到下一节）'
                 % (pg, blank, cur)) if fl == 0 else
                ('第%d页底部空 %.1fcm，下页顶图 %.1fcm（缩到 %.1fcm 低于可读下限 %.0fcm，建议接受留白或把图移到下一节）'
                 % (pg, blank, cur, sug, fl))
                for pg, blank, cur, sug, fl in soft[:2]))
        if parts:
            add('WARN', '分页留白', '；'.join(parts) + '（图宽已按档位定死，留白可接受；仅超档位时才改）')
        else:
            add('PASS', '分页留白', '未发现“底部大段空白 + 下页顶图”的分页问题')


def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='SDD 生成后确定性自检')
    ap.add_argument('docx', nargs='?', default='', help='输出 docx（可只给 --pdf）')
    ap.add_argument('--pdf', default='', help='可选，提供后检查字体/孤行/分页')
    ap.add_argument('--content', default='', help='可选，content.json；用于识别 2.2/7.2 图不缩')
    args = ap.parse_args()

    if not args.docx and not args.pdf:
        sys.exit('至少提供 docx 或 --pdf')

    doc = None
    if args.docx:
        if not Path(args.docx).exists():
            sys.exit('找不到文件: %s' % args.docx)
        doc = check_docx(args.docx)

    if args.pdf:
        if Path(args.pdf).exists():
            content = None
            if args.content:
                try:
                    content = json.loads(Path(args.content).read_text(encoding='utf-8'))
                except Exception as exc:
                    add('WARN', 'content 读取', '%s: %s' % (args.content, exc))
            check_pdf(args.pdf, doc, content)
        else:
            add('WARN', 'PDF 检查', 'PDF 不存在: %s' % args.pdf)

    for level, item, detail in RESULTS:
        print('%s %-14s %s' % (ICO.get(level, level), item, detail))

    fails = [r for r in RESULTS if r[0] == 'FAIL']
    warns = [r for r in RESULTS if r[0] == 'WARN']
    print('\n结论: %d 项通过，%d 项需处理，%d 项失败'
          % (sum(1 for r in RESULTS if r[0] == 'PASS'), len(warns), len(fails)))
    if warns or fails:
        print('只对上面列出的项和 6 类关键页抽图，不用逐页看。')
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
