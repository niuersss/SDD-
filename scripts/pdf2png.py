# -*- coding: utf-8 -*-
"""PDF 转 PNG：支持选页与拼图，避免每次渲染 22 页、再逐页读图。

用法：
    py -3.13 pdf2png.py 输出.pdf ./shots 110
    py -3.13 pdf2png.py 输出.pdf ./shots --pages 1,2,6,10,13,14,22
    py -3.13 pdf2png.py 输出.pdf ./shots --pages 1,2,6,10,13,14 --sheet 6

参数：
    --pages  逗号分隔，支持区间（1,2,6-8）；默认全部
    --sheet  每张拼图放几页，0=不拼；输出 sheet_01.png
    --cols   拼图列数，默认 3
"""
import argparse
import os
import sys


def parse_pages(spec, total):
    if not spec:
        return list(range(1, total + 1))
    out = []
    for part in spec.split(','):
        part = part.strip()
        if not part:
            continue
        if '-' in part:
            a, b = part.split('-', 1)
            out.extend(range(max(1, int(a)), min(total, int(b)) + 1))
        else:
            n = int(part)
            if 1 <= n <= total:
                out.append(n)
    seen, res = set(), []
    for n in out:
        if n not in seen:
            seen.add(n)
            res.append(n)
    return res


def auto_pages(doc):
    """自动挑关键页：封面、目录、2.2 流程图页、7.2 设计图页、末页。

    标题按“行首 2.2./7.2.”识别，避开目录行与正文里的交叉引用；
    标题页没有大图时把下一页（图页）一并带上。
    """
    import re
    n = doc.page_count
    want = {1, 2, n}
    marks = ((r'^\s*2\.2[\.、\s]', '高阶业务流程图'),
             (r'^\s*7\.2[\.、\s]', '高阶设计图'))
    for i in range(n):
        try:
            page = doc[i]
            lines = page.get_text().splitlines()
        except Exception:
            continue
        for pat, key in marks:
            if not any(re.match(pat, ln) and key in ln for ln in lines):
                continue
            want.add(i + 1)
            big = [b for b in page.get_image_info()
                   if len(b.get('bbox') or ()) == 4
                   and (b['bbox'][2] - b['bbox'][0]) > 300]
            if not big:
                want.add(i + 2)
    return sorted(p for p in want if 1 <= p <= n)


def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='PDF 转 PNG（可选选页/拼图）')
    ap.add_argument('pdf')
    ap.add_argument('outdir')
    ap.add_argument('dpi', nargs='?', type=int, default=110)
    ap.add_argument('--pages', default='', help='如 1,2,6-8')
    ap.add_argument('--auto', action='store_true', help='自动选关键页（封面/目录/2.2/7.2/末页），与 --pages 合并')
    ap.add_argument('--sheet', type=int, default=0, help='每张拼图页数，0=不拼')
    ap.add_argument('--cols', type=int, default=3)
    args = ap.parse_args()

    import pymupdf

    os.makedirs(args.outdir, exist_ok=True)
    doc = pymupdf.open(args.pdf)
    pages = parse_pages(args.pages, doc.page_count) if args.pages else []
    if args.auto:
        auto = auto_pages(doc)
        pages = sorted(set(pages) | set(auto))
        print('auto pages:', ','.join(str(p) for p in auto))
    if not pages:
        sys.exit('没有匹配的页（共 %d 页）' % doc.page_count)

    saved = []
    for n in pages:
        pix = doc[n - 1].get_pixmap(dpi=args.dpi)
        p = os.path.join(args.outdir, 'page_%02d.png' % n)
        pix.save(p)
        saved.append((n, p))
        print('saved', p)

    if args.sheet > 0:
        try:
            from PIL import Image
        except ImportError:
            print('未安装 Pillow，跳过拼图（pip install pillow）')
            doc.close()
            return
        cols = max(1, args.cols)
        per = args.sheet
        rows = (per + cols - 1) // cols
        gap, pad = 10, 8
        for si in range(0, len(saved), per):
            chunk = saved[si:si + per]
            ims = [Image.open(p) for _, p in chunk]
            w = max(i.width for i in ims)
            h = max(i.height for i in ims)
            sheet = Image.new('RGB', (cols * w + gap * (cols - 1) + 2 * pad,
                                     rows * h + gap * (rows - 1) + 2 * pad), 'white')
            for k, (_, p) in enumerate(chunk):
                img = Image.open(p)
                r, c = divmod(k, cols)
                sheet.paste(img, (pad + c * (w + gap), pad + r * (h + gap)))
            sp = os.path.join(args.outdir, 'sheet_%02d.png' % (si // per + 1))
            sheet.save(sp)
            print('sheet', sp)

    doc.close()
    print('done: %d 页 -> %s' % (len(pages), args.outdir))


if __name__ == '__main__':
    main()
