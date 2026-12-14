"""补齐/修复 docxtpl 模板（templates/sdd_template.docx）。

修复内容（幂等，可重复执行）：
1. 补回 3.2.1「入参信息」三级标题 + 【流程名】 + 4 列蓝色入参表（当前模板在转换时整段丢失）
2. 2.2 / 7.2 改成固定占位段 [[DIAGRAM_2_2]] / [[DIAGRAM_7_2]]，供 OLE 嵌入后处理替换
3. 四级标题去掉手打的「步骤 N：」，编号交给 Heading 4 样式自动生成

用法：python repair_template.py [模板路径]
"""
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

BASE_DIR = Path(__file__).parent
DEFAULT_TEMPLATE = BASE_DIR / "templates" / "sdd_template.docx"

PARAM_HEADERS = ["字段", "类型及长度", "必填字段", "描述"]
PARAM_FIELDS = ["name", "type", "required", "desc"]
PARAM_WIDTHS = [4.31, 2.71, 2.44, 7.23]
PH_22 = "[[DIAGRAM_2_2]]"
PH_72 = "[[DIAGRAM_7_2]]"
FIXED_ARCH = ("RPA流程方案高阶设计图是以图示的形式，从一个高阶概括性的角度对RPA流程的架构进行描述，"
              "包括（但不限于）初始化、获取事务、处理事务、结束流程、流程涉及的业务系统、业务操作之间的关系等。")


def _set_para_text(p, text):
    """替换段落文字，保留第一个 run 的格式，清空其余 run。"""
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.add_run(text)


def _cell_text(cell, text):
    p = cell.paragraphs[0]
    for extra in cell.paragraphs[1:]:
        extra._element.getparent().remove(extra._element)
    _set_para_text(p, text)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    try:
        p.style = "Table Value"
    except KeyError:
        pass
    for r in p.runs:
        r.font.size = Pt(12)
        rpr = r._element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.append(rf)
        rf.set(qn("w:ascii"), "Consolas")
        rf.set(qn("w:hAnsi"), "Consolas")
        rf.set(qn("w:eastAsia"), "楷体")


def _set_widths(table, widths):
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(sum(widths) * 567)))
    for old in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for gc in list(grid):
            grid.remove(gc)
        for w in widths:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(w * 567)))
            grid.append(gc)
    for row in table.rows:
        for ci, w in enumerate(widths):
            if ci < len(row.cells):
                row.cells[ci].width = Cm(w)


def _repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def _cant_split(table):
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))


def _build_param_table(doc):
    t = doc.add_table(rows=4, cols=len(PARAM_HEADERS))
    try:
        t.style = "Table Grid"
    except KeyError:
        pass
    t.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i, h in enumerate(PARAM_HEADERS):
        _cell_text(t.rows[0].cells[i], h)
        for r in t.rows[0].cells[i].paragraphs[0].runs:
            r.bold = True

    _cell_text(t.rows[1].cells[0], "{%tr for p in input_params %}")
    for i in range(1, len(PARAM_HEADERS)):
        _cell_text(t.rows[1].cells[i], "")

    for i, f in enumerate(PARAM_FIELDS):
        _cell_text(t.rows[2].cells[i], "{{ p.%s }}" % f)

    _cell_text(t.rows[3].cells[0], "{%tr endfor %}")
    for i in range(1, len(PARAM_HEADERS)):
        _cell_text(t.rows[3].cells[i], "")

    _set_widths(t, PARAM_WIDTHS)
    _repeat_header(t.rows[0])
    _cant_split(t)
    return t


def repair(path):
    path = Path(path)
    if not path.exists():
        raise SystemExit("找不到模板：%s" % path)
    doc = Document(str(path))
    log = []

    # 1. 2.2 占位符
    done = False
    for p in doc.paragraphs:
        if "{{ mermaid_flowchart }}" in p.text and not done:
            _set_para_text(p, PH_22)
            done = True
            log.append("2.2 占位段 -> %s" % PH_22)
    if not done:
        log.append("2.2 占位段已存在或未找到（跳过）")

    # 2. 四级标题去掉手打步骤号
    fixed_h4 = 0
    for p in doc.paragraphs:
        if p.style is not None and p.style.name == "Heading 4" and p.text.strip().startswith("步骤 {{"):
            _set_para_text(p, "{{ step.title }}")
            fixed_h4 += 1
    log.append("四级标题改为纯标题：%d 处" % fixed_h4)

    # 3. 3.2.1 入参信息
    anchor = None
    for p in doc.paragraphs:
        if p.style is not None and p.style.name == "Heading 3":
            anchor = p
            break
    has_param = any(p.text.strip() == "入参信息" for p in doc.paragraphs)
    if has_param or anchor is None:
        log.append("3.2.1 入参信息：%s" % ("已存在，跳过" if has_param else "未找到锚点，跳过"))
    else:
        p_h3 = doc.add_paragraph("入参信息", style="Heading 3")
        p_name = doc.add_paragraph("【{{ process_name }}】")
        p_name.alignment = WD_ALIGN_PARAGRAPH.LEFT
        table = _build_param_table(doc)

        anchor._p.addprevious(p_h3._p)
        anchor._p.addprevious(p_name._p)
        anchor._p.addprevious(table._tbl)
        log.append("3.2.1 入参信息：已补回三级标题 + 【流程名】 + 4 列入参表")

    # 4. 7.2 章节 + 占位符（章节整段缺失也要补，不能只补占位段）
    h2_72 = next((p for p in doc.paragraphs
                  if p.style is not None and p.style.name == "Heading 2" and "高阶设计图" in p.text), None)
    if h2_72 is None:
        anchor72 = next((p for p in doc.paragraphs
                         if p.style is not None and p.style.name == "Heading 1" and "流程假设及风险" in p.text), None)
        if anchor72 is None:
            log.append("7.2：找不到「流程假设及风险」锚点，跳过")
        else:
            p_h2 = doc.add_paragraph("RPA流程方案高阶设计图", style="Heading 2")
            p_intro = doc.add_paragraph(FIXED_ARCH)
            p_ph = doc.add_paragraph(PH_72)
            p_ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            anchor72._p.addprevious(p_h2._p)
            anchor72._p.addprevious(p_intro._p)
            anchor72._p.addprevious(p_ph._p)
            h2_72 = p_h2
            log.append("7.2 章节缺失：已补标题 + 说明 + 占位段 %s" % PH_72)

    has_72 = any(PH_72 in p.text for p in doc.paragraphs)
    if has_72:
        log.append("7.2 占位段已存在（跳过）")
    else:
        intro = None
        paras = doc.paragraphs
        for i, p in enumerate(paras):
            if p is h2_72 or (p.style is not None and p.style.name == "Heading 2" and "高阶设计图" in p.text):
                nxt = paras[i + 1] if i + 1 < len(paras) else None
                intro = nxt if nxt is not None and not nxt.style.name.startswith("Heading") else p
                break
        if intro is None:
            log.append("7.2：未找到章节，跳过")
        else:
            p_ph = doc.add_paragraph(PH_72)
            p_ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            intro._p.addnext(p_ph._p)
            log.append("7.2 占位段 -> %s" % PH_72)

    doc.save(str(path))
    return log


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_TEMPLATE
    for line in repair(target):
        print(" -", line)
    print("模板已更新：%s" % target)
