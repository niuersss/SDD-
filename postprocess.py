"""docxtpl 渲染后的确定性排版后处理。

把 sdd-writer skill（build_sdd.py）里沉淀的版式规则移植到模板化路线上：
- 正文/表格字体统一「中文楷体 + 西文 Consolas」，并对 toc/列表/表格/docDefaults 兜底
- 每一步的条目用 Word 自动编号（每个步骤新建 numId + startOverride=1，从 1 重新开始）
- 表格：表头跨页重复、行不跨页、单元格样式/字号/对齐统一
- 3.2.1 入参表：蓝色主题 4F81BD / C6D9F1 + 固定列宽
- 图片段落：居中、去首行缩进
"""
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

CN_FONT = "楷体"
EN_FONT = "Consolas"
BODY_PT = 12
PARAM_WIDTHS = [4.3, 3.2, 2.4, 7.29]
BLUE_HEADER = "4F81BD"
BLUE_ROW = "C6D9F1"
COVER_FIRST_CELLS = ("部门", "发布日期")


# ------------------------------------------------------------------ 字体
def _get_or_add_rfonts(rpr):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    return rf


def _set_rfonts(rpr, cn: Optional[str] = None, en: Optional[str] = EN_FONT) -> None:
    rf = _get_or_add_rfonts(rpr)
    if cn:
        rf.set(qn("w:eastAsia"), cn)
    if en:
        rf.set(qn("w:ascii"), en)
        rf.set(qn("w:hAnsi"), en)
        rf.set(qn("w:cs"), en)


def apply_fonts(doc) -> Dict[str, int]:
    """正文中文楷体、西文 Consolas；目录/列表/表格/标题显式声明西文字体。"""
    stats = {"styles": 0, "cover_runs": 0}
    try:
        _set_rfonts(doc.styles["Normal"].element.get_or_add_rPr(), CN_FONT, EN_FONT)
        stats["styles"] += 1
    except KeyError:
        pass

    for name in ("toc 1", "toc 2", "toc 3", "列表段落1", "列表段落2", "Table Value",
                 "Body Text", "Heading 1", "Heading 2", "Heading 3", "Heading 4"):
        try:
            style = doc.styles[name]
        except KeyError:
            continue
        _set_rfonts(style.element.get_or_add_rPr(), None, EN_FONT)
        stats["styles"] += 1

    # docDefaults 兜底：部分 run 没写 rFonts，会掉回模板默认（Georgia/Times）
    defaults = doc.styles.element.find(qn("w:docDefaults"))
    rpr_default = defaults.find(qn("w:rPrDefault")) if defaults is not None else None
    rpr = rpr_default.find(qn("w:rPr")) if rpr_default is not None else None
    if rpr is not None:
        _set_rfonts(rpr, None, EN_FONT)

    # 封面「RPA」这类英文原来会被 w:hint="eastAsia" 带成中文字体
    for p in doc.paragraphs[:8]:
        for r in p.runs:
            if not r.text.strip():
                continue
            rpr = r._element.get_or_add_rPr()
            rf = _get_or_add_rfonts(rpr)
            rf.set(qn("w:ascii"), EN_FONT)
            rf.set(qn("w:hAnsi"), EN_FONT)
            if rf.get(qn("w:hint")):
                rf.set(qn("w:hint"), "default")
            stats["cover_runs"] += 1
    return stats


# ------------------------------------------------------------------ 编号
def _list_abstract_id(doc, style_name: str = "列表段落1") -> Optional[int]:
    """取列表样式引用的 abstractNumId；样式没挂编号时返回 None。"""
    try:
        style = doc.styles[style_name]
    except KeyError:
        return None
    ppr = style.element.find(qn("w:pPr"))
    numpr = ppr.find(qn("w:numPr")) if ppr is not None else None
    if numpr is None:
        return None
    num_id_el = numpr.find(qn("w:numId"))
    if num_id_el is None:
        return None
    target = int(num_id_el.get(qn("w:val")))
    numbering = doc.part.numbering_part.element
    for num in numbering.findall(qn("w:num")):
        if int(num.get(qn("w:numId"))) == target:
            abs_el = num.find(qn("w:abstractNumId"))
            if abs_el is not None:
                return int(abs_el.get(qn("w:val")))
    return None


def _ensure_decimal_abstract(doc) -> int:
    """样式没挂编号时，自建一个「1. 2. 3.」+ 悬挂缩进的 abstractNum。"""
    numbering = doc.part.numbering_part.element
    ids = [int(a.get(qn("w:abstractNumId"))) for a in numbering.findall(qn("w:abstractNum"))]
    abs_id = (max(ids) + 1) if ids else 0
    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abs_id))
    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), "0")
    for tag, val in (("w:start", "1"), ("w:numFmt", "decimal"), ("w:lvlText", "%1."),
                     ("w:lvlJc", "left")):
        el = OxmlElement(tag)
        el.set(qn("w:val"), val)
        lvl.append(el)
    ppr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "420")
    ind.set(qn("w:hanging"), "210")
    ppr.append(ind)
    lvl.append(ppr)
    abstract.append(lvl)
    first_abs = numbering.find(qn("w:abstractNum"))
    if first_abs is not None:
        first_abs.addprevious(abstract)
    else:
        numbering.append(abstract)
    return abs_id


def _new_num(doc, abstract_id: int) -> int:
    numbering = doc.part.numbering_part.element
    ids = [int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))]
    new_id = (max(ids) + 1) if ids else 1
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(new_id))
    abs_el = OxmlElement("w:abstractNumId")
    abs_el.set(qn("w:val"), str(abstract_id))
    num.append(abs_el)
    override = OxmlElement("w:lvlOverride")
    override.set(qn("w:ilvl"), "0")
    start = OxmlElement("w:startOverride")
    start.set(qn("w:val"), "1")
    override.append(start)
    num.append(override)
    numbering.append(num)
    return new_id


def _apply_num(paragraph: Paragraph, num_id: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    for old in ppr.findall(qn("w:numPr")):
        ppr.remove(old)
    numpr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    numid = OxmlElement("w:numId")
    numid.set(qn("w:val"), str(num_id))
    numpr.append(ilvl)
    numpr.append(numid)
    ppr.append(numpr)


def apply_step_numbering(doc) -> Dict[str, int]:
    """每个步骤（Heading 4）下的条目独立编号，从 1 开始；顺手剥掉手打的「1. 」前缀。"""
    stats = {"steps": 0, "items": 0}
    abstract_id = _list_abstract_id(doc)
    if abstract_id is None:
        abstract_id = _ensure_decimal_abstract(doc)

    in_step = False
    current_num: Optional[int] = None
    for child in doc.element.body.iterchildren():
        if child.tag != qn("w:p"):
            continue
        p = Paragraph(child, doc)
        style_name = p.style.name if p.style is not None else ""
        if style_name.startswith("Heading") or style_name.startswith("标题"):
            in_step = style_name in ("Heading 4", "标题 4")
            current_num = None
            if in_step:
                stats["steps"] += 1
            continue
        if not in_step or style_name not in ("List Paragraph", "列表段落1", "Normal", "Body Text"):
            continue
        text = (p.text or "").strip()
        if not text:
            continue
        if style_name in ("Normal", "Body Text"):
            # 步骤下偶尔出现的散段不算条目，避免把说明文字编号
            continue
        if current_num is None:
            current_num = _new_num(doc, abstract_id)
        _apply_num(p, current_num)
        _strip_manual_number(p)
        stats["items"] += 1
    return stats


def _strip_manual_number(paragraph: Paragraph) -> None:
    """去掉条目开头手打的 1./（1）/1、，避免与自动编号重复。"""
    if not paragraph.runs:
        return
    first = paragraph.runs[0]
    new_text = re.sub(r"^\s*[\(（]?\d{1,2}\s*[\.\)）、．]\s*", "", first.text or "")
    if new_text != (first.text or ""):
        first.text = new_text


# ------------------------------------------------------------------ 表格
def _shade(cell, hex_color: str) -> None:
    tcpr = cell._tc.get_or_add_tcPr()
    for old in tcpr.findall(qn("w:shd")):
        tcpr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcpr.append(shd)


def _set_table_widths(table: Table, widths: List[float]) -> None:
    tbl = table._tbl
    tblpr = tbl.tblPr
    tblw = tblpr.find(qn("w:tblW"))
    if tblw is None:
        tblw = OxmlElement("w:tblW")
        tblpr.append(tblw)
    tblw.set(qn("w:type"), "dxa")
    tblw.set(qn("w:w"), str(int(sum(widths) * 567)))
    for old in tblpr.findall(qn("w:tblLayout")):
        tblpr.remove(old)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblpr.append(layout)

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


def _fix_row_flags(table: Table) -> None:
    for ri, row in enumerate(table.rows):
        trpr = row._tr.get_or_add_trPr()
        if trpr.find(qn("w:cantSplit")) is None:
            trpr.append(OxmlElement("w:cantSplit"))
        if ri == 0 and trpr.find(qn("w:tblHeader")) is None:
            el = OxmlElement("w:tblHeader")
            el.set(qn("w:val"), "true")
            trpr.append(el)


def _format_cells(table: Table, para_style: str) -> None:
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                try:
                    p.style = para_style
                except KeyError:
                    pass
                pf = p.paragraph_format
                pf.first_line_indent = Cm(0)
                pf.left_indent = Cm(0)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for r in p.runs:
                    r.font.size = Pt(BODY_PT)
                    _set_rfonts(r._element.get_or_add_rPr(), CN_FONT, EN_FONT)


def apply_tables(doc) -> Dict[str, int]:
    """表头跨页重复、行不跨页、单元格统一字体字号；3.2.1 入参表套蓝色主题。"""
    stats = {"tables": 0, "param": 0}
    for table in doc.tables:
        if not table.rows:
            continue
        first = (table.rows[0].cells[0].text or "").strip() if table.rows[0].cells else ""
        if first in COVER_FIRST_CELLS:
            continue
        is_param = first == "字段"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        _fix_row_flags(table)
        _format_cells(table, "Body Text" if is_param else "Table Value")
        if is_param:
            _set_table_widths(table, PARAM_WIDTHS)
            for ci in range(len(table.columns)):
                cell = table.cell(0, ci)
                _shade(cell, BLUE_HEADER)
                for p in cell.paragraphs:
                    for r in p.runs:
                        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                        r.bold = True
            for ri in range(1, len(table.rows)):
                for ci in range(len(table.columns)):
                    _shade(table.cell(ri, ci), BLUE_ROW)
            stats["param"] += 1
        stats["tables"] += 1
    return stats


# ------------------------------------------------------------------ 图片
def apply_picture_paragraphs(doc) -> int:
    """图片段落居中、去首行缩进（带编号的图片段落会把编号顶掉一位）。"""
    count = 0
    for p in doc.paragraphs:
        if p._p.findall(".//" + qn("w:drawing")) or p._p.findall(".//" + qn("w:object")):
            pf = p.paragraph_format
            pf.first_line_indent = Cm(0)
            pf.left_indent = Cm(0)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            count += 1
    return count


def replace_placeholder_with_picture(docx_path: Path, placeholder: str, png_path: Path,
                                     width_mm: float = 171.9) -> bool:
    """OLE 嵌入失败时的兜底：把占位段换成普通图片。"""
    from docx import Document as _Doc

    if not Path(png_path).exists():
        return False
    doc = _Doc(str(docx_path))
    for p in doc.paragraphs:
        if placeholder in (p.text or ""):
            for r in list(p.runs):
                r._element.getparent().remove(r._element)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Cm(0)
            p.add_run().add_picture(str(png_path), width=Mm(width_mm))
            doc.save(str(docx_path))
            return True
    return False


def clear_comments(doc) -> int:
    """清掉模板残留的批注引用（换母版时最容易带脏数据）。"""
    removed = 0
    body = doc.element.body
    for tag in ("w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"):
        for el in body.findall(".//" + qn(tag)):
            el.getparent().remove(el)
            removed += 1
    return removed


def postprocess(doc) -> Dict[str, object]:
    """按顺序执行全部排版规则，返回统计供日志展示。"""
    result: Dict[str, object] = {}
    result["comments"] = clear_comments(doc)
    result["fonts"] = apply_fonts(doc)
    result["numbering"] = apply_step_numbering(doc)
    result["tables"] = apply_tables(doc)
    result["pictures"] = apply_picture_paragraphs(doc)
    return result
