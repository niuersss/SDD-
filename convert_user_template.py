"""
将用户提供的原版标准 SDD 文档 (templates/SDD-零售_下载抖店账单V1.0.docx)
无损转换为 docxtpl 模板 (templates/sdd_template.docx)，
100% 保留原文档的封面、页眉页脚、字体、字号、段落样式与表格边框配色。
"""
from copy import deepcopy
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph


def _set_para_text_keep_style(p: Paragraph, new_text: str):
    """替换段落文字，同时保留第一个 run 的字体/字号/颜色等格式。"""
    if p.runs:
        p.runs[0].text = new_text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.text = new_text


def _set_cell_text_keep_style(cell, new_text: str):
    """替换单元格文字，同时保留原有段落和 run 格式。"""
    p = cell.paragraphs[0]
    _set_para_text_keep_style(p, new_text)
    for extra_p in cell.paragraphs[1:]:
        extra_p._element.getparent().remove(extra_p._element)


def _remove_element(el):
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _insert_para_after(ref_p: Paragraph, text: str, style_name: str = None) -> Paragraph:
    new_p_el = OxmlElement("w:p")
    ref_p._element.addnext(new_p_el)
    new_p = Paragraph(new_p_el, ref_p._parent)
    if style_name:
        try:
            new_p.style = style_name
        except Exception:
            pass
    new_p.text = text
    return new_p


def _make_table_loop(table, loop_var: str, fields):
    """
    将现有表格改造为 docxtpl {%tr for item in loop_var %} 动态表格，
    保留表头 (row 0) 和数据行 (row 1) 的全部单元格样式。
    """
    tbl_el = table._tbl
    rows = table.rows
    if len(rows) < 2:
        raise ValueError(f"表格 {loop_var} 至少需要表头+1行数据行")

    # 删除第 2 行之后的多余示例行
    for idx in range(len(rows) - 1, 1, -1):
        _remove_element(rows[idx]._tr)

    data_tr = table.rows[1]._tr
    # 克隆 data_tr 作为 {%tr for %} 和 {%tr endfor %} 行
    start_tr = deepcopy(data_tr)
    end_tr = deepcopy(data_tr)

    # 插入顺序：start_tr -> data_tr -> end_tr
    data_tr.addprevious(start_tr)
    data_tr.addnext(end_tr)

    # 填充 start_tr / end_tr（重新通过 table.rows 读取）
    start_row = table.rows[1]
    data_row = table.rows[2]
    end_row = table.rows[3]

    _set_cell_text_keep_style(start_row.cells[0], f"{{%tr for item in {loop_var} %}}")
    for c in start_row.cells[1:]:
        _set_cell_text_keep_style(c, "")

    for i, f in enumerate(fields):
        _set_cell_text_keep_style(data_row.cells[i], f"{{{{ item.{f} }}}}")

    _set_cell_text_keep_style(end_row.cells[0], "{%tr endfor %}")
    for c in end_row.cells[1:]:
        _set_cell_text_keep_style(c, "")


def convert_template(src_path: Path, dst_path: Path):
    doc = Document(str(src_path))

    # 1. 封面属性表 T[0]
    t0 = doc.tables[0]
    _set_cell_text_keep_style(t0.rows[0].cells[1], "{{ department }}")
    _set_cell_text_keep_style(t0.rows[1].cells[1], "{{ process_name }}")
    _set_cell_text_keep_style(t0.rows[2].cells[1], "{{ author }}")
    _set_cell_text_keep_style(t0.rows[3].cells[1], "{{ date }}")

    # 2. 文件版本表 T[1]
    t1 = doc.tables[1]
    _set_cell_text_keep_style(t1.rows[1].cells[0], "{{ date }}")
    _set_cell_text_keep_style(t1.rows[1].cells[3], "{{ author }}")

    # 3. 2.1 流程基础信息 T[2]
    t2 = doc.tables[2]
    _set_cell_text_keep_style(t2.rows[0].cells[1], "{{ engine }}")
    _set_cell_text_keep_style(t2.rows[1].cells[1], "{{ robot_type }}")
    _set_cell_text_keep_style(t2.rows[2].cells[1], "{{ flow_type }}")
    _set_cell_text_keep_style(t2.rows[3].cells[1], "{{ network_zone }}")
    _set_cell_text_keep_style(t2.rows[4].cells[1], "{{ package_name }}")

    # 4. 2.3 节点校验设计 T[3]
    _make_table_loop(
        doc.tables[3],
        "node_checks",
        ["system", "page", "integrity_check", "human_review", "risk_handling"],
    )

    # 5. 3.2.1 parameters 参数说明 T[5]
    _make_table_loop(
        doc.tables[5],
        "input_params",
        ["name", "type", "required", "desc"],
    )

    # 6. 删除旧示例中的返回参数表 T[6]
    _remove_element(doc.tables[6]._tbl)

    # 7. 4. 流程业务日志 T[6] (原 T[7])
    _make_table_loop(doc.tables[6], "logs", ["step", "content"])

    # 8. 5. 异常处理 T[7] (原 T[8])
    _make_table_loop(
        doc.tables[7],
        "exceptions",
        ["module", "desc", "handling", "type", "notify"],
    )

    # 9. 7.1 Asset T[8] (原 T[9])
    _make_table_loop(doc.tables[8], "assets", ["name", "type", "desc", "value"])

    # 10. 6. 数据交互及存储方式：克隆 Asset 表格样式放到“示例：”后面
    p_data_example = None
    for p in doc.paragraphs:
        if p.text.strip().startswith("示例："):
            p_data_example = p
            break
    if p_data_example is not None:
        _set_para_text_keep_style(p_data_example, "涉及的数据文件清单如下：")
        # 创建一个 5 列表格，复用原表格 Grid 样式
        data_tbl = doc.add_table(rows=4, cols=5)
        data_tbl.style = doc.tables[8].style
        headers = ["文件名", "描述", "文件格式", "数据来源", "存储位置"]
        for i, h in enumerate(headers):
            _set_cell_text_keep_style(data_tbl.rows[0].cells[i], h)
            # 复制表头底色
            src_tcPr = doc.tables[8].rows[0].cells[min(i, 3)]._tc.tcPr
            if src_tcPr is not None:
                for child in src_tcPr:
                    if child.tag.endswith("shd"):
                        data_tbl.rows[0].cells[i]._tc.get_or_add_tcPr().append(deepcopy(child))
        _set_cell_text_keep_style(data_tbl.rows[1].cells[0], "{%tr for item in data_files %}")
        for i, f in enumerate(["name", "desc", "fmt", "source", "storage"]):
            _set_cell_text_keep_style(data_tbl.rows[2].cells[i], f"{{{{ item.{f} }}}}")
        _set_cell_text_keep_style(data_tbl.rows[3].cells[0], "{%tr endfor %}")
        p_data_example._element.addnext(data_tbl._tbl)

    # 11. 段落内容替换
    paras = doc.paragraphs

    # 2.2 高阶业务流程图代码插入
    for p in paras:
        if p.text.strip().startswith("RPA高阶业务流程图是以图示的形式"):
            _insert_para_after(p, "{{ mermaid_flowchart }}")
            break

    # 3.1 背景介绍 & RPA主要流程说明
    for i, p in enumerate(paras):
        t = p.text.strip()
        if t.startswith("背景介绍"):
            _set_para_text_keep_style(p, "背景介绍：{{ background }}")
        elif t == "RPA主要流程说明":
            # 其后 P[i+1]..P[i+4] 为原示例的 4 条列表
            _set_para_text_keep_style(paras[i + 1], "{%p for ov in overview_steps %}")
            _set_para_text_keep_style(paras[i + 2], "{{ ov }}")
            _set_para_text_keep_style(paras[i + 3], "{%p endfor %}")
            _remove_element(paras[i + 4]._element)
            break

    # 3.2.1 【流程名】 & 3.2.2 标题
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "【零售_下载抖店账单】":
            _set_para_text_keep_style(p, "【{{ process_name }}】")
        elif t == "零售_下载抖店账单" and p.style.name == "Heading 3":
            _set_para_text_keep_style(p, "{{ process_name }}")

    # 3.2.2 详细步骤区：从 "数据初始化" (Heading 4) 到 "流程业务日志" (Heading 1) 之前全部替换为动态循环
    start_idx = None
    end_idx = None
    cur_paras = doc.paragraphs
    for idx, p in enumerate(cur_paras):
        if start_idx is None and p.text.strip() == "数据初始化" and p.style.name == "Heading 4":
            start_idx = idx
        elif start_idx is not None and p.text.strip() == "流程业务日志" and p.style.name == "Heading 1":
            end_idx = idx
            break

    if start_idx is not None and end_idx is not None:
        # 保留 start_idx (Heading 4) 和 start_idx+1 (List Paragraph) 作为样式载体
        p_h4 = cur_paras[start_idx]
        p_list = cur_paras[start_idx + 1]

        # 在 p_h4 前插入循环开始
        p_loop_start = _insert_para_after(cur_paras[start_idx - 1], "{%p for step in steps %}")
        _set_para_text_keep_style(p_h4, "步骤 {{ step.idx }}：{{ step.title }}")

        _insert_para_after(p_h4, "{%p for d in step.details %}")
        # 把 p_list 移到循环体内（新建同样式段落更稳妥）
        list_style = p_list.style.name
        p_d_loop = p_h4. _element.getnext()  # {%p for d ... %}
        p_d_item = _insert_para_after(Paragraph(p_d_loop, p_h4._parent), "{{ d }}", style_name=list_style)
        p_d_end = _insert_para_after(p_d_item, "{%p endfor %}")
        p_img_start = _insert_para_after(p_d_end, "{%p for img in step.inline_images %}")
        p_img_item = _insert_para_after(p_img_start, "{{ img }}")
        p_img_end = _insert_para_after(p_img_item, "{%p endfor %}")
        _insert_para_after(p_img_end, "{%p endfor %}")

        # 删除原 start_idx+1 到 end_idx-1 的所有旧示例段落（含旧截图）
        for idx in range(end_idx - 1, start_idx, -1):
            _remove_element(cur_paras[idx]._element)

    dst_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst_path))
    print(f"Successfully converted template -> {dst_path}")


if __name__ == "__main__":
    base = Path(__file__).parent / "templates"
    convert_template(base / "SDD-零售_下载抖店账单V1.0.docx", base / "sdd_template.docx")
