"""
生成标准 RPA SDD Word 模板 (templates/sdd_template.docx)
完全对齐用户提供的 8 章节 SDD 规范，静态内容固化在模板中以实现零 Token 消耗。
"""
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def _set_cell_bg(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _add_table(doc: Document, headers, rows_data):
    table = doc.add_table(rows=1 + len(rows_data), cols=len(headers))
    table.style = "Table Grid"
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        _set_cell_bg(cell, "D9E2F3")
        for p in cell.paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(10)
    for r_idx, row_vals in enumerate(rows_data, start=1):
        for c_idx, val in enumerate(row_vals):
            cell = table.rows[r_idx].cells[c_idx]
            cell.text = val
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9.5)
    doc.add_paragraph("")
    return table


def _add_dynamic_table(doc: Document, headers, loop_var: str, fields):
    """创建支持 docxtpl {%tr for %} 的动态表格。"""
    ncols = len(headers)
    table = doc.add_table(rows=4, cols=ncols)
    table.style = "Table Grid"

    # 表头
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        _set_cell_bg(cell, "D9E2F3")
        for p in cell.paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(10)

    # Jinja2 循环开始行
    table.rows[1].cells[0].text = f"{{%tr for item in {loop_var} %}}"
    # 数据行
    for i, f in enumerate(fields):
        cell = table.rows[2].cells[i]
        cell.text = f"{{{{ item.{f} }}}}"
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.size = Pt(9.5)
    # Jinja2 循环结束行
    table.rows[3].cells[0].text = "{%tr endfor %}"
    doc.add_paragraph("")
    return table


def build_sdd_template(output_path: Path):
    doc = Document()

    # 全局中文字体设置
    style = doc.styles["Normal"]
    style.font.name = "微软雅黑"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    style.font.size = Pt(10.5)

    # 封面标题
    title = doc.add_heading("RPA 解决方案设计文档", level=0)
    subtitle = doc.add_paragraph("（Solution Definition Document）")
    subtitle.runs[0].font.size = Pt(14)
    subtitle.runs[0].font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    _add_table(
        doc,
        ["项目属性", "内容"],
        [
            ["部门", "{{ department }}"],
            ["流程名称", "{{ process_name }}"],
            ["编写人员", "{{ author }}"],
            ["编写日期", "{{ date }}"],
        ],
    )

    doc.add_heading("文件版本", level=2)
    _add_table(
        doc,
        ["发布日期", "版本", "描述", "编者"],
        [["{{ date }}", "1.0", "建立文档", "{{ author }}"]],
    )

    doc.add_heading("文件版本维护策略", level=2)
    doc.add_paragraph(
        "当业务需求发生变更（新增、删除或修改）时，应同步更新本文档中的高阶业务流程图、"
        "节点校验设计、整体说明、流程步骤详解、流程业务日志、异常处理、数据交互及 Asset 资产表；"
        "当涉及的业务系统界面发生显性变化时，应同步更新对应系统界面截图。"
    )
    doc.add_page_break()

    # 1. 介绍
    doc.add_heading("1. 介绍", level=1)
    doc.add_heading("1.1. SDD定义", level=2)
    doc.add_paragraph(
        "解决方案设计文档 (SDD) 是基于流程定义文档（PDD）或业务需求基础上对流程自动化解决方案的设计进行描述。"
        "文档通过流程图、表格以及描述的方式，在高阶流程和详细流程两个层次上描述自动化方案设计，"
        "包含流程步骤、异常处理方式、机器人启动和触发方式、相关数据及潜在风险。"
    )
    doc.add_heading("1.2. 名词解释", level=2)
    doc.add_paragraph("RPA运营平台：管理工具，用户通过运营平台启动流程，查看运行情况，记录、修改资产等。")
    doc.add_paragraph("预警：程序运行过程中遭遇错误时，机器人调用接口通过工作平台或邮件通知相关人员。")
    doc.add_paragraph("工作目录：机器人运行时临时存放相关数据的文件夹，流程结束后清理。")

    # 2. 解决方案高阶概览
    doc.add_heading("2. 解决方案高阶概览", level=1)
    doc.add_heading("2.1. 流程基础信息", level=2)
    _add_table(
        doc,
        ["配置项", "内容"],
        [
            ["引擎", "{{ engine }}"],
            ["机器人类型", "{{ robot_type }}"],
            ["流程类型", "{{ flow_type }}"],
            ["业务环境网段", "{{ network_zone }}"],
            ["Package Name", "{{ package_name }}"],
        ],
    )

    doc.add_heading("2.2. 高阶业务流程图", level=2)
    doc.add_paragraph("主干业务流转如下（可在 Mermaid 渲染器中预览以下流程图代码）：")
    p_mmd = doc.add_paragraph("{{ mermaid_flowchart }}")
    p_mmd.runs[0].font.size = Pt(9)

    doc.add_heading("2.3. 节点校验设计", level=2)
    _add_dynamic_table(
        doc,
        ["环境/系统", "页面/操作", "页面完整性判断", "人工介入审核", "风险提示及处理"],
        "node_checks",
        ["system", "page", "integrity_check", "human_review", "risk_handling"],
    )

    # 3. 详细解决方案描述
    doc.add_heading("3. 详细解决方案描述", level=1)
    doc.add_heading("3.1. 整体说明", level=2)
    doc.add_paragraph("【背景介绍】{{ background }}")
    doc.add_paragraph("【RPA主要流程说明】")
    doc.add_paragraph("{%p for ov in overview_steps %}")
    doc.add_paragraph("• {{ ov }}")
    doc.add_paragraph("{%p endfor %}")

    doc.add_heading("3.2. 流程步骤详解", level=2)
    doc.add_heading("3.2.1. 入参信息", level=3)
    _add_dynamic_table(
        doc,
        ["字段", "类型及长度", "是否必填", "描述"],
        "input_params",
        ["name", "type", "required", "desc"],
    )

    doc.add_heading("3.2.2. {{ process_name }}", level=3)
    doc.add_paragraph("{%p for step in steps %}")
    p_step = doc.add_paragraph("步骤 {{ step.idx }}：{{ step.title }}")
    p_step.runs[0].bold = True
    doc.add_paragraph("{%p for d in step.details %}")
    doc.add_paragraph("  - {{ d }}")
    doc.add_paragraph("{%p endfor %}")
    doc.add_paragraph("{%p for img in step.inline_images %}")
    doc.add_paragraph("{{ img }}")
    doc.add_paragraph("{%p endfor %}")
    doc.add_paragraph("{%p endfor %}")

    # 4. 流程业务日志
    doc.add_heading("4. 流程业务日志", level=1)
    _add_dynamic_table(
        doc,
        ["流程步骤", "输出日志内容"],
        "logs",
        ["step", "content"],
    )

    # 5. 异常处理
    doc.add_heading("5. 异常处理", level=1)
    _add_dynamic_table(
        doc,
        ["流程模块", "描述", "异常处理", "异常类型", "异常通知"],
        "exceptions",
        ["module", "desc", "handling", "type", "notify"],
    )

    # 6. 数据交互及存储方式
    doc.add_heading("6. 数据交互及存储方式", level=1)
    _add_dynamic_table(
        doc,
        ["文件名", "描述", "文件格式", "数据来源", "存储位置"],
        "data_files",
        ["name", "desc", "fmt", "source", "storage"],
    )

    # 7. 代码设计描述
    doc.add_heading("7. 代码设计描述", level=1)
    doc.add_heading("7.1. Asset", level=2)
    _add_dynamic_table(
        doc,
        ["NAME", "TYPE", "DESCRIPTION", "VALUE"],
        "assets",
        ["name", "type", "desc", "value"],
    )

    # 8. 流程假设及风险
    doc.add_heading("8. 流程假设及风险", level=1)
    doc.add_heading("8.1. 技术假设", level=2)
    doc.add_paragraph("• 业务环境与业务系统稳定，不同操作的返回状态可控可知。")
    doc.add_paragraph("• 机器人部署在独立的实体机或虚拟机中，分辨率和屏幕缩放比例固定一致。")
    doc.add_heading("8.2. 业务假设", level=2)
    doc.add_paragraph("• 机器人账号拥有目标系统的相应操作权限，且运行期间不受人为中断。")
    doc.add_heading("8.3. 风险", level=2)
    doc.add_paragraph(
        "• 当目标系统界面改版、业务规则或输入数据格式发生变化时，需对机器人进行重新配置与回归测试。"
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


if __name__ == "__main__":
    out = Path(__file__).parent / "templates" / "sdd_template.docx"
    build_sdd_template(out)
    print(f"Template generated: {out}")
