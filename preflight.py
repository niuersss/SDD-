"""生成前结构校验：把「生成后才发现」的问题挡在渲染之前。

对应 sdd-writer skill 的 validate_content.py，但直接吃内存里的 sdd_data，
不落 JSON 文件；ERROR 会中止本次导出（不产出半成品文档），WARN 只提示。
"""
from pathlib import Path
from typing import Any, Dict, List, Tuple

ERROR = "ERROR"
WARN = "WARN"
PASS = "PASS"

ASSET_TYPES = ("参数", "凭据", "字符", "整数", "布尔")


def _rows(sdd: Dict[str, Any], key: str) -> List[Dict[str, Any]]:
    return [x for x in (sdd.get(key) or []) if isinstance(x, dict)]


def run(sdd: Dict[str, Any], img_dir: Path) -> Tuple[List[Tuple[str, str, str]], List[Tuple[str, str]]]:
    """返回 ((level, item, detail) 列表, (level, message) 列表)。"""
    rows: List[Tuple[str, str, str]] = []

    def add(level: str, item: str, detail: str = "") -> None:
        rows.append((level, item, detail))

    proc = str(sdd.get("process_name") or "").strip()
    if not proc:
        add(ERROR, "流程名", "process_name 为空，封面与 3.2.2 标题会留空")
    elif "_" not in proc:
        add(WARN, "流程名格式", "%s（建议「业务模块_流程名」）" % proc)

    steps = _rows(sdd, "steps")
    if not steps:
        add(ERROR, "流程步骤", "steps 为空，3.2 无法生成")
    if len(steps) < 3:
        add(WARN, "步骤数", "仅 %d 个步骤（基线 4~8 个）" % len(steps))
    for idx, step in enumerate(steps, 1):
        title = str(step.get("title") or "").strip()
        details = [str(d).strip() for d in (step.get("details") or []) if str(d).strip()]
        if not title:
            add(ERROR, "步骤标题", "第 %d 个步骤没有 title" % idx)
        if len(details) < 2:
            add(WARN, "步骤条目", "「%s」只有 %d 条原子操作（基线 3~5 条）" % (title or idx, len(details)))
        for img in step.get("images") or []:
            name = Path(str(img)).name
            if img_dir and not (Path(img_dir) / name).exists():
                add(ERROR, "截图缺失", "「%s」引用了不存在的截图 %s" % (title or idx, name))

    params = _rows(sdd, "input_params")
    if not params:
        add(WARN, "3.2.1 入参", "无接口入参，将输出「本流程由定时排班/手动触发，无接口入参。」")
    for item in params:
        if not str(item.get("name") or "").strip():
            add(WARN, "入参字段", "存在没有字段名的入参行")

    if not _rows(sdd, "node_checks"):
        add(WARN, "2.3 节点校验", "node_checks 为空，表格只有表头")
    if not _rows(sdd, "logs"):
        add(WARN, "第 4 章日志", "logs 为空")
    if not _rows(sdd, "exceptions"):
        add(WARN, "第 5 章异常", "exceptions 为空")
    if not _rows(sdd, "data_files"):
        add(WARN, "第 6 章数据文件", "data_files 为空")
    if not _rows(sdd, "assets"):
        add(WARN, "7.1 Asset", "assets 为空")

    for asset in _rows(sdd, "assets"):
        name = str(asset.get("name") or "")
        if name and proc and not name.startswith(proc + "_"):
            add(WARN, "Asset 前缀", "%s 不以「%s_」开头" % (name, proc))
        typ = str(asset.get("type") or "")
        if typ and typ not in ASSET_TYPES:
            add(WARN, "Asset 类型", "%s 的类型「%s」不是 参数/凭据/字符/整数/布尔" % (name, typ))

    for row in _rows(sdd, "data_files"):
        if len(str(row.get("name") or "")) > 16:
            add(WARN, "数据文件名", "%s 偏长（第 6 章文件名列 3.6cm）" % row.get("name"))

    messages = [(level, "%s：%s" % (item, detail) if detail else item)
                for level, item, detail in rows if level != PASS]
    return rows, messages


def has_error(rows: List[Tuple[str, str, str]]) -> bool:
    return any(r[0] == ERROR for r in rows)


def summary(rows: List[Tuple[str, str, str]]) -> str:
    errors = sum(1 for r in rows if r[0] == ERROR)
    warns = sum(1 for r in rows if r[0] == WARN)
    return "%d 项必须修、%d 项建议修" % (errors, warns)
