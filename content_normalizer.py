"""把模型产出的 SDD 数据机械规范化（不调 API、不改语义）。

移植自 sdd-writer skill 的 auto_content.py：
- 资产名强制「流程名_中文名」，账号/密码合并成一条「凭据」，类型中文化
- 「重试次数」资产统一成整数，并同步异常处理里的「重试N次」
- 数据文件「存储区域」留空时给默认路径
- 截图按像素档位定宽并用 110 DPI 封顶（小图不放大，全屏图不缩水）
- 生成草稿阶段就把最常见的返工点点出来（待确认过多、日志/异常覆盖不到步骤、文件名过长）
"""
import re
import struct
from pathlib import Path
from typing import Any, Dict, List, Optional

CJK_RE = re.compile(r"[\u4e00-\u9fff]")
SEP_CHARS = "_-—– 　"
MAX_DPI = 110

ASSET_ZH = {
    "ACCOUNT": "账号", "ACCOUNTS": "账号", "USER": "用户名", "USERNAME": "用户名",
    "USERID": "用户ID", "PASSWORD": "密码", "PASSWD": "密码", "PWD": "密码",
    "TOKEN": "令牌", "ACCESSTOKEN": "访问令牌", "KEY": "密钥", "APIKEY": "接口密钥",
    "SECRET": "密钥", "URL": "接口地址", "ENDPOINT": "接口地址", "HOST": "主机地址",
    "PATH": "目录", "DIR": "目录", "FOLDER": "目录", "FILE": "文件", "CERT": "证书",
    "PHONE": "手机号", "MOBILE": "手机号", "EMAIL": "邮箱", "BANK": "银行账户",
    "CARDNO": "卡号", "COOKIE": "登录凭证", "SESSION": "会话凭证",
}

TYPE_ZH = {
    "参数": "参数", "变量": "参数", "凭据": "凭据", "credential": "凭据", "password": "凭据",
    "string": "字符", "str": "字符", "text": "字符", "int": "整数", "integer": "整数",
    "number": "整数", "bool": "布尔", "boolean": "布尔",
}


def has_cjk(text: str) -> bool:
    return bool(CJK_RE.search(text or ""))


def asset_suffix_zh(suffix: str) -> str:
    if has_cjk(suffix):
        return suffix
    key = re.sub(r"[^A-Za-z0-9]", "", suffix or "").upper()
    return ASSET_ZH.get(key, suffix)


def norm_type(value: str) -> str:
    text = (value or "").strip() or "参数"
    return TYPE_ZH.get(text.lower(), TYPE_ZH.get(text, text))


def normalize_assets(sdd: Dict[str, Any]) -> List[str]:
    """资产名 -> 流程名_中文名；类型中文化；账号密码合并成一条凭据。"""
    warnings: List[str] = []
    proc = re.sub(r"\s+", "", str(sdd.get("process_name") or "")).strip("_")
    rows: List[Dict[str, str]] = []

    for asset in sdd.get("assets") or []:
        if not isinstance(asset, dict):
            continue
        raw = str(asset.get("name") or "").strip()
        if not raw:
            continue
        suffix = raw
        if proc and raw.startswith(proc):
            suffix = raw[len(proc):].lstrip(SEP_CHARS)
        suffix = asset_suffix_zh(suffix)
        suffix = re.sub(r"[ \t　]+", "", suffix).strip(SEP_CHARS) or asset_suffix_zh(raw)
        if suffix and not has_cjk(suffix):
            warnings.append("资产名未能中文化，已保留原名：%s（请手工改成中文）" % suffix)
        rows.append({
            "name": "%s_%s" % (proc, suffix) if proc and suffix else (suffix or raw),
            "type": norm_type(str(asset.get("type") or "")),
            "desc": str(asset.get("desc") or "").strip(),
            "value": str(asset.get("value") or "").strip(),
        })

    # 账号 + 密码分开写 -> 合并成一条凭据（按行方要求）
    acc = next((i for i, a in enumerate(rows)
                if re.search(r"(账号|用户名|登录名)$", a["name"]) and a["type"] in ("字符", "凭据", "参数")), None)
    pwd = next((i for i, a in enumerate(rows)
                if re.search(r"(密码|口令)$", a["name"]) and a["type"] in ("字符", "凭据", "参数")), None)
    if acc is not None and pwd is not None and acc != pwd:
        acc_row, pwd_row = rows[acc], rows[pwd]
        rows = [a for i, a in enumerate(rows) if i not in (acc, pwd)]
        rows.append({
            "name": "%s_账号密码" % proc if proc else "账号密码",
            "type": "凭据",
            "desc": "登录凭据",
            "value": "用户名：%s，密码：%s" % (acc_row["value"] or "待确认", pwd_row["value"] or "待确认"),
        })
        warnings.append("已把账号/密码两条资产合并为一条凭据")

    sdd["assets"] = rows
    return warnings


def apply_table_defaults(sdd: Dict[str, Any]) -> List[str]:
    """数据文件存储路径补默认值；重试次数取整并同步异常处理文案。"""
    notes: List[str] = []
    proc = re.sub(r"\s+", "", str(sdd.get("process_name") or "")).strip("_")
    default_storage = "C:\\Robots\\%s\\Output" % proc if proc else "C:\\Robots\\Output"

    for row in sdd.get("data_files") or []:
        if not isinstance(row, dict):
            continue
        if not str(row.get("storage") or "").strip():
            row["storage"] = default_storage

    retry: Optional[str] = None
    for asset in sdd.get("assets") or []:
        if str(asset.get("name") or "").endswith("重试次数"):
            value = str(asset.get("value") or "").strip()
            if not value.isdigit():
                asset["value"] = "2"
                notes.append("「重试次数」资产值不是整数，已统一为 2")
            retry = asset["value"]
    if retry:
        for row in sdd.get("exceptions") or []:
            if not isinstance(row, dict):
                continue
            handling = str(row.get("handling") or "")
            fixed = re.sub(r"重试\d+次", "重试%s次" % retry, handling)
            if fixed != handling:
                row["handling"] = fixed
    return notes


def _png_size(path: Path):
    try:
        with open(path, "rb") as f:
            head = f.read(33)
        if head[:8] == b"\x89PNG\r\n\x1a\n":
            return struct.unpack(">II", head[16:24])
    except OSError:
        pass
    return 0, 0


def image_width_mm(path: Path) -> float:
    """按像素档位定宽，再用 110 DPI 封顶：全屏 15.5 / 对话框 11 / 控件 7.5 / 图标 4.5cm。

    返回毫米（Word 的 Mm() 直接可用），上限 171.9mm = 17.19cm 版心宽。
    """
    px_w, px_h = _png_size(Path(path))
    if not px_w:
        try:
            from PIL import Image
            with Image.open(path) as img:
                px_w, px_h = img.size
        except Exception:
            return 145.0
    base_cm = 15.5 if px_w >= 800 else 11.0 if px_w >= 400 else 7.5 if px_w >= 200 else 4.5
    base_cm = min(base_cm, px_w / float(MAX_DPI) * 2.54)
    return round(min(base_cm, 17.19) * 10, 1)


# ----------------------------------------------------------------- 正文措辞
# 模型爱写的两类废话：①每条动作后面都挂“失败时重试N次” ②“读取Asset中的流程名_XX”
_ASSET_REF_RE = re.compile(r"(读取|获取|使用|传入|写入)\s*Asset\s*中的\s*")
_ASSET_WORD_RE = re.compile(r"Asset\s*中的\s*")
# 「，输入失败时重试2次，仍失败则抛出业务异常并截图。」「，超时则重试3次，仍失败则……。」
_RETRY_CLAUSE_RE = re.compile(
    r"[，,；;]\s*(?:[^，。；;]{0,10}?(?:失败时|超时则|则))?"
    r"[^，。；;]*?重试\s*\d+\s*次[^，。；;]*?"
    r"(?:[，,]\s*仍失败[^。；;]*)?(?=[。；;]|$)"
)
# 纯输入 / 读资产类动作：失败没有“重试输入”的意义，重试只属于启动、等待、提交、校验
_PURE_INPUT_RE = re.compile(r"^\s*(?:在[^，。]{0,24}?)?(输入|填入|键入|录入)")
_PURE_READ_RE = re.compile(r"^\s*(?:读取|获取)(?![^，。]*点击)")
MAX_RETRY_PER_STEP = 2


def asset_prefixes(sdd: Dict[str, Any]) -> List[str]:
    """从资产清单里推出正文里会出现的前缀（如 DCOM网关_管理员密码 -> DCOM网关_）。

    同时收进前缀的第一段（DCOM网关_自动登录 -> DCOM网关），因为模型写正文时
    常把流程名缩成短前缀，只用一个前缀规则会漏掉。
    """
    proc = re.sub(r"\s+", "", str(sdd.get("process_name") or "")).strip("_")
    found = {proc} if proc else set()
    for asset in sdd.get("assets") or []:
        name = str(asset.get("name") or "").strip()
        if "_" in name:
            prefix = name.rsplit("_", 1)[0]
            found.add(prefix)
            head = prefix.split("_")[0]
            if len(head) >= 2 and has_cjk(head):
                found.add(head)
    return sorted((p for p in found if p), key=len, reverse=True)


def _strip_asset_refs(text: str, prefixes: List[str]) -> str:
    """去掉「Asset中的」与资产前缀，正文只留业务对象名。"""
    out = _ASSET_REF_RE.sub(lambda m: m.group(1), text)
    out = _ASSET_WORD_RE.sub("", out)
    for prefix in prefixes:
        out = out.replace(prefix + "_", "")
    out = re.sub(r"[ \t]{2,}", " ", out)
    return out


def _drop_retry_clause(text: str) -> str:
    out = _RETRY_CLAUSE_RE.sub("", text)
    out = re.sub(r"[，,]{2,}", "，", out)
    out = re.sub(r"[，,]\s*(?=[。；;])", "", out)
    return out


def polish_wording(sdd: Dict[str, Any]) -> Dict[str, int]:
    """把步骤正文的措辞收敛到人工 SDD 的写法。

    - 「读取Asset中的流程名_管理员密码」-> 「读取管理员密码」
    - 输入 / 读资产这类纯动作不写重试；每个步骤最多保留 2 处重试表述
    """
    prefixes = asset_prefixes(sdd)
    stats = {"asset_ref": 0, "retry_dropped": 0, "steps": 0}

    for step in sdd.get("steps") or []:
        if not isinstance(step, dict):
            continue
        details = [str(d).strip() for d in (step.get("details") or []) if str(d).strip()]
        polished: List[str] = []
        step_retry = 0
        for detail in details:
            before = detail
            text = _strip_asset_refs(detail, prefixes)
            if text != before:
                stats["asset_ref"] += 1

            if "重试" in text:
                pure_input = bool(_PURE_INPUT_RE.match(text)) and "点击" not in text
                pure_read = bool(_PURE_READ_RE.match(text)) and "等待" not in text
                over_budget = step_retry >= MAX_RETRY_PER_STEP
                if pure_input or pure_read or over_budget:
                    trimmed = _drop_retry_clause(text)
                    if trimmed != text:
                        stats["retry_dropped"] += 1
                        text = trimmed
                else:
                    step_retry += 1
            if text:
                polished.append(text)
        step["details"] = polished
        stats["steps"] += 1
    return stats


def count_retry(sdd: Dict[str, Any]) -> int:
    """统计步骤正文里的重试表述条数，用于审校提示。"""
    total = 0
    for step in sdd.get("steps") or []:
        if not isinstance(step, dict):
            continue
        total += sum(1 for d in (step.get("details") or []) if "重试" in str(d))
    return total


def checklist(sdd: Dict[str, Any]) -> List[str]:
    """生成后立刻能点出来的返工点，供界面「审校清单」展示。"""
    warnings: List[str] = []
    steps = [s for s in (sdd.get("steps") or []) if isinstance(s, dict)]
    titles = [str(s.get("title") or "").strip() for s in steps if str(s.get("title") or "").strip()]
    imgs = sum(len(s.get("images") or []) for s in steps)

    if len(steps) < min(8, imgs):
        warnings.append("步骤 %d 个少于截图 %d 张，建议按「不同页面/窗口单独成步」拆细" % (len(steps), imgs))

    logs = [str(x.get("step") or "") for x in (sdd.get("logs") or []) if isinstance(x, dict)]
    excs = [str(x.get("module") or "") for x in (sdd.get("exceptions") or []) if isinstance(x, dict)]
    miss_log = [t for t in titles if t not in logs]
    miss_exc = [t for t in titles if t not in excs]
    if miss_log:
        warnings.append("第 4 章日志缺少步骤：%s" % "、".join(miss_log[:5]))
    if len(logs) < len(titles) * 2:
        warnings.append("日志 %d 行，基线约 2 条/步（目标 ≥ %d 行）" % (len(logs), len(titles) * 2))
    if miss_exc:
        warnings.append("第 5 章异常缺少步骤：%s" % "、".join(miss_exc[:5]))
    if len(excs) < len(titles) + 1:
        warnings.append("异常 %d 行，目标 ≥ 步骤数+1（补失败分支与「异常通知失败」）" % len(excs))

    long_names = [str(r.get("name") or "") for r in (sdd.get("data_files") or [])
                  if isinstance(r, dict) and len(re.sub(r"\.\w+$", "", str(r.get("name") or ""))) > 10]
    if long_names:
        warnings.append("数据文件名过长（第 6 章文件名列仅 3.6cm）：%s" % "、".join(long_names[:3]))

    todo = sum(str(v).count("待确认") for v in _flatten(sdd))
    if todo > 2:
        warnings.append("全文「待确认」%d 处，超出 2 处预算；能按行业默认的项不要留待确认" % todo)

    retries = count_retry(sdd)
    if retries > len(titles) + 2:
        warnings.append("步骤正文有 %d 处「重试」表述（建议 ≤ 步骤数+2，%d 条）：输入/读资产类动作不需要写重试"
                        % (retries, len(titles) + 2))
    return warnings


def _flatten(obj) -> List[str]:
    if isinstance(obj, str):
        return [obj]
    if isinstance(obj, dict):
        out: List[str] = []
        for value in obj.values():
            out.extend(_flatten(value))
        return out
    if isinstance(obj, (list, tuple)):
        out = []
        for value in obj:
            out.extend(_flatten(value))
        return out
    return [str(obj)]
