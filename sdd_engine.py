"""
DeepSeek SDD 方案生成与 docxtpl 渲染引擎
核心省 Token 策略：
1. 固定精简 System Prompt（利用 DeepSeek 自动前缀缓存，命中部分享 90% 折扣）。
2. 单次 JSON Mode 调用完成所有动态章节抽取与推理，避免多轮对话重复烧 Input Token。
3. 静态章节（介绍、名词解释、标准假设与风险）全部固化在 Word 模板中，零 Token 消耗。
4. 截图不转 base64 传给模型，仅传 [截图:img_xx.png] 锚点，最后由本地 docxtpl 插回文档。
"""
import json
import os
import re
from datetime import date
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Mm, Pt
from docx.text.paragraph import Paragraph
from docxtpl import DocxTemplate, InlineImage
import httpx
from openai import OpenAI

from visio_flowchart import render_visio_flowchart
from content_normalizer import (
    apply_table_defaults,
    checklist,
    image_width_mm,
    normalize_assets,
    polish_wording,
)
from postprocess import postprocess, replace_placeholder_with_picture

# 固定不变的 System Prompt 前缀（利于 DeepSeek Context Caching 命中）
SYSTEM_PROMPT = """你是资深RPA架构师。根据用户提供的非标/标准需求文本，输出严格符合以下JSON结构的SDD技术方案（中文，简洁专业，严禁编造无关系统名）：
{
  "process_name": "规范流程名(如:零售_下载抖店账单)",
  "department": "使用/研发部门",
  "background": "2~3句业务背景",
  "overview_steps": ["主干流程步骤1", "步骤2"],
  "node_checks": [
    {"system": "系统名", "page": "页面/操作", "integrity_check": "校验条件", "human_review": "否/是", "risk_handling": "重试N次后抛异常提示..."}
  ],
  "input_params": [
    {"name": "参数名", "type": "string(256)", "required": "是/否", "desc": "用途说明"}
  ],
  "steps": [
    {"title": "子模块名(如:数据初始化/登录系统/核心业务/结果回传)", "details": ["原子操作1", "原子操作2"], "images": ["img_01.png"]}
  ],
  "logs": [
    {"step": "对应steps.title", "content": "日志内容(不含敏感数据)"}
  ],
  "exceptions": [
    {"module": "对应steps.title", "desc": "异常上下文", "handling": "重试/跳过/停止", "type": "业务异常/系统异常", "notify": "告警提示文案"}
  ],
  "data_files": [
    {"name": "文件名(含变量格式)", "desc": "用途", "fmt": "xlsx/csv/json", "source": "来源", "storage": "存储路径"}
  ],
  "assets": [
    {"name": "资产名", "type": "参数/凭据", "desc": "说明", "value": "值或占位符"}
  ],
  "flowchart": {
    "lanes": ["RPA控制台", "业务系统", "共享目录"],
    "nodes": [
      {"id": "n1", "label": "每月定时触发", "lane": 0, "row": 0, "type": "terminal"},
      {"id": "n2", "label": "读取主体清单与所属期间", "lane": 0, "row": 1},
      {"id": "d1", "label": "数据是否完整", "lane": 0, "row": 3, "type": "decision"}
    ],
    "edges": [{"from": "n1", "to": "n2"}, {"from": "d1", "to": "n3", "label": "是"},
              {"from": "d1", "to": "n4", "label": "否"}]
  }
}
要求：
1. 若需求含[截图:img_xx.png]，将文件名准确归入对应step的images数组；无截图则为空数组[]。每张图只引用一次，严禁编造不存在的文件名。
2. steps是3.2的骨架：首步为环境/进程初始化，末步为失败通知与清理；中间按「页面/窗口切换 + 动作」拆分，不要按需求里的「步骤一/步骤二」粗分。通常6~10步；每个[截图]锚点至少落在一个步骤，一张图覆盖多个动作时按动作再拆。
3. 只输出合法JSON，不要Markdown代码块或多余解释。
4. flowchart画成跨职能泳道图（对齐行方既有SDD的高阶业务流程图）：
   a) lanes写2~4个真实的系统/角色名（如 RPA控制台、OA与全税系统、内网共享目录），不要写“系统A/B”；
   b) nodes共6~9个，每个节点给 lane（泳道序号，0起）和 row（行号，沿流程自上而下递增）；开始/结束用 terminal，判断用 decision，其余普通步骤；
   c) 判断节点的每条出边必须写「是」或「否」；分支目标的行号至少比判断节点大1，两条分支彼此错开一行（是→判断行+1，否→判断行+2），不要与判断同行；
   d) 回环（比如返回继续处理下一条）允许，但只连一个节点，不要画成多条交叉线；label全部中文。
5. assets的name必须是「process_name + 下划线 + 中文名称」的格式，且整串为中文，例如 零售_下载抖店账单_抖店账号；严禁使用 ACCOUNT、PASSWORD 这类纯英文名。账号与密码必须合并为一条「凭据」，value写「用户名：xxx，密码：xxx」；证书、异常通知工号、重试次数各自单独成资产，名称带场景（如「生产环境证书名称」「异常通知工号」）；值未知写「待确认」，禁止编造账号密码。
6. steps[].details是交付文档的主体，必须写到可直接照做的粒度，规则如下：
   a) 每个steps写4~6条，每条只描述一个原子操作，按执行先后排列，不得把多个动作挤进一条；
   b) 每条40~120字，写清：操作动作 + 定位的界面元素原文（窗口标题/按钮/输入框/菜单名）+ 等待或判定条件（如“最长等待60秒”）；不要把“失败时重试N次/抛异常并截图”挂到每一条上——只写在真正需要重试的那一条（启动程序、等待页面加载、点击登录或提交、下载/结果校验），其余条目只写动作与判定；
   c) 正文只写业务对象名，例如“输入管理员密码”“读取通知员工号”；不要写“读取Asset中的XX”“Asset中的”或带流程名前缀的资产全名（如 DCOM网关_管理员密码），完整资产名只在第7章列出；涉及文件路径写完整路径，涉及循环写清循环对象；
   d) 不要在details里自己写 1. 2. 3. 序号，序号由导出程序统一添加。
7. 语言风格对齐人工SDD：陈述句、动宾结构、不用“我们/您/建议”，不写“具体操作如下”这类空话。
8. logs覆盖每一个steps.title，每个步骤2条左右（登录、证书、结果校验、通知类步骤2~3条），总行数≥steps数×2；日志内容禁止含账号、密码、身份证等敏感数据。
9. exceptions覆盖每一个可能失败的步骤，并把「异常通知失败」单独列一条，总行数目标≥steps数+1；必须区分业务异常与系统异常；handling统一写「重试N次后停止并预警 / 不重试直接预警 / 跳过继续」。
10. 全文「待确认」总量控制在2处以内：只有需求确实没给、又无法用行业默认值的才写（如证书名称、通知人工号）；存储路径、重试次数、文件名一律给默认值。
11. data_files至少列出运行日志与失败截图（或实际的输入/输出文件）；文件名≤10个汉字（第6章文件名列仅3.6cm），带日期变量的把格式写进desc而不是文件名；storage写具体目录（如 C:\Robots\流程名\Output）。
12. node_checks按「一个界面一行」拆：进程检测、程序启动/初始化等待、客户端账号登录、业务用户登录、证书选择、结果校验各一行，目标5~7行。
13. 出现「重试次数」Asset时其value必须是整数（默认2），exceptions里的「重试N次」与之一致。
14. overview_steps写5~8条主干步骤，与steps的title一一对应，供3.1的整体说明使用。
15. 「重试」是有成本的处置手段，不是每条动作的标配：全文出现「重试」的条目总数控制在 steps数+2 以内，每个步骤最多2条；输入框输入、读取资产、勾选、页面跳转这类动作不写重试，其失败处理统一在第5章异常处理里描述。"""

# 资产名英文兜底词典：模型偶尔输出纯英文名时，尽量翻成中文，保证资产名满足“流程名_中文名”
_ASSET_NAME_ZH = {
    "ACCOUNT": "账号",
    "ACCOUNTS": "账号",
    "USER": "用户名",
    "USERNAME": "用户名",
    "USERID": "用户ID",
    "PASSWORD": "密码",
    "PASSWD": "密码",
    "PWD": "密码",
    "TOKEN": "令牌",
    "ACCESSTOKEN": "访问令牌",
    "KEY": "密钥",
    "APIKEY": "接口密钥",
    "SECRET": "密钥",
    "URL": "接口地址",
    "ENDPOINT": "接口地址",
    "HOST": "主机地址",
    "PATH": "目录",
    "DIR": "目录",
    "FOLDER": "目录",
    "FILE": "文件",
    "CERT": "证书",
    "PHONE": "手机号",
    "MOBILE": "手机号",
    "EMAIL": "邮箱",
    "BANK": "银行账户",
    "CARDNO": "卡号",
}

_CJK_RE = re.compile(r"[\u4e00-\u9fff]")
_SEP_CHARS = "_-—– 　"


def _has_cjk(text: str) -> bool:
    return bool(_CJK_RE.search(text or ""))


def _asset_suffix_to_zh(suffix: str) -> str:
    """资产名英文部分翻成中文；翻不出就原样返回（由上层提示人工修改）。"""
    if _has_cjk(suffix):
        return suffix
    key = re.sub(r"[^A-Za-z0-9]", "", suffix or "").upper()
    return _ASSET_NAME_ZH.get(key, suffix)


def normalize_asset_names(sdd_data: Dict[str, Any]) -> List[str]:
    """
    把 assets 规范成「流程名称_实际名称」且为中文，并把账号/密码合并成一条凭据。

    实现已迁到 content_normalizer（与 skill 的 auto_content.py 对齐），
    这里保留原函数名以免调用方改动。返回“需要人工确认”的提示列表。
    """
    return normalize_assets(sdd_data)


# DeepSeek deepseek-chat 单次输出上限（超过会直接报错）
MAX_OUTPUT_TOKENS_LIMIT = 8192


class SDDGenerateError(RuntimeError):
    """生成阶段的异常，携带可读原因与已消耗的 Token 统计，便于界面给出可操作的提示。"""

    def __init__(self, message: str, reason: str = "api", stats: Optional[Dict[str, Any]] = None):
        super().__init__(message)
        self.reason = reason  # truncated / bad_json / api
        self.stats = stats or {}


def _strip_code_fence(raw: str) -> str:
    """去掉 ```json ... ``` 围栏，只留正文。"""
    text = (raw or "").strip()
    if text.startswith("```"):
        lines = [ln for ln in text.splitlines() if not ln.strip().startswith("```")]
        text = "\n".join(lines).strip()
    return text


def _extract_json(raw: str) -> Dict[str, Any]:
    """
    宽容地解析模型返回的 JSON：
    先去代码块围栏，再尝试截取第一个 { 到最后一个 } 的片段。
    """
    text = _strip_code_fence(raw)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        start, end = text.find("{"), text.rfind("}")
        if start != -1 and end > start:
            return json.loads(text[start:end + 1])
        raise


def build_user_prompt(
    requirement_text: str,
    target_engine: str = "UiBot",
    robot_type: str = "无人值守",
    extra_hint: str = "",
) -> str:
    """组装精简的用户输入 Prompt。"""
    parts = [f"目标引擎:{target_engine} | 机器人类型:{robot_type}"]
    if extra_hint.strip():
        parts.append(f"补充约束:{extra_hint.strip()}")
    parts.append("---需求正文---")
    parts.append(requirement_text.strip())
    return "\n".join(parts)


def _build_stats(resp: Any, attempts: int, max_tokens_used: int) -> Dict[str, Any]:
    """把 API usage 折算成界面要展示的统计与预估费用。"""
    usage = resp.usage
    prompt_tokens = getattr(usage, "prompt_tokens", 0) or 0
    completion_tokens = getattr(usage, "completion_tokens", 0) or 0
    cache_hit = getattr(usage, "prompt_cache_hit_tokens", 0) or 0
    cache_miss = max(0, prompt_tokens - cache_hit)

    # 粗略估算 DeepSeek-chat 费用（参考：缓存未命中 ¥2/M，缓存命中 ¥0.2/M，输出 ¥8/M）
    est_cost_rmb = (cache_miss * 2.0 + cache_hit * 0.2 + completion_tokens * 8.0) / 1_000_000

    return {
        "prompt_tokens": prompt_tokens,
        "cache_hit_tokens": cache_hit,
        "completion_tokens": completion_tokens,
        "total_tokens": prompt_tokens + completion_tokens,
        "est_cost_rmb": round(est_cost_rmb, 5),
        "finish_reason": resp.choices[0].finish_reason,
        "attempts": attempts,
        "max_tokens_used": max_tokens_used,
    }


def generate_sdd_json(
    api_key: str,
    requirement_text: str,
    target_engine: str = "UiBot",
    robot_type: str = "无人值守",
    extra_hint: str = "",
    max_tokens: int = 3200,
    base_url: str = "https://api.deepseek.com",
    model: str = "deepseek-chat",
    auto_escalate: bool = True,
    cancel_check: Optional[Callable[[], bool]] = None,
    http_client: Optional[Any] = None,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """
    调用 DeepSeek API 生成结构化 SDD JSON，并返回 Token 用量统计。

    截断保护：若 finish_reason 为 length（输出被 max_tokens 截断），
    自动把 max_tokens 翻倍重试一次；仍截断则抛出 reason="truncated" 的异常。

    可取消：传入 cancel_check（返回 True 表示取消）后，每次请求前后都会检查；
    界面同时可关闭传入的 http_client，让进行中的请求立刻抛错退出。
    """
    user_prompt = build_user_prompt(requirement_text, target_engine, robot_type, extra_hint)

    current_max = max(1, int(max_tokens))
    last_stats: Dict[str, Any] = {}
    last_reason = ""

    owns_client = http_client is None
    client_http = http_client or httpx.Client(trust_env=False, timeout=90.0)
    try:
        client = OpenAI(api_key=api_key, base_url=base_url, http_client=client_http)

        for attempt in range(1, 3):
            if cancel_check is not None and cancel_check():
                raise SDDGenerateError("已停止：用户取消", reason="cancelled", stats=last_stats)
            try:
                resp = client.chat.completions.create(
                    model=model,
                    messages=[
                        {"role": "system", "content": SYSTEM_PROMPT},
                        {"role": "user", "content": user_prompt},
                    ],
                    response_format={"type": "json_object"},
                    temperature=0.2,
                    max_tokens=current_max,
                )
            except Exception as exc:  # 网络/鉴权/额度等，交给界面原样提示
                if cancel_check is not None and cancel_check():
                    raise SDDGenerateError("已停止：用户取消", reason="cancelled", stats=last_stats)
                raise SDDGenerateError(f"{type(exc).__name__}: {exc}", reason="api", stats=last_stats)

            stats = _build_stats(resp, attempt, current_max)
            last_stats = stats
            content = resp.choices[0].message.content or ""
            finish = stats["finish_reason"]

            if finish == "length":
                # 输出被截断：优先自动抬高上限重试一次，再决定是否放弃
                escalated = min(MAX_OUTPUT_TOKENS_LIMIT, max(current_max * 2, 4000))
                if auto_escalate and escalated > current_max:
                    current_max = escalated
                    last_reason = "truncated"
                    continue
                raise SDDGenerateError(
                    f"方案输出被 max_tokens（{current_max}）截断，JSON 不完整。"
                    f"请把左侧“输出 max_tokens 上限”调大，或精简需求文本后重试。",
                    reason="truncated",
                    stats=stats,
                )

            try:
                data = _extract_json(content)
            except json.JSONDecodeError as exc:
                raise SDDGenerateError(
                    f"模型返回的内容不是合法 JSON（{exc}）。已消耗输出 {stats['completion_tokens']} tokens，"
                    f"请重新生成一次；若反复出现，请把 max_tokens 调大。",
                    reason="bad_json",
                    stats=stats,
                )

            if not isinstance(data, dict) or not data.get("steps"):
                raise SDDGenerateError(
                    "模型返回的 JSON 缺少 steps 章节，无法生成 SDD。请检查需求文本是否过于简略。",
                    reason="bad_json",
                    stats=stats,
                )

            stats["truncated"] = stats.get("attempts", 1) > 1 and last_reason == "truncated"
            # 统一资产名格式：流程名_中文名称（不依赖模型是否听话）
            stats["unlocalized_assets"] = normalize_asset_names(data)
            return data, stats

        # 用完重试机会：若最后一次仍是截断，给出可操作的结论而不是笼统的“失败”
        if last_stats.get("finish_reason") == "length":
            used = last_stats.get("max_tokens_used", current_max)
            tail = (
                f" 已到模型单次输出上限 {MAX_OUTPUT_TOKENS_LIMIT}，无法再抬高。"
                if used >= MAX_OUTPUT_TOKENS_LIMIT
                else ""
            )
            raise SDDGenerateError(
                f"连续 {last_stats.get('attempts', 2)} 次输出都被截断（最后一次 max_tokens={used}）。"
                f"需求文本过长或步骤过多，建议精简到“系统 + 动作 + 判断条件”三要素，"
                f"或拆成两条流程分别生成 SDD。{tail}",
                reason="truncated",
                stats=last_stats,
            )
        raise SDDGenerateError("生成失败：重试次数已用尽。", reason=last_reason or "api", stats=last_stats)
    finally:
        if owns_client:
            try:
                client_http.close()
            except Exception:
                pass


def _norm_text(text: str) -> str:
    """去掉所有空白，便于比对流程图文本在 Word 中的落地段落。"""
    return re.sub(r"\s+", "", text or "")


def number_details(details: List[Any]) -> List[str]:
    """
    给每个原子操作加“1. 2. 3.”序号（与人工 SDD 的写法一致）。
    若模型或人工已经写了序号，先剥掉再统一编号，避免出现“1. 1. xxx”。
    """
    numbered: List[str] = []
    for idx, raw in enumerate(details or [], start=1):
        text = str(raw).strip()
        text = re.sub(r"^[\(（]?\d{1,2}[\.\)）、]\s*", "", text)
        numbered.append(f"{idx}. {text}")
    return numbered


def _usable_area_mm(document: Any) -> Tuple[float, float]:
    """返回页面正文区可用宽高（毫米）。EMU 与毫米的换算为 36000:1。"""
    try:
        section = document.sections[0]
        width = (section.page_width - section.left_margin - section.right_margin) / 36000.0
        height = (section.page_height - section.top_margin - section.bottom_margin) / 36000.0
        return round(width, 1), round(height, 1)
    except Exception:
        return 145.0, 233.0


def _fit_width_mm(png_path: Path, max_width_mm: float, max_height_mm: float) -> float:
    """
    按图片长宽比等比收缩宽度，避免纵向流程图插入后超出页高被截断。
    """
    try:
        from PIL import Image

        with Image.open(png_path) as img:
            px_w, px_h = img.size
        if px_w <= 0 or px_h <= 0:
            return max_width_mm
        width = max_width_mm
        if width * px_h / px_w > max_height_mm:
            width = max_height_mm * px_w / px_h
        return round(width, 1)
    except Exception:
        return max_width_mm


def _fill_picture(paragraph: Paragraph, png_path: Path, width_mm: float) -> None:
    """清空段落原有文字，换成居中的图片。"""
    for run in list(paragraph.runs):
        run._element.getparent().remove(run._element)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run().add_picture(str(png_path), width=Mm(width_mm))


def _estimate_flow_text_mm(png_path: Path, inserted_width_mm: float, font_px: float = 30) -> float:
    """
    估算流程图插入 Word 后正文字号（毫米）。
    Visio 以 2 倍尺寸、96dpi 导出，11pt 字约为 30px；按插入宽度与位图宽度等比换算。
    """
    try:
        from PIL import Image

        with Image.open(png_path) as img:
            px_w = img.size[0]
        if px_w <= 0:
            return 0.0
        return round(font_px * inserted_width_mm / px_w, 2)
    except Exception:
        return 0.0


def _insert_caption_after(paragraph: Paragraph, text: str) -> None:
    """在图片段落下方插入一条居中小字图注。"""
    new_p_el = OxmlElement("w:p")
    paragraph._element.addnext(new_p_el)
    caption = Paragraph(new_p_el, paragraph._parent)
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = caption.add_run(text)
    run.italic = True
    run.font.size = Pt(9)


def synthesize_arch_flow(sdd_data: Dict[str, Any]) -> Dict[str, Any]:
    """7.2「RPA流程方案高阶设计图」：按 RPA 标准架构确定性生成，不额外调 API。

    版式与 2.2 一致（标题条 + 泳道 + 圆角节点）；泳道取 2.3 节点校验里出现的系统名，
    流程固定为 触发 → 环境初始化 → 获取事务 → 处理事务 → 结果通知 → 结束。
    """
    titles = [str(s.get("title") or "").strip()
              for s in (sdd_data.get("steps") or []) if isinstance(s, dict)]
    titles = [t for t in titles if t]
    process_label = titles[1] if len(titles) > 1 else "获取事务"
    handle_label = titles[2] if len(titles) > 2 else "处理事务"
    notify_label = next((t for t in titles if any(k in t for k in ("通知", "回传", "结果"))),
                        "结果通知与回传")

    systems: List[str] = []
    for item in sdd_data.get("node_checks") or []:
        if not isinstance(item, dict):
            continue
        name = str(item.get("system") or "").strip()
        if name and name not in systems:
            systems.append(name)
    lanes = ["RPA控制台"] + systems[:2]
    if len(lanes) < 2:
        lanes.append("业务系统")

    bus_lane = 1 if len(lanes) > 1 else 0
    nodes = [
        {"id": "a0", "label": "开始/触发", "lane": 0, "row": 0, "type": "terminal"},
        {"id": "a1", "label": "环境初始化", "lane": 0, "row": 1},
        {"id": "a2", "label": process_label, "lane": bus_lane, "row": 2},
        {"id": "a3", "label": handle_label, "lane": bus_lane, "row": 3},
        {"id": "a4", "label": notify_label, "lane": 0, "row": 4},
        {"id": "a5", "label": "结束", "lane": 0, "row": 5, "type": "terminal"},
    ]
    edges = [{"from": "a%d" % i, "to": "a%d" % (i + 1)} for i in range(5)]
    title = "%s（高阶设计图）" % (sdd_data.get("process_name") or "RPA 流程")
    return {"title": title, "lanes": lanes, "nodes": nodes, "edges": edges}


def _drop_empty_param_table(document: Any) -> bool:
    """无接口入参时，把只有表头的入参表换成一句话（与人工 SDD 写法一致）。"""
    for table in document.tables:
        if not table.rows:
            continue
        first = (table.rows[0].cells[0].text or "").strip()
        if first != "字段" or len(table.rows) > 1:
            continue
        anchor = table._tbl
        p_el = OxmlElement("w:p")
        anchor.addnext(p_el)
        paragraph = Paragraph(p_el, table._parent)
        paragraph.add_run("本流程由定时排班/手动触发，无接口入参。")
        anchor.getparent().remove(anchor)
        return True
    return False


def _placeholder_paragraphs(document: Any) -> List[str]:
    found = []
    for p in document.paragraphs:
        text = (p.text or "").strip()
        if text.startswith("[[DIAGRAM_"):
            found.append(text)
    return found


def render_sdd_docx(
    template_path: Path,
    output_path: Path,
    sdd_data: Dict[str, Any],
    img_dir: Optional[Path] = None,
    author: str = "RPA项目组",
    department: str = "",
    target_engine: str = "UiBot",
    robot_type: str = "无人值守",
    network_zone: str = "无人值守：办公网/互联网区",
    visio_dir: Optional[Path] = None,
    flowchart_width_mm: float = 171.9,
    flowchart_assets: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    用 docxtpl 把 SDD 数据渲染到标准模板，并做确定性排版后处理。

    2.2 / 7.2 的两张图在文档里只留占位段 [[DIAGRAM_2_2]] / [[DIAGRAM_7_2]]，
    由 pipeline 在保存后统一嵌入 Visio OLE 对象（失败时退回普通图片）。
    """
    doc = DocxTemplate(str(template_path))

    proc_name = sdd_data.get("process_name") or "未命名RPA流程"
    dept = department.strip() or sdd_data.get("department") or "业务与科技部"
    today_str = date.today().strftime("%Y-%m-%d")

    # 手工改过 JSON 后再导出，同样强制资产名/默认值/措辞（幂等）
    normalize_asset_names(sdd_data)
    apply_table_defaults(sdd_data)
    polish_wording(sdd_data)

    rendered_steps: List[Dict[str, Any]] = []
    image_widths: List[Tuple[str, float]] = []
    for idx, step in enumerate(sdd_data.get("steps", []), start=1):
        inline_imgs: List[Any] = []
        if img_dir and img_dir.exists():
            for img_name in step.get("images", []):
                img_file = img_dir / Path(str(img_name)).name
                if not img_file.exists():
                    continue
                width_mm = image_width_mm(img_file)
                image_widths.append((img_file.name, width_mm))
                inline_imgs.append(InlineImage(doc, str(img_file), width=Mm(width_mm)))

        rendered_steps.append(
            {
                "idx": idx,
                "title": step.get("title", f"步骤{idx}"),
                # 序号交给 Word 自动编号（postprocess 按步骤重新起编），这里不再手打
                "details": [str(d).strip() for d in (step.get("details") or []) if str(d).strip()],
                "inline_images": inline_imgs,
            }
        )

    context = {
        "process_name": proc_name,
        "department": dept,
        "author": author.strip() or "RPA项目组",
        "date": today_str,
        "engine": target_engine,
        "robot_type": robot_type,
        "flow_type": "定制流程",
        "network_zone": network_zone,
        "package_name": f"{proc_name}.bot" if target_engine == "UiBot" else proc_name,
        "background": sdd_data.get("background", ""),
        "overview_steps": sdd_data.get("overview_steps", []),
        "node_checks": sdd_data.get("node_checks", []),
        "input_params": sdd_data.get("input_params", []),
        "steps": rendered_steps,
        "logs": sdd_data.get("logs", []),
        "exceptions": sdd_data.get("exceptions", []),
        "data_files": sdd_data.get("data_files", []),
        "assets": sdd_data.get("assets", []),
    }

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.render(context)

    empty_param = _drop_empty_param_table(doc.docx)
    stats = postprocess(doc.docx)
    placeholders = _placeholder_paragraphs(doc.docx)
    doc.save(str(output_path))

    return {
        "path": output_path,
        "image_widths": image_widths,
        "empty_param_text": empty_param,
        "placeholders": placeholders,
        "postprocess": stats,
    }


def flowchart_to_text(sdd_data: Dict[str, Any]) -> str:
    """把结构化流程图降级为纯文本（Visio 不可用时的兜底预览）。"""
    if sdd_data.get("mermaid_flowchart"):
        return str(sdd_data["mermaid_flowchart"])
    flow = sdd_data.get("flowchart") or {}
    lines: List[str] = []
    for n in flow.get("nodes") or []:
        if isinstance(n, dict):
            lines.append(f"{n.get('id', '')}[{n.get('label', '')}]")
    for e in flow.get("edges") or []:
        if isinstance(e, dict):
            label = e.get("label") or ""
            lines.append(f"{e.get('from', '')} --{label}--> {e.get('to', '')}")
    return "\n".join(lines)


def export_sdd_markdown(sdd_data: Dict[str, Any]) -> str:
    """将 SDD 结构化数据导出为轻量 Markdown 预览文本。"""
    lines = [
        f"# {sdd_data.get('process_name', 'RPA流程')} - SDD 方案设计",
        f"**部门**：{sdd_data.get('department', '')}",
        "",
        "## 1. 背景与整体说明",
        sdd_data.get("background", ""),
        "",
        "### 主干流程",
    ]
    for i, s in enumerate(sdd_data.get("overview_steps", []), 1):
        lines.append(f"{i}. {s}")

    flow_text = flowchart_to_text(sdd_data)
    if flow_text:
        lines.extend(["", "## 2. 流程图", "```text", flow_text, "```"])

    lines.extend(["", "## 3. 详细步骤"])
    for i, st in enumerate(sdd_data.get("steps", []), 1):
        lines.append(f"### 3.{i} {st.get('title', '')}")
        for d in number_details(st.get("details") or []):
            lines.append(f"{d}")
        if st.get("images"):
            lines.append(f"*关联截图*: {', '.join(st['images'])}")

    return "\n".join(lines)
