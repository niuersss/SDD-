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
from datetime import date
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx.shared import Mm
from docxtpl import DocxTemplate, InlineImage
import httpx
from openai import OpenAI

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
    {"title": "子模块名(如:数据初始化/登录系统/核心业务/结果回传)", "details": ["具体动作1", "具体动作2"], "images": ["img_01.png"]}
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
  "mermaid_flowchart": "flowchart TD\\n  A([开始]) --> B[步骤1]"
}
要求：
1. 若需求含[截图:img_xx.png]，将文件名准确归入对应step的images数组；无截图则为空数组[]。
2. steps首尾应包含RPA工程标准动作：环境/目录初始化、异常截屏与清理。
3. 只输出合法JSON，不要Markdown代码块或多余解释。"""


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


def generate_sdd_json(
    api_key: str,
    requirement_text: str,
    target_engine: str = "UiBot",
    robot_type: str = "无人值守",
    extra_hint: str = "",
    max_tokens: int = 3200,
    base_url: str = "https://api.deepseek.com",
    model: str = "deepseek-chat",
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """调用 DeepSeek API 生成结构化 SDD JSON，并返回 Token 用量统计。"""
    user_prompt = build_user_prompt(requirement_text, target_engine, robot_type, extra_hint)

    with httpx.Client(trust_env=False, timeout=90.0) as http_client:
        client = OpenAI(api_key=api_key, base_url=base_url, http_client=http_client)
        resp = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": user_prompt},
            ],
            response_format={"type": "json_object"},
            temperature=0.2,
            max_tokens=max_tokens,
        )

    content = resp.choices[0].message.content or "{}"
    data = json.loads(content)

    usage = resp.usage
    prompt_tokens = getattr(usage, "prompt_tokens", 0) or 0
    completion_tokens = getattr(usage, "completion_tokens", 0) or 0
    cache_hit = getattr(usage, "prompt_cache_hit_tokens", 0) or 0
    cache_miss = max(0, prompt_tokens - cache_hit)

    # 粗略估算 DeepSeek-chat 费用（参考：缓存未命中 ¥2/M，缓存命中 ¥0.2/M，输出 ¥8/M）
    est_cost_rmb = (cache_miss * 2.0 + cache_hit * 0.2 + completion_tokens * 8.0) / 1_000_000

    stats = {
        "prompt_tokens": prompt_tokens,
        "cache_hit_tokens": cache_hit,
        "completion_tokens": completion_tokens,
        "total_tokens": prompt_tokens + completion_tokens,
        "est_cost_rmb": round(est_cost_rmb, 5),
        "finish_reason": resp.choices[0].finish_reason,
    }
    return data, stats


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
) -> Path:
    """使用 docxtpl 将结构化 SDD 数据与截图渲染到标准 Word 模板中。"""
    doc = DocxTemplate(str(template_path))

    proc_name = sdd_data.get("process_name") or "未命名RPA流程"
    dept = department.strip() or sdd_data.get("department") or "业务与科技部"
    today_str = date.today().strftime("%Y-%m-%d")

    # 处理步骤中的图片引用 -> docxtpl InlineImage
    rendered_steps: List[Dict[str, Any]] = []
    for idx, step in enumerate(sdd_data.get("steps", []), start=1):
        inline_imgs: List[Any] = []
        if img_dir and img_dir.exists():
            for img_name in step.get("images", []):
                img_file = img_dir / img_name
                if img_file.exists():
                    inline_imgs.append(InlineImage(doc, str(img_file), width=Mm(145)))

        rendered_steps.append(
            {
                "idx": idx,
                "title": step.get("title", f"步骤{idx}"),
                "details": step.get("details", []),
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
        "mermaid_flowchart": sdd_data.get("mermaid_flowchart", ""),
    }

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.render(context)
    doc.save(str(output_path))
    return output_path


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

    if sdd_data.get("mermaid_flowchart"):
        lines.extend(["", "## 2. 流程图 (Mermaid)", "```mermaid", sdd_data["mermaid_flowchart"], "```"])

    lines.extend(["", "## 3. 详细步骤"])
    for i, st in enumerate(sdd_data.get("steps", []), 1):
        lines.append(f"### 3.{i} {st.get('title', '')}")
        for d in st.get("details", []):
            lines.append(f"- {d}")
        if st.get("images"):
            lines.append(f"*关联截图*: {', '.join(st['images'])}")

    return "\n".join(lines)
