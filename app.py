"""
RPA SDD 方案设计文档智能生成助手 (Streamlit + DeepSeek + docxtpl)
"""
import json
import os
from pathlib import Path

import streamlit as st

from build_template import build_sdd_template
from doc_parser import clean_text_for_tokens, estimate_tokens, parse_uploaded_file
from sdd_engine import export_sdd_markdown, generate_sdd_json, render_sdd_docx

BASE_DIR = Path(__file__).parent
TEMPLATE_DIR = BASE_DIR / "templates"
DEFAULT_TEMPLATE = TEMPLATE_DIR / "sdd_template.docx"
WORK_DIR = BASE_DIR / "workspace_tmp"
IMG_DIR = WORK_DIR / "images"
OUTPUT_DOCX = WORK_DIR / "output_sdd.docx"
CONFIG_FILE = BASE_DIR / ".local_config.json"


def _load_saved_api_key() -> str:
    if CONFIG_FILE.exists():
        try:
            cfg = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            if cfg.get("deepseek_api_key"):
                return cfg["deepseek_api_key"]
        except Exception:
            pass
    return os.getenv("DEEPSEEK_API_KEY", "")


def _save_api_key(key: str) -> None:
    CONFIG_FILE.write_text(
        json.dumps({"deepseek_api_key": key.strip()}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


# 首次启动自动确保标准 SDD 模板存在
if not DEFAULT_TEMPLATE.exists():
    build_sdd_template(DEFAULT_TEMPLATE)

st.set_page_config(page_title="RPA SDD 一键生成助手", page_icon="🤖", layout="wide")
st.title("🤖 RPA SDD 方案设计文档一键生成助手")
st.caption("支持非标/标准需求输入 → DeepSeek 省 Token 结构化推理 → 套用标准 SDD 模板导出 .docx")

# ---------------- 侧边栏配置 ----------------
with st.sidebar:
    st.header("⚙️ 参数与省 Token 设置")
    saved_key = _load_saved_api_key()
    api_key = st.text_input(
        "DeepSeek API Key",
        value=saved_key,
        type="password",
        help="输入后点击下方“保存 Key”即可持久保存在本地，无需每次重填",
    )
    k_col1, k_col2 = st.columns(2)
    with k_col1:
        if st.button("💾 保存 Key"):
            if api_key.strip():
                _save_api_key(api_key)
                st.success("已保存")
            else:
                st.warning("Key 为空")
    with k_col2:
        if st.button("🗑️ 清除 Key"):
            if CONFIG_FILE.exists():
                CONFIG_FILE.unlink()
            st.info("已清除")
    if api_key.strip() and api_key.strip() != saved_key:
        _save_api_key(api_key)
    target_engine = st.selectbox("目标 RPA 引擎", ["UiBot", "影刀", "UiPath", "通用"])
    robot_type = st.selectbox("机器人类型", ["无人值守", "人机交互"])
    author = st.text_input("编写人员", value="RPA项目组")
    department = st.text_input("所属部门（留空则自动识别）", value="")
    network_zone = st.text_input("业务环境网段", value="无人值守：办公网/互联网区")

    st.markdown("---")
    st.subheader("💰 Token 控制策略")
    strip_boilerplate = st.checkbox("自动剔除 PDD 模板固定废话", value=True)
    max_input_chars = st.slider("输入文本硬截断上限（字符）", 1500, 15000, 6000, step=500)
    max_output_tokens = st.slider("输出 max_tokens 上限", 1000, 6000, 3200, step=200)

    custom_tpl = st.file_uploader("可选：上传自定义 SDD 模板 (.docx)", type=["docx"])

# ---------------- 主区域：Step 1 输入需求 ----------------
st.subheader("1️⃣ 输入需求文档（格式不限）")
tab_upload, tab_paste = st.tabs(["📄 上传需求文件 (.docx / .pdf / .xlsx / .txt / .md)", "📝 直接粘贴文本"])

cleaned_text = ""
extracted_images = []

with tab_upload:
    uploaded = st.file_uploader(
        "支持标准 PDD、Word 方案、Excel 需求表或纯文本",
        type=["docx", "pdf", "xlsx", "txt", "md"],
    )
    if uploaded is not None:
        parsed = parse_uploaded_file(
            uploaded.name,
            uploaded.getvalue(),
            IMG_DIR,
            strip_boilerplate=strip_boilerplate,
        )
        cleaned_text = parsed["cleaned_text"]
        extracted_images = parsed["images"]
        saved_pct = (
            round((1 - parsed["cleaned_chars"] / max(1, parsed["raw_chars"])) * 100, 1)
            if parsed["raw_chars"] > 0
            else 0
        )
        st.info(
            f"已解析 `{uploaded.name}`：原始 {parsed['raw_chars']} 字符 → 清洗后 {parsed['cleaned_chars']} 字符"
            f"（压缩 **{saved_pct}%**），提取内嵌截图 **{len(extracted_images)}** 张。"
        )

with tab_paste:
    pasted = st.text_area(
        "可直接粘贴微信/钉钉需求描述或非标文档内容",
        height=200,
        placeholder="例如：每天早上9点登录抖店后台，导出昨日资金账单zip，解压后把csv上传到开放银行接口...",
    )
    if pasted.strip() and not cleaned_text:
        cleaned_text = clean_text_for_tokens(pasted, strip_boilerplate=strip_boilerplate)

# 截断保护
if len(cleaned_text) > max_input_chars:
    st.warning(f"清洗后文本共 {len(cleaned_text)} 字符，已按上限自动截取前 {max_input_chars} 字符以控制 Token。")
    cleaned_text = cleaned_text[:max_input_chars]

extra_hint = st.text_input(
    "补充技术约束（可选，简短一句话即可）",
    placeholder="例如：账号密码需AES解密，遇到滑块验证码调用图鉴接口重试5次",
)

if cleaned_text:
    with st.expander(f"🔍 预览将发送给 DeepSeek 的精简文本（预计输入约 {estimate_tokens(cleaned_text) + 450} Tokens）"):
        st.text_area("清洗后正文", value=cleaned_text, height=180, disabled=True)

# ---------------- Step 2 调用 DeepSeek 生成 ----------------
st.subheader("2️⃣ 生成与审校 SDD 方案")
if st.button("🚀 一键调用 DeepSeek 生成 SDD", disabled=not cleaned_text):
    if not api_key.strip():
        st.error("请先在左侧边栏填入 DeepSeek API Key！")
    else:
        with st.spinner("正在调用 DeepSeek 进行结构化方案推理..."):
            try:
                sdd_data, stats = generate_sdd_json(
                    api_key=api_key.strip(),
                    requirement_text=cleaned_text,
                    target_engine=target_engine,
                    robot_type=robot_type,
                    extra_hint=extra_hint,
                    max_tokens=max_output_tokens,
                )
                st.session_state["sdd_data"] = sdd_data
                st.session_state["token_stats"] = stats
            except Exception as e:
                st.error(f"生成失败：{e}")

# 展示用量统计与在线微调
if "sdd_data" in st.session_state:
    stats = st.session_state.get("token_stats", {})
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("输入 Tokens", stats.get("prompt_tokens", 0))
    c2.metric("缓存命中 Tokens", stats.get("cache_hit_tokens", 0))
    c3.metric("输出 Tokens", stats.get("completion_tokens", 0))
    c4.metric("预估费用 (RMB)", f"¥{stats.get('est_cost_rmb', 0):.5f}")

    tab_preview, tab_edit = st.tabs(["👀 方案预览", "✏️ 微调结构化 JSON（不消耗 Token）"])
    with tab_preview:
        st.markdown(export_sdd_markdown(st.session_state["sdd_data"]))
    with tab_edit:
        edited_json_str = st.text_area(
            "可直接修改字段后点击下方导出，无需重新请求 AI",
            value=json.dumps(st.session_state["sdd_data"], ensure_ascii=False, indent=2),
            height=380,
        )
        if st.button("💾 应用修改"):
            try:
                st.session_state["sdd_data"] = json.loads(edited_json_str)
                st.success("已更新内存中的 SDD 数据！")
            except json.JSONDecodeError as je:
                st.error(f"JSON 格式有误：{je}")

    # ---------------- Step 3 导出 Word ----------------
    st.subheader("3️⃣ 导出标准 SDD 文档")
    tpl_path = DEFAULT_TEMPLATE
    if custom_tpl is not None:
        WORK_DIR.mkdir(parents=True, exist_ok=True)
        tpl_path = WORK_DIR / "custom_template.docx"
        tpl_path.write_bytes(custom_tpl.getvalue())

    try:
        render_sdd_docx(
            template_path=tpl_path,
            output_path=OUTPUT_DOCX,
            sdd_data=st.session_state["sdd_data"],
            img_dir=IMG_DIR,
            author=author,
            department=department,
            target_engine=target_engine,
            robot_type=robot_type,
            network_zone=network_zone,
        )
        proc_title = st.session_state["sdd_data"].get("process_name", "RPA方案")
        col_dl1, col_dl2 = st.columns(2)
        with col_dl1:
            with open(OUTPUT_DOCX, "rb") as f:
                st.download_button(
                    "📥 下载标准 SDD (.docx)",
                    data=f,
                    file_name=f"{proc_title}_SDD.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
        with col_dl2:
            st.download_button(
                "📥 下载 Markdown 版 (.md)",
                data=export_sdd_markdown(st.session_state["sdd_data"]),
                file_name=f"{proc_title}_SDD.md",
                mime="text/markdown",
            )
    except Exception as e:
        st.error(f"Word 模板渲染失败：{e}")
