"""RPA SDD 方案设计文档生成器

Streamlit 界面层：只负责渲染、收集参数、启动后台任务与轮询展示。
耗时逻辑在 pipeline.py，任务状态在 jobs.py，参数持久化在 config_store.py。
"""
import json
import shutil
import time
from pathlib import Path

import streamlit as st

import runspace
import ui_zh
from build_template import build_sdd_template
from config_store import ConfigStore
from doc_parser import clean_text_for_tokens, estimate_tokens, parse_uploaded_file
from jobs import Job
from pipeline import run_job
from sdd_engine import export_sdd_markdown

BASE_DIR = Path(__file__).parent
TEMPLATE_DIR = BASE_DIR / "templates"
DEFAULT_TEMPLATE = TEMPLATE_DIR / "sdd_template.docx"

CONFIG = ConfigStore(BASE_DIR / ".local_config.json")
CFG = CONFIG.load()

PERSIST_KEYS = (
    "deepseek_api_key",
    "target_engine",
    "robot_type",
    "author",
    "department",
    "network_zone",
    "strip_boilerplate",
    "max_input_chars",
    "max_output_tokens",
)

if not DEFAULT_TEMPLATE.exists():
    build_sdd_template(DEFAULT_TEMPLATE)
else:
    # 模板自愈：缺少 3.2.1 入参信息或 2.2/7.2 图占位符时自动补齐（幂等）
    try:
        from docx import Document as _Document

        _tpl = _Document(str(DEFAULT_TEMPLATE))
        _texts = [p.text.strip() for p in _tpl.paragraphs]
        _need_repair = ("入参信息" not in _texts
                        or not any("[[DIAGRAM_2_2]]" in t for t in _texts)
                        or not any("高阶设计图" in t for t in _texts))
    except Exception:
        _need_repair = False
    if _need_repair:
        from repair_template import repair as _repair

        for _line in _repair(DEFAULT_TEMPLATE):
            print("[template]", _line)


def _persist() -> None:
    """任何参数变化都立即落盘，刷新页面后自动回填。"""
    CONFIG.save({key: st.session_state.get(key) for key in PERSIST_KEYS if key in st.session_state})


st.set_page_config(page_title="RPA SDD 方案设计文档生成器", layout="wide")
ui_zh.inject()
st.title("RPA SDD 方案设计文档生成器")
st.caption("需求材料 → DeepSeek 结构化推理 → Visio 流程图 → 套用标准模板导出 .docx")


# ---------------- 会话级目录（多人共用时不互相覆盖） ----------------
def _session_parse_dir() -> Path:
    """本会话上传解析的落盘目录，提取的截图存在 images/。"""
    d = st.session_state.get("parse_dir")
    if not d:
        d = str(runspace.new_run_dir())
        st.session_state["parse_dir"] = d
    path = Path(d)
    (path / "images").mkdir(parents=True, exist_ok=True)
    return path


def _new_run_dir() -> Path:
    """为一次生成新建独立目录，并把本会话已解析的截图复制进去。"""
    run_dir = runspace.new_run_dir()
    parse_dir = st.session_state.get("parse_dir")
    if parse_dir:
        src_img = Path(parse_dir) / "images"
        if src_img.exists():
            for f in src_img.glob("img_*"):
                try:
                    shutil.copy2(str(f), str(run_dir / "images" / f.name))
                except OSError:
                    pass
    st.session_state["run_dir"] = str(run_dir)
    st.session_state["output_path"] = str(run_dir / "output_sdd.docx")
    return run_dir


def _current_run_dir() -> Path:
    """「按 JSON 重导出」复用上次的目录；没有则新建。"""
    d = st.session_state.get("run_dir")
    if d and Path(d).exists():
        st.session_state["output_path"] = str(Path(d) / "output_sdd.docx")
        return Path(d)
    return _new_run_dir()


if not st.session_state.get("_runs_cleaned"):
    runspace.cleanup_old_runs()
    st.session_state["_runs_cleaned"] = True

# ---------------- 侧边栏：参数与用量策略 ----------------
with st.sidebar:
    st.header("参数设置")
    api_key = st.text_input(
        "DeepSeek 接口密钥",
        value=CFG["deepseek_api_key"],
        type="password",
        key="deepseek_api_key",
        on_change=_persist,
        placeholder="以 sk- 开头",
    )
    key_col1, key_col2 = st.columns(2)
    with key_col1:
        if st.button("保存密钥"):
            CONFIG.save({"deepseek_api_key": api_key})
            st.success("已保存到本机配置")
    with key_col2:
        if st.button("清除密钥"):
            CONFIG.save({"deepseek_api_key": ""})
            st.session_state.pop("deepseek_api_key", None)
            st.experimental_rerun()
    st.caption("参数修改后自动保存，刷新浏览器不会丢失；密钥以明文保存在本机配置文件。")

    engines = ["UiBot", "影刀", "UiPath", "通用"]
    st.selectbox(
        "目标 RPA 引擎",
        engines,
        index=engines.index(CFG["target_engine"]) if CFG["target_engine"] in engines else 0,
        key="target_engine",
        on_change=_persist,
    )
    robot_types = ["无人值守", "人机交互"]
    st.selectbox(
        "机器人类型",
        robot_types,
        index=robot_types.index(CFG["robot_type"]) if CFG["robot_type"] in robot_types else 0,
        key="robot_type",
        on_change=_persist,
    )
    st.text_input("编写人员", value=CFG["author"], key="author", on_change=_persist)
    st.text_input(
        "所属部门（留空则自动识别）",
        value=CFG["department"],
        key="department",
        on_change=_persist,
    )
    st.text_input(
        "业务环境网段", value=CFG["network_zone"], key="network_zone", on_change=_persist
    )

    st.subheader("用量控制")
    st.checkbox(
        "自动剔除 PDD 模板固定废话",
        value=bool(CFG["strip_boilerplate"]),
        key="strip_boilerplate",
        on_change=_persist,
    )
    st.slider(
        "输入文本硬截断上限（字符）",
        1500,
        15000,
        int(CFG["max_input_chars"]),
        step=500,
        key="max_input_chars",
        on_change=_persist,
    )
    st.slider(
        "输出长度上限（Token）",
        1000,
        6000,
        int(CFG["max_output_tokens"]),
        step=200,
        key="max_output_tokens",
        on_change=_persist,
    )
    custom_tpl = st.file_uploader("可选：上传自定义 SDD 模板（.docx）", type=["docx"])
    st.caption("上传的模板文件无法持久保存，刷新后需重新上传。")

    st.markdown("---")
    if st.button("重新运行页面"):
        st.experimental_rerun()

strip_boilerplate = st.session_state.get("strip_boilerplate", CFG["strip_boilerplate"])
max_input_chars = st.session_state.get("max_input_chars", CFG["max_input_chars"])
max_output_tokens = st.session_state.get("max_output_tokens", CFG["max_output_tokens"])
target_engine = st.session_state.get("target_engine", CFG["target_engine"])
robot_type = st.session_state.get("robot_type", CFG["robot_type"])
author = st.session_state.get("author", CFG["author"])
department = st.session_state.get("department", CFG["department"])
network_zone = st.session_state.get("network_zone", CFG["network_zone"])

# ---------------- ① 输入需求 ----------------
st.subheader("① 输入需求文档（格式不限）")
tab_upload, tab_paste = st.tabs(
    ["上传需求文件（.docx / .pdf / .xlsx / .txt / .md）", "直接粘贴文本"]
)

cleaned_text = ""
extracted_images = []

with tab_upload:
    uploaded = st.file_uploader(
        "支持 Word（.doc / .docx）、PDF、Excel（.xlsx）、纯文本；按文件内容识别格式",
        type=["docx", "doc", "rtf", "pdf", "xlsx", "txt", "md"],
    )
    if uploaded is not None:
        cache_key = f"{uploaded.name}:{uploaded.size}:{strip_boilerplate}"
        if st.session_state.get("parse_key") != cache_key:
            try:
                st.session_state["parse_result"] = parse_uploaded_file(
                    uploaded.name,
                    uploaded.getvalue(),
                    _session_parse_dir() / "images",
                    strip_boilerplate=strip_boilerplate,
                )
            except Exception as exc:
                # 解析失败不再抛原始堆栈，给出可操作的中文提示
                st.session_state["parse_result"] = {
                    "cleaned_text": "", "images": [], "cleaned_chars": 0,
                    "raw_chars": 0, "error": str(exc),
                }
            st.session_state["parse_key"] = cache_key
        parsed = st.session_state["parse_result"]
        if parsed.get("error"):
            st.error("需求文件解析失败：" + parsed["error"] + " 换一个文件或按提示处理后重新上传即可。")
        else:
            cleaned_text = parsed["cleaned_text"]
            extracted_images = parsed["images"]
            saved_pct = (
                round((1 - parsed["cleaned_chars"] / max(1, parsed["raw_chars"])) * 100, 1)
                if parsed["raw_chars"] > 0
                else 0
            )
            st.info(
                f"已解析 `{uploaded.name}`：原始 {parsed['raw_chars']} 字符 → 清洗后 "
                f"{parsed['cleaned_chars']} 字符（压缩 {saved_pct}%），提取内嵌截图 {len(extracted_images)} 张。"
            )

with tab_paste:
    pasted = st.text_area(
        "可直接粘贴微信/钉钉需求描述或非标文档内容",
        height=200,
        placeholder="例如：每天早上9点登录抖店后台，导出昨日资金账单zip，解压后把csv上传到开放银行接口……",
    )
    if pasted.strip() and not cleaned_text:
        cleaned_text = clean_text_for_tokens(pasted, strip_boilerplate=strip_boilerplate)

if len(cleaned_text) > max_input_chars:
    st.warning(
        f"清洗后文本共 {len(cleaned_text)} 字符，已按上限截取前 {max_input_chars} 字符以控制 Token。"
    )
    cleaned_text = cleaned_text[:max_input_chars]

extra_hint = st.text_input(
    "补充技术约束（可选，简短一句话即可）",
    placeholder="例如：账号密码需AES解密，遇到滑块验证码调用图鉴接口重试5次",
)

if cleaned_text:
    with st.expander(
        f"预览将发送给 DeepSeek 的精简文本（预计输入约 {estimate_tokens(cleaned_text) + 450} Token）"
    ):
        st.text_area("清洗后正文", value=cleaned_text, height=180, disabled=True)

# ---------------- ② 生成与审校 ----------------
st.subheader("② 生成与审校 SDD 方案")

job: Job = st.session_state.get("job")
running = bool(job is not None and job.is_running())

btn_col, stop_col = st.columns([1, 1])
generate_clicked = btn_col.button("生成 SDD 方案", disabled=(not cleaned_text or running))
stop_clicked = False
if running:
    stop_clicked = stop_col.button("停止生成")

if stop_clicked and job is not None:
    job.cancel()
    st.experimental_rerun()

if generate_clicked:
    for stale in ("sdd_data", "token_stats", "render_info", "parse_result"):
        st.session_state.pop(stale, None)
    st.session_state["parse_key"] = None
    st.session_state["job_promoted"] = None

    tpl_path = DEFAULT_TEMPLATE
    run_dir = _new_run_dir()
    if custom_tpl is not None:
        tpl_path = run_dir / "custom_template.docx"
        tpl_path.write_bytes(custom_tpl.getvalue())

    new_job = Job("generate", run_dir / "run.log")
    new_job.log("任务已提交，正在准备……")
    st.session_state["job"] = new_job
    job_cfg = {
        "api_key": api_key.strip(),
        "requirement_text": cleaned_text,
        "target_engine": target_engine,
        "robot_type": robot_type,
        "extra_hint": extra_hint,
        "max_tokens": max_output_tokens,
        "template_path": tpl_path,
        "output_path": run_dir / "output_sdd.docx",
        "img_dir": run_dir / "images",
        "author": author,
        "department": department,
        "network_zone": network_zone,
        "images": extracted_images,
    }
    new_job.start(lambda j: run_job(j, job_cfg))
    st.experimental_rerun()

job = st.session_state.get("job")
running = bool(job is not None and job.is_running())

if running and job is not None:
    st.info(f"正在运行：{job.stage}　已用 {job.elapsed():.0f} 秒　可随时点「停止生成」")

if job is not None and not running:
    if job.status == "cancelled":
        st.warning("本次任务已停止，结果未写入文档，临时文件已清理。")
    elif job.status == "failed":
        st.error(f"生成失败：{job.error}")
    elif job.status == "done" and job.result and st.session_state.get("job_promoted") is not job:
        st.session_state["sdd_data"] = job.result["sdd_data"]
        st.session_state["token_stats"] = job.result["stats"]
        st.session_state["render_info"] = job.result["render_info"]
        st.session_state["diagrams"] = job.result.get("diagrams") or {}
        st.session_state["selfcheck"] = job.result.get("selfcheck") or []
        st.session_state["notes"] = job.result.get("notes") or []
        st.session_state["job_promoted"] = job

if "sdd_data" in st.session_state:
    stats = st.session_state.get("token_stats", {})
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("输入用量（Token）", stats.get("prompt_tokens", 0))
    c2.metric("缓存命中（Token）", stats.get("cache_hit_tokens", 0))
    c3.metric("输出用量（Token）", stats.get("completion_tokens", 0))
    c4.metric("预估费用（元）", f"¥{stats.get('est_cost_rmb', 0):.5f}")

    if stats.get("truncated"):
        st.info(
            f"首次输出在 {stats.get('max_tokens_used', 0) // 2} tokens 处被截断，"
            f"已自动提升到 {stats.get('max_tokens_used', 0)} 重试成功，共请求 {stats.get('attempts', 1)} 次。"
        )

    if stats.get("unlocalized_assets"):
        st.warning(
            "资产名规范化提示：" + "；".join(stats["unlocalized_assets"])
            + "。可在下方「微调结构化 JSON」里修改 assets 后重新导出。"
        )

    tab_preview, tab_edit = st.tabs(["方案预览", "微调结构化 JSON（不消耗 Token）"])
    with tab_preview:
        st.markdown(export_sdd_markdown(st.session_state["sdd_data"]))
    with tab_edit:
        edited_json_str = st.text_area(
            "可直接修改字段后点击下方导出，无需重新请求 AI",
            value=json.dumps(st.session_state["sdd_data"], ensure_ascii=False, indent=2),
            height=380,
        )
        if st.button("应用修改"):
            try:
                st.session_state["sdd_data"] = json.loads(edited_json_str)
                st.success("已更新内存中的 SDD 数据，可点下方「按当前 JSON 重新导出」生成文档。")
            except json.JSONDecodeError as je:
                st.error(f"JSON 格式有误：{je}")

    # ---------------- ③ 导出 ----------------
    st.subheader("③ 交付与自检")
    render_info = st.session_state.get("render_info") or {}
    diagrams = st.session_state.get("diagrams") or {}
    checks = st.session_state.get("selfcheck") or []
    notes = st.session_state.get("notes") or []

    fails = [c for c in checks if c[0] == "FAIL"]
    warns = [c for c in checks if c[0] == "WARN"]
    passes = [c for c in checks if c[0] == "PASS"]

    if fails:
        st.error("自检未通过，本次不交付：" + "；".join(f"{i} {d}" for _l, i, d in fails))
    elif checks:
        st.success(f"自检通过：{len(passes)} 项正常，{len(warns)} 项建议确认（可直接交付）")

    if checks:
        with st.expander(f"自检明细（正常 {len(passes)} / 建议 {len(warns)} / 失败 {len(fails)}）", expanded=bool(fails)):
            for lv, item, detail in checks:
                mark = {"PASS": "通过", "WARN": "建议确认", "FAIL": "未通过", "SKIP": "跳过"}.get(lv, lv)
                st.markdown(f"- **[{mark}]** {item}：{detail}")
    if notes:
        with st.expander(f"审校清单（{len(notes)} 条，不阻断交付）", expanded=True):
            for i, note in enumerate(notes, 1):
                st.markdown(f"{i}. {note}")

    for _label, ph, _key in (("2.2 高阶业务流程图", "[[DIAGRAM_2_2]]", "flowchart"),
                             ("7.2 流程方案高阶设计图", "[[DIAGRAM_7_2]]", "arch")):
        info = diagrams.get(ph) or {}
        png = info.get("png")
        if png and Path(png).exists():
            with st.expander(f"查看 {_label}"):
                st.image(str(png))
        if info.get("vsdx") and Path(info["vsdx"]).exists():
            st.download_button(
                f"下载 {_label} Visio 源文件 (.vsdx)",
                data=Path(info["vsdx"]).read_bytes(),
                file_name=f"{st.session_state['sdd_data'].get('process_name', 'RPA方案')}_{'2.2' if '2_2' in ph else '7.2'}.vsdx",
                mime="application/vnd.visio",
                key=f"dl_{_key}",
            )
        if info.get("msg") and not png:
            st.warning(f"{_label}：{info['msg']}")

    if st.button("按当前 JSON 重新导出 Word", disabled=running):
        run_dir = _current_run_dir()
        tpl_path = DEFAULT_TEMPLATE
        if custom_tpl is not None:
            tpl_path = run_dir / "custom_template.docx"
            tpl_path.write_bytes(custom_tpl.getvalue())
        elif (run_dir / "custom_template.docx").exists():
            tpl_path = run_dir / "custom_template.docx"
        redo_job = Job("render", run_dir / "run.log")
        redo_job.log("按当前 JSON 重新导出，不调用 AI。")
        st.session_state["job"] = redo_job
        redo_cfg = {
            "api_key": api_key.strip(),
            "requirement_text": cleaned_text,
            "target_engine": target_engine,
            "robot_type": robot_type,
            "extra_hint": extra_hint,
            "max_tokens": max_output_tokens,
            "template_path": tpl_path,
            "output_path": run_dir / "output_sdd.docx",
            "img_dir": run_dir / "images",
            "author": author,
            "department": department,
            "network_zone": network_zone,
            "images": [],
            "sdd_data": st.session_state["sdd_data"],
            "stats": st.session_state.get("token_stats") or {},
        }
        redo_job.start(lambda j: run_job(j, redo_cfg))
        st.experimental_rerun()

    proc_title = st.session_state["sdd_data"].get("process_name", "RPA方案")
    gate_ok = not [c for c in (st.session_state.get("selfcheck") or []) if c[0] == "FAIL"]
    _out = st.session_state.get("output_path")
    output_path = Path(_out) if _out else None
    col_dl1, col_dl2 = st.columns(2)
    with col_dl1:
        if output_path is not None and output_path.exists() and gate_ok:
            with open(output_path, "rb") as f:
                st.download_button(
                    "下载 SDD (.docx)",
                    data=f,
                    file_name=f"{proc_title}_SDD.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
        elif output_path is not None and output_path.exists():
            st.button("下载 SDD (.docx)（自检未通过，已锁定）", disabled=True)
    with col_dl2:
        st.download_button(
            "下载 Markdown (.md)",
            data=export_sdd_markdown(st.session_state["sdd_data"]),
            file_name=f"{proc_title}_SDD.md",
            mime="text/markdown",
        )

# ---------------- 运行日志 ----------------
job = st.session_state.get("job")
running = bool(job is not None and job.is_running())
log_text = (
    job.log_text() if job is not None else "暂无日志：点「生成 SDD 方案」后，这里会显示每一步操作。"
)

with st.expander("运行日志", expanded=running or job is not None):
    st.text_area("运行日志内容", value=log_text or "暂无日志。", height=240, disabled=True)
    if job is not None and job.log_file and job.log_file.exists():
        st.download_button(
            "下载完整日志 (run.log)",
            data=job.log_file.read_bytes(),
            file_name="run.log",
            mime="text/plain",
        )

# 运行中每秒刷新一次，让状态与日志滚动；不运行时静止
if running:
    time.sleep(1.0)
    st.experimental_rerun()
