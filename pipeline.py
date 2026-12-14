"""一次 SDD 任务的编排。

调用链（与 sdd-writer skill 的流水线对齐，但保留本项目的后台任务/可取消能力）：
    DeepSeek 生成 → 结构预检 → Visio 画 2.2 / 7.2 → docxtpl 套模板 + 排版后处理
    → Visio OLE 嵌入 → 目录更新 → 目录字体修复 → 生成后自检（不通过则不交付）
"""
import json
import os
import subprocess
import sys
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import httpx

import comlock
import embed_visio_ole
import preflight
import selfcheck as selfcheck_mod
from content_normalizer import (
    apply_table_defaults,
    checklist,
    count_retry,
    normalize_assets,
    polish_wording,
)
from jobs import Cancelled, Job
from sdd_engine import generate_sdd_json, render_sdd_docx, synthesize_arch_flow

BASE_DIR = Path(__file__).parent
SCRIPTS_DIR = BASE_DIR / "scripts"
VISIO_TIMEOUT = 150  # 秒；Visio 卡住时直接终止子进程，不让页面僵死
_PS_TIMEOUT = 180
_NO_WINDOW = 0x08000000 if os.name == "nt" else 0

DIAGRAM_JOBS = (
    ("2.2 高阶业务流程图", "[[DIAGRAM_2_2]]", "flowchart"),
    ("7.2 流程方案高阶设计图", "[[DIAGRAM_7_2]]", "arch"),
)


# ------------------------------------------------------------------ Visio
def _render_diagram(job: Job, flow: Optional[Dict[str, Any]], out_dir: Path, label: str) -> Dict[str, Any]:
    """用子进程渲染 Visio 图：可超时、可被停止按钮终止。"""
    if not isinstance(flow, dict) or not flow.get("nodes"):
        job.log("%s：方案未包含结构化节点，保留占位说明。" % label, "WARN")
        return {"png": None, "vsdx": None, "emf": None, "msg": "未包含结构化流程图节点"}

    out_dir.mkdir(parents=True, exist_ok=True)
    # 每个任务用独立的 payload 文件，避免并发时 Visio 子进程读到别人的流程图
    payload_file = out_dir.parent / ("_visio_job_%s.json" % uuid.uuid4().hex[:8])
    payload_file.parent.mkdir(parents=True, exist_ok=True)
    payload_file.write_text(
        json.dumps({"flow": flow, "out_dir": str(out_dir)}, ensure_ascii=False), encoding="utf-8"
    )

    cmd = [sys.executable, str(BASE_DIR / "visio_flowchart.py"), str(payload_file)]
    job.log("%s：启动 Visio 子进程绘制 %d 个节点……" % (label, len(flow.get("nodes") or [])))
    # 串行化 Office COM：同一时刻只允许一个 Visio 子进程在跑
    with comlock.LOCK:
        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="ignore",
            creationflags=_NO_WINDOW,
        )

        def _kill() -> None:
            if proc.poll() is None:
                proc.kill()

        job.register_closer(_kill)
        try:
            out, err = proc.communicate(timeout=VISIO_TIMEOUT)
        except subprocess.TimeoutExpired:
            _kill()
            proc.communicate()
            job.log("%s：Visio 渲染超过 %d 秒，已终止。" % (label, VISIO_TIMEOUT), "ERROR")
            return {"png": None, "vsdx": None, "emf": None, "msg": "Visio 渲染超时"}
        finally:
            try:
                payload_file.unlink()
            except OSError:
                pass

    if proc.returncode != 0:
        tail = ((err or out or "").strip().splitlines() or ["无输出"])[-1][:200]
        job.log("%s：Visio 子进程退出码 %s：%s" % (label, proc.returncode, tail), "ERROR")
        return {"png": None, "vsdx": None, "emf": None, "msg": "Visio 渲染失败"}

    try:
        data = json.loads((out or "").strip().splitlines()[-1])
    except (ValueError, IndexError):
        job.log("%s：Visio 未返回可解析结果。" % label, "ERROR")
        return {"png": None, "vsdx": None, "emf": None, "msg": "Visio 未返回结果"}

    for key in ("png", "vsdx", "emf"):
        if data.get(key):
            job.add_artifact(Path(data[key]))
    job.log("%s：%s" % (label, data.get("msg", "")), "OK" if data.get("png") else "WARN")
    return data


# ------------------------------------------------------------------ OLE
def _usable_height_pt(docx_path: Path, fallback: float = 700.0) -> float:
    try:
        from docx import Document

        doc = Document(str(docx_path))
        sec = doc.sections[-1]
        return float(sec.page_height.pt - sec.top_margin.pt - sec.bottom_margin.pt)
    except Exception:
        return fallback


def _vsdx_aspect(vsdx_path: Path) -> Tuple[float, float]:
    try:
        return embed_visio_ole._page_size(str(vsdx_path))
    except Exception:
        return 6.3, 8.7


def _embed_diagram(job: Job, docx_path: Path, placeholder: str, assets: Dict[str, Any],
                   max_width_pt: float = 487.2) -> bool:
    """把 vsdx 作为 OLE 对象嵌进占位段；失败时退回普通图片，保证文档不缺图。"""
    vsdx = assets.get("vsdx")
    png = assets.get("png")
    if vsdx and Path(vsdx).exists():
        try:
            pw, ph = _vsdx_aspect(Path(vsdx))
            limit_h = _usable_height_pt(docx_path) * 0.92
            width_pt = min(max_width_pt, limit_h * pw / ph)
            with comlock.LOCK:
                info = embed_visio_ole.embed(
                    str(docx_path), str(vsdx), width_pt=width_pt,
                    placeholder=placeholder, emf_path=assets.get("emf"),
                )
            job.log("%s：已嵌入 Visio 对象（%.0f x %.0f pt，Word 里双击可编辑）"
                    % (placeholder, info["width_pt"], info["height_pt"]), "OK")
            return True
        except Exception as exc:
            job.log("%s：OLE 嵌入失败（%s: %s），改为插入图片"
                    % (placeholder, type(exc).__name__, exc), "WARN")
    if png and Path(png).exists():
        try:
            from postprocess import replace_placeholder_with_picture

            width_mm = min(171.9, _usable_height_pt(docx_path) * 0.92 / 2.8346)
            if replace_placeholder_with_picture(docx_path, placeholder, Path(png), width_mm):
                job.log("%s：已插入流程图位图（不可双击编辑）" % placeholder, "WARN")
                return True
        except Exception as exc:
            job.log("%s：插图片也失败：%s" % (placeholder, exc), "ERROR")
    return False


# ------------------------------------------------------------------ Word
def _run_powershell(script: Path, args: List[str], job: Job, label: str) -> bool:
    if not script.exists():
        job.log("%s：缺少脚本 %s" % (label, script.name), "WARN")
        return False
    cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script)] + args
    try:
        proc = subprocess.run(
            cmd, capture_output=True, text=True, encoding="utf-8", errors="ignore",
            timeout=_PS_TIMEOUT, creationflags=_NO_WINDOW,
        )
    except subprocess.TimeoutExpired:
        job.log("%s：执行超过 %d 秒，已跳过" % (label, _PS_TIMEOUT), "WARN")
        return False
    if proc.returncode != 0:
        tail = ((proc.stderr or proc.stdout or "").strip().splitlines() or ["无输出"])[-1][:200]
        job.log("%s：失败 %s" % (label, tail), "WARN")
        return False
    job.log("%s：完成" % label, "OK")
    return True


def _update_toc(job: Job, docx_path: Path) -> None:
    """更新目录页码（消除首次打开时的“是否更新域”提示），再把目录西文改成 Consolas。"""
    with comlock.LOCK:  # Word COM 串行化
        ok = _run_powershell(SCRIPTS_DIR / "update_fields.ps1", ["-Docx", str(docx_path)], job, "更新目录页码")
    if not ok:
        return
    script = SCRIPTS_DIR / "fix_toc_font.py"
    if not script.exists():
        return
    try:
        proc = subprocess.run(
            [sys.executable, str(script), str(docx_path)],
            capture_output=True, text=True, encoding="utf-8", errors="ignore", timeout=120,
            creationflags=_NO_WINDOW,
        )
        if proc.returncode == 0:
            job.log("目录西文字体已统一为 Consolas（%s）" % (proc.stdout or "").strip(), "OK")
        else:
            job.log("目录字体修复失败：%s" % (proc.stderr or "").strip()[:200], "WARN")
    except Exception as exc:
        job.log("目录字体修复异常：%s" % exc, "WARN")


def _selfcheck(job: Job, docx_path: Path) -> List[Tuple[str, str, str]]:
    try:
        rows = selfcheck_mod.run_checks(str(docx_path))
    except Exception as exc:
        job.log("自检执行异常：%s" % exc, "WARN")
        return []
    for level, item, detail in rows:
        if level == "PASS":
            continue
        job.log("自检 %s %s %s" % (level, item, detail), "ERROR" if level == "FAIL" else "WARN")
    fails = [r for r in rows if r[0] == "FAIL"]
    warns = [r for r in rows if r[0] == "WARN"]
    job.log("自检结论：%d 项通过，%d 项待处理，%d 项失败"
            % (sum(1 for r in rows if r[0] == "PASS"), len(warns), len(fails)),
            "OK" if not fails else "ERROR")
    return rows


# ------------------------------------------------------------------ 主流程
def run_job(job: Job, cfg: Dict[str, Any]) -> None:
    """线程内执行；cfg 已把界面参数快照下来，避免线程里访问 session_state。"""
    output_path = Path(cfg["output_path"])
    img_dir = Path(cfg["img_dir"])
    sdd_data = cfg.get("sdd_data")
    stats: Dict[str, Any] = cfg.get("stats") or {}
    notes: List[str] = []

    for name in cfg.get("images") or []:
        candidate = img_dir / name
        if candidate.exists():
            job.add_artifact(candidate)

    # 1) 生成
    if sdd_data is None:
        job.set_stage("调用 DeepSeek 生成方案")
        job.log(f"目标引擎：{cfg['target_engine']}｜机器人类型：{cfg['robot_type']}")
        job.log(f"输入正文 {len(cfg['requirement_text'])} 字符，max_tokens={cfg['max_tokens']}")
        job.log("正在请求 DeepSeek（JSON Mode）……")

        http_client = httpx.Client(trust_env=False, timeout=90.0)
        job.register_closer(http_client.close)
        try:
            sdd_data, stats = generate_sdd_json(
                api_key=cfg["api_key"],
                requirement_text=cfg["requirement_text"],
                target_engine=cfg["target_engine"],
                robot_type=cfg["robot_type"],
                extra_hint=cfg["extra_hint"],
                max_tokens=cfg["max_tokens"],
                cancel_check=lambda: job.cancelled,
                http_client=http_client,
            )
        finally:
            try:
                http_client.close()
            except Exception:
                pass

        steps = sdd_data.get("steps") or []
        detail_count = sum(len(s.get("details") or []) for s in steps if isinstance(s, dict))
        job.log(f"模型返回：流程名「{sdd_data.get('process_name')}」，{len(steps)} 个子模块，{detail_count} 条原子操作", "OK")
        job.log(
            f"Token：输入 {stats.get('prompt_tokens', 0)}（缓存命中 {stats.get('cache_hit_tokens', 0)}）"
            f"｜输出 {stats.get('completion_tokens', 0)}｜约 ¥{stats.get('est_cost_rmb', 0):.5f}"
        )
        if stats.get("truncated"):
            job.log(f"输出曾被截断，已自动提升 max_tokens 到 {stats.get('max_tokens_used')} 重试成功。", "WARN")
        if stats.get("unlocalized_assets"):
            job.log("以下资产名未能自动中文化，需手工修改：" + "、".join(stats["unlocalized_assets"]), "WARN")
        if job.cancelled:
            raise Cancelled()

    # 2) 规范化（幂等）：资产名/凭据合并/类型中文化/默认存储/重试次数一致/正文措辞
    job.set_stage("规范化结构化数据")
    for note in normalize_assets(sdd_data):
        job.log("规范化：" + note, "INFO")
    for note in apply_table_defaults(sdd_data):
        job.log("规范化：" + note, "INFO")
    wording = polish_wording(sdd_data)
    if wording.get("asset_ref") or wording.get("retry_dropped"):
        job.log(
            "正文措辞：去掉 %d 处「Asset中的/资产前缀」、精简 %d 处过度重试表述（剩余 %d 条，覆盖 %d 个步骤）"
            % (wording.get("asset_ref", 0), wording.get("retry_dropped", 0),
               count_retry(sdd_data), wording.get("steps", 0)), "OK")

    # 3) 结构预检（ERROR 直接中止，不产出半成品）
    job.set_stage("生成前结构预检")
    rows, messages = preflight.run(sdd_data, img_dir)
    for level, message in messages:
        job.log("预检 %s %s" % (level, message), "ERROR" if level == preflight.ERROR else "WARN")
    job.log("预检结论：%s" % preflight.summary(rows), "ERROR" if preflight.has_error(rows) else "OK")
    if preflight.has_error(rows):
        raise RuntimeError("结构预检未通过，已中止导出：" + "；".join(
            m for lv, m in messages if lv == preflight.ERROR))

    # 3) 两张 Visio 图
    job.set_stage("Visio 绘制 2.2 / 7.2 图")
    diagrams: Dict[str, Dict[str, Any]] = {}
    proc_name = str(sdd_data.get("process_name") or "RPA 流程")
    for label, placeholder, key in DIAGRAM_JOBS:
        if key == "flowchart":
            flow = dict(sdd_data.get("flowchart") or {})
            flow.setdefault("title", "%s（高阶业务流程图）" % proc_name)
        else:
            flow = synthesize_arch_flow(sdd_data)
        diagrams[placeholder] = _render_diagram(job, flow, img_dir / "visio", label)
        if job.cancelled:
            raise Cancelled()

    # 4) 套模板 + 排版后处理
    job.set_stage("套用模板生成 Word")
    job.log("正在填充 8 章模板、插入截图，并统一字体/编号/表格/图宽……")
    render_info = render_sdd_docx(
        template_path=Path(cfg["template_path"]),
        output_path=output_path,
        sdd_data=sdd_data,
        img_dir=img_dir,
        author=cfg["author"],
        department=cfg["department"],
        target_engine=cfg["target_engine"],
        robot_type=cfg["robot_type"],
        network_zone=cfg["network_zone"],
        visio_dir=img_dir / "visio",
    )
    job.add_artifact(output_path)

    pp = render_info.get("postprocess") or {}
    numbering = pp.get("numbering") or {}
    tables = pp.get("tables") or {}
    job.log(
        "排版后处理：楷体+Consolas %d 个样式｜步骤 %d 个、条目 %d 条自动编号｜表格 %d 张（入参表 %d）"
        % ((pp.get("fonts") or {}).get("styles", 0), numbering.get("steps", 0),
           numbering.get("items", 0), tables.get("tables", 0), tables.get("param", 0)), "OK")
    if render_info.get("empty_param_text"):
        job.log("入参为空，3.2.1 已写成“本流程由定时排班/手动触发，无接口入参。”", "INFO")
    widths = render_info.get("image_widths") or []
    if widths:
        job.log("截图按档位定宽：" + "、".join("%s %.1fcm" % (n, w / 10) for n, w in widths[:8])
                + (" 等" if len(widths) > 8 else ""), "INFO")

    # 5) OLE 嵌入
    job.set_stage("嵌入 Visio 对象")
    embedded = 0
    for label, placeholder, _key in DIAGRAM_JOBS:
        if _embed_diagram(job, output_path, placeholder, diagrams.get(placeholder) or {}):
            embedded += 1
    missing = [ph for _l, ph, _k in DIAGRAM_JOBS if ph in (render_info.get("placeholders") or [])]
    if embedded == 0 and missing:
        job.log("两张图都未嵌入（%s），请检查 Visio 是否可用。" % "、".join(missing), "ERROR")

    # 6) 目录页码 + 目录字体
    job.set_stage("更新目录与页码")
    _update_toc(job, output_path)

    # 7) 生成后自检（不通过不交付）
    job.set_stage("生成后自检")
    checks = _selfcheck(job, output_path)
    fails = [r for r in checks if r[0] == "FAIL"]
    if fails:
        raise RuntimeError("自检未通过，已停止交付：" + "；".join("%s %s" % (i, d) for _l, i, d in fails))

    notes = checklist(sdd_data)
    for note in notes:
        job.log("审校提示：" + note, "WARN")

    job.log(f"文档已保存并通过自检：{output_path}", "OK")
    job.result = {
        "sdd_data": sdd_data,
        "stats": stats,
        "render_info": render_info,
        "diagrams": {k: {kk: (str(vv) if vv else None) for kk, vv in v.items()} for k, v in diagrams.items()},
        "selfcheck": checks,
        "notes": notes,
    }
