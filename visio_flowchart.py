"""
用 Visio COM 生成「高阶业务流程图 / 高阶设计图」（跨职能泳道图）

版式对齐行方既有 SDD（参照 SDD-财务_重点税源申报数据填报）：
- 顶部整条蓝色标题栏（左对齐白字）
- 2~4 条等宽泳道（列），泳道名蓝色条、白字居中
- 节点：浅蓝圆角矩形（普通步骤）、菱形（判断）、高圆角（开始/结束）
- 连线：深蓝直角折线，箭头小，判断分支带「是 / 否」文字

输入 flow：
{
  "title": "重点税源申报数据填报（高阶设计图）",
  "lanes": ["RPA控制台", "OA与全税系统", "内网共享目录"],
  "nodes": [
    {"id": "n1", "label": "每月定时触发", "lane": 0, "row": 0, "type": "terminal"},
    {"id": "n2", "label": "读取主体清单与期间", "lane": 0, "row": 1},
    {"id": "d1", "label": "数据是否完整", "lane": 0, "row": 4, "type": "decision"}
  ],
  "edges": [{"from": "n1", "to": "n2"}, {"from": "d1", "to": "n3", "label": "是"}]
}
旧格式（只有 nodes/edges，没有 lanes）会自动退化成一列泳道。

产物：.vsdx（可继续在 Visio 编辑）+ .png + .emf（OLE 预览）
"""
import hashlib
import json
import os
import time
from collections import defaultdict, deque
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

_KEEP_CACHE = 10
FLOW_STYLE_VERSION = 2  # 改配色/排版时 +1，让旧缓存失效
PAGE_WIDTH_IN = 6.72  # ≈17cm，插入 Word 后接近 1:1

TITLE_FILL = "RGB(68,114,168)"    # #4472A8 标题栏
LANE_FILL = "RGB(91,155,213)"     # #5B9BD5 泳道名条
LANE_BORDER = "RGB(65,113,156)"   # #41719C
NODE_FILL = "RGB(234,242,251)"    # #EAF2FB 节点浅蓝底
NODE_STROKE = "RGB(46,117,182)"   # #2E75B6 节点/连线
NODE_TEXT = "RGB(31,56,100)"      # #1F3864
FONT = "黑体"


# ---------------------------------------------------------------- 数据规整
def _kind(node: Dict[str, Any]) -> str:
    """start/end/terminal → terminal；decision/judge/判断 → decision；其余 normal。"""
    raw = str(node.get("type") or "").strip().lower()
    label = str(node.get("label") or node.get("text") or "").strip()
    if raw in ("start", "end", "begin", "finish", "terminal", "开始", "结束"):
        return "terminal"
    if raw in ("decision", "judge", "判断", "判定") or label.endswith(("?", "？")):
        return "decision"
    return "normal"


def _back_edges(ids: List[str], adj: Dict[str, List[str]]) -> set:
    """DFS 找回边（回环），回边不参与“行号必须递增”的约束。"""
    color = {i: 0 for i in ids}
    back = set()

    def dfs(u: str) -> None:
        color[u] = 1
        for v in adj.get(u, []):
            if v not in color:
                continue
            if color[v] == 1:
                back.add((u, v))
            elif color[v] == 0:
                dfs(v)
        color[u] = 2

    for nid in ids:
        if color.get(nid) == 0:
            dfs(nid)
    return back


def _topo_order(ids: List[str], adj: Dict[str, List[str]], back: set) -> List[str]:
    indeg = {i: 0 for i in ids}
    for u in ids:
        for v in adj.get(u, []):
            if (u, v) not in back and v in indeg:
                indeg[v] += 1
    queue = deque([i for i in ids if indeg[i] == 0])
    order: List[str] = []
    while queue:
        u = queue.popleft()
        order.append(u)
        for v in adj.get(u, []):
            if (u, v) in back or v not in indeg:
                continue
            indeg[v] -= 1
            if indeg[v] == 0:
                queue.append(v)
    order += [i for i in ids if i not in order]
    return order


def _normalize(flow: Dict[str, Any]) -> Dict[str, Any]:
    """把新旧两版 flow 统一成 {lanes, nodes:[{id,text,lane,row,type}], edges:[(a,b,label)]}。"""
    raw_nodes = [n for n in (flow.get("nodes") or []) if isinstance(n, dict)]
    raw_edges = [e for e in (flow.get("edges") or []) if isinstance(e, dict)]
    lanes = [str(x).strip() for x in (flow.get("lanes") or []) if str(x).strip()]

    nodes, seen = [], set()
    for raw in raw_nodes:
        nid = str(raw.get("id") or "").strip()
        if not nid or nid in seen:
            continue
        seen.add(nid)
        text = str(raw.get("label") or raw.get("text") or nid).strip()
        nodes.append({
            "id": nid,
            "text": text,
            "type": _kind(raw),
            "lane_raw": raw.get("lane"),
            "row_raw": raw.get("row"),
        })
    if not nodes:
        return {"lanes": [], "nodes": [], "edges": []}

    if not lanes:
        lanes = ["RPA 流程"]

    def lane_index(value: Any) -> int:
        """lane 支持写序号或直接写泳道名。"""
        if isinstance(value, int):
            return max(0, min(len(lanes) - 1, value))
        if isinstance(value, str):
            name = value.strip()
            if name.isdigit():
                return max(0, min(len(lanes) - 1, int(name)))
            if name in lanes:
                return lanes.index(name)
        return 0

    nodes_by_id = {n["id"]: n for n in nodes}

    for n in nodes:
        n["lane"] = lane_index(n.pop("lane_raw"))
        row = n.pop("row_raw")
        try:
            n["row"] = int(row)
        except (TypeError, ValueError):
            n["row"] = 0

    # ---- 行号编排（对齐参考图：流程严格向下走，判断的两条分支落到下一行再横向分叉）
    adj: Dict[str, List[str]] = defaultdict(list)
    for e in raw_edges:
        a, b = str(e.get("from") or "").strip(), str(e.get("to") or "").strip()
        if a in seen and b in seen and a != b:
            adj[a].append(b)

    back = _back_edges(list(seen), adj)
    order = _topo_order(list(seen), adj, back)
    for u in order:
        for v in adj.get(u, []):
            if (u, v) in back:
                continue
            if nodes_by_id[v]["row"] <= nodes_by_id[u]["row"]:
                nodes_by_id[v]["row"] = nodes_by_id[u]["row"] + 1

    # 同一个判断的多条分支同落一行时错开（是 → row+1，否 → row+2）
    for u in order:
        kids = [v for v in adj.get(u, []) if (u, v) not in back]
        kids.sort(key=lambda v: nodes_by_id[v]["lane"])
        used_rows = set()
        for v in kids:
            while nodes_by_id[v]["row"] in used_rows:
                nodes_by_id[v]["row"] += 1
            used_rows.add(nodes_by_id[v]["row"])
    for u in order:
        for v in adj.get(u, []):
            if (u, v) in back:
                continue
            if nodes_by_id[v]["row"] <= nodes_by_id[u]["row"]:
                nodes_by_id[v]["row"] = nodes_by_id[u]["row"] + 1

    # 同一泳道同一行会重叠：顺次往下挪
    used = set()
    for n in sorted(nodes, key=lambda x: (x["row"], x["lane"])):
        while (n["lane"], n["row"]) in used:
            n["row"] += 1
        used.add((n["lane"], n["row"]))

    edges = []
    for e in raw_edges:
        a, b = str(e.get("from") or "").strip(), str(e.get("to") or "").strip()
        if a in seen and b in seen and a != b:
            edges.append((a, b, str(e.get("label") or "").strip()))
    return {"lanes": lanes, "nodes": nodes, "edges": edges,
            "orientation": flow.get("orientation") or "vertical"}


# ---------------------------------------------------------------- Visio 绘制
def _cell(shape: Any, name: str, formula: str) -> None:
    try:
        shape.CellsU(name).FormulaU = formula
    except Exception:
        pass


def _text_fmt(shape: Any, size_pt: float, bold: bool = False, color: str = NODE_TEXT) -> None:
    _cell(shape, "Char.Font", '"%s"' % FONT)
    _cell(shape, "Char.Size", "%s pt" % size_pt)
    _cell(shape, "Char.Style", "1" if bold else "0")
    _cell(shape, "Char.Color", color)


def _est_lines(text: str, width_in: float, size_pt: float = 9.0) -> int:
    cap = max(4, int((width_in - 0.30) / (size_pt / 72.0)))
    total = 0
    for seg in str(text).split("\n"):
        total += 0 if not seg else -(-len(seg) // cap)
    return max(1, total)


def _find_stencil() -> Optional[str]:
    """找 Visio 中文跨职能流程图模板（泳道/判定等 master 都在里面）。"""
    import glob

    candidates = []
    for root in (r"C:\Program Files\Microsoft Office\root",
                 r"C:\Program Files (x86)\Microsoft Office\root"):
        candidates += glob.glob(os.path.join(root, "Office*", "Visio Content", "*", "CFF_HORIZONTAL_M.VSTX"))
    for path in candidates:
        if os.path.exists(path):
            return path
    return None


class _Builder(object):
    def __init__(self, cfg: Dict[str, Any], page_width_in: float = PAGE_WIDTH_IN):
        self.cfg = cfg
        self.orientation = cfg.get("orientation") or "vertical"
        self.page_width_in = page_width_in
        self.app = None
        self.doc = None
        self.page = None
        self._pythoncom = None

    def open(self) -> None:
        import pythoncom
        import win32com.client as win32

        stencil = _find_stencil()
        if not stencil:
            raise RuntimeError("未找到 Visio 跨职能流程图模板 CFF_HORIZONTAL_M.VSTX")
        self._pythoncom = pythoncom
        pythoncom.CoInitialize()
        self.app = win32.DispatchEx("Visio.Application")
        self.app.Visible = False
        try:
            self.app.AlertResponse = 1
            self.app.ScreenUpdating = False
        except Exception:
            pass
        self.doc = self.app.Documents.OpenEx(stencil, 64)  # visOpenCopy：把 master 带进文档
        self.page = self.doc.Pages.Item(1)
        while self.page.Shapes.Count:
            self.page.Shapes.Item(1).Delete()
        self.m_rect = self.doc.Masters.Item("圆角矩形")
        self.m_sq = self.doc.Masters.Item("流程")
        self.m_dec = self.doc.Masters.Item("判定")
        self.m_conn = self.doc.Masters.Item("动态连接线")

    def close(self) -> None:
        try:
            if self.doc is not None:
                self.doc.Close()
        except Exception:
            pass
        try:
            if self.app is not None:
                self.app.Quit()
        except Exception:
            pass
        try:
            if self._pythoncom is not None:
                self._pythoncom.CoUninitialize()
        except Exception:
            pass

    def rect(self, cx: float, cy: float, w: float, h: float, fill: str = NODE_FILL,
             line: Optional[str] = NODE_STROKE, weight: str = "1 pt",
             rounding: str = "0", permeable: bool = False) -> Any:
        shape = self.page.Drop(self.m_sq, cx, cy)
        _cell(shape, "Width", "%s in" % w)
        _cell(shape, "Height", "%s in" % h)
        _cell(shape, "ShdwPattern", "0")
        _cell(shape, "Rounding", rounding)
        _cell(shape, "FillForegnd", fill)
        if line is None:
            _cell(shape, "LinePattern", "0")
        else:
            _cell(shape, "LineColor", line)
            _cell(shape, "LineWeight", weight)
        if permeable:
            # 泳道/标题是背景，允许连线穿过，否则 Visio 会把它们当障碍物
            _cell(shape, "ShapePermeableX", "1")
            _cell(shape, "ShapePermeableY", "1")
        return shape

    def band(self, cx: float, cy: float, w: float, h: float, text: str, size: float = 10) -> Any:
        shape = self.rect(cx, cy, w, h, fill=LANE_FILL, line=LANE_BORDER, permeable=True)
        shape.Text = text
        _text_fmt(shape, size, True, "RGB(255,255,255)")
        _cell(shape, "Para.HorzAlign", "1")
        _cell(shape, "VerticalAlign", "1")
        return shape

    @staticmethod
    def _conn_map(shape: Any) -> Dict[str, int]:
        """识别四条边的连接点编号（不同 master 编号不同，按相对坐标判断）。"""
        try:
            w = shape.CellsU("Width").ResultIU or 1.0
            h = shape.CellsU("Height").ResultIU or 1.0
        except Exception:
            return {}
        out: Dict[str, int] = {}
        for n in range(1, 5):
            try:
                x = shape.CellsU("Connections.X%d" % n).ResultIU / w
                y = shape.CellsU("Connections.Y%d" % n).ResultIU / h
            except Exception:
                continue
            if abs(y - 0.5) < 0.2:
                if x < 0.2:
                    out["left"] = n
                elif x > 0.8:
                    out["right"] = n
            elif abs(x - 0.5) < 0.2:
                if y < 0.2:
                    out["bottom"] = n
                elif y > 0.8:
                    out["top"] = n
        return out

    def build(self) -> None:
        cfg = self.cfg
        lanes, nodes, edges = cfg["lanes"], cfg["nodes"], cfg["edges"]
        max_row = max((n["row"] for n in nodes), default=0)

        M, TITLE_H, HDR = 0.34, 0.46, 0.36
        row_gap = 0.86
        body_h = max(2.4, (max_row + 1) * row_gap + 0.25)
        page_w = self.page_width_in
        page_h = M + 0.55 + TITLE_H + HDR + body_h

        self.page.PageSheet.CellsU("PageWidth").FormulaU = "%s in" % page_w
        self.page.PageSheet.CellsU("PageHeight").FormulaU = "%s in" % page_h

        left = M
        total_w = page_w - 2 * M
        body_top = page_h - M - TITLE_H - HDR

        # 标题栏
        bar = self.rect(left + total_w / 2, page_h - M - TITLE_H / 2, total_w, TITLE_H,
                        fill=TITLE_FILL, line=None, permeable=True)
        bar.Text = cfg.get("title") or "RPA 高阶业务流程图"
        _text_fmt(bar, 12, True, "RGB(255,255,255)")
        _cell(bar, "Para.HorzAlign", "0")
        _cell(bar, "LeftMargin", "0.16 in")

        # 泳道（等宽列）+ 泳道名条
        lane_w = total_w / len(lanes)
        lane_geo: List[Tuple[float, float]] = []
        for i, name in enumerate(lanes):
            x0 = left + i * lane_w
            self.rect(x0 + lane_w / 2, M + (body_top - M) / 2, lane_w, body_top - M,
                      fill="RGB(255,255,255)", line=LANE_BORDER, permeable=True)
            self.band(x0 + lane_w / 2, body_top + HDR / 2, lane_w, HDR, name)
            lane_geo.append((x0, x0 + lane_w))

        shapes: Dict[str, Any] = {}
        geo: Dict[str, Dict[str, Any]] = {}
        for n in nodes:
            lane = max(0, min(len(lanes) - 1, int(n["lane"])))
            x0, x1 = lane_geo[lane]
            cx = (x0 + x1) / 2
            cy = body_top - 0.42 - n["row"] * row_gap

            node_w = min(1.50, max(1.02, lane_w * 0.72))
            if n["type"] == "decision":
                w, h = min(1.42, node_w * 1.08), 0.66
                shape = self.page.Drop(self.m_dec, cx, cy)
                _cell(shape, "Width", "%s in" % w)
                _cell(shape, "Height", "%s in" % h)
            elif n["type"] == "terminal":
                w = min(1.20, node_w * 0.92)
                h = 0.30 + 0.16 * (_est_lines(n["text"], w) - 1)
                shape = self.page.Drop(self.m_rect, cx, cy)
                _cell(shape, "Width", "%s in" % w)
                _cell(shape, "Height", "%s in" % h)
                _cell(shape, "Rounding", "0.16 in")
            else:
                w = node_w
                h = 0.28 + 0.18 * (_est_lines(n["text"], w) - 1)
                shape = self.page.Drop(self.m_rect, cx, cy)
                _cell(shape, "Width", "%s in" % w)
                _cell(shape, "Height", "%s in" % h)
                _cell(shape, "Rounding", "0.09 in")

            _cell(shape, "FillForegnd", NODE_FILL)
            _cell(shape, "LineColor", NODE_STROKE)
            _cell(shape, "LineWeight", "1.25 pt")
            # 允许连线穿过节点，否则 Visio 绕线会出现多余折点
            _cell(shape, "ShapePermeableX", "1")
            _cell(shape, "ShapePermeableY", "1")
            shape.Text = n["text"]
            _text_fmt(shape, 9)
            _cell(shape, "Para.HorzAlign", "1")
            _cell(shape, "VerticalAlign", "1")
            _cell(shape, "LeftMargin", "0.04 in")
            _cell(shape, "RightMargin", "0.04 in")
            # 文字可能把形状撑大，最后再锁一次尺寸，保证连接点仍在边框上
            _cell(shape, "Width", "%s in" % w)
            _cell(shape, "Height", "%s in" % h)

            shapes[n["id"]] = shape
            geo[n["id"]] = {"lane": lane, "cx": cx, "cy": cy, "w": w, "h": h,
                            "conn": self._conn_map(shape)}

        for a_id, b_id, label in edges:
            if a_id not in shapes or b_id not in shapes:
                continue
            ga, gb = geo[a_id], geo[b_id]
            conn = self.page.Drop(self.m_conn, 0, 0)

            dy = gb["cy"] - ga["cy"]
            same_lane = ga["lane"] == gb["lane"]
            if abs(dy) <= 0.12 and not same_lane:
                # 同一水平线跨泳道：左右对左右，一条直线
                a_side, b_side = ("right", "left") if gb["cx"] >= ga["cx"] else ("left", "right")
            elif dy < 0:
                a_side = "bottom"
                if same_lane:
                    b_side = "top"
                else:
                    # 目标在左 → 粘它右边（朝向源侧），避免线穿过形状
                    b_side = "right" if gb["cx"] < ga["cx"] else "left"
            else:
                if same_lane:
                    a_side = b_side = "right"
                else:
                    a_side = "top"
                    b_side = "right" if gb["cx"] < ga["cx"] else "left"

            na, nb = ga["conn"].get(a_side), gb["conn"].get(b_side)
            try:
                if na and nb:
                    conn.CellsU("BeginX").GlueTo(shapes[a_id].CellsU("Connections.X%d" % na))
                    conn.CellsU("EndX").GlueTo(shapes[b_id].CellsU("Connections.X%d" % nb))
                else:
                    conn.CellsU("BeginX").GlueTo(shapes[a_id].CellsU("PinX"))
                    conn.CellsU("EndX").GlueTo(shapes[b_id].CellsU("PinX"))
            except Exception:
                continue

            straight = (a_side, b_side) in (("right", "left"), ("left", "right"),
                                            ("bottom", "top"), ("top", "bottom"))
            _cell(conn, "ShapeRouteStyle", "2" if straight else "1")
            _cell(conn, "EndArrow", "13")
            _cell(conn, "EndArrowSize", "0")
            _cell(conn, "LineColor", NODE_STROKE)
            _cell(conn, "LineWeight", "1 pt")
            if label:
                conn.Text = label
                _text_fmt(conn, 8)
                _cell(conn, "Para.HorzAlign", "1")


def _prune_cache(work_dir: Path) -> None:
    files = sorted((p for p in work_dir.glob("flow_*.png") if p.is_file()),
                   key=lambda p: p.stat().st_mtime, reverse=True)
    for old in files[_KEEP_CACHE:]:
        try:
            old.unlink()
        except OSError:
            pass


def render_visio_flowchart(flow: Optional[Dict[str, Any]], work_dir: Path,
                           title: str = "RPA 高阶业务流程图") -> Dict[str, Any]:
    """生成泳道流程图，返回 {"png","vsdx","emf","msg"}；失败时路径为 None。"""
    cfg = _normalize(flow or {})
    if not cfg.get("nodes"):
        return {"png": None, "vsdx": None, "emf": None, "msg": "方案中未包含结构化流程图节点"}
    cfg["title"] = str((flow or {}).get("title") or title)

    work_dir = Path(work_dir).resolve()  # Visio SaveAs/Export 只认全限定路径
    work_dir.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha1(
        json.dumps({"v": FLOW_STYLE_VERSION, "cfg": cfg}, ensure_ascii=False, sort_keys=True).encode("utf-8")
    ).hexdigest()[:12]
    png_path = work_dir / f"flow_{digest}.png"
    vsdx_path = work_dir / f"flow_{digest}.vsdx"
    emf_path = work_dir / f"flow_{digest}.emf"
    if png_path.exists() and png_path.stat().st_size > 0:
        return {"png": png_path,
                "vsdx": vsdx_path if vsdx_path.exists() else None,
                "emf": emf_path if emf_path.exists() else None,
                "msg": "已命中本地缓存"}

    builder = _Builder(cfg)
    t0 = time.time()
    try:
        builder.open()
        builder.build()
        builder.doc.SaveAs(str(vsdx_path))
        builder.page.Export(str(png_path))
        try:
            builder.page.Export(str(emf_path))
        except Exception:
            emf_path = None
        _prune_cache(work_dir)
        return {
            "png": png_path if png_path.exists() else None,
            "vsdx": vsdx_path if vsdx_path.exists() else None,
            "emf": emf_path if emf_path and Path(emf_path).exists() else None,
            "msg": "Visio 泳道图已绘制 %d 条泳道、%d 个节点、%d 条连线（%.1fs）"
                   % (len(cfg["lanes"]), len(cfg["nodes"]), len(cfg["edges"]), time.time() - t0),
        }
    except Exception as exc:
        for p in (png_path, vsdx_path, emf_path):
            try:
                if p and Path(p).exists():
                    Path(p).unlink()
            except OSError:
                pass
        return {"png": None, "vsdx": None, "emf": None,
                "msg": "Visio 泳道图生成失败：%s: %s" % (type(exc).__name__, exc)}
    finally:
        builder.close()


if __name__ == "__main__":
    # 子进程入口：由 pipeline 调用，便于超时与取消（COM 调用无法从线程内打断）
    import sys

    payload = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    result = render_visio_flowchart(payload.get("flow"), Path(payload["out_dir"]),
                                    title=payload.get("title") or "RPA 高阶业务流程图")
    print(json.dumps({
        "png": str(result["png"]) if result.get("png") else None,
        "vsdx": str(result["vsdx"]) if result.get("vsdx") else None,
        "emf": str(result["emf"]) if result.get("emf") else None,
        "msg": result.get("msg", ""),
    }, ensure_ascii=False))
