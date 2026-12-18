"""
SOLIDWORKS MCP Server
=====================
透過 SOLIDWORKS API (COM) 讓 AI（Claude Code / VS Code Copilot 等 MCP 用戶端）
用自然語言建立與修改零件。

需求：Windows + 已授權的 SOLIDWORKS + Python 3.10 以上
安裝：pip install -r requirements.txt

單位約定：所有工具的長度參數都用「公釐 (mm)」，角度用「度」。
SOLIDWORKS API 內部使用公尺，本程式會自動換算。

草圖座標：
  前基準面 (front)：草圖 X = 模型 X，草圖 Y = 模型 Y
  上基準面 (top)  ：草圖 X = 模型 X，草圖 Y = 模型 -Z
  右基準面 (right)：草圖 X = 模型 -Z，草圖 Y = 模型 Y
"""

from __future__ import annotations

import concurrent.futures
import functools
import math
import os
import re
import traceback
from typing import Any, Callable

import updater

VERSION = "1.2.2"  # 每次發佈新功能都要調高，check_update / update.bat 靠它判斷有沒有新版

try:  # mcp 2.x
    from mcp.server.mcpserver import MCPServer as _Server
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP as _Server

import pythoncom
import win32com.client
from win32com.client import VARIANT

mcp = _Server(
    "solidworks",
    instructions=(
        "Control a local SOLIDWORKS instance. All lengths are millimetres. "
        "Typical flow: new_part -> sketch_rectangle/sketch_circle/sketch_polygon/sketch_profile on a plane "
        "(or on a face via face_point) -> extrude / cut_extrude / revolve / extrude_thin -> "
        "fillet / chamfer / shell / hole -> linear_pattern / circular_pattern / mirror -> save_part. "
        "For fillet/chamfer, pick edges with list_edges or an `edges` filter such as 'parallel_z' or 'z=20'. "
        "Call get_model_info to see features and dimensions before editing. "
        "check_update / update_server update this server from GitHub."
    ),
)

# --------------------------------------------------------------------------
# COM 一定要在同一條 STA 執行緒上操作，所以所有 SOLIDWORKS 呼叫都丟到這條專用執行緒
# --------------------------------------------------------------------------
_executor = concurrent.futures.ThreadPoolExecutor(
    max_workers=1, initializer=pythoncom.CoInitialize, thread_name_prefix="sw-com"
)
_sw_app: Any = None

MM = 0.001  # mm -> m
SW_DOC_PART = 1
SW_DOC_ASSEMBLY = 2
SW_DOC_DRAWING = 3
SW_DEFAULT_TEMPLATE_PART = 8  # swUserPreferenceStringValue_e.swDefaultTemplatePart
END_BLIND, END_THROUGH_ALL, END_MIDPLANE = 0, 1, 6
PLANE_INDEX = {"front": 0, "top": 1, "right": 2}
# 參考軸 = 兩個基準面的交線：X 軸 = 前∩上，Y 軸 = 前∩右，Z 軸 = 上∩右
AXIS_PLANES = {"x": ("front", "top"), "y": ("front", "right"), "z": ("top", "right")}
THIN_SIDE = {"one_side": 0, "other_side": 1, "mid_plane": 2}  # swThinWallType_e
DEG = math.pi / 180


def com_tool(fn: Callable[..., Any]) -> Callable[..., Any]:
    """把工具函式丟到 COM 執行緒執行，並把錯誤轉成可讀文字回傳給 AI。"""

    @functools.wraps(fn)
    def wrapper(*args: Any, **kwargs: Any) -> Any:
        def run() -> Any:
            try:
                return fn(*args, **kwargs)
            except Exception as e:  # noqa: BLE001
                return f"錯誤 / Error: {e}\n{traceback.format_exc(limit=3)}"

        return _executor.submit(run).result()

    return mcp.tool()(wrapper)


def _nothing() -> VARIANT:
    """COM 的 Nothing（用於 Callout 等可選物件參數）。"""
    return VARIANT(pythoncom.VT_DISPATCH, None)


def _empty_array() -> VARIANT:
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [])


def sw() -> Any:
    global _sw_app
    if _sw_app is not None:
        try:
            _ = _sw_app.Visible
            return _sw_app
        except Exception:  # noqa: BLE001  SOLIDWORKS 被關掉了，重新連線
            _sw_app = None
    try:
        _sw_app = win32com.client.GetActiveObject("SldWorks.Application")
    except Exception:  # noqa: BLE001
        _sw_app = win32com.client.Dispatch("SldWorks.Application")
    _sw_app.Visible = True
    return _sw_app


def doc() -> Any:
    model = sw().ActiveDoc
    if model is None:
        raise RuntimeError("目前沒有開啟的文件，請先呼叫 new_part 或 open_document。")
    return model


def _ref_planes(model: Any) -> list[Any]:
    """依特徵樹順序取得前三個基準面（前、上、右），不受語系影響。"""
    planes = []
    feat = model.FirstFeature()
    while feat is not None and len(planes) < 3:
        if feat.GetTypeName2() == "RefPlane":
            planes.append(feat)
        feat = feat.GetNextFeature()
    return planes


def _select_sketch_target(model: Any, plane: str, face_point: list[float] | None) -> None:
    model.ClearSelection2(True)
    if face_point:
        x, y, z = (v * MM for v in face_point)
        ok = model.Extension.SelectByID2("", "FACE", x, y, z, False, 0, _nothing(), 0)
        if not ok:
            raise RuntimeError(f"在座標 {face_point} mm 找不到面，請確認點位在模型表面上。")
        return
    key = plane.lower()
    if key not in PLANE_INDEX:
        raise ValueError("plane 必須是 front / top / right")
    planes = _ref_planes(model)
    planes[PLANE_INDEX[key]].Select2(False, 0)


def _sketch(plane: str, face_point: list[float] | None, draw: Callable[[Any], None]) -> str:
    model = doc()
    _select_sketch_target(model, plane, face_point)
    skm = model.SketchManager
    skm.InsertSketch(True)
    skm.AddToDB = True  # 避免自動抓取/吸附造成尺寸偏移
    try:
        draw(skm)
    finally:
        skm.AddToDB = False
    skm.InsertSketch(True)  # 結束草圖
    model.ClearSelection2(True)
    name = model.FeatureByPositionReverse(0).Name
    return name


def _select_sketch(model: Any, sketch_name: str | None) -> str:
    model.ClearSelection2(True)
    if sketch_name:
        feat = model.FeatureByName(sketch_name)
        if feat is None:
            raise RuntimeError(f"找不到草圖 {sketch_name}")
    else:
        feat = model.FeatureByPositionReverse(0)
        if feat.GetTypeName2() != "ProfileFeature":
            raise RuntimeError("最後一個特徵不是草圖，請指定 sketch_name。")
    feat.Select2(False, 0)
    return feat.Name


def _value(v: Any) -> Any:
    """無參數成員：沒有型別資訊時 win32com 有時回傳方法本身，這裡統一呼叫取值。"""
    if hasattr(v, "_oleobj_"):
        return v
    return v() if callable(v) else v


def _method(obj: Any, name: str, *args: Any) -> Any:
    """強制以「方法」呼叫（MathUtility / MathPoint 用 late binding 會被當成屬性）。"""
    ole = obj._oleobj_
    res = ole.Invoke(ole.GetIDsOfNames(name), 0, pythoncom.DISPATCH_METHOD, True, *args)
    if isinstance(res, pythoncom.TypeIIDs[pythoncom.IID_IDispatch]):
        return win32com.client.dynamic.Dispatch(res)
    return res


_SIGNATURE_ERRORS = (-2147352562, -2147352561, -2147352570)  # 參數數量錯 / 缺必要參數 / 沒有這個方法


def _try_calls(obj: Any, candidates: list[tuple[str, tuple[Any, ...]]]) -> Any:
    """依序嘗試不同版本的 API（SOLIDWORKS 各版參數數量不同），簽章不合就換下一個。"""
    errors = []
    for name, args in candidates:
        try:
            return getattr(obj, name)(*args)
        except AttributeError as e:
            errors.append(f"{name}: {e}")
        except pythoncom.com_error as e:
            if e.hresult not in _SIGNATURE_ERRORS:
                raise
            errors.append(f"{name}: {e.strerror}")
    raise RuntimeError("這版 SOLIDWORKS 不接受任何已知的呼叫方式：" + "; ".join(errors))


def _select_data(model: Any, mark: int) -> Any:
    sd = _value(model.SelectionManager.CreateSelectData)
    sd.Mark = mark
    return sd


def _last_feature_name(model: Any) -> str:
    feat = model.FeatureByPositionReverse(0)
    return feat.Name if feat is not None else ""


def _new_feature(model: Any, before: str, what: str) -> Any:
    """給回傳 void 的 API（例如薄殼）用：比較前後最後一個特徵判斷有沒有成功。"""
    feat = model.FeatureByPositionReverse(0)
    if feat is None or feat.Name == before:
        raise RuntimeError(f"{what}失敗：沒有產生新特徵。")
    return feat


def _model_to_sketch(skm: Any, x: float, y: float, z: float) -> tuple[float, float]:
    """模型座標 (mm) → 目前開啟草圖的座標 (m)。用於在模型面上畫草圖時精準定位。"""
    sketch = skm.ActiveSketch
    mu = _value(sw().GetMathUtility)
    pt = _method(mu, "CreatePoint", VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [x * MM, y * MM, z * MM]))
    pt = _method(pt, "MultiplyTransform", sketch.ModelToSketchTransform)
    a = list(pt.ArrayData)
    return a[0], a[1]


def _select_plane(model: Any, plane: str, append: bool, mark: int) -> None:
    key = plane.lower()
    if key not in PLANE_INDEX:
        raise ValueError("plane 必須是 front / top / right")
    if not _ref_planes(model)[PLANE_INDEX[key]].Select2(append, mark):
        raise RuntimeError(f"無法選取基準面 {plane}")


def _axis_feature(model: Any, axis: str) -> Any:
    """取得（沒有就建立）通過原點的 X/Y/Z 參考軸。"""
    key = axis.lower()
    if key not in AXIS_PLANES:
        raise ValueError("axis 必須是 x / y / z")
    name = f"MCP_Axis_{key.upper()}"
    feat = model.FeatureByName(name)
    if feat is not None:
        return feat
    model.ClearSelection2(True)
    p1, p2 = AXIS_PLANES[key]
    _select_plane(model, p1, False, 0)
    _select_plane(model, p2, True, 0)
    if not model.InsertAxis2(True):
        raise RuntimeError(f"無法建立 {key.upper()} 參考軸")
    feat = model.FeatureByPositionReverse(0)
    try:
        feat.Name = name
    except Exception:  # noqa: BLE001
        pass
    model.ClearSelection2(True)
    return feat


def _select_direction(model: Any, direction: str | list[float], mark: int, append: bool) -> str:
    """方向/軸：'x' 'y' 'z' 用參考軸；[x,y,z] (mm) 用該點所在的邊（直線邊或圓邊）。"""
    if isinstance(direction, str):
        _axis_feature(model, direction).Select2(append, mark)
        return f"{direction.upper()} 軸"
    x, y, z = (v * MM for v in direction)
    if not model.Extension.SelectByID2("", "EDGE", x, y, z, append, mark, _nothing(), 0):
        raise RuntimeError(f"在 {direction} mm 找不到邊。")
    return f"邊 @ {direction}"


def _resolve_features(model: Any, features: list[str] | None) -> list[str]:
    """沒指定特徵就用最後一個非草圖/參考幾何的特徵。要在建立參考軸「之前」呼叫。"""
    if features:
        return list(features)
    feat = model.FeatureByPositionReverse(0)
    if feat is None or feat.GetTypeName2() in ("ProfileFeature", "RefAxis", "RefPlane"):
        raise RuntimeError("請用 features 指定要複製的特徵名稱（可先用 get_model_info 查）。")
    return [feat.Name]


def _select_features(model: Any, features: list[str] | None, mark: int, append: bool = True) -> list[str]:
    """選取要陣列/鏡射的特徵；沒指定就用最後一個非草圖特徵。"""
    names = _resolve_features(model, features)
    for i, n in enumerate(names):
        feat = model.FeatureByName(n)
        if feat is None:
            raise RuntimeError(f"找不到特徵 {n}")
        feat.Select2(append or i > 0, mark)
    return names


# ---------------- 邊的列舉與篩選（給 fillet / chamfer / list_edges 用） ----------------

def _all_edges(model: Any) -> list[Any]:
    edges: list[Any] = []
    for body in model.GetBodies2(0, True) or ():  # swSolidBody, 只取可見
        edges.extend(_value(body.GetEdges) or ())
    return edges


def _edge_info(edge: Any) -> dict[str, Any]:
    params = _value(edge.GetCurveParams3)
    start = [v / MM for v in list(params.StartPoint)[:3]]
    end = [v / MM for v in list(params.EndPoint)[:3]]
    curve = _value(edge.GetCurve)
    try:
        mid = [v / MM for v in list(curve.Evaluate2((params.UMinValue + params.UMaxValue) / 2, 0))[:3]]
    except Exception:  # noqa: BLE001
        mid = [(a + b) / 2 for a, b in zip(start, end)]
    info: dict[str, Any] = {"start": start, "end": end, "mid": mid, "kind": "other"}
    try:
        if _value(curve.IsLine):
            info["kind"] = "line"
        elif _value(curve.IsCircle):
            info["kind"] = "circle"
            info["diameter"] = list(_value(curve.CircleParams))[6] * 2 / MM
    except Exception:  # noqa: BLE001
        pass
    if info["kind"] == "line":
        info["length"] = math.dist(start, end)
    return info


_COND = re.compile(r"^(x|y|z|d)\s*(=|<|>)\s*(-?[\d.]+)$")


def _edge_matches(info: dict[str, Any], spec: str, tol: float = 0.01) -> bool:
    """spec 例：'all'、'line'、'circle'、'parallel_z'、'z=20'、'x>0'、'd=8'，用空白或 & 組合（AND）。"""
    pts = [info["start"], info["end"], info["mid"]]
    for tok in re.split(r"[\s&,]+", spec.strip().lower()):
        if tok in ("", "all"):
            continue
        if tok in ("line", "circle"):
            if info["kind"] != tok:
                return False
            continue
        if tok.startswith("parallel_") and tok[-1] in "xyz":
            if info["kind"] != "line":
                return False
            i = "xyz".index(tok[-1])
            d = [b - a for a, b in zip(info["start"], info["end"])]
            n = math.hypot(*d) or 1
            if abs(abs(d[i] / n) - 1) > 1e-4:
                return False
            continue
        m = _COND.match(tok)
        if not m:
            raise ValueError(f"看不懂的邊條件：{tok}（可用 all/line/circle/parallel_x|y|z/x=,y=,z=,x>,x</d=）")
        key, op, val = m.group(1), m.group(2), float(m.group(3))
        if key == "d":
            if abs(info.get("diameter", -1) - val) > tol:
                return False
            continue
        i = "xyz".index(key)
        vals = [p[i] for p in pts]
        if op == "=" and any(abs(v - val) > tol for v in vals):
            return False
        if op == ">" and not info["mid"][i] > val:
            return False
        if op == "<" and not info["mid"][i] < val:
            return False
    return True


def _select_edges(
    model: Any,
    mark: int,
    edge_points: list[list[float]] | None,
    edges: str,
    edge_ids: list[int] | None,
) -> int:
    """三種選邊方式可混用：邊上的點、篩選條件字串、list_edges 的編號。回傳選取數量。"""
    model.ClearSelection2(True)
    count = 0
    for x, y, z in edge_points or []:
        if not model.Extension.SelectByID2("", "EDGE", x * MM, y * MM, z * MM, count > 0, mark, _nothing(), 0):
            raise RuntimeError(f"在 {[x, y, z]} mm 找不到邊。")
        count += 1
    if edges or edge_ids:
        all_edges = _all_edges(model)
        chosen: list[Any] = []
        for i in edge_ids or []:
            if not 0 <= i < len(all_edges):
                raise RuntimeError(f"邊編號 {i} 超出範圍（共 {len(all_edges)} 條），請重新 list_edges。")
            chosen.append(all_edges[i])
        if edges:
            chosen += [e for e in all_edges if _edge_matches(_edge_info(e), edges)]
        sd = _select_data(model, mark)
        for e in chosen:
            if e.Select4(count > 0, sd):
                count += 1
    if count == 0:
        raise RuntimeError("沒有選到任何邊。請給 edge_points、edges 條件或 edge_ids（可先用 list_edges 查看）。")
    return count


# ==========================================================================
# 工具
# ==========================================================================


@com_tool
def connect() -> str:
    """連線（或啟動）SOLIDWORKS，回報版本與目前文件。"""
    app = sw()
    model = app.ActiveDoc
    title = model.GetTitle() if model is not None else "(無)"
    msg = f"已連線 SOLIDWORKS {app.RevisionNumber()}；目前文件：{title}；MCP 伺服器版本 {VERSION}"
    try:  # 順便看有沒有新版，網路不通就略過
        _, latest, newer = updater.check(timeout=3)
        if newer:
            msg += f"\n有新版本 {latest} 可更新：請使用者同意後呼叫 update_server，或執行 update.bat。"
    except Exception:  # noqa: BLE001
        pass
    return msg


@com_tool
def new_part(template_path: str = "") -> str:
    """建立新零件。template_path 留空則使用 SOLIDWORKS 預設零件範本。"""
    app = sw()
    template = template_path or app.GetUserPreferenceStringValue(SW_DEFAULT_TEMPLATE_PART)
    if not template:
        raise RuntimeError("找不到預設零件範本，請在 SOLIDWORKS 選項 > 預設範本 設定，或傳入 template_path。")
    model = app.NewDocument(template, 0, 0, 0)
    if model is None:
        raise RuntimeError(f"無法用範本建立零件：{template}")
    return f"已建立新零件：{model.GetTitle()}"


@com_tool
def open_document(path: str) -> str:
    """開啟既有的 .sldprt / .sldasm / .slddrw 檔案。"""
    ext = os.path.splitext(path)[1].lower()
    doc_type = {".sldprt": SW_DOC_PART, ".sldasm": SW_DOC_ASSEMBLY, ".slddrw": SW_DOC_DRAWING}.get(ext)
    if doc_type is None:
        raise ValueError("只支援 .sldprt / .sldasm / .slddrw")
    model = sw().OpenDoc(path, doc_type)
    if model is None:
        raise RuntimeError(f"無法開啟 {path}")
    return f"已開啟：{model.GetTitle()}"


@com_tool
def sketch_rectangle(
    width: float,
    height: float,
    center_x: float = 0,
    center_y: float = 0,
    plane: str = "front",
    face_point: list[float] | None = None,
) -> str:
    """在基準面 (front/top/right) 或模型面上畫一個中心矩形草圖（mm）。
    face_point=[x,y,z] (mm) 若有給，會在該點所在的模型面上畫草圖，忽略 plane。
    回傳草圖名稱，可接著呼叫 extrude 或 cut_extrude。"""

    def draw(skm: Any) -> None:
        cx, cy = center_x * MM, center_y * MM
        skm.CreateCenterRectangle(cx, cy, 0, cx + width * MM / 2, cy + height * MM / 2, 0)

    name = _sketch(plane, face_point, draw)
    return f"已建立矩形草圖 {name}（{width} x {height} mm，中心 {center_x},{center_y}）"


@com_tool
def sketch_circle(
    diameter: float,
    center_x: float = 0,
    center_y: float = 0,
    plane: str = "front",
    face_point: list[float] | None = None,
) -> str:
    """在基準面或模型面上畫圓形草圖（mm）。用法同 sketch_rectangle。"""

    def draw(skm: Any) -> None:
        skm.CreateCircleByRadius(center_x * MM, center_y * MM, 0, diameter * MM / 2)

    name = _sketch(plane, face_point, draw)
    return f"已建立圓形草圖 {name}（直徑 {diameter} mm，中心 {center_x},{center_y}）"


@com_tool
def sketch_circles(
    diameter: float,
    centers: list[list[float]],
    plane: str = "front",
    face_point: list[float] | None = None,
) -> str:
    """在同一張草圖畫多個相同直徑的圓（例如一次畫 4 個安裝孔）。centers=[[x1,y1],[x2,y2],...] mm。"""

    def draw(skm: Any) -> None:
        for cx, cy in centers:
            skm.CreateCircleByRadius(cx * MM, cy * MM, 0, diameter * MM / 2)

    name = _sketch(plane, face_point, draw)
    return f"已建立草圖 {name}，含 {len(centers)} 個直徑 {diameter} mm 的圓"


@com_tool
def sketch_polygon(
    points: list[list[float]],
    plane: str = "front",
    face_point: list[float] | None = None,
) -> str:
    """用折線畫封閉輪廓（自動首尾相連）。points=[[x1,y1],[x2,y2],...] mm，至少 3 點。
    適合 L 形、T 形、梯形等外形。"""
    if len(points) < 3:
        raise ValueError("至少需要 3 個點")

    def draw(skm: Any) -> None:
        pts = points + [points[0]]
        for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
            skm.CreateLine(x1 * MM, y1 * MM, 0, x2 * MM, y2 * MM, 0)

    name = _sketch(plane, face_point, draw)
    return f"已建立多邊形草圖 {name}（{len(points)} 點）"


def _draw_segment(skm: Any, seg: dict[str, Any]) -> None:
    if len(seg) != 1 and not ("arc" in seg or "polyline" in seg):
        raise ValueError(f"每個元素只能有一種圖元：{seg}")
    m = MM
    if "line" in seg:
        x1, y1, x2, y2 = seg["line"]
        skm.CreateLine(x1 * m, y1 * m, 0, x2 * m, y2 * m, 0)
    elif "centerline" in seg:
        x1, y1, x2, y2 = seg["centerline"]
        skm.CreateCenterLine(x1 * m, y1 * m, 0, x2 * m, y2 * m, 0)
    elif "arc" in seg:
        cx, cy, x1, y1, x2, y2 = seg["arc"]
        direction = 1 if seg.get("ccw", True) else -1
        skm.CreateArc(cx * m, cy * m, 0, x1 * m, y1 * m, 0, x2 * m, y2 * m, 0, direction)
    elif "circle" in seg:
        cx, cy, d = seg["circle"]
        skm.CreateCircleByRadius(cx * m, cy * m, 0, d * m / 2)
    elif "rectangle" in seg:
        cx, cy, w, h = seg["rectangle"]
        skm.CreateCenterRectangle(cx * m, cy * m, 0, (cx + w / 2) * m, (cy + h / 2) * m, 0)
    elif "ellipse" in seg:
        vals = list(seg["ellipse"]) + [0]
        cx, cy, major, minor, ang = vals[:5]
        c, s = math.cos(ang * DEG), math.sin(ang * DEG)
        a, b = major / 2, minor / 2
        skm.CreateEllipse(
            cx * m, cy * m, 0,
            (cx + a * c) * m, (cy + a * s) * m, 0,
            (cx - b * s) * m, (cy + b * c) * m, 0,
        )
    elif "slot" in seg:
        x1, y1, x2, y2, width = seg["slot"]
        # swSketchSlotCreationType_Line=0, swSketchSlotLengthType_CenterCenter=0
        skm.CreateSketchSlot(0, 0, width * m, x1 * m, y1 * m, 0, x2 * m, y2 * m, 0, 0, 0, 0, 1, False)
    elif "polyline" in seg:
        pts = [list(p) for p in seg["polyline"]]
        if seg.get("closed", False):
            pts.append(pts[0])
        for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
            skm.CreateLine(x1 * m, y1 * m, 0, x2 * m, y2 * m, 0)
    else:
        raise ValueError(f"不支援的圖元：{seg}")


@com_tool
def sketch_profile(
    segments: list[dict[str, Any]],
    plane: str = "front",
    face_point: list[float] | None = None,
) -> str:
    """在同一張草圖畫多種圖元（mm、度），可組成任意輪廓，例如旋轉用的半剖面 + 中心線。
    segments 每個元素是以下其一：
      {"line": [x1,y1,x2,y2]}                       直線
      {"centerline": [x1,y1,x2,y2]}                 中心線（revolve 的旋轉軸，草圖內只放一條）
      {"arc": [cx,cy,x1,y1,x2,y2], "ccw": true}     圓心 + 起點 + 終點的圓弧（ccw=false 為順時針）
      {"circle": [cx,cy,diameter]}
      {"rectangle": [cx,cy,width,height]}
      {"ellipse": [cx,cy,major,minor,angle_deg]}    major/minor 是全長
      {"slot": [x1,y1,x2,y2,width]}                 直槽口，(x1,y1)(x2,y2) 是兩端圓心
      {"polyline": [[x,y],...], "closed": false}
    封閉輪廓的端點要剛好接上（同一座標）。"""

    def draw(skm: Any) -> None:
        for seg in segments:
            _draw_segment(skm, seg)

    name = _sketch(plane, face_point, draw)
    return f"已建立草圖 {name}（{len(segments)} 個圖元）"


@com_tool
def sketch_slot(
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    width: float,
    plane: str = "front",
    face_point: list[float] | None = None,
) -> str:
    """畫直槽口（腰形孔）。(x1,y1)、(x2,y2) 為兩端圓弧中心 (mm)，width 為槽寬。"""
    name = _sketch(plane, face_point, lambda skm: _draw_segment(skm, {"slot": [x1, y1, x2, y2, width]}))
    return f"已建立槽口草圖 {name}（寬 {width} mm，中心距 {math.dist((x1, y1), (x2, y2)):.2f} mm）"


@com_tool
def sketch_ellipse(
    major: float,
    minor: float,
    center_x: float = 0,
    center_y: float = 0,
    angle: float = 0,
    plane: str = "front",
    face_point: list[float] | None = None,
) -> str:
    """畫橢圓。major/minor 為長軸/短軸全長 (mm)，angle 為長軸與草圖 X 軸夾角（度）。"""
    seg = {"ellipse": [center_x, center_y, major, minor, angle]}
    name = _sketch(plane, face_point, lambda skm: _draw_segment(skm, seg))
    return f"已建立橢圓草圖 {name}（{major} x {minor} mm）"


@com_tool
def extrude(
    depth: float,
    sketch_name: str = "",
    reverse: bool = False,
    mid_plane: bool = False,
    draft_angle: float = 0,
) -> str:
    """把草圖伸長成實體（伸長填料/基材）。depth 單位 mm。
    sketch_name 留空則使用最後建立的草圖。mid_plane=True 為兩側對稱伸長。"""
    model = doc()
    name = _select_sketch(model, sketch_name or None)
    end = END_MIDPLANE if mid_plane else END_BLIND
    feat = model.FeatureManager.FeatureExtrusion2(
        True, reverse, False, end, 0, depth * MM, 0,
        draft_angle != 0, False, False, False, draft_angle * 3.141592653589793 / 180, 0,
        False, False, False, False,
        True, True, True,
        0, 0, False,
    )
    if feat is None:
        raise RuntimeError("伸長失敗：請確認草圖是封閉輪廓。")
    return f"已用 {name} 伸長 {depth} mm → 特徵 {feat.Name}"


@com_tool
def cut_extrude(
    depth: float = 0,
    through_all: bool = False,
    sketch_name: str = "",
    reverse: bool = False,
) -> str:
    """用草圖做伸長除料（挖孔、開槽）。through_all=True 為完全貫穿，否則依 depth (mm)。
    若方向不對導致失敗，可試 reverse=True。"""
    model = doc()
    name = _select_sketch(model, sketch_name or None)
    end = END_THROUGH_ALL if through_all else END_BLIND
    feat = model.FeatureManager.FeatureCut4(
        True, reverse, False, end, 0, depth * MM, 0,
        False, False, False, False, 0, 0,
        False, False, False, False,
        False, True, True, True, True, False,
        0, 0, False, False,
    )
    if feat is None:
        raise RuntimeError("除料失敗：可能方向錯誤（試 reverse=True）或草圖不在實體上。")
    return f"已用 {name} 除料 → 特徵 {feat.Name}"


@com_tool
def fillet(
    radius: float,
    edge_points: list[list[float]] | None = None,
    edges: str = "",
    edge_ids: list[int] | None = None,
) -> str:
    """對邊做圓角（mm）。選邊方式三選一或混用：
    - edge_points=[[x,y,z], ...]：每個點落在邊上（例如邊中點）
    - edges：篩選條件，例如 "parallel_z"（所有垂直邊）、"z=20"（頂面 z=20 的所有邊）、
      "circle d=8"（直徑 8 的圓邊）、"line x>0"，多個條件用空白連接表示「且」
    - edge_ids：list_edges 列出的編號"""
    model = doc()
    n = _select_edges(model, 1, edge_points, edges, edge_ids)
    feat = model.FeatureManager.FeatureFillet3(
        195, radius * MM, 0, 0, 0, 0, 0,
        _empty_array(), _empty_array(), _empty_array(), _empty_array(),
        _empty_array(), _empty_array(), _empty_array(),
    )
    if feat is None:
        raise RuntimeError("圓角失敗：半徑可能太大或選取的邊不正確。")
    return f"已建立 R{radius} 圓角（{n} 條邊）→ 特徵 {feat.Name}"


@com_tool
def chamfer(
    distance: float,
    angle: float = 45,
    distance2: float = 0,
    edge_points: list[list[float]] | None = None,
    edges: str = "",
    edge_ids: list[int] | None = None,
) -> str:
    """對邊做倒角（mm）。預設「距離-角度」：distance + angle（度，預設 45 → C 角）。
    給 distance2 則改用「距離-距離」不等邊倒角。選邊方式同 fillet。"""
    model = doc()
    n = _select_edges(model, 0, edge_points, edges, edge_ids)
    # InsertFeatureChamfer(Options, ChamferType, Width, Angle, OtherDist, VertexDist1..3)
    # Options 4 = swFeatureChamferTangentPropagation；Type 1 = 距離-角度，2 = 距離-距離
    if distance2:
        feat = model.FeatureManager.InsertFeatureChamfer(4, 2, distance * MM, 0, distance2 * MM, 0, 0, 0)
    else:
        feat = model.FeatureManager.InsertFeatureChamfer(4, 1, distance * MM, angle * DEG, 0, 0, 0, 0)
    if feat is None:
        raise RuntimeError("倒角失敗：距離可能太大或選取的邊不正確。")
    size = f"{distance}x{distance2}" if distance2 else f"{distance} mm x {angle}°"
    return f"已建立倒角 {size}（{n} 條邊）→ 特徵 {feat.Name}"


@com_tool
def list_edges(edges: str = "all", limit: int = 80) -> str:
    """列出實體的邊：編號、類型、起點/終點/中點 (mm)、長度或直徑。
    編號可傳給 fillet/chamfer 的 edge_ids（模型改變後編號會變，要重新列）。
    edges 可加篩選條件，例如 "parallel_z"、"z=20"、"circle"。"""
    model = doc()
    rows = []
    total = 0
    for i, e in enumerate(_all_edges(model)):
        info = _edge_info(e)
        if not _edge_matches(info, edges):
            continue
        total += 1
        if len(rows) >= limit:
            continue
        r = lambda p: [round(v, 2) for v in p]  # noqa: E731
        extra = f" L={info['length']:.2f}" if "length" in info else ""
        extra += f" D={info['diameter']:.2f}" if "diameter" in info else ""
        rows.append(f"#{i} {info['kind']}{extra} start={r(info['start'])} end={r(info['end'])} mid={r(info['mid'])}")
    head = f"符合條件的邊：{total} 條" + (f"（只列前 {limit} 條）" if total > limit else "")
    return "\n".join([head] + rows)


@com_tool
def revolve(
    angle: float = 360,
    sketch_name: str = "",
    cut: bool = False,
    reverse: bool = False,
    mid_plane: bool = False,
) -> str:
    """旋轉草圖成實體（旋轉填料），cut=True 為旋轉除料（例如車削溝槽）。
    草圖內需有一條中心線當旋轉軸（用 sketch_profile 的 centerline），輪廓不可跨過中心線。
    angle 單位為度；mid_plane=True 為兩側對稱。"""
    model = doc()
    name = _select_sketch(model, sketch_name or None)
    feat = model.FeatureManager.FeatureRevolve2(
        not mid_plane, True, False, cut, reverse, False,
        END_MIDPLANE if mid_plane else END_BLIND, 0,
        angle * DEG, 0,
        False, False, 0, 0,
        0, 0, 0,
        True, True, True,
    )
    if feat is None:
        raise RuntimeError("旋轉失敗：請確認草圖是封閉輪廓、含一條中心線，且輪廓沒有跨過中心線。")
    return f"已用 {name} 旋轉{'除料' if cut else ''} {angle}° → 特徵 {feat.Name}"


@com_tool
def extrude_thin(
    depth: float,
    thickness: float,
    sketch_name: str = "",
    side: str = "one_side",
    reverse: bool = False,
    mid_plane: bool = False,
    cap_ends: bool = False,
) -> str:
    """薄件伸長：把草圖輪廓（可開放，例如一條折線）伸長成固定壁厚的薄壁。
    depth 為伸長深度、thickness 為壁厚 (mm)。
    side：one_side / other_side（壁長在輪廓另一側）/ mid_plane（壁厚兩側平分）。
    cap_ends=True 時封閉輪廓兩端加蓋（做出中空盒）。"""
    if side not in THIN_SIDE:
        raise ValueError("side 必須是 one_side / other_side / mid_plane")
    model = doc()
    name = _select_sketch(model, sketch_name or None)
    t = thickness * MM
    feat = model.FeatureManager.FeatureExtrusionThin2(
        True, False, reverse,
        END_MIDPLANE if mid_plane else END_BLIND, 0, depth * MM, 0,
        False, False, False, False, 0, 0,
        False, False, False, False,
        True,  # Merge
        t, t, t if cap_ends else 0,
        THIN_SIDE[side], cap_ends,
        False, 0,  # AddBends, BendRad
        True, True,  # UseFeatScope, UseAutoSelect
        0, 0, False,  # T0 = 從草圖平面開始, StartOffset, FlipStartOffset
    )
    if feat is None:
        raise RuntimeError("薄件伸長失敗：請確認草圖和壁厚。")
    return f"已用 {name} 薄件伸長 {depth} mm、壁厚 {thickness} mm → 特徵 {feat.Name}"


@com_tool
def shell(
    thickness: float,
    face_points: list[list[float]] | None = None,
    outward: bool = False,
) -> str:
    """薄殼：把實體挖空成固定壁厚 (mm)。face_points=[[x,y,z], ...] 為要移除（開口）的面上的點，
    例如盒子頂面中心；不給則做成完全封閉的中空體。outward=True 壁厚往外長。"""
    model = doc()
    model.ClearSelection2(True)
    for i, (x, y, z) in enumerate(face_points or []):
        if not model.Extension.SelectByID2("", "FACE", x * MM, y * MM, z * MM, i > 0, 0, _nothing(), 0):
            raise RuntimeError(f"在 {[x, y, z]} mm 找不到面。")
    before = _last_feature_name(model)
    model.InsertFeatureShell(thickness * MM, outward)  # 回傳 void，用特徵樹判斷成功與否
    feat = _new_feature(model, before, "薄殼")
    return f"已建立薄殼 壁厚 {thickness} mm（移除 {len(face_points or [])} 個面）→ 特徵 {feat.Name}"


def _cut_on_face(
    face_point: list[float],
    positions: list[list[float]],
    diameter: float,
    depth: float,
    through_all: bool,
    reverse: bool,
    draft_deg: float = 0,
) -> str:
    """在 face_point 所在面上，於 positions（模型座標 mm）畫同直徑的圓並除料。"""
    model = doc()

    def draw(skm: Any) -> None:
        for x, y, z in positions:
            sx, sy = _model_to_sketch(skm, x, y, z)
            skm.CreateCircleByRadius(sx, sy, 0, diameter * MM / 2)

    _sketch("front", face_point, draw)
    _select_sketch(model, None)
    feat = model.FeatureManager.FeatureCut4(
        True, reverse, False, END_THROUGH_ALL if through_all else END_BLIND, 0, depth * MM, 0,
        draft_deg != 0, False, False, False, draft_deg * DEG, 0,  # Ddir1=False → 拔模向內（越深越小）
        False, False, False, False,
        False, True, True, True, True, False,
        0, 0, False, False,
    )
    if feat is None:
        raise RuntimeError("孔除料失敗：試 reverse=True，或確認孔位在該面上。")
    return feat.Name


@com_tool
def hole(
    diameter: float,
    positions: list[list[float]],
    face_point: list[float] | None = None,
    depth: float = 0,
    cbore_diameter: float = 0,
    cbore_depth: float = 0,
    csk_diameter: float = 0,
    csk_angle: float = 90,
    reverse: bool = False,
) -> str:
    """在模型面上鑽孔（mm）。positions=[[x,y,z], ...] 是孔中心的「模型座標」，要落在同一個面上。
    depth=0 為完全貫穿，否則為孔深。
    沉頭孔（柱坑）：給 cbore_diameter + cbore_depth；錐坑：給 csk_diameter（+ csk_angle，預設 90°）。
    face_point：用來選面的點，要在同一面上但「不在任何孔或沉頭範圍內」；
    只有簡單孔時可省略（會用第一個孔位）。
    註：這是用草圖 + 除料做出來的孔，不是 Hole Wizard 特徵，但尺寸一樣可以用 set_dimension 改。"""
    if not positions:
        raise ValueError("positions 至少要一個孔位")
    if (cbore_diameter or csk_diameter) and not face_point:
        raise ValueError("做沉頭/錐坑時要給 face_point（面上不在孔範圍內的點），因為第一次除料後孔位的面就不見了。")
    fp = face_point or positions[0]
    made = [_cut_on_face(fp, positions, diameter, depth, depth == 0, reverse)]
    if cbore_diameter:
        if not cbore_depth:
            raise ValueError("沉頭孔需要 cbore_depth")
        made.append(_cut_on_face(fp, positions, cbore_diameter, cbore_depth, False, reverse))
    if csk_diameter:
        half = csk_angle / 2
        csk_depth = (csk_diameter - diameter) / 2 / math.tan(half * DEG)
        made.append(_cut_on_face(fp, positions, csk_diameter, csk_depth, False, reverse, draft_deg=half))
    return f"已建立 {len(positions)} 個 Ø{diameter} 孔 → 特徵 {', '.join(made)}"


@com_tool
def linear_pattern(
    count: int,
    spacing: float,
    direction: str | list[float] = "x",
    features: list[str] | None = None,
    reverse: bool = False,
    count2: int = 1,
    spacing2: float = 0,
    direction2: str | list[float] = "y",
    reverse2: bool = False,
) -> str:
    """直線陣列（mm）。count 含原本那一個；spacing 為間距。
    direction：'x' / 'y' / 'z'（模型軸），或 [x,y,z] 一條直線邊上的點。方向相反時設 reverse=True。
    count2 > 1 時做第二方向（direction2 / spacing2）。
    features：要複製的特徵名稱，例如 ["Cut-Extrude1"]；省略則用最後一個特徵。"""
    model = doc()
    features = _resolve_features(model, features)
    model.ClearSelection2(True)
    if isinstance(direction, str):
        _axis_feature(model, direction)
    if count2 > 1 and isinstance(direction2, str):
        _axis_feature(model, direction2)
    model.ClearSelection2(True)
    d1 = _select_direction(model, direction, 1, False)
    if count2 > 1:
        _select_direction(model, direction2, 2, True)
    names = _select_features(model, features, 4)
    fm = model.FeatureManager
    n2, s2 = (count2, spacing2 * MM) if count2 > 1 else (1, 0)
    feat = _try_calls(fm, [
        ("FeatureLinearPattern2", (count, spacing * MM, n2, s2, reverse, reverse2, "", "", False)),
        ("FeatureLinearPattern5", (count, spacing * MM, n2, s2, reverse, reverse2, "", "",
                                   False, False, False, False, False, False, True, 0, _nothing(),
                                   False, 0, _nothing(), False)),
    ])
    if feat is None:
        raise RuntimeError("直線陣列失敗：檢查方向、間距或特徵名稱（可試 reverse=True）。")
    return f"已沿 {d1} 陣列 {names} x{count} 間距 {spacing} mm → 特徵 {feat.Name}"


@com_tool
def circular_pattern(
    count: int,
    axis: str | list[float] = "z",
    total_angle: float = 360,
    features: list[str] | None = None,
    reverse: bool = False,
) -> str:
    """環狀陣列。count 含原本那一個，在 total_angle（度，預設 360）內平均分布。
    axis：'x' / 'y' / 'z'（通過原點的模型軸），或 [x,y,z] 圓形邊上的點（繞該圓的中心軸）。
    features：要複製的特徵名稱；省略則用最後一個特徵。"""
    model = doc()
    features = _resolve_features(model, features)
    if isinstance(axis, str):
        _axis_feature(model, axis)
    model.ClearSelection2(True)
    a = _select_direction(model, axis, 1, False)
    names = _select_features(model, features, 4)
    fm = model.FeatureManager
    total = total_angle * DEG
    step = total / count if abs(total_angle - 360) < 1e-6 else total / max(count - 1, 1)
    feat = _try_calls(fm, [
        # (Number, Spacing, FlipDirection, DName, GeometryPattern, EqualSpacing, VaryInstance)
        ("FeatureCircularPattern4", (count, total, reverse, "", False, True, False)),
        ("FeatureCircularPattern2", (count, step, reverse, "", False)),
    ])
    if feat is None:
        raise RuntimeError("環狀陣列失敗：檢查旋轉軸或特徵名稱。")
    return f"已繞 {a} 環狀陣列 {names} x{count}（{total_angle}°）→ 特徵 {feat.Name}"


@com_tool
def mirror(
    plane: str = "right",
    plane_face_point: list[float] | None = None,
    features: list[str] | None = None,
    whole_body: bool = False,
) -> str:
    """鏡射特徵或整個實體。plane：front / top / right 基準面，或 plane_face_point=[x,y,z] 用模型平面。
    features：要鏡射的特徵名稱；whole_body=True 則鏡射整個實體並合併（適合做對稱零件的另一半）。"""
    model = doc()
    model.ClearSelection2(True)
    if plane_face_point:
        x, y, z = (v * MM for v in plane_face_point)
        if not model.Extension.SelectByID2("", "FACE", x, y, z, False, 2, _nothing(), 0):
            raise RuntimeError(f"在 {plane_face_point} mm 找不到面。")
    else:
        _select_plane(model, plane, False, 2)
    if whole_body:
        sd = _select_data(model, 1)
        bodies = model.GetBodies2(0, True) or ()
        for body in bodies:
            body.Select2(True, sd)
        what = f"{len(bodies)} 個實體"
    else:
        what = str(_select_features(model, features, 1))
    fm = model.FeatureManager
    feat = _try_calls(fm, [
        # (BodyPattern, GeometryPattern, Merge, Knit, ScopeOptions)
        ("InsertMirrorFeature2", (whole_body, False, whole_body, False, 0)),
        ("InsertMirrorFeature", (whole_body, False, whole_body, False)),
    ])
    if feat is None:
        raise RuntimeError("鏡射失敗：檢查鏡射面或特徵名稱。")
    return f"已鏡射 {what} → 特徵 {feat.Name}"


@com_tool
def get_model_info() -> str:
    """列出目前文件的特徵樹與所有尺寸（名稱如 D1@草圖1，可用於 set_dimension）。"""
    model = doc()
    lines = [f"文件：{model.GetTitle()}", "特徵 / 尺寸："]
    feat = model.FirstFeature()
    while feat is not None:
        lines.append(f"- {feat.Name} [{feat.GetTypeName2()}]")
        disp = feat.GetFirstDisplayDimension()
        while disp is not None:
            dim = disp.GetDimension2(0)
            val = dim.SystemValue
            lines.append(f"    {dim.FullName} = {val / MM:.3f} mm (或 rad: {val:.4f})")
            disp = feat.GetNextDisplayDimension(disp)
        feat = feat.GetNextFeature()
    try:
        box = model.GetPartBox(True)  # 包絡範圍，公尺
        if box:
            mn, mx = box[:3], box[3:]
            lines.append(
                "包絡範圍 (mm)：min=" + str([round(v / MM, 2) for v in mn])
                + " max=" + str([round(v / MM, 2) for v in mx])
            )
    except Exception:  # noqa: BLE001
        pass
    return "\n".join(lines)


@com_tool
def set_dimension(full_name: str, value: float, is_angle: bool = False) -> str:
    """修改尺寸並重建模型。full_name 例如 "D1@Boss-Extrude1" 或 "D1@伸長-填料1"
    （請先用 get_model_info 查名稱）。value 為 mm；角度尺寸請設 is_angle=True 並傳度數。"""
    model = doc()
    dim = model.Parameter(full_name)
    if dim is None:
        raise RuntimeError(f"找不到尺寸 {full_name}，請先用 get_model_info 查名稱。")
    old = dim.SystemValue
    dim.SystemValue = value * 3.141592653589793 / 180 if is_angle else value * MM
    model.EditRebuild3()
    return f"{full_name}: 已改為 {value}{'°' if is_angle else ' mm'}（原系統值 {old}），已重建"


@com_tool
def save_part(path: str) -> str:
    """儲存目前文件。副檔名決定格式：.sldprt / .step / .stp / .igs / .stl / .x_t / .pdf 等。
    例如 C:/CAD/block.sldprt 或 C:/CAD/block.step（匯出）。"""
    model = doc()
    folder = os.path.dirname(path)
    if folder:
        os.makedirs(folder, exist_ok=True)
    err = model.SaveAs3(path, 0, 1)  # swSaveAsOptions_Silent
    if err not in (0, None):
        raise RuntimeError(f"存檔失敗，錯誤碼 {err}")
    return f"已存檔：{path}"


@com_tool
def undo(steps: int = 1) -> str:
    """復原最近的操作。"""
    doc().EditUndo2(steps)
    return f"已復原 {steps} 步"


@com_tool
def rebuild_and_zoom() -> str:
    """重建模型並縮放到適合視窗、切換為等角視圖。"""
    model = doc()
    model.EditRebuild3()
    model.ShowNamedView2("*Isometric", 7)
    model.ViewZoomtofit2()
    return "已重建並縮放"


@com_tool
def run_macro(macro_path: str, module_name: str, procedure_name: str = "main") -> str:
    """執行既有的 SOLIDWORKS VBA 巨集 (.swp)，用於本伺服器尚未支援的功能。"""
    ok = sw().RunMacro(macro_path, module_name, procedure_name)
    return "巨集執行完成" if ok else "巨集執行失敗（請確認路徑、模組與程序名稱）"


# ---------------- 版本與更新（不碰 SOLIDWORKS，所以不用 com_tool） ----------------


@mcp.tool()
def check_update() -> str:
    """檢查 GitHub 上有沒有新版的 SOLIDWORKS MCP 伺服器。"""
    try:
        loc, latest, newer = updater.check()
    except Exception as e:  # noqa: BLE001
        return f"目前版本 {VERSION}；無法連到 GitHub 檢查更新：{e}"
    if newer:
        return f"目前版本 {loc}，最新版本 {latest}。經使用者同意後可呼叫 update_server 更新。"
    return f"目前版本 {loc}，已是最新版。"


@mcp.tool()
def update_server(force: bool = False) -> str:
    """從 GitHub 更新本伺服器的程式（git pull 或下載最新 zip），requirements.txt 有變才重裝套件。
    更新後必須重新啟動 MCP 伺服器才會生效。請先徵得使用者同意再呼叫。"""
    try:
        return updater.update(force=force, deps="auto")
    except Exception as e:  # noqa: BLE001
        return f"更新失敗：{e}\n可以關掉 VS Code 後雙擊資料夾裡的 update.bat 再試。"


if __name__ == "__main__":
    mcp.run()
