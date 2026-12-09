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
import os
import traceback
from typing import Any, Callable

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
        "Typical flow: new_part -> sketch_rectangle/sketch_circle/sketch_polygon on a plane "
        "(or on a face via face_point) -> extrude / cut_extrude -> fillet -> save_part. "
        "Call get_model_info to see features and dimensions before editing."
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


# ==========================================================================
# 工具
# ==========================================================================


@com_tool
def connect() -> str:
    """連線（或啟動）SOLIDWORKS，回報版本與目前文件。"""
    app = sw()
    model = app.ActiveDoc
    title = model.GetTitle() if model is not None else "(無)"
    return f"已連線 SOLIDWORKS {app.RevisionNumber()}；目前文件：{title}"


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
def fillet(radius: float, edge_points: list[list[float]]) -> str:
    """對邊做圓角。edge_points=[[x,y,z], ...] (mm)，每個點要落在想圓角的邊上
    （例如方塊的邊中點）。可用 get_model_info 先了解模型尺寸。"""
    model = doc()
    model.ClearSelection2(True)
    for i, (x, y, z) in enumerate(edge_points):
        ok = model.Extension.SelectByID2("", "EDGE", x * MM, y * MM, z * MM, i > 0, 1, _nothing(), 0)
        if not ok:
            raise RuntimeError(f"在 {[x, y, z]} mm 找不到邊。")
    feat = model.FeatureManager.FeatureFillet3(
        195, radius * MM, 0, 0, 0, 0, 0,
        _empty_array(), _empty_array(), _empty_array(), _empty_array(),
        _empty_array(), _empty_array(), _empty_array(),
    )
    if feat is None:
        raise RuntimeError("圓角失敗：半徑可能太大或選取的邊不正確。")
    return f"已建立 R{radius} 圓角（{len(edge_points)} 條邊）→ 特徵 {feat.Name}"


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


if __name__ == "__main__":
    mcp.run()
