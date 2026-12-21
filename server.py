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
import contextlib
import functools
import math
import os
import re
import tempfile
import time
import traceback
from pathlib import Path
from typing import Any, Callable

import updater

VERSION = "1.3.0"  # 每次發佈新功能都要調高，check_update / update.bat 靠它判斷有沒有新版

try:  # mcp 2.x
    from mcp.server.mcpserver import MCPServer as _Server
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP as _Server

import pythoncom
import win32com.client
import win32event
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
        "Always pass the sketch name returned by a sketch tool as sketch_name to the next feature tool. "
        "set_dimension takes mm for lengths, degrees for angles and whole numbers for integer dimensions "
        "(it detects the type itself). If a modelling tool fails, the server has already removed everything "
        "that tool created, so do not call undo for it. If the server reports that modelling is stopped, "
        "tell the user and never call resume_modeling unless the user explicitly asks. "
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
SW_INPUT_DIM_ON_CREATE = 10  # swUserPreferenceToggle_e.swInputDimValOnCreate（加尺寸時跳出輸入框）
SW_DELETE_KEEP_ABSORBED = 0  # DeleteSelection2 選項 0：只刪特徵本身，被吸收的草圖留下（之後另行判斷）
END_BLIND, END_THROUGH_ALL, END_MIDPLANE = 0, 1, 6
PLANE_INDEX = {"front": 0, "top": 1, "right": 2}
# 參考軸 = 兩個基準面的交線：X 軸 = 前∩上，Y 軸 = 前∩右，Z 軸 = 上∩右
AXIS_PLANES = {"x": ("front", "top"), "y": ("front", "right"), "z": ("top", "right")}
THIN_SIDE = {"one_side": 0, "other_side": 1, "mid_plane": 2}  # swThinWallType_e
DEG = math.pi / 180

# swConstrainedStatus_e
SKETCH_STATUS = {1: "未知", 2: "尚未完全定義", 3: "完全定義", 4: "過度定義", 5: "無解", 6: "無效解", 7: "自動求解已關閉"}
SKETCH_STATUS_BAD = {4, 5, 6}

# --------------------------------------------------------------------------
# 尺寸類型（swDimensionParamType_e）
#   官方文件：Unknown = -1、DoubleLinear = 0、DoubleAngular = 1、Integer = 2
#   連線時會再從本機 SOLIDWORKS 的 swconst.tlb 讀一次實際數值，讀不到才用這組。
# --------------------------------------------------------------------------
DIM_TYPE_DOC = {0: "length", 1: "angle", 2: "integer"}
_DIM_ENUM_NAMES = {
    "swDimensionParamTypeDoubleLinear": "length",
    "swDimensionParamTypeDoubleAngular": "angle",
    "swDimensionParamTypeInteger": "integer",
}
DIM_KIND_ZH = {"length": "長度", "angle": "角度", "integer": "整數", "unknown": "未知類型"}
DIM_UNIT = {"length": "mm", "angle": "°", "integer": ""}
_dim_types: dict[int, str] | None = None
_dim_types_source = ""


def _load_dim_types_from_typelib() -> dict[int, str] | None:
    """從 SOLIDWORKS 安裝資料夾的 swconst.tlb 讀出 swDimensionParamType_e 的實際數值。"""
    exe = str(sw().GetExecutablePath() or "")
    folder = os.path.dirname(exe) if exe.lower().endswith(".exe") else exe
    tlb = pythoncom.LoadTypeLib(os.path.join(folder, "swconst.tlb"))
    for i in range(tlb.GetTypeInfoCount()):
        if tlb.GetDocumentation(i)[0] != "swDimensionParamType_e":
            continue
        info = tlb.GetTypeInfo(i)
        out: dict[int, str] = {}
        for j in range(info.GetTypeAttr().cVars):
            vd = info.GetVarDesc(j)
            kind = _DIM_ENUM_NAMES.get(info.GetNames(vd.memid)[0])
            if kind:
                out[int(vd.value)] = kind
        if set(out.values()) == {"length", "angle", "integer"}:
            return out
    return None


def dim_type_map() -> tuple[dict[int, str], str]:
    """回傳 (數值→類型, 來源說明)。"""
    global _dim_types, _dim_types_source
    if _dim_types is None:
        try:
            found = _load_dim_types_from_typelib()
        except Exception:  # noqa: BLE001
            found = None
        if found:
            _dim_types, _dim_types_source = found, "本機 swconst.tlb"
        else:
            _dim_types, _dim_types_source = dict(DIM_TYPE_DOC), "官方文件數值"
    return _dim_types, _dim_types_source


def dim_kind(dim: Any) -> str:
    """'length' / 'angle' / 'integer' / 'unknown'，一律由 SOLIDWORKS 回報的尺寸類型判斷。"""
    try:
        t = int(_value(dim.GetType))
    except Exception:  # noqa: BLE001
        return "unknown"
    return dim_type_map()[0].get(t, "unknown")


def dim_to_user(kind: str, system_value: float) -> float:
    """系統值（公尺 / 弧度 / 整數）→ 使用者單位（mm / 度 / 整數）。"""
    if kind == "length":
        return system_value / MM
    if kind == "angle":
        return system_value / DEG
    if kind == "integer":
        return int(round(system_value))
    raise ValueError("未知類型的尺寸無法換算")


def dim_to_system(kind: str, value: float) -> float:
    value = _finite("value", value)
    if kind == "length":
        return value * MM
    if kind == "angle":
        return value * DEG
    if kind == "integer":
        if value != int(value):
            raise ValueError(f"這是整數尺寸（例如陣列數量），不能設成 {value}")
        return float(int(value))
    raise ValueError("未知類型的尺寸無法修改")


def fmt_dim(kind: str, system_value: float) -> str:
    if kind == "unknown":
        return f"{system_value}（未知類型的系統值）"
    v = dim_to_user(kind, system_value)
    if kind == "integer":
        return str(v)
    return f"{round(v, 4)}{' ' if kind == 'length' else ''}{DIM_UNIT[kind]}"


# --------------------------------------------------------------------------
# 跨程序共用鎖：VS Code 的 MCP、操作介面 ui.py、介面裡的 AI（另一個 server.py 程序）
# 都用同一個 Windows 具名 mutex，一次只有一個「完整工具操作」在改 SOLIDWORKS。
# 一個工具（例如 hole：選面→畫草圖→除料→沉頭）從頭到尾都在鎖裡。
# 這個鎖擋不住使用者在 SOLIDWORKS 視窗裡手動操作。
# --------------------------------------------------------------------------
LOCK_NAME = "Local\\SolidworksMCP_ModelLock"
LOCK_TIMEOUT_S = 120


class ModelLock:
    """同一程序內可重入（所有 COM 呼叫都在同一條執行緒）。"""

    def __init__(self, name: str) -> None:
        self.name = name
        self.handle: Any = None
        self.depth = 0

    @contextlib.contextmanager
    def hold(self, timeout_s: float | None = None) -> Any:
        if timeout_s is None:
            timeout_s = LOCK_TIMEOUT_S
        if self.depth == 0:
            if self.handle is None:
                self.handle = win32event.CreateMutex(None, False, self.name)
            r = win32event.WaitForSingleObject(self.handle, int(timeout_s * 1000))
            if r not in (win32event.WAIT_OBJECT_0, win32event.WAIT_ABANDONED):
                raise BusyError(
                    f"另一個程式（VS Code 的 MCP、操作介面或介面裡的 AI）正在操作 SOLIDWORKS，"
                    f"等了 {timeout_s:g} 秒還沒結束。這個指令沒有執行，請稍後再試。"
                )
        self.depth += 1
        try:
            yield
        finally:
            self.depth -= 1
            if self.depth == 0:
                win32event.ReleaseMutex(self.handle)


class BusyError(RuntimeError):
    pass


MODEL_LOCK = ModelLock(LOCK_NAME)


def locked(fn: Callable[..., Any], *args: Any, timeout_s: float | None = None) -> Any:
    """在鎖裡執行（給 ui.py 讀畫面、特徵樹用；要在 COM 執行緒上呼叫）。"""
    with MODEL_LOCK.hold(timeout_s):
        return fn(*args)


# --------------------------------------------------------------------------
# 停止狀態：自動復原失敗時寫入，所有程序都看得到；使用者確認模型後呼叫 resume_modeling 解除
# --------------------------------------------------------------------------
HALT_FILE = Path(tempfile.gettempdir()) / "solidworks-mcp-halt.txt"


def halted() -> str | None:
    try:
        return HALT_FILE.read_text(encoding="utf-8")
    except FileNotFoundError:
        return None


def set_halt(reason: str) -> None:
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    with HALT_FILE.open("a", encoding="utf-8") as f:
        f.write(f"[{stamp}] {reason}\n")


def clear_halt() -> None:
    try:
        HALT_FILE.unlink()
    except FileNotFoundError:
        pass


# --------------------------------------------------------------------------
# 工具包裝：鎖 → 檢查停止狀態 → （改模型的工具）交易：失敗只撤回本次建立的特徵
# --------------------------------------------------------------------------
_pinned: list[Any] = []  # 交易中鎖定的目標文件（只在 COM 執行緒上使用）


class UserError(ValueError):
    """參數或狀態錯誤：訊息已經講清楚，不用附 traceback。"""


def com_tool(kind: str = "model") -> Callable[[Callable[..., Any]], Callable[..., Any]]:
    """kind：
    read  — 只讀（不檢查停止狀態，不開交易）
    doc   — 換文件 / 復原等，不開交易
    save  — 存檔，停止狀態下拒絕
    model — 修改目前零件：停止狀態下拒絕；失敗時撤回本次建立的特徵
    """

    def deco(fn: Callable[..., Any]) -> Callable[..., Any]:
        @functools.wraps(fn)
        def wrapper(*args: Any, **kwargs: Any) -> Any:
            def run() -> Any:
                try:
                    with MODEL_LOCK.hold():
                        if kind in ("model", "save"):
                            h = halted()
                            if h:
                                raise UserError(
                                    "建模已停止：之前的自動復原沒有成功，模型狀態不確定。\n" + h
                                    + "請先在 SOLIDWORKS 檢查模型（必要時手動復原或重新開檔），"
                                    "確認沒問題後由使用者呼叫 resume_modeling 解除。"
                                )
                        if kind == "model":
                            return _transaction(fn, args, kwargs)
                        return fn(*args, **kwargs)
                except (UserError, BusyError, OperationFailed) as e:
                    return f"錯誤 / Error: {e}"
                except Exception as e:  # noqa: BLE001
                    return f"錯誤 / Error: {e}\n{traceback.format_exc(limit=3)}"

            return _executor.submit(run).result()

        return mcp.tool()(wrapper)

    return deco


class OperationFailed(RuntimeError):
    pass


def _same(a: Any, b: Any) -> bool:
    """兩個 COM 物件是不是同一個（比較 IUnknown）。"""
    if a is None or b is None:
        return a is b
    try:
        return a._oleobj_ == b._oleobj_
    except Exception:  # noqa: BLE001
        return a is b


def _feature_names(model: Any) -> list[str]:
    names = []
    feat = model.FirstFeature()
    while feat is not None:
        names.append(feat.Name)
        feat = feat.GetNextFeature()
    return names


def _feature_error(feat: Any) -> tuple[int, bool]:
    """(錯誤碼, 是否只是警告)。用 GetErrorCode2（有 out 參數，要指定型別呼叫），不行再用舊版 GetErrorCode。"""
    try:
        ole = feat._oleobj_
        code, warn = ole.InvokeTypes(
            ole.GetIDsOfNames("GetErrorCode2"), 0, pythoncom.DISPATCH_METHOD,
            (pythoncom.VT_I4, 0), ((pythoncom.VT_BOOL | pythoncom.VT_BYREF, 2),), False,
        )
        return int(code), bool(warn)
    except Exception:  # noqa: BLE001
        pass
    try:
        return int(_value(feat.GetErrorCode)), False
    except Exception:  # noqa: BLE001
        return 0, False


def _feature_errors(model: Any) -> dict[str, int]:
    """所有有錯誤（不含警告）的特徵 {名稱: 錯誤碼}。"""
    out = {}
    feat = model.FirstFeature()
    while feat is not None:
        code, warn = _feature_error(feat)
        if code and not warn:
            out[feat.Name] = code
        feat = feat.GetNextFeature()
    return out


def _new_errors(before: dict[str, int], model: Any) -> dict[str, int]:
    return {n: c for n, c in _feature_errors(model).items() if n not in before}


def _rebuild_check(model: Any, errors_before: dict[str, int]) -> str:
    """重建並確認。回傳空字串 = 成功；否則回傳問題說明。
    模型原本就有出錯的特徵時，EditRebuild3 會一直回傳 False，這時只看有沒有「新」出錯的特徵。"""
    ok = model.EditRebuild3()
    bad = _new_errors(errors_before, model)
    if bad:
        return f"重建後特徵出錯：{_fmt_errors(bad)}"
    if not ok and not errors_before:
        return "重建失敗"
    return ""


def _active_sketch(model: Any) -> Any:
    try:
        return _value(model.SketchManager.ActiveSketch)
    except Exception:  # noqa: BLE001
        return None


class _Snapshot:
    def __init__(self, model: Any) -> None:
        self.names = set(_feature_names(model))
        self.errors = _feature_errors(model)


def _transaction(fn: Callable[..., Any], args: tuple[Any, ...], kwargs: dict[str, Any]) -> Any:
    model = sw().ActiveDoc
    if model is None:
        raise UserError("目前沒有開啟的文件，請先呼叫 new_part 或 open_document。")
    if _active_sketch(model) is not None:
        raise UserError(
            "SOLIDWORKS 目前正在編輯一張草圖（可能是手動操作或其他程式留下的）。"
            "請先在 SOLIDWORKS 退出草圖再下指令；這個指令沒有修改模型。"
        )
    snap = _Snapshot(model)
    _pinned.append(model)
    try:
        result = fn(*args, **kwargs)
        doc()  # 確認目標文件從頭到尾沒有被切換
        bad = _new_errors(snap.errors, model)
        if bad:
            raise OperationFailed(f"操作後有特徵出現重建錯誤：{_fmt_errors(bad)}")
        return result
    except Exception as e:
        report = _rollback(model, snap)
        if isinstance(e, (UserError, OperationFailed)):
            raise type(e)(f"{e}\n{report}") from e
        raise OperationFailed(f"{e}\n{report}\n{traceback.format_exc(limit=3)}") from e
    finally:
        _pinned.pop()


def _fmt_errors(errs: dict[str, int]) -> str:
    return "、".join(f"{n}（錯誤碼 {c}）" for n, c in errs.items())


def _rollback(model: Any, snap: _Snapshot) -> str:
    """只刪除本次交易新增的特徵（依名稱比對），不用 undo 猜步數，原有特徵不動。"""
    try:
        sk = _active_sketch(model)
        if sk is not None:  # 交易開始時沒有在編輯草圖，所以現在編輯中的一定是本次的
            model.SketchManager.InsertSketch(True)
            if _active_sketch(model) is not None:
                raise RuntimeError("無法退出本次草圖")
        removed: list[str] = []
        for _ in range(6):  # 刪掉特徵後，被它吸收的本次草圖會浮出來，再刪一輪
            created = [n for n in _feature_names(model) if n not in snap.names]
            if not created:
                break
            for name in reversed(created):
                feat = model.FeatureByName(name)
                if feat is None:
                    continue
                model.ClearSelection2(True)
                if not feat.Select2(False, 0) or not model.Extension.DeleteSelection2(SW_DELETE_KEEP_ABSORBED):
                    raise RuntimeError(f"無法刪除本次建立的 {name}")
                removed.append(name)
        model.ClearSelection2(True)
        problem = _rebuild_check(model, snap.errors)
        if problem:
            raise RuntimeError(f"刪除本次特徵後{problem}")
        left = [n for n in _feature_names(model) if n not in snap.names]
        if left:
            raise RuntimeError(f"仍有本次建立的特徵沒刪掉：{left}")
        missing = snap.names - set(_feature_names(model))
        if missing:
            raise RuntimeError(f"原有特徵不見了：{sorted(missing)}")
        if removed:
            return f"已撤回本次建立的特徵 {removed}，模型回到這個指令之前的狀態。"
        return "這個指令沒有留下任何特徵，模型未變動。"
    except Exception as e:  # noqa: BLE001
        msg = f"自動復原失敗：{e}。為避免在錯誤的模型上繼續操作，已停止後續建模指令。"
        set_halt(msg)
        return msg


# --------------------------------------------------------------------------
# 參數檢查：在動模型之前擋掉明顯錯誤
# --------------------------------------------------------------------------


def _finite(name: str, v: Any) -> float:
    if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v):
        raise UserError(f"{name} 必須是有限的數值，收到 {v!r}")
    return float(v)


def _positive(name: str, v: Any) -> float:
    v = _finite(name, v)
    if v <= 0:
        raise UserError(f"{name} 必須大於 0，收到 {v}")
    return v


def _non_negative(name: str, v: Any) -> float:
    v = _finite(name, v)
    if v < 0:
        raise UserError(f"{name} 不能是負數，收到 {v}")
    return v


def _count(name: str, v: Any, minimum: int) -> int:
    if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v) or v != int(v):
        raise UserError(f"{name} 必須是整數，收到 {v!r}")
    if int(v) < minimum:
        raise UserError(f"{name} 至少要 {minimum}，收到 {int(v)}")
    return int(v)


def _point(name: str, p: Any, n: int) -> list[float]:
    if not isinstance(p, (list, tuple)) or len(p) != n:
        raise UserError(f"{name} 必須是 {n} 個數字的座標，收到 {p!r}")
    return [_finite(name, v) for v in p]


def _points(name: str, pts: Any, n: int, minimum: int = 1) -> list[list[float]]:
    if not isinstance(pts, (list, tuple)) or len(pts) < minimum:
        raise UserError(f"{name} 至少要 {minimum} 個座標")
    return [_point(f"{name}[{i}]", p, n) for i, p in enumerate(pts)]


def _plane_or_face(plane: str, face_point: list[float] | None) -> None:
    if face_point:
        _point("face_point", face_point, 3)
    elif str(plane).lower() not in PLANE_INDEX:
        raise UserError("plane 必須是 front / top / right")


def _need(obj: Any, what: str) -> Any:
    if obj is None:
        raise OperationFailed(f"{what}失敗（SOLIDWORKS 沒有建立圖元）")
    return obj


# --------------------------------------------------------------------------
# SOLIDWORKS 連線與文件
# --------------------------------------------------------------------------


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
    if _pinned:
        target = _pinned[-1]
        if model is None or not _same(model, target):
            raise OperationFailed("操作過程中 SOLIDWORKS 的目前文件被切換了，已停止，不會改到別的文件。")
        return target
    if model is None:
        raise UserError("目前沒有開啟的文件，請先呼叫 new_part 或 open_document。")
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
            raise UserError(f"在座標 {face_point} mm 找不到面，請確認點位在模型表面上。")
        return
    key = plane.lower()
    if key not in PLANE_INDEX:
        raise UserError("plane 必須是 front / top / right")
    planes = _ref_planes(model)
    if not planes[PLANE_INDEX[key]].Select2(False, 0):
        raise OperationFailed(f"無法選取基準面 {plane}")


def _sketch(plane: str, face_point: list[float] | None, draw: Callable[[Any], Any]) -> tuple[str, Any]:
    """開一張新草圖 → draw(skm) → 退出「本次」草圖。回傳 (草圖名稱, draw 的回傳值)。

    - 開始前若已在編輯其他草圖就拒絕（交易包裝已檢查一次，這裡再保險）。
    - 只在目前編輯中的仍是本次草圖時才呼叫 InsertSketch 退出（它是切換操作，不能無條件呼叫）。
    - draw 失敗時丟出例外，由交易包裝刪除本次草圖；退出草圖本身不會撤銷已畫的內容。
    """
    model = doc()
    skm = model.SketchManager
    if _active_sketch(model) is not None:
        raise UserError("SOLIDWORKS 目前正在編輯其他草圖，請先退出再試。")
    before = set(_feature_names(model))
    _select_sketch_target(model, plane, face_point)
    skm.InsertSketch(True)
    ours = _active_sketch(model)
    if ours is None:
        raise OperationFailed("無法開始草圖：選到的面或基準面不能放草圖。")
    error: BaseException | None = None
    extra: Any = None
    skm.AddToDB = True  # 避免自動抓取/吸附造成尺寸偏移
    try:
        extra = draw(skm)
        segs = _value(ours.GetSketchSegments) or ()
        if not segs:
            raise OperationFailed("草圖裡沒有任何圖元")
    except Exception as e:  # noqa: BLE001
        error = e
    try:
        skm.AddToDB = False
    except Exception:  # noqa: BLE001
        pass
    current = _active_sketch(model)
    if current is not None:
        if _same(current, ours):
            skm.InsertSketch(True)  # 退出本次草圖
        elif error is None:
            error = OperationFailed("目前編輯中的不是本次草圖，沒有自動退出，請在 SOLIDWORKS 檢查。")
    if error is None and _active_sketch(model) is not None:
        error = OperationFailed("無法退出本次草圖")
    if error is not None:
        raise error
    model.ClearSelection2(True)
    feat = model.FeatureByPositionReverse(0)
    if feat is None or feat.Name in before or feat.GetTypeName2() != "ProfileFeature":
        raise OperationFailed("草圖沒有建立成功")
    return feat.Name, extra


def _sketch_to_model(skm: Any, sx: float, sy: float) -> tuple[float, float, float]:
    """目前草圖座標 (m) → 模型座標 (m)。"""
    mu = _value(sw().GetMathUtility)
    inv = _method(skm.ActiveSketch.ModelToSketchTransform, "Inverse")
    pt = _method(mu, "CreatePoint", VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [sx, sy, 0.0]))
    pt = _method(pt, "MultiplyTransform", inv)
    a = list(pt.ArrayData)
    return a[0], a[1], a[2]


def _select_in_sketch(model: Any, skm: Any, what: str, sx: float, sy: float, append: bool) -> None:
    x, y, z = _sketch_to_model(skm, sx, sy)
    if not model.Extension.SelectByID2("", what, x, y, z, append, 0, _nothing(), 0):
        raise OperationFailed(f"選不到草圖{'點' if what == 'SKETCHPOINT' else '圖元'} ({sx / MM:g}, {sy / MM:g}) mm")


def _fix_points(model: Any, skm: Any, points: list[tuple[float, float]]) -> None:
    """把點（例如矩形中心、圓心）加上「固定」拘束，改寬度/直徑時位置不會跑掉。"""
    for sx, sy in points:
        model.ClearSelection2(True)
        _select_in_sketch(model, skm, "SKETCHPOINT", sx, sy, False)
        model.SketchAddConstraints("sgFIXED")
    model.ClearSelection2(True)


def _add_dims(model: Any, skm: Any, items: list[tuple[str, float, float, float, float, float]]) -> list[tuple[str, str]]:
    """加驅動尺寸。items：(說明, 選取點 sx, sy, 文字位置 tx, ty, 預期系統值)，座標為草圖座標 (m)。
    回傳 [(說明, 尺寸名稱如 D1)]。暫時關閉「建立尺寸時輸入數值」對話框，結束後還原。"""
    app = sw()
    old = app.GetUserPreferenceToggle(SW_INPUT_DIM_ON_CREATE)
    app.SetUserPreferenceToggle(SW_INPUT_DIM_ON_CREATE, False)
    out = []
    try:
        for label, sx, sy, tx, ty, expected in items:
            model.ClearSelection2(True)
            _select_in_sketch(model, skm, "SKETCHSEGMENT", sx, sy, False)
            disp = model.AddDimension2(*_sketch_to_model(skm, tx, ty))
            if disp is None:
                raise OperationFailed(f"無法加上{label}尺寸（可改用 dimension=False 只畫圖形、不加尺寸）")
            dim = disp.GetDimension2(0)
            if abs(dim.SystemValue - expected) > 1e-7:
                raise OperationFailed(f"{label}尺寸量到 {dim.SystemValue / MM:g} mm，預期 {expected / MM:g} mm，可能選錯圖元")
            out.append((label, dim.Name))
    finally:
        app.SetUserPreferenceToggle(SW_INPUT_DIM_ON_CREATE, old)
        model.ClearSelection2(True)
    return out


def _sketch_status(skm: Any) -> int:
    try:
        return int(_value(skm.ActiveSketch.GetConstrainedStatus))
    except Exception:  # noqa: BLE001
        return 1


def _check_status(skm: Any) -> str:
    st = _sketch_status(skm)
    if st in SKETCH_STATUS_BAD:
        raise OperationFailed(f"草圖{SKETCH_STATUS[st]}，已撤回")
    return SKETCH_STATUS.get(st, "未知")


def _dims_text(sketch: str, dims: list[tuple[str, str]], status: str) -> str:
    if not dims:
        return ""
    parts = "、".join(f"{label} {name}@{sketch}" for label, name in dims)
    return f"\n驅動尺寸：{parts}（可用 set_dimension 修改）；草圖狀態：{status}"


def _select_sketch(model: Any, sketch_name: str | None) -> str:
    doc()  # 交易中會確認目標文件沒被切換
    model.ClearSelection2(True)
    if sketch_name:
        feat = model.FeatureByName(sketch_name)
        if feat is None:
            raise UserError(f"找不到草圖 {sketch_name}")
    else:
        feat = model.FeatureByPositionReverse(0)
        if feat.GetTypeName2() != "ProfileFeature":
            raise UserError("最後一個特徵不是草圖，請指定 sketch_name。")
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
    raise UserError("這版 SOLIDWORKS 不接受任何已知的呼叫方式：" + "; ".join(errors))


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
        raise UserError(f"{what}失敗：沒有產生新特徵。")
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
        raise UserError(f"無法選取基準面 {plane}")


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
        raise UserError(f"無法建立 {key.upper()} 參考軸")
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
        raise UserError(f"在 {direction} mm 找不到邊。")
    return f"邊 @ {direction}"


def _resolve_features(model: Any, features: list[str] | None) -> list[str]:
    """沒指定特徵就用最後一個非草圖/參考幾何的特徵。要在建立參考軸「之前」呼叫。"""
    if features:
        return list(features)
    feat = model.FeatureByPositionReverse(0)
    if feat is None or feat.GetTypeName2() in ("ProfileFeature", "RefAxis", "RefPlane"):
        raise UserError("請用 features 指定要複製的特徵名稱（可先用 get_model_info 查）。")
    return [feat.Name]


def _select_features(model: Any, features: list[str] | None, mark: int, append: bool = True) -> list[str]:
    """選取要陣列/鏡射的特徵；沒指定就用最後一個非草圖特徵。"""
    names = _resolve_features(model, features)
    for i, n in enumerate(names):
        feat = model.FeatureByName(n)
        if feat is None:
            raise UserError(f"找不到特徵 {n}")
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
            raise UserError(f"在 {[x, y, z]} mm 找不到邊。")
        count += 1
    if edges or edge_ids:
        all_edges = _all_edges(model)
        chosen: list[Any] = []
        for i in edge_ids or []:
            if not 0 <= i < len(all_edges):
                raise UserError(f"邊編號 {i} 超出範圍（共 {len(all_edges)} 條），請重新 list_edges。")
            chosen.append(all_edges[i])
        if edges:
            chosen += [e for e in all_edges if _edge_matches(_edge_info(e), edges)]
        sd = _select_data(model, mark)
        for e in chosen:
            if e.Select4(count > 0, sd):
                count += 1
    if count == 0:
        raise UserError("沒有選到任何邊。請給 edge_points、edges 條件或 edge_ids（可先用 list_edges 查看）。")
    return count


# ==========================================================================
# 工具
# ==========================================================================


@com_tool("read")
def connect() -> str:
    """連線（或啟動）SOLIDWORKS，回報版本、目前文件、尺寸類型對照與是否處於停止狀態。"""
    app = sw()
    model = app.ActiveDoc
    title = model.GetTitle() if model is not None else "(無)"
    types, source = dim_type_map()
    kinds = "、".join(f"{DIM_KIND_ZH[k]}={v}" for v, k in sorted(types.items()))
    msg = (f"已連線 SOLIDWORKS {app.RevisionNumber()}；目前文件：{title}；MCP 伺服器版本 {VERSION}\n"
           f"尺寸類型對照（{source}）：{kinds}")
    h = halted()
    if h:
        msg += "\n⚠ 建模目前是停止狀態（之前自動復原失敗）：\n" + h + "使用者確認模型沒問題後，呼叫 resume_modeling 解除。"
    try:  # 順便看有沒有新版，網路不通就略過
        _, latest, newer = updater.check(timeout=3)
        if newer:
            msg += f"\n有新版本 {latest} 可更新：請使用者同意後呼叫 update_server，或執行 update.bat。"
    except Exception:  # noqa: BLE001
        pass
    return msg


@com_tool("read")
def resume_modeling() -> str:
    """解除「建模停止」狀態。只有在自動復原失敗、使用者已在 SOLIDWORKS 檢查並確認模型沒問題後，
    由使用者明確要求時才呼叫；AI 不可以自己決定解除。"""
    h = halted()
    clear_halt()
    return "已解除停止狀態，可以繼續建模。" if h else "目前不是停止狀態。"


@com_tool("doc")
def new_part(template_path: str = "") -> str:
    """建立新零件。template_path 留空則使用 SOLIDWORKS 預設零件範本。"""
    app = sw()
    template = template_path or app.GetUserPreferenceStringValue(SW_DEFAULT_TEMPLATE_PART)
    if not template:
        raise UserError("找不到預設零件範本，請在 SOLIDWORKS 選項 > 預設範本 設定，或傳入 template_path。")
    model = app.NewDocument(template, 0, 0, 0)
    if model is None:
        raise OperationFailed(f"無法用範本建立零件：{template}")
    return f"已建立新零件：{model.GetTitle()}"


@com_tool("doc")
def open_document(path: str) -> str:
    """開啟既有的 .sldprt / .sldasm / .slddrw 檔案。"""
    ext = os.path.splitext(path)[1].lower()
    doc_type = {".sldprt": SW_DOC_PART, ".sldasm": SW_DOC_ASSEMBLY, ".slddrw": SW_DOC_DRAWING}.get(ext)
    if doc_type is None:
        raise UserError("只支援 .sldprt / .sldasm / .slddrw")
    model = sw().OpenDoc(path, doc_type)
    if model is None:
        raise OperationFailed(f"無法開啟 {path}")
    return f"已開啟：{model.GetTitle()}"


@com_tool()
def sketch_rectangle(
    width: float,
    height: float,
    center_x: float = 0,
    center_y: float = 0,
    plane: str = "front",
    face_point: list[float] | None = None,
    dimension: bool = True,
) -> str:
    """在基準面 (front/top/right) 或模型面上畫一個中心矩形草圖（mm）。
    face_point=[x,y,z] (mm) 若有給，會在該點所在的模型面上畫草圖，忽略 plane。
    dimension=True（預設）會加上「寬度」「高度」兩個驅動尺寸並固定矩形中心，
    之後可用 set_dimension 改寬高，矩形以中心對稱變化、不會偏移。
    回傳草圖名稱與尺寸名稱，可接著呼叫 extrude 或 cut_extrude（請把草圖名稱傳給 sketch_name）。"""
    w, h = _positive("width", width) * MM, _positive("height", height) * MM
    cx, cy = _finite("center_x", center_x) * MM, _finite("center_y", center_y) * MM
    _plane_or_face(plane, face_point)

    def draw(skm: Any) -> Any:
        _need(skm.CreateCenterRectangle(cx, cy, 0, cx + w / 2, cy + h / 2, 0), "畫矩形")
        if not dimension:
            return [], ""
        model = doc()
        _fix_points(model, skm, [(cx, cy)])
        dims = _add_dims(model, skm, [
            ("寬度", cx, cy + h / 2, cx, cy + h / 2 + max(h, w) * 0.15, w),
            ("高度", cx + w / 2, cy, cx + w / 2 + max(h, w) * 0.15, cy, h),
        ])
        return dims, _check_status(skm)

    name, (dims, status) = _sketch(plane, face_point, draw)
    return (f"已建立矩形草圖 {name}（{width} x {height} mm，中心 {center_x},{center_y}）"
            + _dims_text(name, dims, status))


@com_tool()
def sketch_circle(
    diameter: float,
    center_x: float = 0,
    center_y: float = 0,
    plane: str = "front",
    face_point: list[float] | None = None,
    dimension: bool = True,
) -> str:
    """在基準面或模型面上畫圓形草圖（mm）。用法同 sketch_rectangle；
    dimension=True 會加上「直徑」驅動尺寸並固定圓心。"""
    r = _positive("diameter", diameter) * MM / 2
    cx, cy = _finite("center_x", center_x) * MM, _finite("center_y", center_y) * MM
    _plane_or_face(plane, face_point)

    def draw(skm: Any) -> Any:
        _need(skm.CreateCircleByRadius(cx, cy, 0, r), "畫圓")
        if not dimension:
            return [], ""
        model = doc()
        _fix_points(model, skm, [(cx, cy)])
        dims = _add_dims(model, skm, [("直徑", cx + r, cy, cx + r * 1.6, cy + r * 1.6, 2 * r)])
        return dims, _check_status(skm)

    name, (dims, status) = _sketch(plane, face_point, draw)
    return f"已建立圓形草圖 {name}（直徑 {diameter} mm，中心 {center_x},{center_y}）" + _dims_text(name, dims, status)


@com_tool()
def sketch_circles(
    diameter: float,
    centers: list[list[float]],
    plane: str = "front",
    face_point: list[float] | None = None,
    dimension: bool = True,
) -> str:
    """在同一張草圖畫多個相同直徑的圓（例如一次畫 4 個安裝孔）。centers=[[x1,y1],[x2,y2],...] mm。
    dimension=True 會固定所有圓心、所有圓加「相等」拘束，並在第一個圓加一個「直徑」驅動尺寸（改它全部一起變）。"""
    r = _positive("diameter", diameter) * MM / 2
    pts = [(x * MM, y * MM) for x, y in _points("centers", centers, 2)]
    _plane_or_face(plane, face_point)

    def draw(skm: Any) -> Any:
        for cx, cy in pts:
            _need(skm.CreateCircleByRadius(cx, cy, 0, r), "畫圓")
        if not dimension:
            return [], ""
        model = doc()
        _fix_points(model, skm, pts)
        if len(pts) > 1:
            model.ClearSelection2(True)
            for i, (cx, cy) in enumerate(pts):
                _select_in_sketch(model, skm, "SKETCHSEGMENT", cx + r, cy, i > 0)
            model.SketchAddConstraints("sgSAMELENGTH")
            model.ClearSelection2(True)
        cx, cy = pts[0]
        dims = _add_dims(model, skm, [("直徑", cx + r, cy, cx + r * 1.6, cy + r * 1.6, 2 * r)])
        return dims, _check_status(skm)

    name, (dims, status) = _sketch(plane, face_point, draw)
    return f"已建立草圖 {name}，含 {len(pts)} 個直徑 {diameter} mm 的圓" + _dims_text(name, dims, status)


@com_tool()
def sketch_polygon(
    points: list[list[float]],
    plane: str = "front",
    face_point: list[float] | None = None,
) -> str:
    """用折線畫封閉輪廓（自動首尾相連）。points=[[x1,y1],[x2,y2],...] mm，至少 3 點。
    適合 L 形、T 形、梯形等外形。"""
    pts = _points("points", points, 2, minimum=3)
    _check_polyline(pts + [pts[0]], "points")
    _plane_or_face(plane, face_point)

    def draw(skm: Any) -> None:
        loop = pts + [pts[0]]
        for (x1, y1), (x2, y2) in zip(loop, loop[1:]):
            _need(skm.CreateLine(x1 * MM, y1 * MM, 0, x2 * MM, y2 * MM, 0), "畫線")

    name, _ = _sketch(plane, face_point, draw)
    return f"已建立多邊形草圖 {name}（{len(pts)} 點）"


def _check_polyline(pts: list[list[float]], name: str) -> None:
    for i, (a, b) in enumerate(zip(pts, pts[1:])):
        if math.dist(a, b) < 1e-6:
            raise UserError(f"{name} 第 {i} 段長度為 0（相鄰兩點重複）：{a}")


_SEGMENT_ARGS = {"line": 4, "centerline": 4, "arc": 6, "circle": 3, "rectangle": 4, "slot": 5}


def _validate_segment(i: int, seg: Any) -> None:
    """在畫任何東西之前檢查每個圖元的格式與數值。"""
    if not isinstance(seg, dict):
        raise UserError(f"segments[{i}] 必須是物件，例如 {{\"line\": [x1,y1,x2,y2]}}")
    kinds = [k for k in seg if k in _SEGMENT_ARGS or k in ("ellipse", "polyline")]
    extras = [k for k in seg if k not in kinds and k not in ("ccw", "closed")]
    if len(kinds) != 1 or extras:
        raise UserError(f"segments[{i}] 只能有一種圖元：{seg}")
    kind = kinds[0]
    where = f"segments[{i}].{kind}"
    if kind == "polyline":
        pts = _points(where, seg[kind], 2, minimum=2)
        _check_polyline(pts + ([pts[0]] if seg.get("closed") else []), where)
        return
    vals = seg[kind]
    n = _SEGMENT_ARGS.get(kind)
    if kind == "ellipse":
        if not isinstance(vals, (list, tuple)) or len(vals) not in (4, 5):
            raise UserError(f"{where} 需要 [cx,cy,major,minor] 或 [cx,cy,major,minor,angle]")
        vals = [_finite(where, v) for v in vals]
        if vals[2] <= 0 or vals[3] <= 0:
            raise UserError(f"{where} 長短軸必須大於 0")
        return
    vals = _point(where, vals, n)
    if kind in ("line", "centerline") and math.dist(vals[:2], vals[2:]) < 1e-6:
        raise UserError(f"{where} 長度為 0")
    if kind == "circle" and vals[2] <= 0:
        raise UserError(f"{where} 直徑必須大於 0")
    if kind == "rectangle" and (vals[2] <= 0 or vals[3] <= 0):
        raise UserError(f"{where} 寬高必須大於 0")
    if kind == "slot" and (vals[4] <= 0 or math.dist(vals[:2], vals[2:4]) < 1e-6):
        raise UserError(f"{where} 槽寬必須大於 0，兩端中心不能重合")
    if kind == "arc":
        r1, r2 = math.dist(vals[:2], vals[2:4]), math.dist(vals[:2], vals[4:])
        if r1 < 1e-6 or abs(r1 - r2) > max(1e-3, r1 * 1e-3):
            raise UserError(f"{where} 起點與終點到圓心的距離必須相同且大於 0（{r1:g} / {r2:g}）")


def _draw_segment(skm: Any, seg: dict[str, Any]) -> None:
    m = MM
    if "line" in seg:
        x1, y1, x2, y2 = seg["line"]
        _need(skm.CreateLine(x1 * m, y1 * m, 0, x2 * m, y2 * m, 0), "畫線")
    elif "centerline" in seg:
        x1, y1, x2, y2 = seg["centerline"]
        _need(skm.CreateCenterLine(x1 * m, y1 * m, 0, x2 * m, y2 * m, 0), "畫中心線")
    elif "arc" in seg:
        cx, cy, x1, y1, x2, y2 = seg["arc"]
        direction = 1 if seg.get("ccw", True) else -1
        _need(skm.CreateArc(cx * m, cy * m, 0, x1 * m, y1 * m, 0, x2 * m, y2 * m, 0, direction), "畫圓弧")
    elif "circle" in seg:
        cx, cy, d = seg["circle"]
        _need(skm.CreateCircleByRadius(cx * m, cy * m, 0, d * m / 2), "畫圓")
    elif "rectangle" in seg:
        cx, cy, w, h = seg["rectangle"]
        _need(skm.CreateCenterRectangle(cx * m, cy * m, 0, (cx + w / 2) * m, (cy + h / 2) * m, 0), "畫矩形")
    elif "ellipse" in seg:
        vals = list(seg["ellipse"]) + [0]
        cx, cy, major, minor, ang = vals[:5]
        c, s = math.cos(ang * DEG), math.sin(ang * DEG)
        a, b = major / 2, minor / 2
        _need(skm.CreateEllipse(
            cx * m, cy * m, 0,
            (cx + a * c) * m, (cy + a * s) * m, 0,
            (cx - b * s) * m, (cy + b * c) * m, 0,
        ), "畫橢圓")
    elif "slot" in seg:
        x1, y1, x2, y2, width = seg["slot"]
        # swSketchSlotCreationType_Line=0, swSketchSlotLengthType_CenterCenter=0
        _need(skm.CreateSketchSlot(0, 0, width * m, x1 * m, y1 * m, 0, x2 * m, y2 * m, 0, 0, 0, 0, 1, False), "畫槽口")
    elif "polyline" in seg:
        pts = [list(p) for p in seg["polyline"]]
        if seg.get("closed", False):
            pts.append(pts[0])
        for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
            _need(skm.CreateLine(x1 * m, y1 * m, 0, x2 * m, y2 * m, 0), "畫線")
    else:
        raise UserError(f"不支援的圖元：{seg}")


@com_tool()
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
    封閉輪廓的端點要剛好接上（同一座標）。任何一個圖元格式錯誤，整張草圖都不會畫。"""
    if not isinstance(segments, list) or not segments:
        raise UserError("segments 至少要一個圖元")
    for i, seg in enumerate(segments):
        _validate_segment(i, seg)
    _plane_or_face(plane, face_point)

    def draw(skm: Any) -> None:
        for seg in segments:
            _draw_segment(skm, seg)

    name, _ = _sketch(plane, face_point, draw)
    return f"已建立草圖 {name}（{len(segments)} 個圖元）"


@com_tool()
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
    seg = {"slot": [x1, y1, x2, y2, width]}
    _validate_segment(0, seg)
    _plane_or_face(plane, face_point)
    name, _ = _sketch(plane, face_point, lambda skm: _draw_segment(skm, seg))
    return f"已建立槽口草圖 {name}（寬 {width} mm，中心距 {math.dist((x1, y1), (x2, y2)):.2f} mm）"


@com_tool()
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
    _validate_segment(0, seg)
    _plane_or_face(plane, face_point)
    name, _ = _sketch(plane, face_point, lambda skm: _draw_segment(skm, seg))
    return f"已建立橢圓草圖 {name}（{major} x {minor} mm）"


# FeatureExtrusion2 / FeatureCut4 / FeatureExtrusionThin2 的前三個參數是 (Sd, Flip, Dir)：
#   Sd   = True 單一方向
#   Flip = 除料時「反轉除料側」（切掉輪廓外側），伸長填料用不到 → 一律 False
#   Dir  = 反轉伸長/除料方向 → 這才是 reverse
@com_tool()
def extrude(
    depth: float,
    sketch_name: str = "",
    reverse: bool = False,
    mid_plane: bool = False,
    draft_angle: float = 0,
) -> str:
    """把草圖伸長成實體（伸長填料/基材）。depth 單位 mm。
    sketch_name 留空則使用最後建立的草圖（建議明確傳入草圖名稱）。
    reverse=True 往草圖平面法向的反方向伸長；mid_plane=True 為兩側對稱伸長。"""
    d = _positive("depth", depth)
    draft = _finite("draft_angle", draft_angle)
    if not -89 < draft < 89:
        raise UserError("draft_angle 必須在 -89° 到 89° 之間")
    model = doc()
    name = _select_sketch(model, sketch_name or None)
    end = END_MIDPLANE if mid_plane else END_BLIND
    feat = model.FeatureManager.FeatureExtrusion2(
        True, False, reverse, end, 0, d * MM, 0,
        draft != 0, False, False, False, draft * DEG, 0,
        False, False, False, False,
        True, True, True,
        0, 0, False,
    )
    if feat is None:
        raise OperationFailed("伸長失敗：請確認草圖是封閉輪廓。")
    way = "兩側對稱" if mid_plane else ("反向" if reverse else "正向")
    return f"已用 {name} {way}伸長 {depth} mm → 特徵 {feat.Name}"


@com_tool()
def cut_extrude(
    depth: float = 0,
    through_all: bool = False,
    sketch_name: str = "",
    reverse: bool = False,
) -> str:
    """用草圖做伸長除料（挖孔、開槽），切掉輪廓「內側」。through_all=True 為完全貫穿，否則依 depth (mm)。
    reverse=True 反轉除料方向（草圖在實體表面、要往另一側切時用）。"""
    if not through_all:
        _positive("depth", depth)
    model = doc()
    name = _select_sketch(model, sketch_name or None)
    end = END_THROUGH_ALL if through_all else END_BLIND
    feat = model.FeatureManager.FeatureCut4(
        True, False, reverse, end, 0, depth * MM, 0,
        False, False, False, False, 0, 0,
        False, False, False, False,
        False, True, True, True, True, False,
        0, 0, False, False,
    )
    if feat is None:
        raise OperationFailed("除料失敗：可能方向錯誤（試 reverse=True）或草圖不在實體上。")
    return f"已用 {name} {'反向' if reverse else '正向'}除料 → 特徵 {feat.Name}"


@com_tool()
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
    r = _positive("radius", radius)
    if edge_points:
        _points("edge_points", edge_points, 3)
    model = doc()
    n = _select_edges(model, 1, edge_points, edges, edge_ids)
    feat = model.FeatureManager.FeatureFillet3(
        195, r * MM, 0, 0, 0, 0, 0,
        _empty_array(), _empty_array(), _empty_array(), _empty_array(),
        _empty_array(), _empty_array(), _empty_array(),
    )
    if feat is None:
        raise OperationFailed("圓角失敗：半徑可能太大或選取的邊不正確。")
    return f"已建立 R{radius} 圓角（{n} 條邊）→ 特徵 {feat.Name}"


@com_tool()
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
    _positive("distance", distance)
    if distance2:
        _positive("distance2", distance2)
    elif not 0 < _finite("angle", angle) < 90:
        raise UserError("angle 必須在 0° 到 90° 之間")
    if edge_points:
        _points("edge_points", edge_points, 3)
    model = doc()
    n = _select_edges(model, 0, edge_points, edges, edge_ids)
    # InsertFeatureChamfer(Options, ChamferType, Width, Angle, OtherDist, VertexDist1..3)
    # Options 4 = swFeatureChamferTangentPropagation；Type 1 = 距離-角度，2 = 距離-距離
    if distance2:
        feat = model.FeatureManager.InsertFeatureChamfer(4, 2, distance * MM, 0, distance2 * MM, 0, 0, 0)
    else:
        feat = model.FeatureManager.InsertFeatureChamfer(4, 1, distance * MM, angle * DEG, 0, 0, 0, 0)
    if feat is None:
        raise OperationFailed("倒角失敗：距離可能太大或選取的邊不正確。")
    size = f"{distance}x{distance2}" if distance2 else f"{distance} mm x {angle}°"
    return f"已建立倒角 {size}（{n} 條邊）→ 特徵 {feat.Name}"


@com_tool("read")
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


@com_tool()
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
    a = _positive("angle", angle)
    if a > 360:
        raise UserError("angle 不能超過 360°")
    model = doc()
    name = _select_sketch(model, sketch_name or None)
    feat = model.FeatureManager.FeatureRevolve2(
        not mid_plane, True, False, cut, reverse, False,
        END_MIDPLANE if mid_plane else END_BLIND, 0,
        a * DEG, 0,
        False, False, 0, 0,
        0, 0, 0,
        True, True, True,
    )
    if feat is None:
        raise OperationFailed("旋轉失敗：請確認草圖是封閉輪廓、含一條中心線，且輪廓沒有跨過中心線。")
    return f"已用 {name} 旋轉{'除料' if cut else ''} {angle}° → 特徵 {feat.Name}"


@com_tool()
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
        raise UserError("side 必須是 one_side / other_side / mid_plane")
    _positive("depth", depth)
    t = _positive("thickness", thickness) * MM
    model = doc()
    name = _select_sketch(model, sketch_name or None)
    feat = model.FeatureManager.FeatureExtrusionThin2(
        True, False, reverse,  # Sd, Flip, Dir（本來就正確）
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
        raise OperationFailed("薄件伸長失敗：請確認草圖和壁厚。")
    return f"已用 {name} 薄件伸長 {depth} mm、壁厚 {thickness} mm → 特徵 {feat.Name}"


@com_tool()
def shell(
    thickness: float,
    face_points: list[list[float]] | None = None,
    outward: bool = False,
) -> str:
    """薄殼：把實體挖空成固定壁厚 (mm)。face_points=[[x,y,z], ...] 為要移除（開口）的面上的點，
    例如盒子頂面中心；不給則做成完全封閉的中空體。outward=True 壁厚往外長。"""
    t = _positive("thickness", thickness)
    pts = _points("face_points", face_points, 3) if face_points else []
    model = doc()
    model.ClearSelection2(True)
    for i, (x, y, z) in enumerate(pts):
        if not model.Extension.SelectByID2("", "FACE", x * MM, y * MM, z * MM, i > 0, 0, _nothing(), 0):
            raise UserError(f"在 {[x, y, z]} mm 找不到面。")
    before = _last_feature_name(model)
    model.InsertFeatureShell(t * MM, outward)  # 回傳 void，用特徵樹判斷成功與否
    feat = _new_feature(model, before, "薄殼")
    return f"已建立薄殼 壁厚 {thickness} mm（移除 {len(pts)} 個面）→ 特徵 {feat.Name}"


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
            _need(skm.CreateCircleByRadius(sx, sy, 0, diameter * MM / 2), "畫孔")

    sketch, _ = _sketch("front", face_point, draw)
    _select_sketch(model, sketch)
    feat = model.FeatureManager.FeatureCut4(
        True, False, reverse, END_THROUGH_ALL if through_all else END_BLIND, 0, depth * MM, 0,
        draft_deg != 0, False, False, False, draft_deg * DEG, 0,  # Ddir1=False → 拔模向內（越深越小）
        False, False, False, False,
        False, True, True, True, True, False,
        0, 0, False, False,
    )
    if feat is None:
        raise OperationFailed("孔除料失敗：試 reverse=True，或確認孔位在該面上。")
    return feat.Name


@com_tool()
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
    所有參數會先檢查；任何一步失敗，這次建立的草圖與除料會全部撤回，原有模型不受影響。
    註：這是用草圖 + 除料做出來的孔，不是 Hole Wizard 特徵，但尺寸一樣可以用 set_dimension 改。"""
    d = _positive("diameter", diameter)
    pts = _points("positions", positions, 3)
    dep = _non_negative("depth", depth)
    cb_d, cb_dep = _non_negative("cbore_diameter", cbore_diameter), _non_negative("cbore_depth", cbore_depth)
    cs_d, cs_a = _non_negative("csk_diameter", csk_diameter), _finite("csk_angle", csk_angle)
    if cb_d and cs_d:
        raise UserError("沉頭孔（cbore）和錐坑（csk）只能選一種")
    if cb_dep and not cb_d:
        raise UserError("給了 cbore_depth 卻沒有 cbore_diameter")
    if cb_d:
        if cb_d <= d:
            raise UserError(f"cbore_diameter ({cb_d}) 必須大於孔徑 ({d})")
        if not cb_dep:
            raise UserError("沉頭孔需要 cbore_depth（大於 0）")
        if dep and cb_dep >= dep:
            raise UserError(f"cbore_depth ({cb_dep}) 必須小於孔深 depth ({dep})")
    csk_depth = 0.0
    if cs_d:
        if cs_d <= d:
            raise UserError(f"csk_diameter ({cs_d}) 必須大於孔徑 ({d})")
        if not 0 < cs_a < 180:
            raise UserError("csk_angle 必須在 0° 到 180° 之間")
        csk_depth = (cs_d - d) / 2 / math.tan(cs_a / 2 * DEG)
        if dep and csk_depth >= dep:
            raise UserError(f"錐坑深度 {csk_depth:.2f} mm 超過孔深 depth ({dep})")
    if (cb_d or cs_d) and not face_point:
        raise UserError("做沉頭/錐坑時要給 face_point（面上不在孔範圍內的點），因為第一次除料後孔位的面就不見了。")
    fp = _point("face_point", face_point, 3) if face_point else pts[0]

    made = [_cut_on_face(fp, pts, d, dep, dep == 0, reverse)]
    if cb_d:
        made.append(_cut_on_face(fp, pts, cb_d, cb_dep, False, reverse))
    if cs_d:
        made.append(_cut_on_face(fp, pts, cs_d, csk_depth, False, reverse, draft_deg=cs_a / 2))
    return f"已建立 {len(pts)} 個 Ø{diameter} 孔 → 特徵 {', '.join(made)}"


@com_tool()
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
    count = _count("count", count, 2)
    sp = _positive("spacing", spacing)
    count2 = _count("count2", count2, 1)
    sp2 = _positive("spacing2", spacing2) if count2 > 1 else 0
    for nm, dv in (("direction", direction), ("direction2", direction2)):
        if isinstance(dv, str):
            if dv.lower() not in AXIS_PLANES:
                raise UserError(f"{nm} 必須是 x / y / z 或邊上的點 [x,y,z]")
        else:
            _point(nm, dv, 3)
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
    n2, s2 = (count2, sp2 * MM) if count2 > 1 else (1, 0)
    feat = _try_calls(fm, [
        ("FeatureLinearPattern2", (count, sp * MM, n2, s2, reverse, reverse2, "", "", False)),
        ("FeatureLinearPattern5", (count, sp * MM, n2, s2, reverse, reverse2, "", "",
                                   False, False, False, False, False, False, True, 0, _nothing(),
                                   False, 0, _nothing(), False)),
    ])
    if feat is None:
        raise OperationFailed("直線陣列失敗：檢查方向、間距或特徵名稱（可試 reverse=True）。")
    return f"已沿 {d1} 陣列 {names} x{count} 間距 {spacing} mm → 特徵 {feat.Name}"


@com_tool()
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
    count = _count("count", count, 2)
    ta = _positive("total_angle", total_angle)
    if ta > 360:
        raise UserError("total_angle 不能超過 360°")
    if isinstance(axis, str):
        if axis.lower() not in AXIS_PLANES:
            raise UserError("axis 必須是 x / y / z 或圓形邊上的點 [x,y,z]")
    else:
        _point("axis", axis, 3)
    model = doc()
    features = _resolve_features(model, features)
    if isinstance(axis, str):
        _axis_feature(model, axis)
    model.ClearSelection2(True)
    a = _select_direction(model, axis, 1, False)
    names = _select_features(model, features, 4)
    fm = model.FeatureManager
    total = ta * DEG
    step = total / count if abs(ta - 360) < 1e-6 else total / max(count - 1, 1)
    feat = _try_calls(fm, [
        # (Number, Spacing, FlipDirection, DName, GeometryPattern, EqualSpacing, VaryInstance)
        ("FeatureCircularPattern4", (count, total, reverse, "", False, True, False)),
        ("FeatureCircularPattern2", (count, step, reverse, "", False)),
    ])
    if feat is None:
        raise OperationFailed("環狀陣列失敗：檢查旋轉軸或特徵名稱。")
    return f"已繞 {a} 環狀陣列 {names} x{count}（{total_angle}°）→ 特徵 {feat.Name}"


@com_tool()
def mirror(
    plane: str = "right",
    plane_face_point: list[float] | None = None,
    features: list[str] | None = None,
    whole_body: bool = False,
) -> str:
    """鏡射特徵或整個實體。plane：front / top / right 基準面，或 plane_face_point=[x,y,z] 用模型平面。
    features：要鏡射的特徵名稱；whole_body=True 則鏡射整個實體並合併（適合做對稱零件的另一半）。"""
    if plane_face_point:
        _point("plane_face_point", plane_face_point, 3)
    model = doc()
    model.ClearSelection2(True)
    if plane_face_point:
        x, y, z = (v * MM for v in plane_face_point)
        if not model.Extension.SelectByID2("", "FACE", x, y, z, False, 2, _nothing(), 0):
            raise UserError(f"在 {plane_face_point} mm 找不到面。")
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
        raise OperationFailed("鏡射失敗：檢查鏡射面或特徵名稱。")
    return f"已鏡射 {what} → 特徵 {feat.Name}"


@com_tool("read")
def get_model_info() -> str:
    """列出目前文件的特徵樹與所有尺寸（名稱如 D1@草圖1，可用於 set_dimension）。
    每個尺寸會標示類型：長度 (mm)、角度 (°)、整數（例如陣列數量）。"""
    model = doc()
    lines = [f"文件：{model.GetTitle()}", "特徵 / 尺寸："]
    feat = model.FirstFeature()
    while feat is not None:
        code, warn = _feature_error(feat)
        flag = f"  ⚠ {'警告' if warn else '錯誤'}碼 {code}" if code else ""
        lines.append(f"- {feat.Name} [{feat.GetTypeName2()}]{flag}")
        disp = feat.GetFirstDisplayDimension()
        while disp is not None:
            dim = disp.GetDimension2(0)
            kind = dim_kind(dim)
            lines.append(f"    {dim.FullName} = {fmt_dim(kind, dim.SystemValue)}（{DIM_KIND_ZH[kind]}）")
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


def _close(a: float, b: float) -> bool:
    return abs(a - b) <= max(1e-9, abs(b) * 1e-7)


@com_tool()
def set_dimension(full_name: str, value: float, is_angle: bool | None = None) -> str:
    """修改尺寸並重建模型。full_name 例如 "D1@Boss-Extrude1" 或 "D1@伸長-填料1"
    （請先用 get_model_info 查名稱）。value 的單位由尺寸類型自動決定：
    長度 → mm、角度 → 度、整數（例如陣列數量）→ 整數。不需要傳 is_angle（舊參數，只用來核對）。
    改完會重建並確認數值已套用、沒有特徵出錯；失敗會自動改回原值並再重建確認。
    若連還原都失敗，會停止後續建模指令並回報。"""
    model = doc()
    dim = model.Parameter(full_name)
    if dim is None:
        raise UserError(f"找不到尺寸 {full_name}，請先用 get_model_info 查名稱。")
    kind = dim_kind(dim)
    if kind == "unknown":
        raise UserError(f"{full_name} 的尺寸類型無法辨識，為避免用錯單位，沒有修改。")
    if is_angle is not None and bool(is_angle) != (kind == "angle"):
        raise UserError(
            f"{full_name} 是{DIM_KIND_ZH[kind]}尺寸，與 is_angle={is_angle} 不符，沒有修改。"
            "不用傳 is_angle，伺服器會依尺寸類型自動換算單位。"
        )
    new = dim_to_system(kind, value)
    if kind == "length" and new <= 0:
        raise UserError("長度尺寸必須大於 0")
    if kind == "integer" and new < 1:
        raise UserError("整數尺寸（例如陣列數量）至少要 1")
    old = dim.SystemValue
    errors_before = _feature_errors(model)

    problem = ""
    got = old
    try:
        dim.SystemValue = new
        problem = _rebuild_check(model, errors_before)
        got = dim.SystemValue
        if not problem and not _close(got, new):
            problem = f"尺寸沒有套用（讀回 {fmt_dim(kind, got)}）"
    except Exception as e:  # noqa: BLE001  改值或重建時丟例外，也一定要走還原
        problem = f"發生例外（{e}）"
    if not problem:
        return f"{full_name}：{fmt_dim(kind, old)} → {fmt_dim(kind, got)}，已重建並確認沒有特徵出錯"

    restored, detail = _restore_dimension(model, full_name, kind, old, errors_before)
    if restored:
        raise OperationFailed(
            f"{full_name} 改成 {fmt_dim(kind, new)} 時{problem}。"
            f"已改回原值 {fmt_dim(kind, old)} 並重建確認，模型與修改前相同。"
        )
    reason = f"{full_name} 改成 {fmt_dim(kind, new)} 時{problem}，還原原值 {fmt_dim(kind, old)} 也失敗（{detail}）"
    set_halt(reason)
    raise OperationFailed(reason + "。已停止後續建模指令，請在 SOLIDWORKS 檢查模型。")


def _restore_dimension(model: Any, full_name: str, kind: str, old: float,
                       errors_before: dict[str, int]) -> tuple[bool, str]:
    """改回原值 → 重建 → 確認：重建成功、讀回原值、沒有新出錯的特徵。回傳 (是否還原成功, 說明)。"""
    try:
        dim = model.Parameter(full_name)  # 例外後舊的尺寸物件可能失效，重新取得
        if dim is None:
            return False, "找不到這個尺寸"
        dim.SystemValue = old
        problem = _rebuild_check(model, errors_before)
        back = dim.SystemValue
    except Exception as e:  # noqa: BLE001
        return False, f"還原時發生例外：{e}"
    if problem:
        return False, f"{problem}，目前值 {fmt_dim(kind, back)}"
    if not _close(back, old):
        return False, f"讀回 {fmt_dim(kind, back)}，不是原值"
    return True, ""


@com_tool("save")
def save_part(path: str) -> str:
    """儲存目前文件。副檔名決定格式：.sldprt / .step / .stp / .igs / .stl / .x_t / .pdf 等。
    例如 C:/CAD/block.sldprt 或 C:/CAD/block.step（匯出）。"""
    model = doc()
    folder = os.path.dirname(path)
    if folder:
        os.makedirs(folder, exist_ok=True)
    err = model.SaveAs3(path, 0, 1)  # swSaveAsOptions_Silent
    if err not in (0, None):
        raise OperationFailed(f"存檔失敗，錯誤碼 {err}")
    return f"已存檔：{path}"


@com_tool("doc")
def undo(steps: int = 1) -> str:
    """復原最近的操作（SOLIDWORKS 的復原）。建模指令失敗時伺服器已經自動撤回，不需要再呼叫這個。"""
    steps = _count("steps", steps, 1)
    doc().EditUndo2(steps)
    return f"已復原 {steps} 步"


@com_tool("read")
def rebuild_and_zoom() -> str:
    """重建模型並縮放到適合視窗、切換為等角視圖。"""
    model = doc()
    model.EditRebuild3()
    model.ShowNamedView2("*Isometric", 7)
    model.ViewZoomtofit2()
    return "已重建並縮放"


@com_tool("save")
def run_macro(macro_path: str, module_name: str, procedure_name: str = "main") -> str:
    """執行既有的 SOLIDWORKS VBA 巨集 (.swp)，用於本伺服器尚未支援的功能。巨集的修改不會自動撤回。"""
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
