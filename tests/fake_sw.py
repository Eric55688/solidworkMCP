"""
模擬測試用的假 SOLIDWORKS
=========================
在沒有 Windows / SOLIDWORKS 的電腦上跑 server.py 的邏輯：
- 用假的 pythoncom / win32com / win32event 模組取代 pywin32
- 用很簡化的假特徵樹、草圖、尺寸，記錄 server.py 對 API 傳了什麼參數

它只驗證「我們的程式怎麼呼叫 API、失敗時怎麼復原」，不驗證 SOLIDWORKS 真的會怎麼建模；
實際幾何結果要用 tests/sw_acceptance.py 在 Windows + SOLIDWORKS 上驗收。
"""

from __future__ import annotations

import math
import sys
import threading
import types
from typing import Any


# --------------------------------------------------------------------------
# 假的 pywin32 模組
# --------------------------------------------------------------------------


def install_fake_pywin32() -> None:
    if "pythoncom" in sys.modules and getattr(sys.modules["pythoncom"], "_fake", False):
        return
    pc = types.ModuleType("pythoncom")
    pc._fake = True
    pc.CoInitialize = lambda: None
    pc.VT_DISPATCH, pc.VT_ARRAY, pc.VT_R8, pc.VT_I4, pc.VT_BOOL, pc.VT_BYREF = 9, 0x2000, 5, 3, 11, 0x4000
    pc.DISPATCH_METHOD = 1
    pc.IID_IDispatch = "IDispatch"
    pc.TypeIIDs = {"IDispatch": object}

    class com_error(Exception):  # noqa: N801
        def __init__(self, hresult: int = 0, strerror: str = "") -> None:
            super().__init__(strerror)
            self.hresult, self.strerror = hresult, strerror

    pc.com_error = com_error

    def load_type_lib(path: str) -> Any:
        raise OSError(f"no type library in tests: {path}")

    pc.LoadTypeLib = load_type_lib

    w32 = types.ModuleType("win32com")
    client = types.ModuleType("win32com.client")

    class VARIANT:  # noqa: N801
        def __init__(self, vt: int, value: Any) -> None:
            self.vt, self.value = vt, value

    client.VARIANT = VARIANT
    client.Dispatch = lambda name: (_ for _ in ()).throw(RuntimeError("no SOLIDWORKS in tests"))
    client.GetActiveObject = client.Dispatch
    client.dynamic = types.SimpleNamespace(Dispatch=lambda x: x)
    w32.client = client

    ev = types.ModuleType("win32event")
    ev.WAIT_OBJECT_0, ev.WAIT_ABANDONED, ev.WAIT_TIMEOUT = 0, 0x80, 0x102
    ev._mutexes = {}

    def create_mutex(sa: Any, initial: bool, name: str) -> Any:
        return ev._mutexes.setdefault(name, threading.Lock())

    def wait(handle: Any, ms: int) -> int:
        return ev.WAIT_OBJECT_0 if handle.acquire(timeout=ms / 1000) else ev.WAIT_TIMEOUT

    ev.CreateMutex = create_mutex
    ev.WaitForSingleObject = wait
    ev.ReleaseMutex = lambda handle: handle.release()

    sys.modules.update({"pythoncom": pc, "win32com": w32, "win32com.client": client, "win32event": ev})


# --------------------------------------------------------------------------
# 假的 SOLIDWORKS 物件
# --------------------------------------------------------------------------


class FakeFeature:
    def __init__(self, model: "FakeModel", name: str, type_name: str) -> None:
        self.model, self.Name, self.type_name = model, name, type_name
        self.error = 0
        self.absorbed: list[FakeFeature] = []
        self.segments: list[dict[str, Any]] = []

    def GetTypeName2(self) -> str:  # noqa: N802
        return self.type_name

    def GetNextFeature(self) -> "FakeFeature | None":  # noqa: N802
        tree = self.model.tree
        i = tree.index(self)
        return tree[i + 1] if i + 1 < len(tree) else None

    def Select2(self, append: bool, mark: int) -> bool:  # noqa: N802
        if not append:
            self.model.selected = []
        self.model.selected.append(self)
        return True

    def GetErrorCode(self) -> int:  # noqa: N802
        return self.error

    def GetFirstDisplayDimension(self) -> None:  # noqa: N802
        return None

    # 草圖（ISketch）也用同一個物件
    def GetSketchSegments(self) -> tuple[Any, ...]:  # noqa: N802
        return tuple(self.segments)

    def GetConstrainedStatus(self) -> int:  # noqa: N802
        return self.model.sketch_status


class FakeDim:
    def __init__(self, model: "FakeModel", name: str, kind: int, value: float) -> None:
        self.model, self.Name, self.FullName, self.kind, self._value = model, name, name, kind, value
        self.refuse_values: set[float] = set()  # 設這些值時靜靜地不生效
        self.raise_values: set[float] = set()  # 設這些值時丟例外（模擬 COM 錯誤）

    def GetType(self) -> int:  # noqa: N802
        return self.kind

    @property
    def SystemValue(self) -> float:  # noqa: N802
        return self._value

    @SystemValue.setter
    def SystemValue(self, v: float) -> None:  # noqa: N802
        self.model.log.append(("set_dim", self.Name, v))
        if v in self.raise_values:
            raise RuntimeError("COM error while setting dimension")
        if v not in self.refuse_values:
            self._value = v


class FakeDisplayDim:
    def __init__(self, dim: FakeDim) -> None:
        self.dim = dim

    def GetDimension2(self, i: int) -> FakeDim:  # noqa: N802
        return self.dim


class FakeSketchManager:
    def __init__(self, model: "FakeModel") -> None:
        self.model = model
        self.ActiveSketch: FakeFeature | None = None
        self.AddToDB = False
        self.fail_create: dict[str, int] = {}  # 方法名稱 → 第幾次呼叫回傳 None（1 起算）
        self.calls: dict[str, int] = {}

    def InsertSketch(self, update: bool) -> None:  # noqa: N802
        self.model.log.append(("InsertSketch", self.ActiveSketch is not None))
        if self.ActiveSketch is None:
            if not self.model.selected:
                return
            sk = self.model.add_feature("Sketch", "ProfileFeature")
            self.ActiveSketch = sk
        else:
            self.ActiveSketch = None

    def _create(self, method: str, seg: dict[str, Any]) -> Any:
        self.calls[method] = self.calls.get(method, 0) + 1
        if self.fail_create.get(method) == self.calls[method]:
            return None
        assert self.ActiveSketch is not None, f"{method} called outside a sketch"
        self.ActiveSketch.segments.append(seg)
        return seg

    def CreateCenterRectangle(self, cx, cy, cz, x2, y2, z2):  # noqa: N802, ANN001
        hw, hh = x2 - cx, y2 - cy
        corners = [(cx - hw, cy - hh), (cx + hw, cy - hh), (cx + hw, cy + hh), (cx - hw, cy + hh)]
        lines = []
        for a, b in zip(corners, corners[1:] + corners[:1]):
            lines.append(self._create("CreateCenterRectangle", {"line": (a, b)}))
            if lines[-1] is None:
                return None
        self.ActiveSketch.segments.append({"point": (cx, cy)})
        return tuple(lines)

    def CreateCircleByRadius(self, cx, cy, cz, r):  # noqa: N802, ANN001
        return self._create("CreateCircleByRadius", {"circle": (cx, cy, r)})

    def CreateLine(self, x1, y1, z1, x2, y2, z2):  # noqa: N802, ANN001
        return self._create("CreateLine", {"line": ((x1, y1), (x2, y2))})

    def CreateCenterLine(self, x1, y1, z1, x2, y2, z2):  # noqa: N802, ANN001
        return self._create("CreateCenterLine", {"centerline": ((x1, y1), (x2, y2))})

    def CreateArc(self, *a):  # noqa: N802, ANN002
        return self._create("CreateArc", {"arc": a})


class FakeFeatureManager:
    def __init__(self, model: "FakeModel") -> None:
        self.model = model
        self.calls: list[tuple[str, tuple[Any, ...]]] = []
        self.fail: dict[str, int] = {}  # 方法名稱 → 第幾次呼叫回傳 None
        self.error_on: dict[str, int] = {}  # 方法名稱 → 第幾次呼叫建立的特徵帶錯誤碼

    def _make(self, method: str, prefix: str, args: tuple[Any, ...]) -> Any:
        self.calls.append((method, args))
        n = sum(1 for m, _ in self.calls if m == method)
        if self.fail.get(method) == n:
            return None
        sketches = [f for f in self.model.selected if f.type_name == "ProfileFeature"]
        feat = self.model.add_feature(prefix, prefix)
        for sk in sketches:  # 特徵吸收草圖
            self.model.tree.remove(sk)
            feat.absorbed.append(sk)
        if self.error_on.get(method) == n:
            feat.error = 41
        return feat

    def FeatureExtrusion2(self, *a):  # noqa: N802, ANN002
        return self._make("FeatureExtrusion2", "Boss-Extrude", a)

    def FeatureCut4(self, *a):  # noqa: N802, ANN002
        return self._make("FeatureCut4", "Cut-Extrude", a)

    def FeatureExtrusionThin2(self, *a):  # noqa: N802, ANN002
        return self._make("FeatureExtrusionThin2", "Thin-Extrude", a)

    def FeatureRevolve2(self, *a):  # noqa: N802, ANN002
        return self._make("FeatureRevolve2", "Revolve", a)


class FakeExtension:
    def __init__(self, model: "FakeModel") -> None:
        self.model = model

    def SelectByID2(self, name, typ, x, y, z, append, mark, callout, opt):  # noqa: N802, ANN001
        m = self.model
        m.log.append(("SelectByID2", typ, round(x, 9), round(y, 9), round(z, 9)))
        if not append:
            m.selected = []
        if typ == "FACE":
            if (x, y, z) in m.bad_points:
                return False
            m.selected.append(("FACE", (x, y, z)))
            return True
        sk = m.SketchManager.ActiveSketch
        if sk is None:
            return False
        for seg in sk.segments:
            if typ == "SKETCHPOINT" and seg.get("point") == (x, y):
                m.selected.append(seg)
                return True
            if typ == "SKETCHPOINT" and "circle" in seg and seg["circle"][:2] == (x, y):
                m.selected.append({"point": (x, y)})
                return True
            if typ == "SKETCHSEGMENT" and _on_segment(seg, x, y):
                m.selected.append(seg)
                return True
        return False

    def DeleteSelection2(self, options: int) -> bool:  # noqa: N802
        m = self.model
        m.log.append(("DeleteSelection2", [getattr(f, "Name", f) for f in m.selected]))
        for f in list(m.selected):
            if isinstance(f, FakeFeature) and f in m.tree:
                i = m.tree.index(f)
                m.tree[i:i + 1] = f.absorbed  # 被吸收的草圖浮回特徵樹
        m.selected = []
        return True


def _on_segment(seg: dict[str, Any], x: float, y: float) -> bool:
    if "line" in seg:
        (x1, y1), (x2, y2) = seg["line"]
        d = math.dist((x1, y1), (x2, y2))
        return abs(math.dist((x1, y1), (x, y)) + math.dist((x, y), (x2, y2)) - d) < 1e-12
    if "circle" in seg:
        cx, cy, r = seg["circle"]
        return abs(math.dist((cx, cy), (x, y)) - r) < 1e-12
    return False


def _measure(seg: dict[str, Any]) -> float:
    if "line" in seg:
        return math.dist(*seg["line"])
    return seg["circle"][2] * 2


class FakeModel:
    def __init__(self, title: str = "Part1") -> None:
        self.title = title
        self.log: list[Any] = []
        self.selected: list[Any] = []
        self.counters: dict[str, int] = {}
        self.tree: list[FakeFeature] = []
        for n, t in [("Front Plane", "RefPlane"), ("Top Plane", "RefPlane"), ("Right Plane", "RefPlane"),
                     ("Origin", "OriginProfileFeature")]:
            self.tree.append(FakeFeature(self, n, t))
        self.SketchManager = FakeSketchManager(self)
        self.FeatureManager = FakeFeatureManager(self)
        self.Extension = FakeExtension(self)
        self.params: dict[str, FakeDim] = {}
        self.rebuild_hook = lambda model: True
        self.bad_points: set[tuple[float, float, float]] = set()
        self.sketch_status = 3
        self.constraints: list[tuple[str, list[Any]]] = []
        self.dims_added: list[FakeDim] = []
        self.undo_calls = 0

    def add_feature(self, prefix: str, type_name: str) -> FakeFeature:
        self.counters[prefix] = self.counters.get(prefix, 0) + 1
        f = FakeFeature(self, f"{prefix}{self.counters[prefix]}", type_name)
        self.tree.append(f)
        return f

    # IModelDoc2
    def GetTitle(self) -> str:  # noqa: N802
        return self.title

    def FirstFeature(self) -> FakeFeature | None:  # noqa: N802
        return self.tree[0] if self.tree else None

    def FeatureByName(self, name: str) -> FakeFeature | None:  # noqa: N802
        return next((f for f in self.tree if f.Name == name), None)

    def FeatureByPositionReverse(self, i: int) -> FakeFeature | None:  # noqa: N802
        return self.tree[-1 - i] if len(self.tree) > i else None

    def ClearSelection2(self, all_: bool) -> None:  # noqa: N802
        self.selected = []

    def EditRebuild3(self) -> bool:  # noqa: N802
        self.log.append(("EditRebuild3",))
        return self.rebuild_hook(self)

    def EditUndo2(self, n: int) -> None:  # noqa: N802
        self.undo_calls += n

    def Parameter(self, name: str) -> FakeDim | None:  # noqa: N802
        return self.params.get(name)

    def SketchAddConstraints(self, c: str) -> None:  # noqa: N802
        self.constraints.append((c, list(self.selected)))

    def AddDimension2(self, x: float, y: float, z: float) -> FakeDisplayDim | None:  # noqa: N802
        segs = [s for s in self.selected if isinstance(s, dict)]
        if len(segs) != 1:
            return None
        n = len(self.dims_added) + 1
        dim = FakeDim(self, f"D{n}", 0, _measure(segs[0]))
        self.dims_added.append(dim)
        return FakeDisplayDim(dim)

    def InsertFeatureShell(self, t: float, outward: bool) -> None:  # noqa: N802
        self.add_feature("Shell", "Shell")

    def GetPartBox(self, b: bool) -> None:  # noqa: N802
        return None


class FakeApp:
    def __init__(self) -> None:
        self.ActiveDoc: FakeModel | None = FakeModel()
        self.Visible = True
        self.prefs: dict[int, bool] = {10: True}

    def RevisionNumber(self) -> str:  # noqa: N802
        return "32.0.0"

    def GetExecutablePath(self) -> str:  # noqa: N802
        return "C:/nowhere"

    def GetUserPreferenceToggle(self, k: int) -> bool:  # noqa: N802
        return self.prefs.get(k, False)

    def SetUserPreferenceToggle(self, k: int, v: bool) -> None:  # noqa: N802
        self.prefs[k] = v
