"""
SOLIDWORKS 實機驗收腳本（Windows + SOLIDWORKS）
==============================================
在 solidworks-mcp 資料夾執行：

    .venv\\Scripts\\python.exe tests\\sw_acceptance.py

它會開新零件逐項驗收，最後印出每一項「通過 / 失敗」並寫到 tests\\acceptance_report.txt。
不會動到你已開啟的檔案（每一項都在新零件裡做，匯出的 STEP 放在暫存資料夾）。
執行前請先關掉 ui.bat 裡的 AI 指令，跑的時候不要手動操作 SOLIDWORKS。
"""

from __future__ import annotations

import math
import sys
import tempfile
import time
import traceback
from pathlib import Path
from typing import Any, Callable

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import server  # noqa: E402

RESULTS: list[tuple[str, bool, str]] = []
TMP = Path(tempfile.gettempdir()) / "solidworks-mcp-acceptance"
TMP.mkdir(exist_ok=True)


def com(fn: Callable[..., Any], *args: Any) -> Any:
    return server._executor.submit(fn, *args).result()


def ok(out: str) -> bool:
    return not str(out).startswith("錯誤")


def check(name: str, cond: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(cond), detail))
    print(("  ✔ " if cond else "  ✘ ") + name + (f" — {detail}" if detail and not cond else ""))


def step(out: str) -> str:
    print("    " + str(out).replace("\n", "\n    "))
    if not ok(out):
        raise RuntimeError(out)
    return out


def names() -> list[str]:
    return com(lambda: server._feature_names(server.sw().ActiveDoc))


def volume_mm3() -> float:
    def run() -> float:
        mp = server.sw().ActiveDoc.Extension.CreateMassProperty()
        return mp.Volume / server.MM ** 3

    return com(run)


def box() -> list[float]:
    return com(lambda: [round(v / server.MM, 3) for v in server.sw().ActiveDoc.GetPartBox(True)])


def sketch_name(out: str) -> str:
    return out.split("草圖 ")[1].split("（")[0].split("，")[0].strip()


def new_part() -> None:
    step(server.new_part())


def plate(w: float = 100, h: float = 60, t: float = 10) -> str:
    sk = sketch_name(step(server.sketch_rectangle(w, h)))
    step(server.extrude(t, sketch_name=sk))
    return sk


# ---------------------------------------------------------------------------


def t_extrude_direction() -> None:
    print("1. 正向 / 反向伸長")
    new_part()
    sk = sketch_name(step(server.sketch_rectangle(40, 30, dimension=False)))
    step(server.extrude(20, sketch_name=sk))
    b = box()
    check("正向伸長往 +Z（z 0→20）", abs(b[2]) < 1e-3 and abs(b[5] - 20) < 1e-3, f"包絡 {b}")
    new_part()
    sk = sketch_name(step(server.sketch_rectangle(40, 30, dimension=False)))
    step(server.extrude(20, sketch_name=sk, reverse=True))
    b = box()
    check("反向伸長往 -Z（z -20→0）", abs(b[2] + 20) < 1e-3 and abs(b[5]) < 1e-3, f"包絡 {b}")


def t_cut_direction() -> None:
    print("2. 正向 / 反向除料（只切輪廓內側）")
    new_part()
    plate()  # z 0→10，前基準面是底面
    v0 = volume_mm3()
    sk = sketch_name(step(server.sketch_circle(10, dimension=False)))
    out = server.cut_extrude(4, sketch_name=sk)
    print("    " + out)
    v1 = volume_mm3()
    hole = math.pi * 25 * 4
    check("正向除料只挖掉圓柱（體積少 π·5²·4）", ok(out) and abs((v0 - v1) - hole) < 1, f"少了 {v0 - v1:.1f} mm³")

    new_part()
    plate()
    v0 = volume_mm3()
    sk = sketch_name(step(server.sketch_circle(10, dimension=False)))
    out = server.cut_extrude(4, sketch_name=sk, reverse=True)  # 往 -Z，沒有材料
    print("    " + out)
    removed = v0 - volume_mm3()
    check("反向除料不會改成切輪廓外側", removed < 1, f"少了 {removed:.1f} mm³（舊版會切掉圓外的板子）")

    new_part()
    plate()
    top = [30, 20, 10]
    results = []
    for rev in (False, True):
        v0 = volume_mm3()
        sk = sketch_name(step(server.sketch_circle(8, center_x=0, center_y=0, face_point=top, dimension=False)))
        out = server.cut_extrude(3, sketch_name=sk, reverse=rev)
        print("    " + out)
        results.append((ok(out), round(v0 - volume_mm3(), 1)))
    cut = [r for r in results if r[0] and r[1] > 1]
    check("在頂面上，正向與反向除料結果不同（剛好一個切進材料）", len(cut) == 1, f"{results}")


def t_angle() -> None:
    print("3. 90° 角度尺寸顯示與修改")
    import ui

    new_part()
    sk = sketch_name(step(server.sketch_profile(
        [{"centerline": [0, -10, 0, 40]}, {"polyline": [[0, 0], [20, 0], [20, 30], [0, 30]]},
         {"line": [0, 30, 0, 0]}], plane="front")))
    step(server.revolve(90, sketch_name=sk))

    def find() -> list[dict[str, Any]]:
        model = server.sw().ActiveDoc
        feat = model.FeatureByPositionReverse(0)
        out = []
        disp = feat.GetFirstDisplayDimension()
        while disp is not None:
            out.append(ui._dim_entry(disp))
            disp = feat.GetNextDisplayDimension(disp)
        return [d for d in out if d]

    dims = com(find)
    angles = [d for d in dims if d["kind"] == "angle"]
    check("旋轉 90° 的角度尺寸顯示為 90°", any(abs(d["value"] - 90) < 1e-6 and d["unit"] == "°" for d in angles),
          f"{dims}")
    if angles:
        out = step(server.set_dimension(angles[0]["full_name"], 120))
        dims = com(find)
        check("角度改成 120° 後讀回 120°", any(abs(d["value"] - 120) < 1e-6 for d in dims if d["kind"] == "angle"),
              f"{out} / {dims}")


def t_bad_sketch_and_cbore() -> None:
    print("4. 故意給錯的草圖 / 沉頭孔參數，模型要恢復")
    new_part()
    plate()
    before, v0 = names(), volume_mm3()
    out = server.sketch_profile([{"line": [0, 0, 10, 0]}, {"arc": [0, 0, 5, 0, 0, 7]}])
    check("錯誤圓弧在動模型前就被拒絕", not ok(out) and names() == before, out)
    out = server.sketch_circle(5, face_point=[500, 500, 500])
    check("找不到面時模型不變", not ok(out) and names() == before, out)
    out = server.hole(6.6, [[20, 20, 10]], face_point=[50, 30, 10], cbore_diameter=11)
    check("沉頭孔缺 cbore_depth：第一個孔之前就拒絕", not ok(out) and names() == before, out)
    out = server.hole(6.6, [[20, 20, 10]], face_point=[50, 30, 10], cbore_diameter=5, cbore_depth=3)
    check("沉頭直徑小於孔徑：拒絕", not ok(out) and names() == before, out)
    # face_point 故意放在孔位上：第一刀成功後找不到面 → 第二步失敗，整個 hole 要撤回
    out = server.hole(6.6, [[20, 20, 10]], face_point=[20, 20, 10], cbore_diameter=11, cbore_depth=4)
    print("    " + out)
    check("沉頭第二步失敗時，連第一個孔一起撤回", not ok(out) and names() == before and abs(volume_mm3() - v0) < 1e-3,
          f"特徵 {names()}，體積差 {v0 - volume_mm3():.3f}")
    check("沒有進入停止狀態", server.halted() is None, str(server.halted()))


def t_dimension_restore() -> None:
    print("5. 尺寸修改造成重建失敗，要還原原值")
    new_part()
    plate()
    step(server.fillet(2, edges="parallel_z"))
    model_dims = com(lambda: [
        (d.FullName, d.SystemValue)
        for d in [server.sw().ActiveDoc.FeatureByPositionReverse(0).GetFirstDisplayDimension().GetDimension2(0)]
    ])
    name, old = model_dims[0]
    v0 = volume_mm3()
    out = server.set_dimension(name, 100)  # R100 在 100x60 的板上做不出來
    print("    " + out)
    now = com(lambda: server.sw().ActiveDoc.Parameter(name).SystemValue)
    check("重建失敗時回報錯誤並改回原值", not ok(out) and abs(now - old) < 1e-9, f"{out}")
    check("還原後體積與修改前相同", abs(volume_mm3() - v0) < 1e-3, f"{v0} → {volume_mm3()}")
    check("沒有進入停止狀態", server.halted() is None, str(server.halted()))


def t_driving_dims() -> None:
    print("6. 驅動尺寸：改寬度時矩形不偏移")
    new_part()
    out = step(server.sketch_rectangle(100, 60))
    sk = sketch_name(out)
    check("草圖完全定義", "完全定義" in out and "尚未" not in out, out)
    width = out.split("寬度 ")[1].split("、")[0].strip()
    step(server.extrude(10, sketch_name=sk))
    step(server.set_dimension(width, 120))
    b = box()
    check("寬度 120 且仍以原點為中心", abs(b[0] + 60) < 1e-3 and abs(b[3] - 60) < 1e-3, f"包絡 {b}")


def t_step_roundtrip() -> None:
    print("7. STEP 匯出後重新開啟，檢查尺寸與幾何")
    new_part()
    plate(100, 60, 10)
    step(server.hole(8, [[20, 20, 10], [80, 40, 10]]))
    b0, v0 = box(), volume_mm3()
    path = str(TMP / f"plate_{int(time.time())}.step")
    step(server.save_part(path))

    def load() -> Any:
        return server.sw().LoadFile2(path, "r")

    model = com(load)
    check("STEP 可以重新開啟", model is not None)
    if model is not None:
        b1, v1 = box(), volume_mm3()
        check("重新開啟後包絡尺寸相同", all(abs(a - b) < 0.01 for a, b in zip(b0, b1)), f"{b0} vs {b1}")
        check("重新開啟後體積相同", abs(v0 - v1) < 0.5, f"{v0:.2f} vs {v1:.2f}")


def t_plate_flow() -> None:
    print("8. 板件流程（README 範例）")
    new_part()
    sk = plate(100, 60, 20)
    step(server.hole(8, [[10, 10, 20], [90, 10, 20], [90, 50, 20], [10, 50, 20]]))
    step(server.fillet(5, edges="parallel_z line"))
    step(server.chamfer(1, edges="z=20 line"))
    info = step(server.get_model_info())
    check("板件流程全部成功", "⚠" not in info, info)
    _ = sk


TESTS = [t_extrude_direction, t_cut_direction, t_angle, t_bad_sketch_and_cbore, t_dimension_restore,
         t_driving_dims, t_step_roundtrip, t_plate_flow]


def main() -> int:
    if server.halted():
        print("目前是「建模停止」狀態，請先確認模型後解除再跑驗收：\n" + server.halted())
        return 2
    print(f"SOLIDWORKS MCP {server.VERSION} 實機驗收")
    print(server.connect())
    for t in TESTS:
        try:
            t()
        except Exception as e:  # noqa: BLE001
            check(f"{t.__name__} 執行中斷", False, f"{e}\n{traceback.format_exc(limit=2)}")
    passed = sum(1 for _, good, _ in RESULTS if good)
    lines = [f"SOLIDWORKS MCP {server.VERSION} 實機驗收：{passed}/{len(RESULTS)} 通過", ""]
    lines += [f"{'通過' if good else '失敗'}  {name}" + (f"\n      {detail}" if detail and not good else "")
              for name, good, detail in RESULTS]
    report = "\n".join(lines)
    (HERE / "acceptance_report.txt").write_text(report, encoding="utf-8")
    print("\n" + report + f"\n\n報告：{HERE / 'acceptance_report.txt'}")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    sys.exit(main())
