"""
SOLIDWORKS 實機驗收腳本（Windows + SOLIDWORKS）
==============================================
在 solidworks-mcp 資料夾執行：

    .venv\\Scripts\\python.exe tests\\sw_acceptance.py

它會開新零件逐項驗收，最後印出每一項「通過 / 失敗」並寫到 tests\\acceptance_report.txt。
不會動到你已開啟的檔案（每一項都在新零件裡做，存檔與匯出的檔案放在暫存資料夾）。
執行前請先關掉 ui.bat 裡的 AI 指令，跑的時候不要手動操作 SOLIDWORKS。

座標約定（和 server.py 一樣）：
  板子用 sketch_rectangle 在前基準面畫「以原點為中心」的矩形，再往 +Z 伸長，
  所以 W×H×T 的板子範圍是 x ∈ [-W/2, W/2]、y ∈ [-H/2, H/2]、z ∈ [0, T]，頂面在 z = T。
  孔位、選面點都必須落在這個範圍內。
"""

from __future__ import annotations

import math
import re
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
TOL_MM3 = 1.0  # 體積容許誤差 mm³


# ---------------------------------------------------------------------------
# 小工具
# ---------------------------------------------------------------------------


def com(fn: Callable[..., Any], *args: Any) -> Any:
    return server._executor.submit(fn, *args).result()


def ok(out: str) -> bool:
    return not str(out).startswith("錯誤")


def check(name: str, cond: bool, detail: str = "") -> bool:
    RESULTS.append((name, bool(cond), detail))
    print(("  ✔ " if cond else "  ✘ ") + name + (f" — {detail}" if detail and not cond else ""))
    return bool(cond)


def show(out: str) -> str:
    print("    " + str(out).replace("\n", "\n    "))
    return out


def step(out: str) -> str:
    """一定要成功的步驟；失敗就中斷這一項驗收。"""
    show(out)
    if not ok(out):
        raise RuntimeError(out)
    return out


def names() -> list[str]:
    return com(lambda: server._feature_names(server.sw().ActiveDoc))


def volume() -> float:
    def run() -> float:
        mp = server.sw().ActiveDoc.Extension.CreateMassProperty()
        return mp.Volume / server.MM ** 3

    return com(run)


def box() -> list[float]:
    return com(lambda: [round(v / server.MM, 3) for v in server.sw().ActiveDoc.GetPartBox(True)])


def rebuild_ok() -> bool:
    """重建成功、而且沒有任何特徵帶錯誤。"""
    def run() -> bool:
        model = server.sw().ActiveDoc
        return bool(model.EditRebuild3()) and not server._feature_errors(model)

    return com(run)


def edge_count(spec: str) -> int:
    out = step(server.list_edges(spec, limit=1))
    return int(re.search(r"(\d+) 條", out).group(1))


def sketch_name(out: str) -> str:
    return re.search(r"草圖 (\S+?)[（，]", out).group(1)


def dim_name(out: str, label: str) -> str:
    return re.search(label + r" (\S+?@\S+?)[、（]", out).group(1)


def same_box(a: list[float], b: list[float], tol: float = 0.01) -> bool:
    return all(abs(x - y) < tol for x, y in zip(a, b))


def new_part() -> None:
    step(server.new_part())


def plate(w: float = 100, h: float = 60, t: float = 10, dimension: bool = False) -> str:
    """W×H×T 的板子，以原點為中心、z 0→T。回傳草圖工具的輸出。"""
    out = step(server.sketch_rectangle(w, h, dimension=dimension))
    step(server.extrude(t, sketch_name=sketch_name(out)))
    return out


def no_halt() -> None:
    check("沒有進入停止狀態", server.halted() is None, str(server.halted()))


# ---------------------------------------------------------------------------
# 驗收項目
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
    check("伸長後重建正常", rebuild_ok())


def t_cut_direction() -> None:
    print("2. 正向 / 反向除料（只切輪廓內側）")
    hole_vol = math.pi * 5 ** 2 * 4

    # 前基準面就是板子底面 z=0，草圖法向 +Z 指向材料
    new_part()
    plate(100, 60, 10)
    v0 = volume()
    sk = sketch_name(step(server.sketch_circle(10, dimension=False)))
    out = show(server.cut_extrude(4, sketch_name=sk))
    removed = v0 - volume()
    check("正向除料只挖掉 Ø10×4 的圓柱", ok(out) and abs(removed - hole_vol) < TOL_MM3,
          f"少了 {removed:.1f} mm³，預期 {hole_vol:.1f}")
    check("正向除料後包絡不變", same_box(box(), [-50, -30, 0, 50, 30, 10]), f"{box()}")

    new_part()
    plate(100, 60, 10)
    v0 = volume()
    sk = sketch_name(step(server.sketch_circle(10, dimension=False)))
    before = names()
    out = show(server.cut_extrude(4, sketch_name=sk, reverse=True))  # 往 -Z，那邊沒有材料
    removed = v0 - volume()
    check("反向除料不會變成切掉圓外的板子", removed < TOL_MM3, f"少了 {removed:.1f} mm³（舊版會切掉大半塊板子）")
    check("反向除料若失敗，特徵已撤回且重建正常", ok(out) or (names() == before and rebuild_ok()), out)

    # 在頂面 z=10 上打盲孔：正向與反向應該剛好一個切進材料
    results = []
    for rev in (False, True):
        new_part()
        plate(100, 60, 10)
        before, v0 = names(), volume()
        out = show(server.hole(8, [[20, 10, 10]], depth=3, reverse=rev))
        removed = v0 - volume()
        results.append((rev, ok(out), round(removed, 1), ok(out) or names() == before))
    expected = math.pi * 4 ** 2 * 3
    cut = [r for r in results if r[1] and abs(r[2] - expected) < TOL_MM3]
    untouched = [r for r in results if not r[1] and r[2] < TOL_MM3 and r[3]]
    check("頂面盲孔：正反向剛好一個切進材料，另一個失敗且模型不變", len(cut) == 1 and len(untouched) == 1,
          f"(reverse, 成功, 體積減少, 特徵樹正常) = {results}，預期減少 {expected:.1f}")


def t_angle() -> None:
    print("3. 90° 角度尺寸顯示與修改")
    import ui

    new_part()
    sk = sketch_name(step(server.sketch_profile(
        [{"centerline": [0, -10, 0, 40]},
         {"polyline": [[0, 0], [20, 0], [20, 30], [0, 30]]},
         {"line": [0, 30, 0, 0]}], plane="front")))
    step(server.revolve(90, sketch_name=sk))

    def entries() -> list[dict[str, Any]]:
        feat = server.sw().ActiveDoc.FeatureByPositionReverse(0)
        out = []
        disp = feat.GetFirstDisplayDimension()
        while disp is not None:
            out.append(ui._dim_entry(disp))
            disp = feat.GetNextDisplayDimension(disp)
        return [d for d in out if d]

    dims = com(entries)
    angles = [d for d in dims if d["kind"] == "angle"]
    check("旋轉 90° 的角度尺寸在介面顯示為 90°",
          any(abs(d["value"] - 90) < 1e-6 and d["unit"] == "°" for d in angles), f"{dims}")
    info = step(server.get_model_info())
    check("get_model_info 也顯示 90°（角度）", "90.0°（角度）" in info, info)
    if not angles:
        check("找到角度尺寸", False, f"{dims}")
        return
    out = step(server.set_dimension(angles[0]["full_name"], 120))
    dims = com(entries)
    check("角度改成 120° 後讀回 120°", any(abs(d["value"] - 120) < 1e-6 for d in dims if d["kind"] == "angle"),
          f"{out} / {dims}")
    check("改角度後重建正常", rebuild_ok())


def t_bad_input_recovery() -> None:
    print("4. 故意給錯草圖、沉頭孔參數，模型要恢復")
    new_part()
    plate(100, 60, 10)  # x -50~50、y -30~30、頂面 z=10
    before, v0 = names(), volume()

    def unchanged(label: str, out: str) -> None:
        show(out)
        check(label, not ok(out) and names() == before and abs(volume() - v0) < 1e-6,
              f"特徵 {names()}，體積差 {v0 - volume():.4f}")

    unchanged("錯誤圓弧（起終點半徑不同）：動模型前拒絕",
              server.sketch_profile([{"line": [0, 0, 10, 0]}, {"arc": [0, 0, 5, 0, 0, 7]}]))
    unchanged("多邊形有重複點：動模型前拒絕", server.sketch_polygon([[0, 0], [10, 0], [10, 0], [0, 10]]))
    unchanged("不認得的圖元：動模型前拒絕", server.sketch_profile([{"spline": [0, 0, 1, 1]}]))
    unchanged("選面點不在模型上：模型不變", server.sketch_circle(5, face_point=[500, 500, 500]))
    unchanged("沉頭孔缺 cbore_depth：第一個孔之前就拒絕",
              server.hole(6.6, [[-30, -15, 10]], face_point=[0, 0, 10], cbore_diameter=11))
    unchanged("沉頭直徑小於孔徑：拒絕",
              server.hole(6.6, [[-30, -15, 10]], face_point=[0, 0, 10], cbore_diameter=5, cbore_depth=3))
    unchanged("沉頭與錐坑同時給：拒絕",
              server.hole(6.6, [[-30, -15, 10]], face_point=[0, 0, 10], cbore_diameter=11, cbore_depth=3,
                          csk_diameter=12))
    # face_point 故意放在孔位上：第一刀成功後那裡已經沒有面 → 第二步失敗，整個 hole 要撤回
    unchanged("沉頭第二步失敗時，連第一個孔與兩張草圖一起撤回",
              server.hole(6.6, [[-30, -15, 10]], face_point=[-30, -15, 10], cbore_diameter=11, cbore_depth=4))
    check("錯誤處理後重建正常", rebuild_ok())
    no_halt()

    # 開放輪廓伸長：草圖是上一個工具建立的，所以會留下；伸長本身失敗不應改到實體
    sk = sketch_name(step(server.sketch_profile([{"line": [0, 0, 20, 0]}], face_point=[0, 0, 10])))
    out = show(server.extrude(5, sketch_name=sk))
    check("開放輪廓伸長失敗時實體不變",
          not ok(out) and abs(volume() - v0) < 1e-6 and names() == before + [sk], f"{names()}")

    # 正確的沉頭孔：確認參數正確時能做出來
    out = show(server.hole(6.6, [[-30, -15, 10], [30, 15, 10]], face_point=[0, 0, 10],
                           cbore_diameter=11, cbore_depth=4))
    expected = 2 * (math.pi * 3.3 ** 2 * 6 + math.pi * 5.5 ** 2 * 4)
    check("正確參數的沉頭孔體積正確", ok(out) and abs((v0 - volume()) - expected) < TOL_MM3,
          f"少了 {v0 - volume():.1f}，預期 {expected:.1f}")


def t_dimension_restore() -> None:
    print("5. 尺寸修改造成重建失敗，要還原原值")
    new_part()
    plate(100, 60, 10)
    step(server.fillet(2, edges="parallel_z"))

    def fillet_dim() -> tuple[str, float] | None:
        model = server.sw().ActiveDoc
        feat = model.FeatureByPositionReverse(0)
        disp = feat.GetFirstDisplayDimension()
        if disp is not None:
            d = disp.GetDimension2(0)
            return d.FullName, d.SystemValue
        d = model.Parameter(f"D1@{feat.Name}")
        return (f"D1@{feat.Name}", d.SystemValue) if d is not None else None

    found = com(fillet_dim)
    if not check("找到圓角半徑尺寸", found is not None):
        return
    name, old = found
    v0 = volume()
    out = show(server.set_dimension(name, 100))  # R100 在 100x60 的板上做不出來
    now = com(lambda: server.sw().ActiveDoc.Parameter(name).SystemValue)
    check("重建失敗時回報錯誤並改回原值", not ok(out) and "已改回原值" in out and abs(now - old) < 1e-9, out)
    check("還原後重建成功、沒有特徵出錯", rebuild_ok())
    check("還原後體積與修改前相同", abs(volume() - v0) < 1e-6, f"{v0} → {volume()}")
    no_halt()
    out = show(server.set_dimension(name, 3))
    check("之後正常修改仍可用（R3）", ok(out) and rebuild_ok(), out)


def t_driving_dims() -> None:
    print("6. 驅動尺寸：改寬高時矩形不偏移、不變形")
    new_part()
    out = plate(100, 60, 10, dimension=True)
    check("草圖完全定義", "完全定義" in out and "尚未" not in out, out)
    width, height = dim_name(out, "寬度"), dim_name(out, "高度")
    step(server.set_dimension(width, 120))
    b = box()
    check("寬度 120 且仍以原點為中心", same_box(b, [-60, -30, 0, 60, 30, 10]), f"包絡 {b}")
    step(server.set_dimension(height, 80))
    b = box()
    check("高度 80 且仍以原點為中心", same_box(b, [-60, -40, 0, 60, 40, 10]), f"包絡 {b}")
    check("體積 = 120×80×10", abs(volume() - 120 * 80 * 10) < TOL_MM3, f"{volume():.1f}")
    check("改尺寸後重建正常", rebuild_ok())


def _step_roundtrip(label: str, b0: list[float], v0: float, holes: int) -> None:
    stamp = int(time.time() * 1000)
    sld, stp = str(TMP / f"{label}_{stamp}.sldprt"), str(TMP / f"{label}_{stamp}.step")
    step(server.save_part(sld))
    step(server.save_part(stp))
    model = com(lambda: server.sw().LoadFile2(stp, "r"))
    if not check(f"{label}：STEP 可以重新開啟", model is not None):
        return
    b1, v1 = box(), volume()
    check(f"{label}：重新開啟後包絡尺寸相同", same_box(b0, b1), f"{b0} vs {b1}")
    check(f"{label}：重新開啟後體積相同", abs(v0 - v1) < TOL_MM3, f"{v0:.2f} vs {v1:.2f}")
    if holes:
        n = edge_count("circle d=8")
        check(f"{label}：重新開啟後仍有 {holes} 個 Ø8 孔（{holes * 2} 條圓邊）", n == holes * 2, f"{n} 條")


def t_step_roundtrip() -> None:
    print("7. STEP 匯出後重新開啟，檢查尺寸與幾何")
    new_part()
    plate(100, 60, 10)
    step(server.hole(8, [[-30, -15, 10], [30, 15, 10]]))
    _step_roundtrip("step", box(), volume(), holes=2)


def t_plate_flow() -> None:
    print("8. 完整板件流程：建模 → 驗證 → 參數修改 → 存檔 → STEP")
    new_part()
    out = plate(100, 60, 20, dimension=True)  # x -50~50、y -30~30、z 0~20
    width = dim_name(out, "寬度")
    step(server.fillet(5, edges="parallel_z line"))  # 先做外圍 4 條垂直邊，避免選到孔的邊
    v0 = volume()
    holes = [[-40, -20, 20], [40, -20, 20], [40, 20, 20], [-40, 20, 20]]
    step(server.hole(8, holes))
    check("四個 Ø8 貫穿孔的體積", abs((v0 - volume()) - 4 * math.pi * 16 * 20) < TOL_MM3,
          f"少了 {v0 - volume():.1f}")
    check("頂面有 4 條 Ø8 圓邊", edge_count("circle d=8 z=20") == 4)
    step(server.chamfer(1, edges="z=20 line"))
    info = step(server.get_model_info())
    check("建模後沒有特徵錯誤", "⚠" not in info and rebuild_ok(), info)

    step(server.set_dimension(width, 120))
    b = box()
    check("寬度改 120 後包絡為 x -60~60 且仍置中", same_box(b, [-60, -30, 0, 60, 30, 20]), f"{b}")
    check("改寬度後孔還在、沒有特徵錯誤", edge_count("circle d=8") == 8 and rebuild_ok())
    no_halt()
    _step_roundtrip("plate", box(), volume(), holes=4)


TESTS = [t_extrude_direction, t_cut_direction, t_angle, t_bad_input_recovery, t_dimension_restore,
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
        if server.halted():  # 某一項讓建模停止了：記為失敗，解除後繼續下一項，避免後面全部被擋
            check(f"{t.__name__} 結束後不應進入停止狀態", False, server.halted())
            server.clear_halt()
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
