"""
模擬測試（不需要 SOLIDWORKS）：python -m unittest discover -s tests -v

用 tests/fake_sw.py 的假 SOLIDWORKS 檢查 server.py 的呼叫參數、參數檢查、失敗復原與共用鎖。
這些測試通過，只代表程式邏輯照設計運作；實際建模結果要用 tests/sw_acceptance.py 實機驗收。
"""

from __future__ import annotations

import math
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))

import fake_sw  # noqa: E402

fake_sw.install_fake_pywin32()

import server  # noqa: E402

MM = server.MM


def names(model: fake_sw.FakeModel) -> list[str]:
    return [f.Name for f in model.tree]


class Base(unittest.TestCase):
    def setUp(self) -> None:
        self.app = fake_sw.FakeApp()
        self.model = self.app.ActiveDoc
        self._orig = (server.sw, server._model_to_sketch, server._sketch_to_model, server.HALT_FILE)
        server.sw = lambda: self.app
        server._model_to_sketch = lambda skm, x, y, z: (x * MM, y * MM)
        server._sketch_to_model = lambda skm, sx, sy: (sx, sy, 0.0)
        self.tmp = tempfile.TemporaryDirectory()
        server.HALT_FILE = Path(self.tmp.name) / "halt.txt"
        server._dim_types = None

    def tearDown(self) -> None:
        server.sw, server._model_to_sketch, server._sketch_to_model, server.HALT_FILE = self._orig
        self.tmp.cleanup()

    def plate(self) -> None:
        """先做一塊板（不檢查細節，只是給後續測試一個既有特徵）。"""
        out = server.sketch_rectangle(100, 60, dimension=False)
        self.assertNotIn("錯誤", out)
        out = server.extrude(10, sketch_name="Sketch1")
        self.assertNotIn("錯誤", out)
        self.model.FeatureManager.calls.clear()

    def calls(self, method: str) -> list[tuple]:
        return [a for m, a in self.model.FeatureManager.calls if m == method]


class ReverseTests(Base):
    def test_extrude_reverse_uses_dir_not_flip(self) -> None:
        server.sketch_rectangle(100, 60, dimension=False)
        server.extrude(20, sketch_name="Sketch1")
        server.sketch_rectangle(10, 10, dimension=False)
        server.extrude(20, sketch_name="Sketch2", reverse=True)
        fwd, rev = self.calls("FeatureExtrusion2")
        self.assertEqual(fwd[:3], (True, False, False))
        self.assertEqual(rev[:3], (True, False, True))

    def test_cut_reverse_uses_dir_not_flip(self) -> None:
        self.plate()
        server.sketch_circle(10, dimension=False)
        server.cut_extrude(5, sketch_name="Sketch2", reverse=True)
        (args,) = self.calls("FeatureCut4")
        self.assertEqual(args[:3], (True, False, True))  # Flip（切輪廓外側）必須維持 False

    def test_hole_reverse_uses_dir_not_flip(self) -> None:
        self.plate()
        server.hole(6, [[20, 20, 10]], reverse=True)
        (args,) = self.calls("FeatureCut4")
        self.assertEqual(args[:3], (True, False, True))

    def test_extrude_thin_unchanged(self) -> None:
        server.sketch_polygon([[0, 0], [10, 0], [10, 10]])
        server.extrude_thin(10, 1, sketch_name="Sketch1", reverse=True)
        (args,) = self.calls("FeatureExtrusionThin2")
        self.assertEqual(args[:3], (True, False, True))


class DimensionTypeTests(Base):
    def add_dim(self, name: str, kind: int, value: float) -> fake_sw.FakeDim:
        d = fake_sw.FakeDim(self.model, name, kind, value)
        self.model.params[name] = d
        return d

    def test_type_map_follows_official_values(self) -> None:
        types, source = server.dim_type_map()
        self.assertEqual(types, {0: "length", 1: "angle", 2: "integer"})
        self.assertEqual(source, "官方文件數值")

    def test_ui_shows_90_degrees(self) -> None:
        import ui  # 匯入介面模組（不會啟動網頁伺服器）

        angle = fake_sw.FakeDisplayDim(fake_sw.FakeDim(self.model, "D1@Revolve1", 1, math.pi / 2))
        e = ui._dim_entry(angle)
        self.assertEqual((e["value"], e["unit"], e["kind"]), (90.0, "°", "angle"))
        length = fake_sw.FakeDisplayDim(fake_sw.FakeDim(self.model, "D1@Sketch1", 0, 0.1))
        self.assertEqual((ui._dim_entry(length)["value"], ui._dim_entry(length)["unit"]), (100.0, "mm"))
        count = fake_sw.FakeDisplayDim(fake_sw.FakeDim(self.model, "D3@LPattern1", 2, 4.0))
        e = ui._dim_entry(count)
        self.assertEqual((e["value"], e["unit"], e["kind"]), (4, "", "integer"))

    def test_set_angle_in_degrees(self) -> None:
        d = self.add_dim("D1@Revolve1", 1, math.pi / 2)
        out = server.set_dimension("D1@Revolve1", 120)
        self.assertNotIn("錯誤", out)
        self.assertAlmostEqual(d.SystemValue, 120 * math.pi / 180)

    def test_backend_ignores_wrong_ui_hint(self) -> None:
        d = self.add_dim("D1@Revolve1", 1, math.pi / 2)
        out = server.set_dimension("D1@Revolve1", 45, is_angle=False)
        self.assertIn("錯誤", out)
        self.assertEqual(d.SystemValue, math.pi / 2)

    def test_integer_dimension(self) -> None:
        d = self.add_dim("D3@LPattern1", 2, 4.0)
        self.assertNotIn("錯誤", server.set_dimension("D3@LPattern1", 6))
        self.assertEqual(d.SystemValue, 6.0)
        self.assertIn("整數", server.set_dimension("D3@LPattern1", 2.5))
        self.assertEqual(d.SystemValue, 6.0)

    def test_length_dimension_mm(self) -> None:
        d = self.add_dim("D1@Sketch1", 0, 0.1)
        self.assertNotIn("錯誤", server.set_dimension("D1@Sketch1", 120))
        self.assertAlmostEqual(d.SystemValue, 0.12)


class SetDimensionRecoveryTests(Base):
    def setUp(self) -> None:
        super().setUp()
        self.plate()
        self.dim = fake_sw.FakeDim(self.model, "D1@Fillet1", 0, 0.002)
        self.model.params["D1@Fillet1"] = self.dim

        def rebuild(model: fake_sw.FakeModel) -> bool:
            bad = self.dim.SystemValue > 0.05  # 半徑太大 → 特徵出錯
            model.FeatureByName("Boss-Extrude1").error = 41 if bad else 0
            return not bad

        self.model.rebuild_hook = rebuild

    def test_rebuild_failure_restores_original(self) -> None:
        out = server.set_dimension("D1@Fillet1", 100)
        self.assertIn("已改回原值", out)
        self.assertAlmostEqual(self.dim.SystemValue, 0.002)
        self.assertEqual(self.model.FeatureByName("Boss-Extrude1").error, 0)
        self.assertGreaterEqual(sum(1 for x in self.model.log if x == ("EditRebuild3",)), 2)
        self.assertIsNone(server.halted())

    def test_failed_restore_stops_further_modelling(self) -> None:
        self.dim.refuse_values.add(0.002)  # 改不回原值
        out = server.set_dimension("D1@Fillet1", 100)
        self.assertIn("還原原值", out)
        self.assertIn("已停止", out)
        self.assertIsNotNone(server.halted())
        blocked = server.sketch_circle(5, dimension=False)
        self.assertIn("建模已停止", blocked)
        self.assertIn("建模已停止", server.save_part("C:/x.sldprt"))
        self.assertFalse(server.get_model_info().startswith("錯誤 / Error"))  # 讀資料仍可用
        server.resume_modeling()
        self.assertIsNone(server.halted())


    def test_exception_while_setting_restores_original(self) -> None:
        self.dim.raise_values.add(0.1)  # 設新值時 COM 丟例外
        out = server.set_dimension("D1@Fillet1", 100)
        self.assertIn("發生例外", out)
        self.assertIn("已改回原值", out)
        self.assertAlmostEqual(self.dim.SystemValue, 0.002)
        self.assertIsNone(server.halted())

    def test_exception_during_rebuild_restores_original(self) -> None:
        calls = []
        orig = self.model.rebuild_hook

        def rebuild(model: fake_sw.FakeModel) -> bool:
            calls.append(self.dim.SystemValue)
            if len(calls) == 1:
                raise RuntimeError("COM error during rebuild")
            return orig(model)

        self.model.rebuild_hook = rebuild
        out = server.set_dimension("D1@Fillet1", 3)
        self.assertIn("已改回原值", out)
        self.assertAlmostEqual(self.dim.SystemValue, 0.002)
        self.assertGreaterEqual(len(calls), 2)  # 還原後有再重建確認
        self.assertIsNone(server.halted())

    def test_restore_rebuild_failure_stops(self) -> None:
        self.model.rebuild_hook = lambda model: False  # 改回原值後重建仍然失敗
        out = server.set_dimension("D1@Fillet1", 3)
        self.assertIn("還原原值", out)
        self.assertIn("重建失敗", out)
        self.assertIsNotNone(server.halted())

    def test_exception_while_restoring_stops(self) -> None:
        self.dim.raise_values.add(0.002)  # 改回原值時丟例外
        out = server.set_dimension("D1@Fillet1", 100)
        self.assertIn("還原時發生例外", out)
        self.assertIsNotNone(server.halted())

    def test_preexisting_error_does_not_block_restore(self) -> None:
        other = self.model.add_feature("Fillet", "Fillet")
        other.error = 7  # 模型原本就有出錯的特徵，EditRebuild3 一直回傳 False

        def rebuild(model: fake_sw.FakeModel) -> bool:
            bad = self.dim.SystemValue > 0.05
            model.FeatureByName("Boss-Extrude1").error = 41 if bad else 0
            return False

        self.model.rebuild_hook = rebuild
        self.assertIn("已改回原值", server.set_dimension("D1@Fillet1", 100))
        self.assertIsNone(server.halted())
        self.assertNotIn("錯誤", server.set_dimension("D1@Fillet1", 3))


class RollbackRebuildTests(Base):
    def test_rebuild_failure_after_rollback_stops(self) -> None:
        self.plate()
        self.model.FeatureManager.error_on["FeatureCut4"] = 1
        self.model.rebuild_hook = lambda model: False  # 刪掉本次特徵後重建仍失敗
        out = server.hole(6, [[20, 20, 10]])
        self.assertIn("自動復原失敗", out)
        self.assertIn("重建失敗", out)
        self.assertIsNotNone(server.halted())
        self.assertIn("建模已停止", server.sketch_circle(5, dimension=False))

    def test_rollback_rebuilds_and_confirms(self) -> None:
        self.plate()
        self.model.FeatureManager.fail["FeatureCut4"] = 1
        n = sum(1 for x in self.model.log if x == ("EditRebuild3",))
        out = server.hole(6, [[20, 20, 10]])
        self.assertIn("已撤回", out)
        self.assertEqual(sum(1 for x in self.model.log if x == ("EditRebuild3",)), n + 1)
        self.assertIsNone(server.halted())


class SketchRecoveryTests(Base):
    def test_bad_segments_rejected_before_touching_model(self) -> None:
        before = names(self.model)
        out = server.sketch_profile([{"line": [0, 0, 10, 0]}, {"arc": [0, 0, 5, 0, 0, 7]}])
        self.assertIn("錯誤", out)
        self.assertEqual(names(self.model), before)
        self.assertFalse(any(x[0] == "InsertSketch" for x in self.model.log if isinstance(x, tuple)))

    def test_draw_failure_exits_sketch_and_removes_it(self) -> None:
        self.plate()
        before = names(self.model)
        self.model.SketchManager.fail_create["CreateLine"] = 2
        out = server.sketch_polygon([[0, 0], [10, 0], [10, 10]])
        self.assertIn("錯誤", out)
        self.assertIsNone(self.model.SketchManager.ActiveSketch)
        self.assertEqual(names(self.model), before)
        self.assertFalse(self.model.SketchManager.AddToDB)
        self.assertEqual(self.model.undo_calls, 0)

    def test_refuses_when_another_sketch_is_open(self) -> None:
        other = self.model.add_feature("Sketch", "ProfileFeature")
        self.model.SketchManager.ActiveSketch = other
        before = names(self.model)
        out = server.sketch_circle(5, dimension=False)
        self.assertIn("正在編輯", out)
        self.assertIs(self.model.SketchManager.ActiveSketch, other)  # 沒有被切換
        self.assertEqual(names(self.model), before)

    def test_face_not_found_leaves_model_unchanged(self) -> None:
        self.plate()
        self.model.bad_points.add((0.0, 0.0, 0.5))
        before = names(self.model)
        out = server.sketch_circle(5, face_point=[0, 0, 500], dimension=False)
        self.assertIn("找不到面", out)
        self.assertEqual(names(self.model), before)

    def test_over_defined_sketch_is_removed(self) -> None:
        self.model.sketch_status = 4
        out = server.sketch_rectangle(100, 60)
        self.assertIn("過度定義", out)
        self.assertEqual(names(self.model), ["Front Plane", "Top Plane", "Right Plane", "Origin"])


class HoleTests(Base):
    def test_cbore_without_depth_rejected_before_first_cut(self) -> None:
        self.plate()
        before = names(self.model)
        out = server.hole(6.6, [[20, 20, 10]], face_point=[50, 30, 10], cbore_diameter=11)
        self.assertIn("cbore_depth", out)
        self.assertEqual(names(self.model), before)
        self.assertEqual(self.calls("FeatureCut4"), [])

    def test_bad_cbore_diameter_rejected(self) -> None:
        self.plate()
        out = server.hole(6.6, [[20, 20, 10]], face_point=[50, 30, 10], cbore_diameter=5, cbore_depth=3)
        self.assertIn("必須大於孔徑", out)
        self.assertEqual(self.calls("FeatureCut4"), [])

    def test_second_step_failure_rolls_back_whole_hole(self) -> None:
        self.plate()
        before = names(self.model)
        self.model.FeatureManager.fail["FeatureCut4"] = 2  # 沉頭那一刀失敗
        out = server.hole(6.6, [[20, 20, 10], [80, 20, 10]], face_point=[50, 30, 10],
                          cbore_diameter=11, cbore_depth=6.5)
        self.assertIn("錯誤", out)
        self.assertIn("已撤回", out)
        self.assertEqual(names(self.model), before)  # 兩張草圖與第一個除料都刪掉，原有特徵還在
        self.assertEqual(self.model.undo_calls, 0)  # 沒有用 undo 猜步數

    def test_feature_with_rebuild_error_is_removed(self) -> None:
        self.plate()
        before = names(self.model)
        self.model.FeatureManager.error_on["FeatureCut4"] = 1
        out = server.hole(6, [[20, 20, 10]])
        self.assertIn("重建錯誤", out)
        self.assertEqual(names(self.model), before)

    def test_successful_cbore_hole(self) -> None:
        self.plate()
        out = server.hole(6.6, [[20, 20, 10]], face_point=[50, 30, 10], cbore_diameter=11, cbore_depth=6.5)
        self.assertNotIn("錯誤", out)
        self.assertEqual(len(self.calls("FeatureCut4")), 2)


class DrivingDimensionTests(Base):
    def test_rectangle_gets_width_height_and_fixed_center(self) -> None:
        out = server.sketch_rectangle(100, 60, center_x=10, center_y=5)
        self.assertNotIn("錯誤", out)
        self.assertIn("寬度 D1@Sketch1", out)
        self.assertIn("高度 D2@Sketch1", out)
        self.assertIn("完全定義", out)
        widths = [round(d.SystemValue, 9) for d in self.model.dims_added]
        self.assertEqual(widths, [0.1, 0.06])
        fixed = [sel for c, sel in self.model.constraints if c == "sgFIXED"]
        self.assertEqual(fixed, [[{"point": (0.01, 0.005)}]])
        self.assertTrue(self.app.prefs[10])  # 「輸入尺寸值」設定有還原

    def test_circles_equal_and_one_diameter(self) -> None:
        out = server.sketch_circles(8, [[10, 10], [90, 10], [90, 50]])
        self.assertNotIn("錯誤", out)
        self.assertEqual(len(self.model.dims_added), 1)
        self.assertEqual([c for c, _ in self.model.constraints].count("sgSAMELENGTH"), 1)
        self.assertEqual([c for c, _ in self.model.constraints].count("sgFIXED"), 3)


class ValidationTests(Base):
    def test_invalid_numbers(self) -> None:
        for out in (
            server.sketch_rectangle(-1, 10),
            server.sketch_circle(float("nan")),
            server.sketch_circles(5, [[1, 2, 3]]),
            server.extrude(0),
            server.linear_pattern(1.5, 10),
            server.circular_pattern(0),
            server.fillet(0, edges="all"),
        ):
            self.assertIn("錯誤", out)
        self.assertEqual(names(self.model), ["Front Plane", "Top Plane", "Right Plane", "Origin"])


class LockTests(Base):
    def test_waits_for_other_process_then_gives_up(self) -> None:
        import win32event

        handle = win32event.CreateMutex(None, False, server.LOCK_NAME)
        handle.acquire()  # 模擬另一個程式正在建模
        old = server.LOCK_TIMEOUT_S
        server.LOCK_TIMEOUT_S = 0.2
        try:
            out = server.sketch_circle(5, dimension=False)
        finally:
            server.LOCK_TIMEOUT_S = old
            handle.release()
        self.assertIn("另一個程式", out)
        self.assertEqual(names(self.model), ["Front Plane", "Top Plane", "Right Plane", "Origin"])

    def test_whole_tool_runs_inside_lock(self) -> None:
        import win32event

        handle = win32event.CreateMutex(None, False, server.LOCK_NAME)
        seen = []
        orig = self.model.FeatureManager.FeatureCut4

        def cut(*a):  # noqa: ANN002, ANN202
            got = handle.acquire(blocking=False)  # 別的程式此時應該拿不到鎖
            if got:
                handle.release()
            seen.append(got)
            return orig(*a)

        self.plate()
        self.model.FeatureManager.FeatureCut4 = cut
        server.hole(6.6, [[20, 20, 10]], face_point=[50, 30, 10], cbore_diameter=11, cbore_depth=6.5)
        self.assertEqual(seen, [False, False])

    def test_document_switch_mid_operation(self) -> None:
        self.plate()
        before = names(self.model)
        other = fake_sw.FakeModel("Part2")
        orig = self.model.SketchManager.CreateCircleByRadius

        def switch(*a):  # noqa: ANN002, ANN202
            r = orig(*a)
            self.app.ActiveDoc = other  # 使用者在操作中切到別的文件
            return r

        self.model.SketchManager.CreateCircleByRadius = switch
        out = server.hole(6, [[20, 20, 10]])
        self.assertIn("切換", out)
        self.assertEqual(names(self.model), before)
        self.assertEqual(names(other), ["Front Plane", "Top Plane", "Right Plane", "Origin"])


if __name__ == "__main__":
    unittest.main()
