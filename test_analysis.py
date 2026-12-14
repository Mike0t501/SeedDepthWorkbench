"""Regression checks for calibration editing, timestamp pairing and independent depth."""
import csv
import json
import struct
import tempfile
import unittest
from pathlib import Path

import numpy as np
from openpyxl import load_workbook

from analysis_core import (DEFAULT_SPEEDS, DIRECT, EXPORT_SCHEMA, MODES, RESEARCH, STATUS, RUN_ENCODER, Log,
                           add_interval, check_profile, collect, default_profile, detail_columns, encoder_line,
                           export, gear_from_name, read_log, segment, speed_from_name, stream, summary_columns,
                           summary_csv_path)
from workbench import Workbench, pair_text, parse_pairs


class CalibrationTests(unittest.TestCase):
    def test_editing_an_unrelated_formula_preserves_encoder_counts(self):
        stored = list(parse_pairs(pair_text(RUN_ENCODER)).items())
        self.assertEqual(stored, RUN_ENCODER)
        np.testing.assert_array_equal(encoder_line(stored), encoder_line(RUN_ENCODER))

    def test_default_profile_includes_builtin_speeds_for_any_batch(self):
        profile = check_profile(default_profile(Path("20261210_field_test")))
        self.assertEqual(profile["speeds"], {float(k): float(v) for k, v in DEFAULT_SPEEDS.items()})

    def test_gear_and_speed_parsing_from_filenames(self):
        cases = [
            ("50-20-25.csv", 25.0, None),
            ("50-20-25--left.csv", 25.0, None),
            ("50-20-25-2.csv", 25.0, None),
            ("50_20_35_run1.csv", 35.0, None),
            ("50-20-15frq-2.csv", 15.0, None),
            ("sample_45frq.csv", 45.0, None),
            ("run_4kmh.csv", None, 4.0),
            ("test-6.5km_h.csv", None, 6.5),
            ("2026-12-02.csv", None, None),
            ("unstructured_log.csv", None, None),
        ]
        for name, expected_gear, expected_speed in cases:
            with self.subTest(name=name):
                self.assertEqual(gear_from_name(Path(name)), expected_gear)
                self.assertEqual(speed_from_name(Path(name)), expected_speed)

    def test_manual_speed_for_unstructured_name_and_override(self):
        profile = check_profile(default_profile(Path("any_batch")))
        profile.update(encoder_points=RUN_ENCODER, formula="U / 10")
        auto_log = Log(Path("50-20-25.csv"), stream([(0.1, 1000)]), stream([(0, 20)]), stream([]),
                       gear_from_name(Path("50-20-25.csv")))
        self.assertEqual(auto_log.speed(profile), 3.0)
        auto_log.manual_speed = 3.5
        self.assertEqual(auto_log.speed(profile), 3.5)
        auto_log.manual_speed = None
        self.assertEqual(auto_log.speed(profile), 3.0)

        manual_log = Log(Path("custom_run.csv"), stream([(0.1, 1000), (0.2, 1100)]), stream([(0, 25)]), stream([]), None)
        w = add_interval(manual_log, 0.05, 0.2)
        with self.assertRaisesRegex(ValueError, "设置车速"):
            segment(manual_log, w, profile)
        manual_log.manual_speed = 4.5
        seg = segment(manual_log, w, profile)
        self.assertEqual(seg.speed, 4.5)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "manual.xlsx"
            export(out, [seg], profile, MODES[0])
            wb = load_workbook(out, read_only=True, data_only=True)
            try:
                summary = list(wb["区间汇总"].values)[1]
                self.assertIsNone(summary[3])
                self.assertEqual(summary[4], 4.5)
            finally:
                wb.close()

    def test_depth_has_priority_and_expired_values_stay_empty(self):
        profile = default_profile(Path("test"))
        profile.update(speeds={15: 2}, encoder_points=RUN_ENCODER)
        log = Log(Path("test.csv"), stream([(0.1, 1100), (0.5, 1200), (0.6, 1300)]),
                  stream([(0, 32)]), stream([(0, 5472728), (0.4, 5472728)]), 15)
        window = add_interval(log, 0, 0.6)
        s = segment(log, window, check_profile(profile))
        self.assertEqual(s.source, DIRECT)
        np.testing.assert_allclose(s.time, [0.1, 0.5])
        np.testing.assert_allclose(s.d, [32, np.nan], equal_nan=True)
        self.assertEqual((s.mean_u, s.mean_d), (1100, 32))


class ResearchTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "50-20-25--left.csv"
        self.p = check_profile(default_profile(self.path.parent))
        self.p.update(speeds={25: 3}, encoder_points=RUN_ENCODER, formula="U / 10")

    def read(self, frames):
        with self.path.open("w", newline="", encoding="utf8") as file:
            w = csv.writer(file)
            w.writerow(["relative_us","direction","can_id_hex","data_hex","dlc","frame_format","frame_type"])
            for t, cid, data, *extra in frames:
                w.writerow([t, "RX", hex(cid), data.hex(), *(extra or [len(data), "Standard", "Data"])])
        return read_log(self.path,self.p)

    @staticmethod
    def frame(idx, words=(10000, 11000, 12000)):
        return struct.pack("<4H",idx,*words)

    @staticmethod
    def rate(value):
        return struct.pack("<BHBI",2,0x2300,10,value)

    def test_unpack_wrap_gap_invalid_duplicate_and_rate_change(self):
        second = self.frame(4,(13000,65535,15000))
        log = self.read([(0,0x680,self.rate(2)),(10000,0x684,self.frame(65534)),
                         (12000,0x684,self.frame(1),8,"Extended","Data"),
                         (14000,0x684,self.frame(1),8,"Standard","Remote"),
                         (15000,0x684,self.frame(1),6,"Standard","Data"),
                         (22000,0x684,second),(22001,0x684,second),
                         (40000,0x680,self.rate(4)),(60000,0x684,self.frame(0))])
        r = log.research
        np.testing.assert_allclose(r["time_s"], [*.006 + np.arange(9)*.002, .04,.05,.06])
        np.testing.assert_array_equal(r["sample_index"], [*range(65534,65543),0,1,2])
        np.testing.assert_allclose(r["sample_mv"][:9],
                                   [1000,1100,1200,np.nan,np.nan,np.nan,1300,np.nan,1500])
        np.testing.assert_array_equal(r["sample_in_frame"], [0,1,2,-1,-1,-1,0,1,2,0,1,2])
        np.testing.assert_array_equal(r["missing"], [0,0,0,1,1,1,0,1,0,0,0,0])
        np.testing.assert_array_equal(r["rate_hz"], [500]*9+[100]*3)
        np.testing.assert_array_equal(r["session"], [0]*9+[1]*3)

    def test_rate_requires_evidence_and_supported_rates_are_inferred(self):
        frames = [(10000,0x684,self.frame(1200))]
        short = self.read(frames)
        self.assertEqual(short.research["sample_index"].tolist(), [1200,1201,1202])
        with self.assertRaisesRegex(ValueError,"research_hz"):
            short.signal_data(RESEARCH)
        self.p["research_hz"] = 250
        np.testing.assert_allclose(self.read(frames).signal_data(RESEARCH)[:,0], [.002,.006,.010])
        self.p["research_hz"] = None
        for hz in (100,250,500,1000):
            with self.subTest(hz=hz):
                log = self.read([(i*3e6/hz,0x684,self.frame(3*i)) for i in range(1100)])
                np.testing.assert_equal(log.research["rate_hz"],hz)

    def test_same_window_two_grids_export_and_stale_reference(self):
        log = self.read([(0,0x680,self.rate(2)),(0,0x18b,struct.pack("<iH",5472728,0)),
                         (4000,0x684,self.frame(10)),(5000,0x682,bytes.fromhex("A05BCC5B066C002A")),
                         (16000,0x684,self.frame(16,(65535,13000,14000)))])
        self.p["max_age_s"] = .010
        window = add_interval(log, .002, .016, RESEARCH)
        s = segment(log,window,self.p,RESEARCH)
        np.testing.assert_allclose(s.time,np.arange(1,8)*.002)
        np.testing.assert_array_equal(s.u,[1100,1200,np.nan,np.nan,np.nan,np.nan,1300])
        self.assertTrue(np.isnan(s.d[-1]))
        self.assertEqual(s.mean_u,1150)
        for selected in (STATUS, RESEARCH):
            self.p["signal"] = selected
            for both in (False,True):
                out = self.path.with_suffix(".xlsx")
                export(out,collect([log],self.p),self.p,MODES[0],compare=both)
                book = load_workbook(out, read_only=True,data_only=True)
                try:
                    self.assertEqual(book.sheetnames,["逐点明细","区间汇总"])
                    detail = list(book.worksheets[0].values)[1:]
                    summary = list(book.worksheets[1].values)[1:]
                    self.assertEqual(summary[0][16],selected)
                    self.assertEqual(len(summary),2 if both else 1)
                    if selected == RESEARCH or both:
                        rows = [r for r in detail if r[11] == RESEARCH]
                        np.testing.assert_allclose([r[5] for r in rows],s.time)
                        self.assertEqual([r[13] for r in rows],list(range(11,18)))
                        self.assertEqual([r[15] for r in rows],[0,0,1,1,1,1,0])
                        self.assertTrue(all(r[16] == 500 for r in rows))
                        self.assertIsNone(rows[2][8])
                        self.assertIsNone(rows[2][9])
                        self.assertEqual(rows[-1][9],130)
                        self.assertIsNone(rows[-1][6])
                    if selected == STATUS or both:
                        rows = [r for r in detail if r[11] == STATUS]
                        self.assertEqual([(r[5],r[8],r[9]) for r in rows],[(.005,2350,235)])
                finally:
                    book.close()


class MultiFormatAndDirectExportTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)

    def test_direct_export_allows_missing_speed_and_no_reference_depth(self):
        profile = check_profile(default_profile(self.dir))
        log = Log(self.dir / "field_raw.csv",
                  stream([(0.1, 1500.5), (0.2, np.nan), (0.3, 1520.0), (0.4, 1530.0)]),
                  stream([]), stream([]), None)
        add_interval(log, 0.1, 0.35)

        with self.assertRaises(ValueError):
            collect([log], profile, strict=True)

        samples = collect([log], profile, strict=False)
        self.assertIsNone(samples[0].speed)
        self.assertEqual(samples[0].source, "")
        self.assertAlmostEqual(samples[0].mean_u, 1510.25)
        self.assertTrue(np.isnan(samples[0].mean_d))

        # 1) CSV single-file detail export (default)
        csv_path = self.dir / "raw.csv"
        written = export(csv_path, samples, profile, mode=None)
        self.assertEqual(written, [csv_path])
        self.assertFalse(summary_csv_path(csv_path).exists())
        with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f))
        self.assertEqual(rows[0], detail_columns(False, localized=False))
        self.assertNotIn("pred_depth_mm", rows[0])
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows[1][4], "")  # speed_kmh
        self.assertEqual(rows[1][6], "")  # ref_depth_mm
        self.assertEqual(rows[1][8], "1500.5")
        self.assertEqual(rows[2][8], "")  # missing voltage
        self.assertEqual(rows[2][14], "1")  # missing flag

        # 2) CSV with companion summary file
        written = export(csv_path, samples, profile, mode=None, include_summary=True)
        sum_path = summary_csv_path(csv_path)
        self.assertEqual(written, [csv_path, sum_path])
        with sum_path.open("r", encoding="utf-8-sig", newline="") as f:
            s_rows = list(csv.reader(f))
        self.assertEqual(s_rows[0], summary_columns(False, localized=False))
        self.assertNotIn("fit_mode", s_rows[0])
        self.assertNotIn("rmse_mm", s_rows[0])
        self.assertEqual(s_rows[1][7], "1510.25")
        self.assertEqual(s_rows[1][8], "")  # mean_ref_depth_mm
        self.assertEqual(s_rows[1][10], "3")  # sample_count
        self.assertEqual(s_rows[1][11], "0")  # paired_count

        # 3) CSV summary-only writes directly to target path
        only_sum_path = self.dir / "summary_only.csv"
        written = export(only_sum_path, samples, profile, mode=None, include_detail=False, include_summary=True)
        self.assertEqual(written, [only_sum_path])
        with only_sum_path.open("r", encoding="utf-8-sig", newline="") as f:
            only_rows = list(csv.reader(f))
        self.assertEqual(only_rows[0], summary_columns(False, localized=False))

        # 4) Excel direct export (detail only vs detail + summary)
        xlsx_detail = self.dir / "raw_detail.xlsx"
        export(xlsx_detail, samples, profile, mode=None, include_summary=False)
        wb = load_workbook(xlsx_detail, read_only=True, data_only=True)
        try:
            self.assertEqual(wb.sheetnames, ["逐点明细"])
            header = list(wb["逐点明细"].values)[0]
            self.assertEqual(list(header), detail_columns(False, localized=True))
            self.assertNotIn("换算检测播深(mm)", header)
        finally:
            wb.close()

        xlsx_both = self.dir / "raw_both.xlsx"
        export(xlsx_both, samples, profile, mode=None, include_summary=True)
        wb = load_workbook(xlsx_both, read_only=True, data_only=True)
        try:
            self.assertEqual(wb.sheetnames, ["逐点明细", "区间汇总"])
            s_header = list(wb["区间汇总"].values)[0]
            self.assertEqual(list(s_header), summary_columns(False, localized=True))
            self.assertNotIn("检测播深公式(U=mV,v=km/h)", s_header)
        finally:
            wb.close()

        # 5) JSON direct export (strict valid JSON, no NaN)
        json_path = self.dir / "raw.json"
        export(json_path, samples, profile, mode=None, include_summary=True)
        payload = json.loads(json_path.read_text(encoding="utf-8"))
        self.assertEqual(payload["schema"], EXPORT_SCHEMA)
        self.assertFalse(payload["meta"]["fit_enabled"])
        self.assertIsNone(payload["meta"]["fit_mode"])
        self.assertEqual(payload["detail"]["columns"], detail_columns(False, localized=False))
        self.assertEqual(len(payload["detail"]["rows"]), 3)
        self.assertIsNone(payload["detail"]["rows"][1][8])
        self.assertEqual(len(payload["summary"]), 1)
        self.assertIsNone(payload["summary"][0]["mean_ref_depth_mm"])

        # 6) Attempting fitted export on relaxed segment raises clear error
        with self.assertRaisesRegex(ValueError, "车速"):
            export(csv_path, samples, profile, mode=MODES[0])

    def test_fitted_csv_json_and_csv_roundtrip_reimport(self):
        profile = check_profile(default_profile(self.dir))
        profile.update(speeds={25: 3, 45: 6}, encoder_points=RUN_ENCODER, formula="0.05*U - 30")
        log1 = Log(self.dir / "50-20-25.csv",
                   stream([(0.1, 1000.0), (0.2, 1020.0), (0.3, 1040.0)]),
                   stream([(0.05, 20.0), (0.15, 21.0)]),
                   stream([]), 25.0)
        log2 = Log(self.dir / "50-60-25.csv",
                   stream([(0.1, 1800.0), (0.2, 1820.0), (0.3, 1840.0)]),
                   stream([(0.05, 60.0), (0.15, 61.0)]),
                   stream([]), 25.0)
        add_interval(log1, 0.05, 0.25)
        add_interval(log2, 0.05, 0.25)
        samples = collect([log1, log2], profile, strict=True)

        csv_out = self.dir / "fitted.csv"
        written = export(csv_out, samples, profile, mode=MODES[2], include_summary=True)
        self.assertEqual(len(written), 2)
        with csv_out.open("r", encoding="utf-8-sig", newline="") as f:
            d_rows = list(csv.DictReader(f))
        self.assertIn("pred_depth_mm", d_rows[0])
        self.assertEqual(d_rows[0]["ref_depth_source"], "direct")
        self.assertAlmostEqual(float(d_rows[0]["pred_depth_mm"]), 20.0, places=5)

        with written[1].open("r", encoding="utf-8-sig", newline="") as f:
            s_rows = list(csv.DictReader(f))
        self.assertEqual(s_rows[0]["fit_mode"], "per_speed")
        self.assertEqual(s_rows[0]["fit_signal"], STATUS)
        self.assertIn("*U", s_rows[0]["formula"])

        json_out = self.dir / "fitted.json"
        export(json_out, samples, profile, mode=MODES[2], include_summary=True)
        payload = json.loads(json_out.read_text(encoding="utf-8"))
        self.assertTrue(payload["meta"]["fit_enabled"])
        self.assertEqual(payload["meta"]["fit_mode"], "per_speed")
        self.assertIn("pred_depth_mm", payload["detail"]["columns"])
        self.assertEqual(len(payload["summary"]), 2)

        # Exported standard CSV can be re-imported directly by read_log()
        single_csv = self.dir / "reimport_single.csv"
        export(single_csv, [samples[0]], profile, mode=None)
        reloaded = read_log(single_csv, profile)
        np.testing.assert_allclose(reloaded.voltage[:, 0], [0.1, 0.2])
        np.testing.assert_allclose(reloaded.voltage[:, 1], [1000.0, 1020.0])
        np.testing.assert_allclose(reloaded.depth[:, 1], [20.0, 21.0])

    def test_dual_stream_direct_export_and_validation_errors(self):
        raw_path = self.dir / "unstructured_dual.csv"
        with raw_path.open("w", newline="", encoding="utf8") as f:
            w = csv.writer(f)
            w.writerow(["relative_us", "direction", "can_id_hex", "data_hex", "dlc", "frame_format", "frame_type"])
            w.writerow([0, "RX", hex(0x680), struct.pack("<BHBI", 2, 0x2300, 10, 2).hex(), 8, "Standard", "Data"])
            w.writerow([4000, "RX", hex(0x684), struct.pack("<4H", 10, 10000, 11000, 12000).hex(), 8, "Standard", "Data"])
            w.writerow([5000, "RX", hex(0x682), "A05BCC5B066C002A", 8, "Standard", "Data"])
            w.writerow([10000, "RX", hex(0x684), struct.pack("<4H", 13, 13000, 14000, 15000).hex(), 8, "Standard", "Data"])
        profile = check_profile(default_profile(self.dir))
        profile["signal"] = RESEARCH
        log = read_log(raw_path, profile)
        add_interval(log, 0.0, 0.01, RESEARCH)
        samples = collect([log], profile, strict=False)

        dual_json = self.dir / "dual_raw.json"
        export(dual_json, samples, profile, mode=None, compare=True, include_summary=True)
        payload = json.loads(dual_json.read_text(encoding="utf-8"))
        self.assertTrue(payload["meta"]["compare"])
        self.assertEqual([r["signal"] for r in payload["summary"]], [RESEARCH, STATUS])
        self.assertEqual(payload["summary"][0]["rate_hz"], 500)

        with self.assertRaisesRegex(ValueError, "至少勾选"):
            export(self.dir / "empty.csv", samples, profile, mode=None, include_detail=False, include_summary=False)
        with self.assertRaisesRegex(ValueError, "不支持的导出文件格式"):
            export(self.dir / "bad.txt", samples, profile, mode=None)


class WorkbenchShortcutTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        self.files = []
        for idx, name in enumerate(["50-20-25.csv", "50-40-35.csv", "50-60-45.csv"]):
            p = self.dir / name
            with p.open("w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(["time_s", "u_mean_mv", "current_depth_mm"])
                for step in range(10):
                    w.writerow([f"{step * 0.1:.1f}", f"{1000 + idx * 100 + step * 5}", f"{20 + idx * 20}"])
            self.files.append(p)
        self.app = Workbench()
        self.app.geometry("+20000+20000")
        self.app.profile_path = lambda: self.dir / "workbench_state.json"
        self.addCleanup(self.app.destroy)
        self.app.import_files(self.files)
        while self.app.loading or len(self.app.logs) < len(self.files):
            self.app.update()
        self.app.focus_force()
        self.app.update()

    def test_arrow_keys_switch_records_from_tree_and_canvas_without_skipping(self):
        names = [p.name for p in self.files]
        self.assertEqual(self.app.active.path.name, names[0])

        # From Treeview focus: Down moves strictly by 1 record (no double-step).
        self.app.tree.focus_set()
        self.app.update()
        self.app.tree.event_generate("<Down>")
        self.app.update()
        self.assertEqual(self.app.active.path.name, names[1])

        # From Matplotlib canvas focus: Down moves to record 3, clamped at end.
        canvas_w = self.app.canvas.get_tk_widget()
        canvas_w.focus_set()
        self.app.update()
        canvas_w.event_generate("<Down>")
        self.app.update()
        self.assertEqual(self.app.active.path.name, names[2])

        canvas_w.event_generate("<Down>")
        self.app.update()
        self.assertEqual(self.app.active.path.name, names[2])

        # From interval list focus: Up moves back to record 2, then record 1.
        self.app.windows.focus_set()
        self.app.update()
        self.app.windows.event_generate("<Up>")
        self.app.update()
        self.assertEqual(self.app.active.path.name, names[1])

        self.app.start_entry.focus_set()
        self.app.update()
        self.app.start_entry.event_generate("<Up>")
        self.app.update()
        self.assertEqual(self.app.active.path.name, names[0])

    def test_select_span_and_return_saves_and_escape_cancels(self):
        # Zero-width click is ignored and does not populate start/end.
        self.app.select_span(0.3, 0.3)
        self.assertEqual(self.app.start.get(), "")
        self.assertEqual(self.app.pending_spans, [])

        # Dragged span highlights both axes and cancels cleanly on Escape.
        self.app.select_span(0.1, 0.5)
        self.assertEqual(len(self.app.pending_spans), 2)
        self.assertNotEqual(self.app.start.get(), "")
        self.app.canvas.get_tk_widget().event_generate("<Escape>")
        self.app.update()
        self.assertEqual(self.app.pending_spans, [])
        self.assertEqual(self.app.start.get(), "")
        self.assertEqual(len(self.app.active.intervals), 0)

        # Dragged span saves automatically on Return and persists to disk.
        self.app.select_span(0.2, 0.6)
        self.app.canvas.get_tk_widget().event_generate("<Return>")
        self.app.update()
        self.assertEqual(len(self.app.active.intervals), 1)
        self.assertEqual(self.app.pending_spans, [])
        self.assertEqual(self.app.start.get(), "")
        self.assertTrue((self.dir / "workbench_state.json").exists())
        saved = json.loads((self.dir / "workbench_state.json").read_text(encoding="utf-8"))
        self.assertEqual(len(saved["logs"][self.files[0].name]["intervals"]), 1)

        # Pressing Return with no span selected does not add anything or fail.
        self.app.canvas.get_tk_widget().event_generate("<Return>")
        self.app.update()
        self.assertEqual(len(self.app.active.intervals), 1)

        # Switch to next record with Down and save with Return from tree focus.
        self.app.canvas.get_tk_widget().event_generate("<Down>")
        self.app.update()
        self.assertEqual(self.app.active.path.name, self.files[1].name)
        self.app.select_span(0.1, 0.4)
        self.app.tree.focus_set()
        self.app.update()
        self.app.tree.event_generate("<Return>")
        self.app.update()
        self.assertEqual(len(self.app.active.intervals), 1)

        # Manual start/end entry edit also saves on Return.
        self.app.start.set("0.5")
        self.app.end.set("0.8")
        self.app.end_entry.focus_set()
        self.app.update()
        self.app.end_entry.event_generate("<Return>")
        self.app.update()
        self.assertEqual(len(self.app.active.intervals), 2)


if __name__ == "__main__":
    unittest.main()

