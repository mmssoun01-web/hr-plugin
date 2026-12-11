"""build_dashboard.py 테스트. 실행: python make_dashboard/scripts/test_build_dashboard.py

작업 폴더에 기준 워크북(HR_합성데이터_픽스쳐랩스_2026-04-30.xlsx)과 퇴직위험_결과_202604.xlsx가 없으면 건너뛴다.
"""

from __future__ import annotations

import json
import re
import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_dashboard as bd  # noqa: E402

BASE = bd.SKILL_ROOT.parent
RAW = BASE / "HR_합성데이터_픽스쳐랩스_2026-04-30.xlsx"
RESULT = BASE / "퇴직위험_결과_202604.xlsx"


def payload_of(html_path: Path) -> dict:
    text = html_path.read_text(encoding="utf-8")
    m = re.search(r'<script type="application/json" id="data">(.*?)</script>', text, re.S)
    return json.loads(m.group(1))


def write_variant(src: Path, dst: Path, edit) -> Path:
    sheets = pd.read_excel(src, sheet_name=None)
    edit(sheets)
    with pd.ExcelWriter(dst) as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name, index=False)
    return dst


@unittest.skipUnless(RAW.exists() and RESULT.exists(), "기준 워크북 없음")
class BuildDashboardTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        out = Path(cls.tmp.name)
        cls.internal, cls.share, cls.raw = bd.build(RESULT, RAW, out / "full")
        cls.internal_noraw, cls.share_noraw, cls.raw_none = bd.build(RESULT, None, out / "noraw")
        emp = pd.read_excel(RAW, sheet_name="v_employees_current")
        cls.names = emp["name"].astype(str).tolist()
        cls.ids = emp["employee_id"].astype(str).tolist()

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_counts_match_result_excel(self):
        p = payload_of(self.internal)
        grades = pd.Series([r["grade"] for r in p["rows"]]).value_counts().to_dict()
        self.assertEqual(p["total"], 186)
        self.assertEqual((grades["상"], grades["중"], grades["하"]), (4, 61, 121))
        self.assertEqual(p["as_of"], "2026-04-30")

    def test_scores_are_copied_not_recomputed(self):
        result = pd.read_excel(RESULT, sheet_name="결과")
        p = payload_of(self.internal)
        self.assertEqual([r["total"] for r in p["rows"]], result["합계"].tolist())
        self.assertEqual([r["grade"] for r in p["rows"]], result["등급"].tolist())

    def test_no_names_or_employee_ids_in_any_html(self):
        for path in (self.internal, self.share, self.internal_noraw, self.share_noraw):
            text = path.read_text(encoding="utf-8")
            self.assertFalse([n for n in self.names if n in text], path.name)
            self.assertFalse([i for i in self.ids if i in text], path.name)

    def test_share_has_no_employee_rows(self):
        p = payload_of(self.share)
        self.assertNotIn("rows", p)
        self.assertNotIn('"no":', self.share.read_text(encoding="utf-8"))
        self.assertEqual(sum(g["n"] for g in p["groups"]), 186)

    def test_no_external_resources(self):
        for path in (self.internal, self.share):
            text = path.read_text(encoding="utf-8")
            self.assertNotRegex(text, r"<script[^>]+src=|<link[^>]+href=|https?://(?!www\.w3\.org/2000/svg)")

    def test_raw_fields_present_with_raw(self):
        p = payload_of(self.internal)
        self.assertTrue(p["raw"]["ok"])
        self.assertEqual(len(p["months"]), 12)
        self.assertEqual(p["months"][-1], "2026-04")  # 기준일 이후 달(2026-05~07)은 없다
        self.assertTrue(any(r["m"]["raise"] is not None for r in p["rows"]))
        self.assertTrue(p["hypothesis"]["ok"])

    def test_result_only_still_builds_with_reason(self):
        p = payload_of(self.internal_noraw)
        self.assertFalse(p["raw"]["ok"])
        self.assertIn("원본 워크북 없음", p["raw"]["reason"])
        self.assertTrue(all(r["ot12"] is None and r["m"]["raise"] is None for r in p["rows"]))
        self.assertFalse(payload_of(self.share_noraw)["dept_ot12"])

    def test_order_mismatch_disables_raw(self):
        def swap(sheets):
            df = sheets["결과"]
            df.loc[[0, 1], "합계"] = df.loc[[1, 0], "합계"].to_numpy() + 1
        with tempfile.TemporaryDirectory() as d:
            bad = write_variant(RESULT, Path(d) / "bad_퇴직위험.xlsx", swap)
            _, _, raw = bd.build(bad, RAW, Path(d) / "out")
        self.assertFalse(raw.ok)
        self.assertIn("순서가 맞지 않음", raw.reason)

    def test_as_of_mismatch_stops_without_writing(self):
        def shift(sheets):
            crit = sheets["기준"]
            crit.loc[crit["항목"] == "기준일", "위험 기준"] = "2026-03-31"
        with tempfile.TemporaryDirectory() as d:
            bad = write_variant(RESULT, Path(d) / "march_퇴직위험.xlsx", shift)
            with self.assertRaises(SystemExit) as stop:
                bd.build(bad, RAW, Path(d) / "out")
            self.assertIn("기준일 불일치", str(stop.exception))
            self.assertFalse((Path(d) / "out").exists())
            # 결과만 넣으면 비교할 원본이 없으므로 그대로 만든다
            internal, _, _ = bd.build(bad, None, Path(d) / "out")
            self.assertEqual(internal.parent.name, "202603")

    def test_share_hides_small_department_metrics(self):
        def tiny(sheets):
            sheets["결과"].loc[[0, 1], "부서"] = "신설팀"
        with tempfile.TemporaryDirectory() as d:
            src = write_variant(RESULT, Path(d) / "tiny_퇴직위험.xlsx", tiny)
            _, share, _ = bd.build(src, None, Path(d) / "out")
            p = payload_of(share)
        self.assertEqual(p["dept_metrics"]["신설팀"], {"_n": 2, "_suppressed": True})
        self.assertNotIn("신설팀", p["dept_ot12"])

    def test_resorted_result_disables_raw(self):
        def resort(sheets):
            df = sheets["결과"]
            df["순번"] = df["순번"][::-1].to_numpy()
        with tempfile.TemporaryDirectory() as d:
            src = write_variant(RESULT, Path(d) / "sorted_퇴직위험.xlsx", resort)
            _, _, raw = bd.build(src, RAW, Path(d) / "out")
        self.assertFalse(raw.ok)
        self.assertIn("순번", raw.reason)

    def test_refuses_to_write_html_containing_a_name(self):
        name = self.names[0]
        def leak(sheets):
            sheets["결과"].loc[0, "사유"] = name
        with tempfile.TemporaryDirectory() as d:
            src = write_variant(RESULT, Path(d) / "leak_퇴직위험.xlsx", leak)
            with self.assertRaises(SystemExit):
                bd.build(src, RAW, Path(d) / "out")
            self.assertFalse(list((Path(d) / "out").rglob("*.html")))

    def test_workbook_without_labels_is_graded_and_shown(self):
        # 매월 초에는 기준일 이후 90일 라벨이 아직 없다
        rs = bd.load_module(bd.find_hr_risk_dir(None) / "risk_score.py", "hr_risk_score")
        with tempfile.TemporaryDirectory() as d:
            src = write_variant(RAW, Path(d) / "nolabel.xlsx", lambda sheets: sheets.pop("퇴사라벨"))
            out, summary, validation = rs.run(src)
            internal, _, raw = bd.build(out, src, Path(d) / "out")
            p = payload_of(internal)
        self.assertEqual(summary["인원"].tolist(), [4, 61, 121, 0])
        self.assertTrue(validation["퇴사율"].isna().all())
        self.assertIn("라벨 없음", validation["구분"].iloc[-1])
        self.assertTrue(raw.ok)
        self.assertFalse(p["hypothesis"]["ok"])
        self.assertIn("퇴사 라벨", p["hypothesis"]["reason"])

    def test_hypothesis_follows_as_of(self):
        hr_dir = bd.find_hr_risk_dir(None)
        april = bd.run_hypothesis(hr_dir, RAW, pd.Timestamp("2026-04-30"))
        july = bd.run_hypothesis(hr_dir, RAW, pd.Timestamp("2026-07-31"))
        self.assertTrue(april["ok"] and july["ok"], (april, july))
        item = lambda h, name: next(r for r in h["rows"] if r["항목"] == name)
        self.assertEqual(item(april, "근속")["AUC"], 0.68)
        self.assertNotEqual(item(april, "초과근무_6m"), item(july, "초과근무_6m"))
        self.assertTrue(item(april, "평가변화_25H1to25H2"))
        self.assertTrue(item(july, "평가변화_25H2to26H1"))  # 7월에는 2026-H1 평가가 확정돼 있다

    def test_blank_grades_are_counted_as_ungraded(self):
        for blank in (2, 186):
            with self.subTest(blank=blank), tempfile.TemporaryDirectory() as d:
                def drop(sheets):
                    r = sheets["결과"]
                    sheets["결과"] = r.assign(등급=r["등급"].astype(object).where(r.index >= blank, None))
                src = write_variant(RESULT, Path(d) / RESULT.name, drop)
                internal, share, _ = bd.build(src, None, Path(d) / "out")
                self.assertNotIn("NaN", internal.read_text(encoding="utf-8").split('id="data">')[1].split("</script>")[0])
                rows, groups = payload_of(internal)["rows"], payload_of(share)["groups"]
                self.assertEqual(sum(r["grade"] == "미분류" for r in rows), blank)
                self.assertEqual(sum(g["n"] for g in groups), 186)
                self.assertEqual(sum(g["n"] for g in groups if g["grade"] == "미분류"), blank)
                self.assertIn("미분류", payload_of(share)["grades"])
        self.assertNotIn("미분류", payload_of(self.share)["grades"])

    def test_hypothesis_without_leavers_gives_reason(self):
        with tempfile.TemporaryDirectory() as d:
            src = write_variant(RAW, Path(d) / "zero.xlsx", lambda sheets: sheets.update({"퇴사라벨": sheets["퇴사라벨"].assign(left=0)}))
            h = bd.run_hypothesis(bd.find_hr_risk_dir(None), src, pd.Timestamp("2026-04-30"))
        self.assertFalse(h["ok"])
        self.assertIn("퇴사자", h["reason"])

    def test_risk_score_names_missing_sheets(self):
        rs = bd.load_module(bd.find_hr_risk_dir(None) / "risk_score.py", "hr_risk_score")
        with self.assertRaises(SystemExit) as stop:
            rs.run(RESULT)
        self.assertIn("v_attendance_monthly", str(stop.exception))
        with self.assertRaises(SystemExit):
            rs.run(BASE / "없는파일.xlsx")

    def test_rejects_non_result_workbook(self):
        with self.assertRaises(SystemExit):
            bd.build(RAW, None, Path(self.tmp.name) / "x")


if __name__ == "__main__":
    unittest.main(verbosity=2)
