"""핵심 규칙 테스트(엑셀·네트워크 없이 빠르게 실행)."""
import sys
import tempfile
import unittest
from datetime import date, datetime, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import core
from core import KST, Response, Student
from store import History


def ts(d, h=14, m=40, s=0):
    return datetime.fromisoformat(d).replace(hour=h, minute=m, second=s, tzinfo=KST)


def resp(source, row, when, sid, name="학생", scores=(5,) * 6, comment=None):
    return Response(source, row, when, str(when), sid, name, comment, list(scores))


ROSTER = [Student(5 + i, str(20250000 + i), 20250000 + i, f"학생{i:02d}") for i in range(40)]


def sources(**groups):
    """groups: name=(type, [(date, count, hour)])"""
    out = {}
    for name, (typ, spec) in groups.items():
        rs, row = [], 2
        for d, n, hour in spec:
            for i in range(n):
                rs.append(resp(name, row, ts(d, hour, i % 60), ROSTER[i % len(ROSTER)].id_value))
                row += 1
        out[name] = {"type": typ, "responses": rs}
    return out


class ParseIds(unittest.TestCase):
    def test_separators_and_duplicates(self):
        ids, problems, dups = core.parse_id_input("20250001\n20250002\t20250003, 20250001 20250004,20250002")
        self.assertEqual(ids, ["20250001", "20250002", "20250003", "20250004"])
        self.assertEqual(problems, [])
        self.assertEqual(dups, ["20250001", "20250002"])

    def test_leading_zero_preserved(self):
        ids, _, _ = core.parse_id_input("01234567")
        self.assertEqual(ids, ["01234567"])

    def test_invalid_tokens_not_corrected(self):
        ids, problems, _ = core.parse_id_input("2025001 202500011 2025000120250002 2025000a ２０２５０００１")
        self.assertEqual(ids, [])
        reasons = {p["token"]: p["reason"] for p in problems}
        self.assertIn("7자리", reasons["2025001"])
        self.assertIn("9자리", reasons["202500011"])
        self.assertIn("2개가 붙어", reasons["2025000120250002"])
        self.assertIn("숫자가 아닌", reasons["2025000a"])
        self.assertIn("숫자가 아닌", reasons["２０２５０００１"])  # 전각 숫자도 교정하지 않음

    def test_empty(self):
        self.assertEqual(core.parse_id_input("  \n\t "), ([], [], []))


class Columns(unittest.TestCase):
    def test_survey_layouts(self):
        g = {"score_count": 6, "excluded_headers": ["점수"]}
        q = [f"문항{i}\n1. 전혀 그렇지 않다" for i in range(6)]
        s1 = core.map_columns(["타임스탬프", *q, "학번 8자리", "이름을 입력", "기타 의견"], g, "설문1")
        self.assertEqual((s1["ts"], s1["scores"], s1["id"], s1["name"], s1["comment"]), (0, [1, 2, 3, 4, 5, 6], 7, 8, 9))
        self.assertEqual(s1["score_titles"][0], "문항0")
        s3 = core.map_columns(["타임스탬프", "학번 8자리", "이름을 입력", *q, "기타 의견", "점수"], g, "설문3")
        self.assertEqual((s3["id"], s3["name"], s3["scores"], s3["comment"]), (1, 2, [3, 4, 5, 6, 7, 8], 9))
        self.assertEqual(s3["excluded"], ["K"])  # 설문3의 '점수' 열은 6문항 대신 쓰지 않음

    def test_special_17(self):
        h = ["타임스탬프", "학번", "이름", *[f"Q{i}" for i in range(17)], "기타 의견"]
        m = core.map_columns(h, {"score_count": 17}, "사후")
        self.assertEqual(m["scores"], list(range(3, 20)))

    def test_wrong_count_stops(self):
        with self.assertRaises(core.UserError):
            core.map_columns(["타임스탬프", "학번", "이름", "Q1", "Q2", "기타 의견"], {"score_count": 6}, "x")


class Responses(unittest.TestCase):
    def test_build_preserves_order_spaces_and_skips_blank_rows(self):
        header = ["타임스탬프", "학번", "이름", *[f"Q{i}" for i in range(6)], "의견"]
        m = core.map_columns(header, {"score_count": 6}, "s")
        serial = (datetime(2026, 12, 2, 14, 42, 14) - datetime(1899, 12, 30)).total_seconds() / 86400
        raw = [[serial, 20250001, " 홍길동 ", 5, 5, 5, 5, 5, 5, "=1+1"], [], ["", ""],
               [serial, "2025000 2", "김", 4, 4, 4, 4, 4, ""]]
        fmt = [["2026. 12. 2 오후 2:42:14"], [], [], ["2026. 12. 2 오후 2:42:14"]]
        rs, bad = core.build_responses("s", "Asia/Dili", header, raw, fmt, m)
        self.assertEqual([r.row for r in rs], [2, 5])
        self.assertEqual(rs[0].name, " 홍길동 ")
        self.assertEqual(rs[0].comment, "=1+1")
        self.assertEqual(rs[1].sid, "2025000 2")
        self.assertEqual(rs[0].ts_text, "2026. 12. 2 오후 2:42:14")
        self.assertEqual(rs[0].ts, datetime(2026, 12, 2, 14, 42, 14, tzinfo=KST))
        self.assertEqual(bad, [])

    def test_timezone_conversion(self):
        serial = (datetime(2026, 12, 2, 5, 30) - datetime(1899, 12, 30)).total_seconds() / 86400
        self.assertEqual(core.serial_to_kst(serial, "UTC"), datetime(2026, 12, 2, 14, 30, tzinfo=KST))
        self.assertEqual(core.serial_to_kst(serial, "Asia/Dili").hour, 5)


class Sessions(unittest.TestCase):
    def test_latest_session_and_late_straggler(self):
        src = sources(설문2=("general", [("2026-11-25", 30, 14), ("2026-12-02", 30, 14), ("2026-12-03", 1, 9)]))
        sel = core.select_session(src, 12, {})
        self.assertEqual(sel["status"], "ok")
        self.assertEqual(sel["date"], "2026-12-02")       # 다음 날 늦은 1건을 새 수업으로 보지 않음
        self.assertEqual(len(sel["batch"]), 30)           # 마지막 한 건이 아니라 해당 수업 전체
        self.assertEqual(len(sel["strays"]), 1)

    def test_other_survey_same_day_not_merged(self):
        src = sources(설문2=("general", [("2026-12-02", 30, 14)]), 설문3=("general", [("2026-12-02", 3, 14)]))
        sel = core.select_session(src, 12, {})
        self.assertEqual(sel["source"], "설문2")
        self.assertEqual(len(sel["batch"]), 30)
        self.assertEqual({r.source for r in sel["strays"]}, {"설문3"})

    def test_ambiguous_then_stored_choice(self):
        src = sources(설문1=("general", [("2026-12-02", 20, 14)]), 설문2=("general", [("2026-12-02", 25, 14)]))
        sel = core.select_session(src, 12, {})
        self.assertEqual(sel["status"], "ambiguous")
        self.assertEqual({c["source"] for c in sel["choices"]}, {"설문1", "설문2"})
        sel = core.select_session(src, 12, {}, {"date": "2026-12-02", "source": "설문1"})
        self.assertEqual((sel["status"], sel["source"]), ("ok", "설문1"))
        stored = {"2026-12-02": {"source": "설문1"}}  # 저장된 선택은 재처리 때 유지
        self.assertEqual(core.select_session(src, 12, stored)["source"], "설문1")

    def test_special_type(self):
        src = sources(설문3=("general", [("2026-12-09", 2, 12)]), 사후=("special_post", [("2026-12-09", 30, 14)]))
        sel = core.select_session(src, 12, {})
        self.assertEqual((sel["source"], sel["type"]), ("사후", "special_post"))

    def test_already_processed(self):
        src = sources(설문2=("general", [("2026-12-02", 30, 14)]))
        hist = {"2026-12-02": {"runs": [{"at": "x"}], "source": "설문2", "direct_absent_ids": ["20250001"]}}
        sel = core.select_session(src, 12, hist)
        self.assertEqual(sel["status"], "confirm_reprocess")
        self.assertIn("아직 없습니다", sel["message"])
        self.assertEqual(core.select_session(src, 12, hist, confirm_reprocess=True)["status"], "ok")

    def test_new_class_in_progress_is_not_applied_to_previous_class(self):
        src = sources(설문2=("general", [("2026-12-02", 30, 14), ("2026-12-09", 8, 14)]))
        hist = {"2026-12-02": {"runs": [{"at": "x"}], "source": "설문2"}}
        sel = core.select_session(src, 12, hist)
        self.assertEqual(sel["status"], "waiting")
        self.assertEqual([c["date"] for c in sel["choices"]], ["2026-12-09", "2026-12-02"])
        self.assertEqual(core.select_session(src, 12, hist, {"date": "2026-12-09", "source": "설문2"})["date"], "2026-12-09")

    def test_no_session_is_not_zero_responses(self):
        src = sources(설문2=("general", [("2026-12-02", 3, 14)]))
        self.assertEqual(core.select_session(src, 12, {})["status"], "no_session")

    def test_threshold(self):
        self.assertEqual(core.session_threshold({"min_session_count": 10, "min_session_ratio": 0.3}, 116), 35)


class Attendance(unittest.TestCase):
    def test_final_absent_and_exceptions(self):
        roster = ROSTER[:6]
        batch = [resp("s", 2, ts("2026-12-02"), 20250000), resp("s", 3, ts("2026-12-02"), 20250001),
                 resp("s", 4, ts("2026-12-02"), "20250002 "),   # 공백 붙은 문자열 → 자동 인정 안 함
                 resp("s", 5, ts("2026-12-02"), 20250009)]      # 명단에 없는 학번
        a = core.compute_attendance(roster, batch, ["20250001", "20250003"], ["20250004"])
        rows = lambda ids: {5 + int(i) - 20250000 for i in ids}
        self.assertEqual(a["submitted"], rows(["20250000", "20250001"]))
        self.assertEqual(a["direct"], rows(["20250001", "20250003"]))
        self.assertEqual(a["final"], rows(["20250001", "20250002", "20250003", "20250005"]))
        self.assertEqual(a["additional"], rows(["20250002", "20250005"]))
        self.assertEqual(a["effective_exceptions"], rows(["20250004"]))

    def test_exception_does_not_override_direct_absence(self):
        a = core.compute_attendance(ROSTER[:3], [], ["20250000"], ["20250000", "20250001"])
        self.assertEqual(a["effective_exceptions"], {6})
        self.assertEqual(a["final"], {5, 7})

    def test_exceptions_are_per_date(self):
        with tempfile.TemporaryDirectory() as td:
            h = History(Path(td) / "h.json")
            h.set_exception("2026-12-09", "20259999", True, "메모")
            self.assertEqual(h.exception_ids("2026-12-09"), ["20259999"])
            self.assertEqual(h.exception_ids("2026-12-16"), [])
            h.set_exception("2026-12-09", "20259999", False, "취소")
            self.assertEqual(h.exception_ids("2026-12-09"), [])
            self.assertEqual([e["action"] for e in h.data["exception_log"]], ["추가", "취소"])

    def test_checks_duplicates_typos_names(self):
        roster = [Student(5, "20250001", 20250001, "김가희"), Student(6, "20250002", 20250002, "이나")]
        batch = [resp("s", 2, ts("2026-12-02"), 20250001, "김가희"), resp("s", 3, ts("2026-12-02"), 20250001, "김가희"),
                 resp("s", 4, ts("2026-12-02"), 20250011, "김가희"), resp("s", 5, ts("2026-12-02"), 20250002, "이나나")]
        c = core.response_checks(roster, batch + [resp("s", 6, ts("2026-12-02"), None, "익명"), resp("s", 7, ts("2026-12-02"), None, "익명2")])
        self.assertEqual((c["response_count"], c["unique_ids"]), (6, 3))   # 빈 학번은 고유 응답자·중복에서 제외
        self.assertEqual(len(c["blank_ids"]), 2)
        self.assertEqual(c["duplicates"][0]["rows"], [2, 3])
        self.assertEqual(c["unknown_ids"][0]["suspect_ids"], ["20250001"])
        self.assertEqual(c["name_mismatch"][0]["roster_name"], "이나")


class Stats(unittest.TestCase):
    def test_17_questions_blank_and_invalid(self):
        titles = [f"Q{i}" for i in range(17)]
        batch = [resp("p", 2, ts("2026-12-09"), 1, scores=[5] * 17),
                 resp("p", 3, ts("2026-12-09"), 2, scores=[3] * 16 + [None]),
                 resp("p", 4, ts("2026-12-09"), 3, scores=[6, "5", 4.5, 0] + [4] * 13, comment="  좋았어요 ")]
        st = core.survey_stats(batch, titles)
        self.assertEqual(len(st["questions"]), 17)
        q1 = st["questions"][0]
        self.assertEqual((q1["valid"], q1["blank"], len(q1["invalid"]), q1["mean"]), (2, 0, 1, 4.0))
        self.assertEqual(st["questions"][16]["blank"], 1)
        self.assertEqual(st["comments"][0]["comment"], "  좋았어요 ")
        self.assertEqual(sum(d["count"] for d in q1["distribution"]), 2)


class Notice(unittest.TestCase):
    cfg = {"class_label": "대면수업", "email": "a@b.c", "phone": "010", "signature": "TA 드림.", "deadline_time": "13:30"}

    def test_format_sorting_and_future_deadline(self):
        n = core.make_notice(date(2026, 12, 2), [("20250002", "이나"), ("20252111", "TSOY"), ("20250001", "가나")],
                             datetime(2026, 12, 2, 18, 0, tzinfo=KST), self.cfg)
        t = n["text"]
        self.assertTrue(t.startswith("안녕하세요.\n12월 2일 대면수업 결석자 명단입니다.\n\n20252111 TSOY\n20250001 가나\n20250002 이나\n\n"))
        self.assertIn("12월 4일(금) 오후 1시 30분에 SAINT에 반영할 예정입니다.", t)
        self.assertIn("12월 4일(금) 오후 1시 30분까지 아래 연락처로", t)
        self.assertTrue(t.endswith("감사합니다.\nTA 드림."))

    def test_zero_absentees(self):
        n = core.make_notice(date(2026, 12, 2), [], datetime(2026, 12, 2, 18, tzinfo=KST), self.cfg)
        self.assertIn("\n\n해당 수업의 결석자는 없습니다.\n\n", n["text"])

    def test_past_deadline_not_future_wording(self):
        n = core.make_notice(date(2026, 12, 9), [("1", "가")], datetime(2026, 12, 11, 16, tzinfo=KST), self.cfg)
        self.assertTrue(n["deadline_passed"])
        self.assertIn("반영할 예정이었습니다", n["text"])
        self.assertNotIn("예정입니다", n["text"])
        self.assertNotIn("반영되었습니다", n["text"])

    def test_deadline_weekday_and_override(self):
        self.assertEqual(core.saint_deadline(date(2026, 12, 9)).date(), date(2026, 12, 11))   # 수→금
        self.assertEqual(core.saint_deadline(date(2026, 12, 11)).date(), date(2026, 12, 11))  # 금→당일
        self.assertEqual(core.saint_deadline(date(2026, 12, 30)).date(), date(2027, 1, 1))    # 연·월 경계
        n = core.make_notice(date(2026, 12, 9), [], datetime(2026, 12, 9, tzinfo=KST), self.cfg, "2026-12-14 10:00")
        self.assertIn("12월 14일(월) 오전 10시에", n["text"])

    def test_output_stem_year(self):
        self.assertEqual(core.output_stem(date(2027, 9, 16), 2026), "20270916")
        self.assertEqual(core.output_stem(date(2026, 9, 16), 2026), "0916")
        self.assertEqual(core.output_stem(date(2026, 9, 16), None), "0916")


class Safety(unittest.TestCase):
    def test_place_rolls_back_everything_on_failure(self):
        import engine
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            a, b = td / "a.xlsx", td / "b.xlsx"
            a.write_bytes(b"OLD-A")
            (td / "new").mkdir()
            (td / "new" / "a.xlsx").write_bytes(b"NEW-A")
            (td / "new" / "b.xlsx").write_bytes(b"NEW-B")
            real = engine.os.replace
            calls = []

            def flaky(src, dst):
                calls.append(dst)
                if str(dst).endswith("b.xlsx"):
                    raise PermissionError("잠김")
                return real(src, dst)
            engine.os.replace = flaky
            try:
                with self.assertRaises(core.UserError):
                    engine._place({"a": td / "new" / "a.xlsx", "b": td / "new" / "b.xlsx"}, {"a": a, "b": b}, "백업",
                                  datetime(2026, 12, 2, tzinfo=KST))
            finally:
                engine.os.replace = real
            self.assertEqual(a.read_bytes(), b"OLD-A")       # 먼저 바꾼 파일은 되돌림
            self.assertFalse(b.exists())                     # 실패한 파일은 남기지 않음
            self.assertFalse(any(td.glob("*.new")))
            self.assertEqual((td / "백업").exists(), True)

    def test_settings_validation(self):
        import copy
        import store
        s = copy.deepcopy(store.DEFAULT_SETTINGS)
        store.validate_settings(s)                      # 처음 받은 상태(설문 원본 없음)도 저장할 수 있어야 함
        s["sources"] = [{"name": "설문A", "type": "general", "sheet": "", "url": "https://docs.google.com/spreadsheets/d/example/edit"}]
        store.validate_settings(s)
        for key, bad in (("min_session_count", None), ("min_session_ratio", 3), ("today_timestamp_width", -1)):
            t = copy.deepcopy(s)
            t[key] = bad
            with self.assertRaises(core.UserError):
                store.validate_settings(t)
        for bad in ({"deadline_time": "1330"},):
            t = copy.deepcopy(s)
            t["notice"].update(bad)
            with self.assertRaises(core.UserError):
                store.validate_settings(t)
        t = copy.deepcopy(s)
        t["sources"][0]["url"] = "아무 글자"
        with self.assertRaises(core.UserError):
            store.validate_settings(t)

    def test_settings_saved_as_differences_and_survive_moving(self):
        import copy
        import json
        import store
        old = store.DATA_DIR
        with tempfile.TemporaryDirectory() as td:
            store.DATA_DIR = Path(td)
            try:
                s = store.load_settings()
                s["notice"]["email"] = "ta@school.test"
                store.save_settings(s)
                saved = json.loads((Path(td) / "settings.json").read_text(encoding="utf-8"))
                self.assertEqual(saved, {"notice": {"email": "ta@school.test"}})   # 이 PC의 절대 경로는 저장 안 함
                (Path(td) / "settings.json").write_text('\ufeff' + json.dumps({"project_root": "C:\\없는\\경로"}), encoding="utf-8")
                s = store.load_settings()                                          # BOM·옮겨진 폴더도 동작
                self.assertEqual(s["project_root"], store.DEFAULT_SETTINGS["project_root"])
                self.assertTrue(s["_warnings"])
                self.assertEqual(store.rel(s, Path(s["project_root"]) / "날짜별 출결" / "1202.xlsx"), str(Path("날짜별 출결", "1202.xlsx")))
            finally:
                store.DATA_DIR = old

    def test_notice_contact_check(self):
        self.assertIn("비어", core.notice_contact_problem({"email": "", "phone": "", "signature": ""}))
        self.assertIn("예시", core.notice_contact_problem({"email": "ta@example.com", "phone": "010-0000-0000", "signature": "TA 홍길동 드림."}))
        self.assertIsNone(core.notice_contact_problem({"email": "a@b.ac.kr", "phone": "02-1", "signature": "TA 김 드림."}))

    def test_read_marks_imports_direct_and_exceptions(self):
        import openpyxl
        import excel_io
        with tempfile.TemporaryDirectory() as td:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "명단"
            ws["D4"], ws["E4"] = "학번", "이름"
            rows = [(20250001, "ㅇ", None), (20250002, None, "출석예외"), (20250003, None, 20250003), (20250004, "ㅇ", "결석")]
            for i, (sid, p, k) in enumerate(rows, 5):
                ws[f"D{i}"], ws[f"E{i}"], ws[f"P{i}"], ws[f"K{i}"] = sid, f"학생{i}", p, k
            f = Path(td) / "1202.xlsx"
            wb.save(f)
            lay = excel_io.Layout("명단", "today", 4, "D", "E", "K", "P", "R", [], 4, [])
            self.assertEqual(excel_io.read_marks(f, lay), (["20250001", "20250004"], ["20250002"]))

    def test_year_detection_formats(self):
        import openpyxl
        import excel_io
        with tempfile.TemporaryDirectory() as td:
            for text, year in (("2026/09/16 2:33:18 오후 GMT+9", 2026), ("2027. 3. 4 오후 2:00:00", 2027)):
                wb = openpyxl.Workbook()
                wb.active.title = "today"
                wb.active["A4"] = text
                f = Path(td) / f"{year}.xlsx"
                wb.save(f)
                self.assertEqual(excel_io.year_from_content(f, "today"), year)


if __name__ == "__main__":
    unittest.main()
