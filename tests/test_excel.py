"""실제 Microsoft Excel로 파일을 만들고 검증하는 통합 테스트.

설정에 지정된 실제 출결 원본 양식·특강 결과 파일을 '읽기만' 해서 임시 폴더에 복사해 사용한다.
실제 결과 폴더에는 쓰지 않으며, 끝나면 실제 파일·폴더가 그대로인지 확인한다.
명단 인원·시트 이름·특강 파일 구조는 실제 파일에서 읽어 맞추므로 학기가 바뀌어도 그대로 쓸 수 있다.
Excel이나 원본 양식이 없으면 이유를 표시하고 건너뛴다(skipped).
"""
import copy
import ctypes
import hashlib
import math
import re
import shutil
import sys
import tempfile
import unittest
import zipfile
from ctypes import wintypes
from datetime import datetime, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import openpyxl

import engine
import excel_io as xio
import store
from core import ABSENT_MARK, EXCEPTION_MARK, KST, Response, UserError

REAL = store.load_settings()
REAL_TEMPLATE = store.resolve(REAL, REAL["template_path"])
REAL_SPECIAL = store.resolve(REAL, REAL["survey_types"]["special_post"]["special_file"]) \
    if REAL["survey_types"].get("special_post", {}).get("special_file") else Path("__없음__")
MIN_ROSTER = 40
EXCEL_OK = None
EXCEL_WHY = ""


def setUpModule():
    global EXCEL_OK, EXCEL_WHY
    try:
        with xio.Excel():
            EXCEL_OK = True
    except Exception as e:
        EXCEL_OK, EXCEL_WHY = False, str(e)
        print(f"\n[Excel 미검증] Excel을 실행할 수 없어 통합 테스트를 건너뜁니다: {e}")


def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def lock(path, access, share):
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                                wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    h = k32.CreateFileW(str(path), access, share, None, 3, 0x80, None)
    assert h not in (None, wintypes.HANDLE(-1).value), ctypes.get_last_error()
    return lambda: k32.CloseHandle(h)


GENERIC_READ, DELETE = 0x80000000, 0x00010000


def snapshot(d):
    d = Path(d)
    return sorted((p.name, p.stat().st_size, p.stat().st_mtime_ns) for p in d.rglob("*") if p.is_file()) if d.exists() else []


class Base(unittest.TestCase):
    def setUp(self):
        if not EXCEL_OK:
            self.skipTest(f"Excel 미검증: {EXCEL_WHY}")
        if not REAL_TEMPLATE.exists():
            self.skipTest(f"출결 원본 양식이 없어 건너뜀: {REAL_TEMPLATE}")
        self.real_hashes = {p: sha(p) for p in (REAL_TEMPLATE, REAL_SPECIAL) if p.exists()}
        self.real_dirs = {d: snapshot(d) for d in (store.resolve(REAL, REAL[k]) for k in ("attendance_dir", "survey_dir", "notice_dir"))}
        self.tmp = Path(tempfile.mkdtemp(prefix="attendance-test-"))
        (self.tmp / "날짜별 출결").mkdir()
        (self.tmp / "사후설문 결과").mkdir()
        (self.tmp / "날짜별 출결" / REAL_TEMPLATE.name).write_bytes(xio.read_shared(REAL_TEMPLATE))
        self.s = copy.deepcopy(store.DEFAULT_SETTINGS)   # 사용자가 바꾼 절대 경로가 테스트에 섞이지 않게
        self.s["project_root"] = str(self.tmp)
        self.s["template_path"] = f"날짜별 출결/{REAL_TEMPLATE.name}"
        self.s["roster_sheet"], self.s["today_sheet"] = REAL["roster_sheet"], REAL["today_sheet"]
        self.s["notice"].update(email="ta@school.test", phone="02-000-0000", signature="TA 테스트 드림.")
        if REAL_SPECIAL.exists():
            (self.tmp / "사후설문 결과" / REAL_SPECIAL.name).write_bytes(xio.read_shared(REAL_SPECIAL))
            self.s["survey_types"]["special_post"]["special_file"] = f"사후설문 결과/{REAL_SPECIAL.name}"
        self.h = store.History(self.tmp / "history.json")
        layout_copy = self.tmp / "layout.xlsx"
        layout_copy.write_bytes((self.tmp / "날짜별 출결" / REAL_TEMPLATE.name).read_bytes())
        self.layout = xio.inspect_template(layout_copy, self.s["roster_sheet"], self.s["today_sheet"])
        self.st = self.layout.students
        self.n = len(self.st)
        if self.n < MIN_ROSTER:
            self.skipTest(f"명단이 {self.n}명이라 테스트 시나리오(최소 {MIN_ROSTER}명)를 만들 수 없어 건너뜀")
        self.threshold = engine.core.session_threshold(self.s, self.n)
        self.sources = {}

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)
        for p, h in getattr(self, "real_hashes", {}).items():
            self.assertEqual(sha(p), h, f"실제 파일이 바뀌었습니다: {p}")
        for d, snap in getattr(self, "real_dirs", {}).items():
            self.assertEqual(snapshot(d), snap, f"실제 결과 폴더가 바뀌었습니다: {d}")

    def add(self, name, typ, day, students, n_scores, extra=()):
        t0 = datetime.fromisoformat(day).replace(hour=14, minute=40, tzinfo=KST)
        rs = []
        for i, st in enumerate(students):
            t = t0 + timedelta(seconds=7 * i)
            rs.append(Response(name, 2 + i, t, f"{t:%Y. %#m. %#d} 오후 {t.hour - 12}:{t:%M:%S}", st.id_value, st.name,
                               None, [5 - (i % 3)] * n_scores))
        for j, r in enumerate(extra):
            r.row = 2 + len(rs) + j
            rs.append(r)
        src = self.sources.setdefault(name, {"type": typ, "title": name, "timezone": "Asia/Seoul", "sheet": "응답",
                                             "url": "https://docs.google.com/spreadsheets/d/test/edit",
                                             "mapping": {"score_titles": [f"문항{k + 1}" for k in range(n_scores)],
                                                         "excluded": []},
                                             "responses": [], "bad_ts": []})
        base = len(src["responses"])
        for r in rs:
            r.row += base
        src["responses"] += rs
        return rs

    def run_engine(self, **req):
        return engine.process(req, self.s, self.h, lambda s: self.sources, datetime(2026, 12, 2, 18, tzinfo=KST))

    def path(self, *p):
        return self.tmp.joinpath(*p)

    def r_set(self, path):
        ws = openpyxl.load_workbook(path, data_only=True)[self.layout.roster_sheet]
        return {s.id for s in self.st if ws[f"{self.layout.final_col}{s.row}"].value == "최종결석"}

    @property
    def submit_count(self):  # 대부분 제출(약 69%), 나머지는 미제출
        return int(self.n * 0.69)


class GeneralFlow(Base):
    def test_normal_reprocess_exception_and_preservation(self):
        st, n, S = self.st, self.n, self.submit_count
        first = self.layout.today_first_row
        t = datetime(2026, 12, 2, 15, 1, tzinfo=KST)
        tricky = [
            Response("설문2", 0, t, "2026. 12. 2 오후 3:01:00", st[0].id_value, st[0].name, "=1+1", [5] * 6),       # 중복 + 수식 모양
            Response("설문2", 0, t, "2026. 12. 2 오후 3:01:05", f"{st[S].id} ", st[S].name, "'인용", [4] * 6),      # 공백 붙은 학번
            Response("설문2", 0, t, "2026. 12. 2 오후 3:01:09", 29990000, st[S + 1].name, "  앞뒤 공백  ", [3, None, 3, 3, 3, 3]),  # 오타
        ]
        self.add("설문2", "general", "2026-12-02", st[:S], 6, tricky)
        self.add("설문3", "general", "2026-12-02", st[n - 3:n - 1], 6)   # 같은 날 다른 설문 소수 응답(합치지 않음)
        direct = [st[2], st[S + 5], st[S + 6]]
        r = self.run_engine(ids_text=f"{direct[0].id}\n{direct[1].id}, {direct[2].id}\t{direct[1].id}")
        self.assertEqual(r["status"], "done", r)
        self.assertEqual(r["source"]["name"], "설문2")
        self.assertEqual(r["counts"]["direct"], 3)
        expected = {s.id for s in st[S:]} | {st[2].id}
        self.assertEqual({p["id"] for p in r["final"]}, expected)
        self.assertEqual(r["counts"]["responses"], S + 3)
        self.assertEqual(r["counts"]["unique_ids"], S + 2)
        self.assertEqual(len(r["strays"]), 2)
        self.assertTrue(any("중복 입력" in w for w in r["warnings"]))
        self.assertTrue(any("설문을 제출한 학생" in w for w in r["warnings"]))
        self.assertFalse(any("연락처" in w for w in r["warnings"]))

        att, sur = self.path("날짜별 출결", "1202.xlsx"), self.path("날짜별 설문", "1202_.xlsx")
        notice = self.path("결석 공지", "1202_결석공지.txt")
        for p in (att, sur, notice):
            self.assertTrue(p.exists(), p)
        self.assertEqual(r["files"]["attendance"], str(Path("날짜별 출결", "1202.xlsx")))  # 이력·결과는 상대 경로
        wb = openpyxl.load_workbook(att)
        ws = wb[self.layout.roster_sheet]
        marked = {s.id for s in st if ws[f"{self.layout.direct_col}{s.row}"].value == ABSENT_MARK}
        self.assertEqual(marked, {s.id for s in direct})
        self.assertEqual(self.r_set(att), expected)
        today = wb[self.layout.today_sheet]
        self.assertEqual(today["A1"].value, "=COUNTA(A4:A1048576)")
        self.assertEqual(today["I1"].value, "=AVERAGE(B4:G1048576)")
        row_formula, row_space, row_typo = first + S, first + S + 1, first + S + 2
        self.assertEqual(today[f"J{row_formula}"].value, "=1+1")           # 문자열 그대로(수식 실행 안 함)
        self.assertNotEqual(today[f"J{row_formula}"].data_type, "f")
        self.assertEqual(today[f"J{row_space}"].value, "'인용")
        self.assertEqual(today[f"H{row_space}"].value, f"{st[S].id} ")     # 학번 오타·공백 보존
        self.assertEqual(today[f"H{row_typo}"].value, 29990000)
        self.assertEqual(today[f"J{row_typo}"].value, "  앞뒤 공백  ")
        self.assertIsNone(today[f"A{row_typo + 1}"].value)
        sb = openpyxl.load_workbook(sur)
        self.assertEqual(sb.sheetnames, [self.layout.today_sheet])
        self.assertEqual([[c.value for c in row] for row in sb[self.layout.today_sheet].iter_rows(max_col=10)],
                         [[c.value for c in row] for row in today.iter_rows(max_col=10, max_row=sb[self.layout.today_sheet].max_row)])
        lines = notice.read_text(encoding="utf-8-sig").split("\n\n")[1].split("\n")
        self.assertEqual(len(lines), len(expected))
        self.assertEqual(lines, sorted(lines, key=lambda x: (x.split(" ", 1)[1], x.split(" ")[0])))
        # 수식 보존: 모든 시트의 수식이 원본과 같다(이번 처리에는 예외 없음)
        tpl = openpyxl.load_workbook(self.path("날짜별 출결", REAL_TEMPLATE.name))
        for name in tpl.sheetnames:
            f1 = {c.coordinate: c.value for row in tpl[name].iter_rows() for c in row if c.data_type == "f"}
            f2 = {c.coordinate: c.value for row in wb[name].iter_rows() for c in row if c.data_type == "f"}
            self.assertEqual(f1, f2, name)

        # 같은 날짜 재처리: 확인 요청 → 추가(merge) → 백업 생성
        before = sha(att)
        r2 = self.run_engine(ids_text=st[S + 7].id)
        self.assertEqual(r2["status"], "confirm_reprocess")
        self.assertEqual(sha(att), before)
        r2 = self.run_engine(ids_text=st[S + 7].id, confirm_reprocess=True, reprocess_mode="merge")
        self.assertEqual(r2["status"], "done", r2)
        self.assertEqual(r2["counts"]["direct"], 4)
        self.assertEqual(len(r2["backups"]), 3)
        self.assertTrue(all(store.resolve(self.s, b).exists() for b in r2["backups"]))
        self.assertEqual(sha(store.resolve(self.s, r2["backups"][0])), before)

        # 출석 정정(추가 결석자 1명) → 이 수업에만 예외
        target = st[S + 10]
        r3 = engine.set_exceptions({"date": "2026-12-02", "ids": [target.id], "action": "add", "note": "테스트"},
                                   self.s, self.h, lambda s: self.sources, datetime(2026, 12, 2, 19, tzinfo=KST))
        self.assertEqual(r3["status"], "done", r3)
        self.assertNotIn(target.id, {p["id"] for p in r3["final"]})
        self.assertIn(target.id, {e["id"] for e in r3["exceptions"]})
        ws = openpyxl.load_workbook(att)[self.layout.roster_sheet]
        tws = tpl[self.layout.roster_sheet]
        k, p, rc = self.layout.qr_col, self.layout.direct_col, self.layout.final_col
        self.assertEqual(ws[f"{k}{target.row}"].value, EXCEPTION_MARK)
        self.assertEqual(ws[f"{rc}{target.row}"].value, tws[f"{rc}{target.row}"].value)   # R열 수식은 원본 그대로

        # 다른 수업일에는 예외가 적용되지 않음
        self.add("설문1", "general", "2026-12-16", st[:max(int(n * 0.52), self.threshold)], 6)
        r4 = engine.process({"no_absent": True}, self.s, self.h, lambda s: self.sources, datetime(2026, 12, 16, 18, tzinfo=KST))
        self.assertEqual(r4["status"], "done", r4)
        self.assertEqual(r4["date"], "2026-12-16")
        self.assertIn(target.id, {p["id"] for p in r4["final"]})
        self.assertEqual(r4["counts"]["direct"], 0)
        ws = openpyxl.load_workbook(self.path("날짜별 출결", "1216.xlsx"))[self.layout.roster_sheet]
        self.assertEqual(ws[f"{k}{target.row}"].value, tws[f"{k}{target.row}"].value)    # 다른 수업은 K열 수식 그대로
        self.assertFalse(any(ws[f"{p}{s.row}"].value for s in st))   # 이전 수업 P 표시가 남지 않음

        # 이력을 잃어도 결과 파일 K열의 '출석예외'에서 정정 기록을 되살린다(인수인계 대비)
        h2 = store.History(self.tmp / "history2.json")
        store.seed_history(self.s, h2, self.layout, self.s["today_sheet"])
        self.assertIn(target.id, h2.exception_ids("2026-12-02"))
        self.assertEqual(set(h2.sessions["2026-12-02"]["direct_absent_ids"]), {s.id for s in direct} | {st[S + 7].id})


class InputErrors(Base):
    def test_invalid_and_unknown_ids_stop_without_files(self):
        st = self.st
        self.add("설문2", "general", "2026-12-02", st[:self.submit_count], 6)
        r = self.run_engine(ids_text=f"{st[0].id} 2025 99999999 {st[1].id}{st[2].id}")
        self.assertEqual(r["status"], "input_error")
        self.assertEqual(len(r["items"]), 3)
        self.assertFalse(self.path("날짜별 출결", "1202.xlsx").exists())
        r = self.run_engine(ids_text="   ")
        self.assertEqual(r["status"], "input_error")       # 빈 입력 ≠ 결석자 없음

    def test_ambiguous_surveys_ask(self):
        half = self.n // 2
        self.add("설문1", "general", "2026-12-02", self.st[:half], 6)
        self.add("설문2", "general", "2026-12-02", self.st[half:], 6)
        r = self.run_engine(no_absent=True)
        self.assertEqual(r["status"], "ambiguous")
        self.assertFalse(self.path("날짜별 출결", "1202.xlsx").exists())

    def test_source_read_failure_is_not_zero_responses(self):
        def broken(s):
            raise UserError("설문 원본 '설문2'을(를) 읽지 못했습니다.")
        r = engine.process({"no_absent": True}, self.s, self.h, broken)
        self.assertEqual(r["status"], "error")
        self.assertFalse(self.path("날짜별 출결").joinpath("1202.xlsx").exists())

    def test_missing_contact_is_warned(self):
        self.s["notice"].update(email="", phone="", signature="")
        self.add("설문2", "general", "2026-12-02", self.st[:self.submit_count], 6)
        r = self.run_engine(no_absent=True)
        self.assertEqual(r["status"], "done", r)
        self.assertIn("연락처", r["warnings"][0])


class SpecialFlow(Base):
    def setUp(self):
        super().setUp()
        if not REAL_SPECIAL.exists():
            self.skipTest(f"특강 사후설문 결과 파일이 없어 건너뜀: {REAL_SPECIAL}")
        self.sl = xio.inspect_special(self.path("사후설문 결과", REAL_SPECIAL.name),
                                      self.s["survey_types"]["special_post"]["score_count"])
        self.cap = self.sl.capacity_end - self.sl.header_row   # 집계 수식이 덮는 응답 칸 수
        self.m = min(self.cap - 4, self.n - 20)
        if self.m < self.threshold:
            self.skipTest(f"특강 파일 응답 칸({self.cap})이 명단 기준({self.threshold}건)보다 작아 건너뜀")

    def test_special_questions_and_capacity(self):
        st, n, m, q = self.st, self.n, self.m, self.s["survey_types"]["special_post"]["score_count"]
        scores = (list(range(1, 6)) * 4)[:q - 1] + [None]
        extra = [Response("사후", 0, datetime(2026, 12, 9, 14, 50, tzinfo=KST), "2026. 12. 9 오후 2:50:00",
                          st[0].id_value, " " + st[0].name, " 좋았어요 ", scores)]
        self.add("사후", "special_post", "2026-12-09", st[:m], q, extra)
        self.add("설문3", "general", "2026-12-09", st[n - 6:n - 4], 6)
        self.h.ensure()
        exc, absent_check, direct = st[n - 16], st[n - 11], st[m + 1]
        self.h.set_exception("2026-12-09", exc.id, True, "테스트 예외")
        r = engine.process({"ids_text": direct.id}, self.s, self.h, lambda s: self.sources,
                           datetime(2026, 12, 9, 18, tzinfo=KST))
        self.assertEqual(r["status"], "done", r)
        self.assertEqual(r["mode"], "special_post")
        self.assertNotIn("survey", r["files"])                   # 일반 MMDD_.xlsx 만들지 않음
        self.assertFalse(self.path("날짜별 설문").exists())
        att = self.path("날짜별 출결", "1209.xlsx")
        wb = openpyxl.load_workbook(att)
        self.assertFalse(any(c.value is not None for row in wb[self.layout.today_sheet].iter_rows(min_row=self.layout.today_first_row) for c in row[:10]))
        ws = wb[self.layout.roster_sheet]
        k = self.layout.qr_col
        self.assertEqual(ws[f"{k}{st[0].row}"].value, st[0].id_value)
        self.assertEqual(ws[f"{k}{exc.row}"].value, EXCEPTION_MARK)
        self.assertEqual(ws[f"{k}{absent_check.row}"].value, "결석")
        expected = {s.id for s in st[m:]} - {exc.id}
        self.assertEqual(self.r_set(att), expected)               # today가 비어도 전원 결석이 아님
        self.assertEqual(len(r["survey"]["stats"]["questions"]), q)
        self.assertEqual(r["survey"]["stats"]["questions"][q - 1]["blank"], 1)

        post_path = self.path("사후설문 결과", REAL_SPECIAL.name)
        first = self.sl.header_row + 1
        post = openpyxl.load_workbook(post_path)[self.sl.sheet]
        self.assertEqual(post.cell(first, 3).value, st[0].name)
        self.assertEqual(post.cell(first + m, 3).value, " " + st[0].name)   # 앞 공백 보존
        self.assertEqual(post.cell(first + m, self.sl.width).value, " 좋았어요 ")
        self.assertEqual([post.cell(first + m, c).value for c in range(4, 4 + q)], scores)
        self.assertIsNone(post.cell(first + m + 1, 1).value)
        with zipfile.ZipFile(post_path) as z:
            self.assertEqual(sum(1 for x in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", x)), self.sl.chart_count)
        self.assertEqual(len(r["backups"]), 1)                    # 기존 사후설문 파일 백업

        # 응답 칸 초과 → 행 삽입으로 집계 범위 확장(엔진의 검증이 수식·차트 보존을 확인)
        more = self.cap - (m + 1) + 7
        self.add("사후", "special_post", "2026-12-09", [st[(m + i) % n] for i in range(more)], q)
        r = engine.process({"ids_text": direct.id, "confirm_reprocess": True}, self.s, self.h,
                           lambda s: self.sources, datetime(2026, 12, 9, 19, tzinfo=KST))
        self.assertEqual(r["status"], "done", r)
        self.assertTrue(any("7행을 추가" in w for w in r["warnings"]), r["warnings"])
        post = openpyxl.load_workbook(post_path)[self.sl.sheet]
        self.assertEqual(post.cell(first + self.cap + 6, 3).value, st[(m + more - 1) % n].name)
        if self.sl.from_formulas:
            end = self.sl.capacity_end
            refs = [c.value for row in post.iter_rows() for c in row if c.data_type == "f"]
            self.assertTrue(any(f"{end + 7}" in f for f in refs))
            self.assertFalse(any(re.search(r"\$?[A-Z]+\$?%d\b" % end, f) and f"{end + 7}" not in f for f in refs if ":" in f))


class SpecialHeaderOnly(Base):
    def test_header_only_result_file_keeps_header(self):
        f = self.tmp / "header_only.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "새 특강 사후설문"
        for c, h in enumerate(["타임스탬프", "학번", "이름", *[f"{i}번" for i in range(1, 18)], "추가의견"], 1):
            ws.cell(3, c, h)
        wb.save(f)
        sl = xio.inspect_special(f, 17)
        self.assertFalse(sl.from_formulas)
        rows = [[f"2026. 12. 9 오후 2:4{i}:00", s.id_value, s.name, *[5] * 17, None] for i, s in enumerate(self.st[:5])]
        out = self.tmp / "out.xlsx"
        with xio.Excel() as xl:
            info = xio.build_special(xl, f, out, sl, rows)
        self.assertEqual(info["inserted_rows"], 0)
        self.assertEqual(xio.verify_special(f, out, sl, rows, 0), [])
        ws = openpyxl.load_workbook(out).active
        self.assertEqual(ws["A3"].value, "타임스탬프")
        self.assertEqual(ws["C4"].value, self.st[0].name)


class FilesAndLocks(Base):
    def test_locked_output_keeps_old_file(self):
        self.add("설문2", "general", "2026-12-02", self.st[:self.submit_count], 6)
        self.assertEqual(self.run_engine(no_absent=True)["status"], "done")
        att = self.path("날짜별 출결", "1202.xlsx")
        before = sha(att)
        release = lock(att, GENERIC_READ, 0x1)  # Excel처럼 쓰기 공유 거부
        try:
            r = self.run_engine(no_absent=True, confirm_reprocess=True)
        finally:
            release()
        self.assertEqual(r["status"], "error")
        self.assertIn("닫은 뒤", r["message"])
        self.assertEqual(sha(att), before)

    def test_template_locked_uses_shared_read_or_asks_to_close(self):
        tpl = self.path("날짜별 출결", REAL_TEMPLATE.name)
        release = lock(tpl, GENERIC_READ | DELETE, 0x7)  # 일반 읽기는 실패, 공유 읽기는 가능
        try:
            with self.assertRaises(PermissionError):
                tpl.read_bytes()
            self.assertEqual(xio.read_shared(tpl)[:2], b"PK")
        finally:
            release()
        release = lock(tpl, GENERIC_READ, 0x0)           # 완전 잠금 → 닫아 달라고 안내
        try:
            self.add("설문2", "general", "2026-12-02", self.st[:self.submit_count], 6)
            r = self.run_engine(no_absent=True)
            self.assertEqual(r["status"], "error")
            self.assertIn("닫은 뒤", r["message"])
        finally:
            release()

    def test_excel_detects_repair_needed(self):
        self.add("설문2", "general", "2026-12-02", self.st[:self.submit_count], 6)
        r = self.run_engine(no_absent=True)
        self.assertEqual(r["status"], "done", r)
        good = self.path("날짜별 설문", "1202_.xlsx")
        self.assertEqual(xio.namespace_problems(good), [])
        bad = self.tmp / "bad.xlsx"
        with zipfile.ZipFile(good) as zin, zipfile.ZipFile(bad, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "xl/worksheets/sheet1.xml":
                    data = re.sub(rb'\sxmlns:x14ac="[^"]*"', b"", data)
                zout.writestr(item, data)
        self.assertTrue(any("x14ac" in p for p in xio.namespace_problems(bad)))
        with self.assertRaises(UserError):
            xio.excel_reopen_check([bad])


if __name__ == "__main__":
    unittest.main()
