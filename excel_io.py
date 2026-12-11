"""엑셀 파일 처리.

- 쓰기·재계산·저장은 Microsoft Excel(COM)이 직접 한다 → 서식·수식·차트·인쇄 설정을 Excel이 그대로 보존.
- 검증은 openpyxl로 저장된 파일을 독립적으로 다시 읽어 비교한다.
- 'Excel에서 복구 경고 없이 열림'은 새 Excel 인스턴스에서 일반 모드(복구 안 함)로 열어 확인한다.
"""
from __future__ import annotations

import ctypes
import os
import re
import time
import zipfile
from ctypes import wintypes
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

from core import ABSENT_MARK, EXCEPTION_MARK, FINAL_ABSENT, QR_ABSENT, Student, UserError, excel_equal

XL_WORKBOOK = 51          # xlOpenXMLWorkbook
XL_NORMAL_LOAD = 0        # xlNormalLoad: 복구가 필요하면 열기 자체가 실패한다
FORMULA_START = ("=", "+", "-", "@", "'")


# ---------------------------------------------------------------- 잠긴 파일 읽기
class FileLockedError(UserError):
    pass


def read_shared(path: Path) -> bytes:
    """원본을 바꾸지 않고 읽는다. 일반 읽기가 막히면 공유 읽기(FILE_SHARE_READ|WRITE|DELETE)를 시도."""
    try:
        return Path(path).read_bytes()
    except PermissionError:
        pass
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                                wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    handle = k32.CreateFileW(str(path), 0x80000000, 0x7, None, 3, 0x80, None)  # GENERIC_READ, share all, OPEN_EXISTING
    if handle in (None, wintypes.HANDLE(-1).value):
        raise FileLockedError(f"'{Path(path).name}' 파일을 다른 프로그램이 잠그고 있어 읽을 수 없습니다. "
                              f"Excel 등에서 이 파일을 닫은 뒤 다시 실행해 주세요.")
    import msvcrt
    fd = msvcrt.open_osfhandle(handle, os.O_RDONLY | os.O_BINARY)
    with os.fdopen(fd, "rb") as f:
        return f.read()


def ensure_writable(path: Path):
    """기존 결과 파일이 Excel 등에 열려 있으면 덮어쓰기 전에 중단한다(강제 종료하지 않음)."""
    if not path.exists():
        return
    try:
        with open(path, "r+b"):
            pass
    except PermissionError:
        raise FileLockedError(f"'{path.name}' 파일이 열려 있거나 잠겨 있어 업데이트할 수 없습니다. "
                              f"Excel에서 파일을 닫은 뒤 다시 실행해 주세요. (기존 파일은 그대로 보존했습니다)")


# ---------------------------------------------------------------- 양식 구조 확인
@dataclass
class Layout:
    roster_sheet: str
    today_sheet: str
    header_row: int
    id_col: str
    name_col: str
    qr_col: str        # K: 제출 여부(=IFERROR(I,"결석"))
    direct_col: str    # P: 직접 결석 ㅇ
    final_col: str     # R: 최종결석
    students: list[Student]
    today_first_row: int
    sheetnames: list[str]
    baseline_errors: set = field(default_factory=set)

    @property
    def first_row(self):
        return min(s.row for s in self.students)

    @property
    def last_row(self):
        return max(s.row for s in self.students)


def _is_id(v):
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)) and float(v).is_integer():
        return 10_000_000 <= int(v) <= 99_999_999
    return isinstance(v, str) and re.fullmatch(r"\d{8}", v.strip()) is not None


def inspect_template(path: Path, roster_sheet: str, today_sheet: str) -> Layout:
    wb = openpyxl.load_workbook(path)
    for name in (roster_sheet, today_sheet):
        if name not in wb.sheetnames:
            raise UserError(f"양식에 '{name}' 시트가 없습니다. 시트 목록: {', '.join(wb.sheetnames)}")
    ws = wb[roster_sheet]
    header = None
    for r in range(1, 16):
        for c in ws[r]:
            if str(c.value or "").strip() == "학번" and str(ws.cell(r, c.column + 1).value or "").strip() == "이름":
                header = (r, c.column)
                break
        if header:
            break
    if not header:
        raise UserError(f"'{roster_sheet}' 시트에서 '학번'·'이름' 헤더를 찾지 못했습니다.")
    hrow, idc = header
    id_col, name_col = openpyxl.utils.get_column_letter(idc), openpyxl.utils.get_column_letter(idc + 1)
    final_hits = [c.column_letter for c in ws[hrow] if str(c.value or "").strip() == FINAL_ABSENT]
    if len(final_hits) != 1:
        raise UserError(f"'{roster_sheet}' {hrow}행에서 '{FINAL_ABSENT}' 헤더를 하나로 찾지 못했습니다.")
    final_col = final_hits[0]

    students = []
    for r in range(hrow + 1, ws.max_row + 1):
        v, n = ws[f"{id_col}{r}"].value, ws[f"{name_col}{r}"].value
        if _is_id(v) and isinstance(n, str) and n.strip():
            sid = str(int(v)) if isinstance(v, (int, float)) else v.strip()
            students.append(Student(r, sid, v, n))
    if not students:
        raise UserError("수강생 행을 찾지 못했습니다.")

    # 판정 수식 구조 확인 — 예상과 다르면 추정하지 않고 중단
    qr_col = direct_col = lookup_col = None
    for s in students:
        r = s.row
        f = str(ws[f"{final_col}{r}"].value or "")
        m = re.fullmatch(r'=IF\(OR\(([A-Z]+)%d="%s",\s*([A-Z]+)%d="%s"\),\s*"%s",\s*""\)' % (r, QR_ABSENT, r, ABSENT_MARK, FINAL_ABSENT), f)
        if not m:
            raise UserError(f"{final_col}{r} 최종결석 수식이 예상과 다릅니다: {f}")
        if (qr_col, direct_col) not in ((None, None), (m[1], m[2])):
            raise UserError(f"{final_col}{r} 수식이 다른 행과 다른 열을 참조합니다.")
        qr_col, direct_col = m[1], m[2]
        k = str(ws[f"{qr_col}{r}"].value or "")
        m2 = re.fullmatch(r'=IFERROR\(([A-Z]+)%d,"%s"\)' % (r, QR_ABSENT), k)
        if not m2:
            raise UserError(f"{qr_col}{r} 제출 판정 수식이 예상과 다릅니다: {k}")
        lookup_col = m2[1]
        lk = str(ws[f"{lookup_col}{r}"].value or "")
        if not re.fullmatch(r"=VLOOKUP\(%s%d,'?%s'?!\$H:\$H,1,(FALSE|0)?\)" % (id_col, r, re.escape(today_sheet)), lk):
            raise UserError(f"{lookup_col}{r} 학번 확인 수식이 '{today_sheet}' H열을 참조하지 않습니다: {lk}")

    dup = {s.id for s in students if sum(t.id == s.id for t in students) > 1}
    if dup:
        raise UserError(f"수강생 명단에 중복 학번이 있습니다: {', '.join(sorted(dup))}")

    t = wb[today_sheet]
    trow = None
    for r in range(1, 11):
        heads = [str(t.cell(r, c).value or "").strip() for c in range(1, 11)]
        if heads[0] == "타임스탬프" and heads[7] == "학번" and heads[8] == "이름":
            trow = r
            break
    if trow is None:
        raise UserError(f"'{today_sheet}' 시트에서 A=타임스탬프, H=학번, I=이름 헤더 행을 찾지 못했습니다.")

    values = openpyxl.load_workbook(path, data_only=True)
    baseline = {(w.title, c.coordinate) for w in values for row in w.iter_rows() for c in row if c.data_type == "e"}
    return Layout(roster_sheet, today_sheet, hrow, id_col, name_col, qr_col, direct_col, final_col, students,
                  trow + 1, wb.sheetnames, baseline)


@dataclass
class SpecialLayout:
    sheet: str
    header_row: int
    width: int            # 타임스탬프+학번+이름+문항+의견
    capacity_end: int     # 집계 수식이 참조하는 마지막 응답 행
    chart_count: int
    from_formulas: bool = True   # capacity_end가 실제 집계 수식 범위에서 나왔는지
    baseline_errors: set = field(default_factory=set)


def inspect_special(path: Path, score_count: int, sheet: str = "") -> SpecialLayout:
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    hrow = next((r for r in range(1, 11) if str(ws.cell(r, 1).value or "").strip() == "타임스탬프"), None)
    if hrow is None:
        raise UserError(f"사후설문 파일 '{ws.title}' 시트에서 '타임스탬프' 헤더를 찾지 못했습니다.")
    heads = [str(ws.cell(hrow, c).value or "").strip() for c in range(1, score_count + 5)]
    if heads[1] != "학번" or heads[2] != "이름" or "의견" not in heads[3 + score_count]:
        raise UserError(f"사후설문 파일 헤더가 '타임스탬프, 학번, 이름, {score_count}문항, 추가의견' 구조가 아닙니다: {heads}")
    first = hrow + 1
    ends = []
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                for m in re.finditer(r"\$?[A-Z]{1,3}\$?(\d+):\$?[A-Z]{1,3}\$?(\d+)", c.value):
                    if int(m[1]) == first and int(m[2]) < 1_000_000:
                        ends.append(int(m[2]))
    with zipfile.ZipFile(path) as z:
        charts = sum(1 for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n))
    values = openpyxl.load_workbook(path, data_only=True)
    baseline = {(w.title, c.coordinate) for w in values for row in w.iter_rows() for c in row if c.data_type == "e"}
    return SpecialLayout(ws.title, hrow, 3 + score_count + 1, max(ends) if ends else max(ws.max_row, hrow), charts,
                         bool(ends), baseline)


# ---------------------------------------------------------------- Excel COM
EXCEL_BUSY = (-2147418111, -2147417846)  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER: Excel이 잠시 바쁨


def is_busy(e: Exception) -> bool:
    return bool(getattr(e, "args", None)) and e.args[0] in EXCEL_BUSY


def com_retry(fn, seconds: float = 30):
    """Excel이 시작·파일 열기 중이라 호출을 거부하면 잠시 후 다시 시도한다."""
    deadline = time.monotonic() + seconds
    while True:
        try:
            return fn()
        except Exception as e:
            if not is_busy(e) or time.monotonic() > deadline:
                raise
            time.sleep(0.25)


class Excel:
    """사용자가 열어 둔 Excel과 분리된 새 인스턴스. 끝나면 이 인스턴스만 종료한다."""

    def __enter__(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        try:
            self.app = win32com.client.DispatchEx("Excel.Application")
        except Exception as e:
            pythoncom.CoUninitialize()
            raise UserError("Microsoft Excel을 실행할 수 없습니다. 이 프로그램은 Excel이 설치된 Windows에서 동작합니다. "
                            f"(Excel 미검증) {e}")
        for prop in ("Visible", "DisplayAlerts", "ScreenUpdating", "EnableEvents", "AskToUpdateLinks"):
            com_retry(lambda: setattr(self.app, prop, False))
        self.mine = set()    # 이 인스턴스에서 우리가 연 파일만 닫는다
        self.handle = None   # 우리가 띄운 프로세스의 핸들(시작 시점에 확보 → PID 재사용 문제 없음)
        try:
            import win32api
            import win32con
            import win32process
            pid = win32process.GetWindowThreadProcessId(self.app.Hwnd)[1]
            self.handle = win32api.OpenProcess(win32con.SYNCHRONIZE | win32con.PROCESS_TERMINATE, False, pid)
        except Exception:
            pass
        return self

    def open(self, path: Path):
        try:
            wb = com_retry(lambda: self.app.Workbooks.Open(str(path), 0, False, None, None, None, True, None, None,
                                                           False, False, None, False, False, XL_NORMAL_LOAD))
        except Exception as e:
            if is_busy(e):
                raise
            raise UserError(f"Excel이 '{Path(path).name}' 파일을 복구 없이 열지 못했습니다(복구 경고 가능성). {e}")
        self.mine.add(com_retry(lambda: wb.FullName).lower())
        return wb

    def __exit__(self, *exc):
        import pythoncom
        others = 0
        try:
            for wb in list(self.app.Workbooks):
                if wb.FullName.lower() in self.mine or not wb.Path:  # 우리가 연 파일·저장 안 된 새 문서
                    wb.Close(False)
                else:
                    others += 1
        except Exception:
            pass
        if others:  # 사용자가 연 파일이 이 인스턴스로 들어왔으면 닫지 않고 화면에 넘겨준다
            try:
                self.app.ScreenUpdating = True
                self.app.EnableEvents = True
                self.app.DisplayAlerts = True
                self.app.Visible = True
            except Exception:
                pass
        else:
            try:
                self.app.Quit()
            except Exception:
                pass
        self.app = None
        pythoncom.CoUninitialize()
        if self.handle:
            try:
                import win32api
                import win32event
                if not others and win32event.WaitForSingleObject(self.handle, 15000) != win32event.WAIT_OBJECT_0:
                    win32api.TerminateProcess(self.handle, 1)  # 우리가 띄운 인스턴스만
                win32api.CloseHandle(self.handle)
            except Exception:
                pass


def _same(expected, actual) -> bool:
    if expected is None or expected == "":
        return actual is None or actual == ""
    if isinstance(expected, bool) or isinstance(actual, bool):
        return type(expected) is type(actual) and expected == actual
    if isinstance(expected, (int, float)):
        return isinstance(actual, (int, float)) and float(expected) == float(actual)
    if isinstance(expected, str):
        return isinstance(actual, str) and actual == expected
    return type(expected) is type(actual) and expected == actual  # 날짜 등


def _rows_value(rng):
    v = rng.Value
    if not isinstance(v, tuple):
        return ((v,),)
    return v


def write_block(ws, top: int, left: int, rows: list[list]):
    """값을 '값'으로 쓴다. 수식처럼 시작하는 문자열은 접두 작은따옴표로 텍스트 고정,
    Excel이 숫자·날짜 등으로 바꾼 문자열은 다시 텍스트로 쓴다. 최종적으로 모든 셀을 되읽어 확인."""
    if not rows:
        return
    width = max(len(r) for r in rows)
    rows = [list(r) + [None] * (width - len(r)) for r in rows]
    prep = [tuple(("'" + v) if isinstance(v, str) and v[:1] in FORMULA_START else v for v in r) for r in rows]
    rng = ws.Range(ws.Cells(top, left), ws.Cells(top + len(rows) - 1, left + width - 1))
    rng.Value = tuple(prep)
    back = _rows_value(rng)
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            if not _same(v, back[i][j]):
                if not isinstance(v, str):
                    raise UserError(f"엑셀 쓰기 확인 실패: {ws.Name}!R{top + i}C{left + j} 값 {v!r} → {back[i][j]!r}")
                ws.Cells(top + i, left + j).Value = "'" + v
    back = _rows_value(rng)
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            cell = ws.Cells(top + i, left + j)
            if not _same(v, back[i][j]) or cell.HasFormula:
                raise UserError(f"엑셀 쓰기 확인 실패: {ws.Name}!R{top + i}C{left + j} 값 {v!r} → {back[i][j]!r}")


def _clear_from(ws, first_row: int, last_col: str):
    used = ws.UsedRange
    last = max(used.Row + used.Rows.Count - 1, first_row)
    ws.Range(f"A{first_row}:{last_col}{last}").ClearContents()


def build_attendance(xl: Excel, src: Path, dst: Path, layout: Layout, direct_rows: set, today_rows: list[list],
                     k_values: dict, ts_col_width: float | None):
    wb = xl.open(src)
    ws = wb.Worksheets(layout.roster_sheet)
    rows = [s.row for s in layout.students]
    current = _rows_value(ws.Range(f"{layout.direct_col}{layout.first_row}:{layout.direct_col}{layout.last_row}"))
    for r in rows:  # 학생 영역 P열만: 이전 표시 지우고 이번 입력만
        cell = ws.Range(f"{layout.direct_col}{r}")
        if r in direct_rows:
            cell.Value = ABSENT_MARK
        elif current[r - layout.first_row][0] is not None:
            cell.ClearContents()
    for r, v in k_values.items():
        ws.Range(f"{layout.qr_col}{r}").Value = v
    t = wb.Worksheets(layout.today_sheet)
    _clear_from(t, layout.today_first_row, "J")
    write_block(t, layout.today_first_row, 1, today_rows)
    if ts_col_width and today_rows:
        t.Columns("A").ColumnWidth = ts_col_width
    xl.app.CalculateFull()
    p_back = {r: ws.Range(f"{layout.direct_col}{r}").Value for r in rows}
    bad = [r for r in rows if (p_back[r] == ABSENT_MARK) != (r in direct_rows) or (p_back[r] not in (None, ABSENT_MARK))]
    if bad:
        raise UserError(f"P열 쓰기 확인 실패(행 {bad[:5]})")
    wb.SaveAs(str(dst), XL_WORKBOOK)
    wb.Close(False)


def export_today_only(xl: Excel, attendance: Path, today_sheet: str, dst: Path):
    wb = xl.open(attendance)
    wb.Worksheets(today_sheet).Copy()  # 인수 없이 복사 → 이 시트만 있는 새 통합 문서(활성 문서)
    nb = xl.app.ActiveWorkbook
    if nb.FullName == wb.FullName or nb.Path or nb.Worksheets.Count != 1 or nb.Worksheets(1).Name != today_sheet:
        raise UserError("today 시트를 새 통합 문서로 복사하지 못했습니다.")
    nb.SaveAs(str(dst), XL_WORKBOOK)
    xl.mine.add(nb.FullName.lower())
    nb.Close(False)
    wb.Close(False)


def build_special(xl: Excel, src: Path, dst: Path, sl: SpecialLayout, rows: list[list]):
    wb = xl.open(src)
    ws = wb.Worksheets(sl.sheet)
    first = sl.header_row + 1
    end = sl.capacity_end
    need = first + len(rows) - 1
    inserted = 0
    if need > end and sl.from_formulas and end >= first:
        # 집계 범위 안쪽(마지막 응답 행)에 행을 넣으면 Excel이 수식 범위를 함께 늘린다
        inserted = need - end
        ws.Rows(f"{end}:{end + inserted - 1}").Insert()
    end = max(end, need, first)
    last_col = openpyxl.utils.get_column_letter(sl.width)
    ws.Range(f"A{first}:{last_col}{end}").ClearContents()
    write_block(ws, first, 1, rows)
    xl.app.CalculateFull()
    wb.SaveAs(str(dst), XL_WORKBOOK)
    wb.Close(False)
    return {"inserted_rows": inserted, "capacity_end": end}


def excel_reopen_check(paths: list[Path]) -> dict:
    """새 Excel 인스턴스에서 복구 없이 열고, 전체 재계산 후 저장한다."""
    result = {}
    with Excel() as xl:
        for p in paths:
            wb = xl.open(p)
            xl.app.CalculateFull()
            wb.Save()
            wb.Close(False)
            result[str(p)] = "ok"
    return result


# ---------------------------------------------------------------- openpyxl 검증
class F(str):
    """수식 셀. '='로 시작하는 텍스트 셀과 구분하기 위해 openpyxl의 셀 형식(data_type 'f')으로 판단."""


def _cell_value(c):
    if c.data_type == "f":
        return F(getattr(c.value, "text", c.value))  # ArrayFormula 포함
    return c.value


def _cells(path, data_only=False):
    wb = openpyxl.load_workbook(path, data_only=data_only)
    out = {}
    for ws in wb:
        out[ws.title] = {c.coordinate: _cell_value(c) for row in ws.iter_rows() for c in row if c.value is not None}
    return wb, out


def _formula(v):
    return str(v) if isinstance(v, F) else None


def namespace_problems(path: Path) -> list[str]:
    """mc:Ignorable, mc:Choice/@Requires 의 접두사가 모두 선언되어 있는지."""
    problems = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not name.endswith((".xml", ".rels")):
                continue
            text = z.read(name).decode("utf-8", "replace")
            declared = set(re.findall(r'xmlns:([A-Za-z0-9_.-]+)=', text))
            for attr in re.findall(r'(?:Ignorable|Requires)="([^"]*)"', text):
                for prefix in attr.split():
                    if prefix not in declared:
                        problems.append(f"{name}: 선언되지 않은 접두사 {prefix}")
    return problems


def error_cells(path: Path, baseline: set | None = None) -> dict:
    """새 수식 오류와 기존 오류를 구분한다. VLOOKUP의 #N/A(미제출·미배정)는 설계상 정상."""
    formulas = openpyxl.load_workbook(path)
    values = openpyxl.load_workbook(path, data_only=True)
    pre, expected, new = [], [], []
    baseline = baseline or set()
    for ws in values:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type != "e":
                    continue
                key = (ws.title, c.coordinate)
                f = _formula(_cell_value(formulas[ws.title][c.coordinate])) or ""
                if c.value == "#N/A" and f.upper().startswith("=VLOOKUP("):
                    expected.append(f"{ws.title}!{c.coordinate}")
                elif key in baseline:
                    pre.append(f"{ws.title}!{c.coordinate} {c.value}")
                else:
                    new.append(f"{ws.title}!{c.coordinate} {c.value} {f}")
    return {"pre_existing": pre, "lookup_no_match": len(expected), "new": new}


def verify_attendance(template: Path, out: Path, layout: Layout, direct_rows: set, today_rows: list[list],
                      k_values: dict, expected_final: set, ts_col_width) -> tuple[list[str], dict]:
    problems = []
    twb, tcells = _cells(template)
    owb, ocells = _cells(out)
    _, ovals = _cells(out, data_only=True)
    if owb.sheetnames != twb.sheetnames:
        problems.append(f"시트 구성이 바뀜: {owb.sheetnames}")
        return problems, {}
    roster, today = layout.roster_sheet, layout.today_sheet
    student_rows = {s.row for s in layout.students}
    allowed = {(roster, f"{layout.direct_col}{r}") for r in student_rows}
    allowed |= {(roster, f"{layout.qr_col}{r}") for r in k_values}
    for name in twb.sheetnames:
        for coord in set(tcells[name]) | set(ocells[name]):
            if (name, coord) in allowed:
                continue
            if name == today:
                row = openpyxl.utils.cell.coordinate_from_string(coord)[1]
                col = openpyxl.utils.cell.column_index_from_string(openpyxl.utils.cell.coordinate_from_string(coord)[0])
                if row >= layout.today_first_row and col <= 10:
                    continue
            a, b = tcells[name].get(coord), ocells[name].get(coord)
            fa, fb = _formula(a), _formula(b)
            if fa or fb:
                if fa != fb:
                    problems.append(f"수식 변경: {name}!{coord} {fa} → {fb}")
            elif not _same(a, b):
                problems.append(f"값 변경: {name}!{coord} {a!r} → {b!r}")
    for name in twb.sheetnames:  # 서식 일부·인쇄 설정 비교
        a, b = twb[name], owb[name]
        if set(map(str, a.merged_cells.ranges)) != set(map(str, b.merged_cells.ranges)):
            problems.append(f"병합 셀 변경: {name}")
        if a.sheet_state != b.sheet_state:
            problems.append(f"시트 표시 상태 변경: {name}")
        for attr in ("orientation", "paperSize", "fitToWidth", "fitToHeight", "scale"):
            if getattr(a.page_setup, attr) != getattr(b.page_setup, attr):
                problems.append(f"인쇄 설정 변경: {name} {attr}")
        if str(a.print_area) != str(b.print_area) or str(a.print_title_rows) != str(b.print_title_rows):
            problems.append(f"인쇄 영역 변경: {name}")
        for col, dim in a.column_dimensions.items():
            if name == today and col == "A" and ts_col_width:
                continue
            w2 = b.column_dimensions[col].width if col in b.column_dimensions else None
            if dim.width and w2 and abs(dim.width - w2) > 0.01:
                problems.append(f"열 너비 변경: {name}!{col}")
    p = {r: ocells[roster].get(f"{layout.direct_col}{r}") for r in student_rows}
    marked = {r for r, v in p.items() if v == ABSENT_MARK}
    if marked != direct_rows or any(v not in (None, ABSENT_MARK) for v in p.values()):
        problems.append(f"P열 표시 불일치: 기대 {len(direct_rows)}명, 실제 {len(marked)}명")
    for r, v in k_values.items():
        if not _same(v, ocells[roster].get(f"{layout.qr_col}{r}")):
            problems.append(f"K{r} 제출 판정 값 불일치")
    final = {r for r in student_rows if ovals[roster].get(f"{layout.final_col}{r}") == FINAL_ABSENT}
    if final != expected_final:
        problems.append(f"최종결석(R열) 불일치: 기대 {sorted(expected_final - final)} / 예상 밖 {sorted(final - expected_final)}")
    problems += _today_problems(owb[today], layout.today_first_row, today_rows)
    errs = error_cells(out, layout.baseline_errors)
    problems += [f"새 수식 오류: {e}" for e in errs["new"]]
    problems += namespace_problems(out)
    names = {s.row: s for s in layout.students}
    return problems, {"final_rows": sorted(final), "final": [(names[r].id, names[r].name) for r in sorted(final)],
                      "errors": errs}


def _today_problems(ws, first: int, rows: list[list]) -> list[str]:
    problems = []
    for i, expected in enumerate(rows):
        for j, v in enumerate(expected):
            cell = ws.cell(first + i, j + 1)
            if not _same(v, cell.value) or cell.data_type == "f":
                problems.append(f"today {cell.coordinate}: {v!r} → {cell.value!r}")
                if len(problems) > 20:
                    return problems
    for r in range(first + len(rows), ws.max_row + 1):
        if any(ws.cell(r, c).value is not None for c in range(1, 11)):
            problems.append(f"today {r}행에 이전 응답이 남아 있음")
            break
    return problems


def verify_survey_copy(attendance: Path, survey: Path, today_sheet: str) -> list[str]:
    _, ca = _cells(attendance)
    b, cb = _cells(survey)
    problems = []
    if b.sheetnames != [today_sheet]:
        problems.append(f"설문 파일에 today 외 시트가 있음: {b.sheetnames}")
        return problems
    ca, cb = ca[today_sheet], cb[today_sheet]
    same = lambda x, y: (_formula(x) == _formula(y)) and (_formula(x) is not None or _same(x, y))
    if ca.keys() != cb.keys() or any(not same(ca[k], cb[k]) for k in ca):
        problems.append("출결 파일과 설문 파일의 today 내용(값·수식·순서·건수)이 다릅니다")
    with zipfile.ZipFile(survey) as z:
        if any(n.startswith("xl/externalLinks/") for n in z.namelist()):
            problems.append("설문 파일에 외부 연결이 생겼습니다")
    problems += [f"새 수식 오류: {e}" for e in error_cells(survey)["new"] if not e.startswith(f"{today_sheet}!I1 #DIV/0!")]
    problems += namespace_problems(survey)
    return problems


def verify_special(before: Path, out: Path, sl: SpecialLayout, rows: list[list], inserted: int) -> list[str]:
    problems = []
    bwb, bcells = _cells(before)
    owb, ocells = _cells(out)
    if bwb.sheetnames != owb.sheetnames:
        return [f"사후설문 파일 시트 구성 변경: {owb.sheetnames}"]
    first = sl.header_row + 1
    shift = lambda f: re.sub(r"(\$?[A-Z]{1,3}\$?)%d\b" % sl.capacity_end,
                             lambda m: f"{m[1]}{sl.capacity_end + inserted}", f) if inserted else f
    bf = {k: shift(_formula(v)) for k, v in bcells[sl.sheet].items() if _formula(v)}
    of = {k: _formula(v) for k, v in ocells[sl.sheet].items() if _formula(v)}
    if inserted:  # 삽입 행 아래의 수식은 주소가 이동하므로 개수와 내용 집합으로 비교
        if sorted(bf.values()) != sorted(of.values()):
            problems.append("사후설문 집계 수식이 바뀌었습니다")
    elif bf != of:
        diff = sorted(set(bf) ^ set(of) | {k for k in bf.keys() & of.keys() if bf[k] != of[k]})
        problems.append(f"사후설문 집계 수식이 바뀌었습니다: {diff[:5]}")
    problems += _today_problems_generic(owb[sl.sheet], first, rows, sl.width)
    for k, v in bcells[sl.sheet].items():  # 헤더 등 응답 영역 위쪽 값 보존
        if openpyxl.utils.cell.coordinate_from_string(k)[1] < first and not _formula(v) and not _same(v, ocells[sl.sheet].get(k)):
            problems.append(f"사후설문 파일 {k} 값이 바뀌었습니다")
    with zipfile.ZipFile(out) as z:
        charts = sum(1 for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n))
    if charts != sl.chart_count:
        problems.append(f"차트 개수 변경: {sl.chart_count} → {charts}")
    problems += [f"새 수식 오류: {e}" for e in error_cells(out, sl.baseline_errors)["new"]]
    problems += namespace_problems(out)
    return problems


def _today_problems_generic(ws, first, rows, width):
    problems = []
    for i, expected in enumerate(rows):
        for j in range(width):
            v = expected[j] if j < len(expected) else None
            cell = ws.cell(first + i, j + 1)
            if not _same(v, cell.value) or cell.data_type == "f":
                problems.append(f"{ws.title} {cell.coordinate}: {v!r} → {cell.value!r}")
    for r in range(first + len(rows), ws.max_row + 1):
        if any(ws.cell(r, c).value is not None for c in range(1, width + 1)):
            problems.append(f"{ws.title} {r}행에 이전 응답이 남아 있음")
            break
    return problems


def year_from_content(path: Path, today_sheet: str) -> int | None:
    """기존 MMDD 파일 today의 타임스탬프 연도('2026. 12. 2…', '2026/09/16…', 날짜 값). 없으면 None."""
    import io
    from datetime import datetime
    try:
        wb = openpyxl.load_workbook(io.BytesIO(read_shared(path)), read_only=True)
        if today_sheet in wb.sheetnames:
            for (v,) in wb[today_sheet].iter_rows(min_row=1, max_row=30, max_col=1, values_only=True):
                if isinstance(v, datetime):
                    return v.year
                m = re.match(r"\s*(\d{4})\s*[./-]", str(v or ""))
                if m:
                    return int(m[1])
    except Exception:
        pass
    return None


def year_of_existing(path: Path, today_sheet: str) -> int | None:
    """today 타임스탬프 → 없으면(특강 모드 등) 수정 연도."""
    if not path.exists():
        return None
    from datetime import datetime
    return year_from_content(path, today_sheet) or datetime.fromtimestamp(path.stat().st_mtime).year


def read_marks(path: Path, layout: Layout) -> tuple[list[str], list[str]]:
    """기존 결과 파일에서 (P열 ㅇ 직접 결석 학번, K열 '출석예외' 학번). 그 파일 자체의 명단 행 전체를 본다."""
    import io
    ws = openpyxl.load_workbook(io.BytesIO(read_shared(path)), read_only=True)[layout.roster_sheet]
    idc = openpyxl.utils.column_index_from_string(layout.id_col) - 1
    pc = openpyxl.utils.column_index_from_string(layout.direct_col) - 1
    kc = openpyxl.utils.column_index_from_string(layout.qr_col) - 1
    direct, excepted = [], []
    for row in ws.iter_rows(min_row=layout.header_row + 1, values_only=True):
        if len(row) <= max(idc, pc, kc) or not _is_id(row[idc]):
            continue
        sid = str(int(row[idc])) if not isinstance(row[idc], str) else row[idc].strip()
        if row[pc] == ABSENT_MARK:
            direct.append(sid)
        if row[kc] == EXCEPTION_MARK:
            excepted.append(sid)
    return direct, excepted
