"""설정·처리 이력 저장. 인증정보는 OneDrive 밖(사용자 홈 폴더)에 둔다."""
from __future__ import annotations

import copy
import json
import os
import re
import threading
import time
from datetime import date, datetime
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("ATTENDANCE_DATA_DIR") or APP_DIR / "data")
SECRET_DIR = Path(os.environ.get("ATTENDANCE_SECRET_DIR") or Path.home() / ".attendance-helper")

DEFAULT_SETTINGS = {
    "project_root": str(APP_DIR.parent),
    "template_path": "날짜별 출결/출결 양식_최종.xlsx",
    "attendance_dir": "날짜별 출결",
    "survey_dir": "날짜별 설문",
    "notice_dir": "결석 공지",
    "backup_subdir": "백업",
    "roster_sheet": "saint-26 1학기",
    "today_sheet": "today",
    "today_timestamp_width": 30,
    "min_session_count": 10,
    "min_session_ratio": 0.3,
    # 설문 원본(Google Sheets 주소)은 이 PC의 data\settings.json에 둔다(저장소에 올리지 않음)
    "sources": [],
    "survey_types": {
        "general": {"label": "일반 수업 설문(6문항)", "score_count": 6, "score_min": 1, "score_max": 5,
                    "excluded_headers": ["점수"], "output": "today"},
        "special_post": {"label": "특강 사후설문(17문항)", "score_count": 17, "score_min": 1, "score_max": 5,
                         "excluded_headers": ["점수"], "output": "special_file",
                         "special_file": "사후설문 결과/미래를쓰다_사후설문.xlsx", "special_sheet": ""},
    },
    # 연락처·서명도 data\settings.json(설정 탭)에서 입력
    "notice": {"class_label": "대면수업", "email": "", "phone": "", "signature": "",
               "deadline_weekday": 4, "deadline_time": "13:30"},
    "port": 8765,
}

def seed_exceptions() -> dict:
    """기존 기록 연동용 출석 예외 {수업일: [학번…]} — 학생 정보라 저장소가 아닌 data/seed_exceptions.json에 둔다."""
    p = DATA_DIR / "seed_exceptions.json"
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}

_lock = threading.RLock()


def _merge(base, over):
    out = copy.deepcopy(base)
    for k, v in (over or {}).items():
        out[k] = _merge(out[k], v) if isinstance(v, dict) and isinstance(out.get(k), dict) else v
    return out


def load_settings() -> dict:
    p = DATA_DIR / "settings.json"
    saved = json.loads(p.read_text(encoding="utf-8-sig")) if p.exists() else {}
    s = _merge(DEFAULT_SETTINGS, saved)
    s["_warnings"] = []
    if not Path(s["project_root"]).exists():  # 다른 PC로 옮긴 data\settings.json 등
        s["_warnings"].append(f"저장된 프로젝트 루트({s['project_root']})가 없어 프로그램 폴더의 상위 폴더를 사용합니다.")
        s["project_root"] = DEFAULT_SETTINGS["project_root"]
    return s


def _diff(base, cur):
    """기본값과 다른 항목만(사전은 재귀, 목록은 통째로)."""
    out = {}
    for k, v in cur.items():
        if k.startswith("_"):
            continue
        if isinstance(v, dict) and isinstance(base.get(k), dict):
            sub = _diff(base[k], v)
            if sub:
                out[k] = sub
        elif k not in base or base[k] != v:
            out[k] = v
    return out


def save_settings(settings: dict):
    """기본값과 다른 값만 저장한다 → 이 PC의 절대 경로(프로젝트 루트)가 고정되지 않아 폴더를 옮겨도 동작."""
    _write_json(DATA_DIR / "settings.json", _diff(DEFAULT_SETTINGS, settings))


def resolve(settings: dict, rel: str) -> Path:
    p = Path(rel)
    return p if p.is_absolute() else Path(settings["project_root"]) / p


def rel(settings: dict, path) -> str:
    """프로젝트 폴더 안이면 상대 경로로(이력·결과를 다른 PC로 옮겨도 열 수 있게)."""
    p = Path(path)
    try:
        return str(p.resolve().relative_to(Path(settings["project_root"]).resolve()))
    except ValueError:
        return str(p)


def _write_json(path: Path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    for attempt in range(10):  # OneDrive·백신이 잠깐 파일을 잡고 있는 경우 재시도
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            if attempt == 9:
                raise
            time.sleep(0.5)


def validate_settings(s: dict):
    """잘못된 설정을 저장 전에 거른다(빈 값·형식 오류로 처리 도중 실패하지 않도록)."""
    from core import UserError

    def need(cond, label):
        if not cond:
            raise UserError(f"설정 확인: {label}")
    num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
    need(Path(str(s.get("project_root", ""))).exists(), "프로젝트 루트 폴더가 없습니다")
    for k in ("template_path", "attendance_dir", "survey_dir", "notice_dir", "backup_subdir", "roster_sheet", "today_sheet"):
        need(isinstance(s.get(k), str) and s[k].strip(), f"'{k}' 값이 비어 있습니다")
    need(num(s.get("min_session_count")) and s["min_session_count"] >= 1, "수업 묶음 최소 응답 수는 1 이상의 숫자")
    need(num(s.get("min_session_ratio")) and 0 < s["min_session_ratio"] <= 1, "수업 묶음 최소 비율은 0~1 사이 숫자")
    need(s.get("today_timestamp_width") is None or (num(s["today_timestamp_width"]) and s["today_timestamp_width"] > 0),
         "today 타임스탬프 열 너비는 비우거나 양수")
    need(num(s.get("port")) and 1024 <= s["port"] <= 65535, "포트 번호")
    types = s.get("survey_types") or {}
    for k, t in types.items():
        need(all(num(t.get(x)) for x in ("score_count", "score_min", "score_max")) and t["score_count"] >= 1
             and t["score_min"] < t["score_max"], f"설문 유형 '{k}'의 문항 수·점수 범위")
        need(t.get("output") in ("today", "special_file"), f"설문 유형 '{k}'의 저장 방식")
        need(t["output"] != "special_file" or str(t.get("special_file") or "").strip(), f"설문 유형 '{k}'의 지정 결과 파일")
    names = [str(x.get("name", "")).strip() for x in s.get("sources", [])]  # 원본이 아직 없어도 저장 가능
    need(all(names), "설문 원본 이름이 비어 있는 행이 있습니다")
    need(len(set(names)) == len(names), "설문 원본 이름이 서로 겹칩니다")
    for x in s.get("sources", []):
        need(x.get("type") in types, f"설문 원본 '{x.get('name')}'의 유형")
        url = str(x.get("url", "")).strip()
        need("docs.google.com/spreadsheets/d/" in url or re.fullmatch(r"[A-Za-z0-9_-]{20,}", url),
             f"설문 원본 '{x.get('name')}'의 주소가 Google 스프레드시트 주소(https://docs.google.com/spreadsheets/d/…) 형식이 아닙니다")
    n = s.get("notice") or {}
    need(isinstance(n.get("deadline_weekday"), int) and 0 <= n["deadline_weekday"] <= 6, "SAINT 반영 요일")
    import re as _re
    m = _re.fullmatch(r"(\d{1,2}):(\d{2})", str(n.get("deadline_time", "")))
    need(m and int(m[1]) < 24 and int(m[2]) < 60, "SAINT 반영 시각은 HH:MM 형식(예: 13:30)")


class History:
    """수업별 처리 이력과 출석 예외(수업일·학번별)."""

    def __init__(self, path: Path | None = None):
        self.path = path or DATA_DIR / "history.json"
        with _lock:
            self.data = json.loads(self.path.read_text(encoding="utf-8")) if self.path.exists() else None

    @property
    def exists(self):
        return self.data is not None

    @property
    def sessions(self) -> dict:
        return (self.data or {}).get("sessions", {})

    def save(self):
        with _lock:
            _write_json(self.path, self.data)

    def ensure(self):
        if self.data is None:
            self.data = {"sessions": {}, "exceptions": {}, "exception_log": []}

    def exception_ids(self, d: str) -> list[str]:
        return list((self.data or {}).get("exceptions", {}).get(d, {}))

    def exceptions(self, d: str) -> dict:
        return (self.data or {}).get("exceptions", {}).get(d, {})

    def set_exception(self, d: str, sid: str, add: bool, note: str, name: str = ""):
        self.ensure()
        ex = self.data["exceptions"].setdefault(d, {})
        at = datetime.now().isoformat(timespec="seconds")
        if add:
            ex[sid] = {"added_at": at, "note": note, "name": name}
        else:
            ex.pop(sid, None)
            if not ex:
                self.data["exceptions"].pop(d, None)
        self.data["exception_log"].append({"at": at, "date": d, "id": sid, "name": name,
                                           "action": "추가" if add else "취소", "note": note})

    def record_run(self, d: str, entry: dict, run: dict, result: dict):
        self.ensure()
        s = self.data["sessions"].setdefault(d, {"date": d, "runs": []})
        s.update(entry)
        s["runs"].append(run)
        s["last_result"] = result


def seed_history(settings: dict, history: History, layout, today_sheet: str):
    """최초 실행(이력이 없을 때): 기존 날짜별 출결 파일을 '이미 처리된 수업'으로 가져온다.
    P열 'ㅇ' → 직접 결석, K열 '출석예외' → 그 수업의 출석 예외. data/seed_exceptions.json도 함께 연동."""
    from excel_io import read_marks, year_of_existing
    history.ensure()
    att_dir = resolve(settings, settings["attendance_dir"])
    for f in sorted(att_dir.glob("*.xlsx")) if att_dir.exists() else []:
        m = re.fullmatch(r"(\d{4})?(\d{2})(\d{2})", f.stem)
        if not m:
            continue
        try:
            year = int(m[1]) if m[1] else year_of_existing(f, today_sheet)
            d = date(year, int(m[2]), int(m[3])).isoformat()
        except Exception:
            continue
        s = history.data["sessions"].setdefault(d, {"date": d, "runs": []})
        try:
            direct, excepted = read_marks(f, layout)
            s.setdefault("direct_absent_ids", direct)
            for sid in excepted:
                if sid not in history.data["exceptions"].get(d, {}):
                    name = next((x.name for x in layout.students if x.id == sid), "")
                    history.set_exception(d, sid, True, f"기존 결과 파일 {f.name}의 K열 '출석예외'", name)
        except Exception as e:  # 열 수 없어도 '처리된 수업'으로는 남겨 재처리 확인을 받게 한다
            s.setdefault("direct_absent_ids", [])
            s["direct_absent_unknown"] = True
            history.data.setdefault("seed_warnings", []).append(f"{f.name}: 직접 결석 입력을 읽지 못함({e})")
        s["runs"].append({"at": datetime.fromtimestamp(f.stat().st_mtime).isoformat(timespec="seconds"),
                          "imported": True, "files": {"attendance": rel(settings, f)}})
    for d, ids in seed_exceptions().items():
        for sid in ids:
            if sid not in history.data["exceptions"].get(d, {}):
                name = next((s.name for s in layout.students if s.id == sid), "")
                history.set_exception(d, sid, True, f"기존 기록 연동({d} 사용자 지정)", name)
    history.save()
