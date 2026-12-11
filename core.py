"""출결·설문 처리의 순수 규칙(파일·네트워크 없음). 테스트는 주로 이 모듈을 검증한다."""
from __future__ import annotations

import math
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from zoneinfo import ZoneInfo

KST = ZoneInfo("Asia/Seoul")
ABSENT_MARK = "ㅇ"  # 한글 자모 ㅇ
QR_ABSENT = "결석"
FINAL_ABSENT = "최종결석"
EXCEPTION_MARK = "출석예외"
WEEKDAYS = "월화수목금토일"


class UserError(Exception):
    """사용자에게 그대로 보여 줄 오류."""


# ---------------------------------------------------------------- 학번 입력
def parse_id_input(text: str):
    """줄바꿈·공백·탭·쉼표로 나눈다. 8자리 ASCII 숫자만 학번으로 인정하고 고치지 않는다.

    반환: (고유 학번 목록(입력 순서), 문제 항목 목록, 중복 입력된 학번 목록)
    """
    ids, problems, dups, seen = [], [], [], set()
    for token in re.split(r"[\s,]+", text or ""):
        if not token:
            continue
        if re.fullmatch(r"[0-9]{8}", token):
            if token in seen:
                if token not in dups:
                    dups.append(token)
            else:
                seen.add(token)
                ids.append(token)
            continue
        if re.fullmatch(r"[0-9]+", token):
            if len(token) > 8 and len(token) % 8 == 0:
                reason = f"{len(token)}자리: 학번 {len(token) // 8}개가 붙어 있는 것으로 보입니다(구분자 필요)"
            else:
                reason = f"{len(token)}자리 숫자입니다(학번은 8자리)"
        else:
            reason = "숫자가 아닌 문자가 포함되어 있습니다"
        problems.append({"token": token, "reason": reason})
    return ids, problems, dups


# ---------------------------------------------------------------- 명단
@dataclass
class Student:
    row: int
    id: str          # 8자리 문자열
    id_value: object  # 엑셀 셀의 원래 값(숫자 또는 문자열) — VLOOKUP 비교용
    name: str


def excel_equal(a, b) -> bool:
    """VLOOKUP(…,FALSE) 정확히 일치 규칙: 숫자는 숫자끼리, 문자열은 대소문자 무시."""
    if a is None or b is None or isinstance(a, bool) or isinstance(b, bool):
        return False
    a_num, b_num = isinstance(a, (int, float)), isinstance(b, (int, float))
    if a_num and b_num:
        return float(a) == float(b)
    if a_num or b_num:
        return False
    return str(a).casefold() == str(b).casefold()


def id_text(value) -> str:
    """화면 표시용 학번 문자열(원본 값 그대로, 숫자는 정수 표기)."""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return "" if value is None else str(value)


# ---------------------------------------------------------------- 설문 응답
@dataclass
class Response:
    source: str
    row: int                 # 원본 시트 행 번호(1부터)
    ts: datetime | None      # 한국 시간
    ts_text: str             # 원본 표시 문자열
    sid: object
    name: object
    comment: object
    scores: list = field(default_factory=list)

    def brief(self):
        return {
            "source": self.source, "row": self.row,
            "time": self.ts.strftime("%Y-%m-%d %H:%M:%S") if self.ts else self.ts_text,
            "id": id_text(self.sid), "name": "" if self.name is None else str(self.name),
        }


def serial_to_kst(serial: float, source_tz: str) -> datetime:
    """Google Sheets 날짜 일련번호(원본 시간대의 벽시계 시각)를 한국 시간으로."""
    naive = datetime(1899, 12, 30) + timedelta(seconds=round(float(serial) * 86400))
    return naive.replace(tzinfo=ZoneInfo(source_tz)).astimezone(KST)


def map_columns(header: list, type_cfg: dict, source_name: str) -> dict:
    """실제 헤더로 열을 찾는다. 위치를 가정하지 않는다."""
    def find(pred, label, required=True):
        hits = [i for i, h in enumerate(header) if pred(str(h or "").strip())]
        if len(hits) > 1:
            raise UserError(f"{source_name}: '{label}' 열이 여러 개입니다({', '.join(col_letter(i) for i in hits)}). 설문 열을 확인해 주세요.")
        if not hits:
            if required:
                raise UserError(f"{source_name}: '{label}' 열을 찾지 못했습니다. 헤더: {', '.join(first_line(h) for h in header)}")
            return None
        return hits[0]

    ts = find(lambda h: h == "타임스탬프" or h.lower() == "timestamp", "타임스탬프")
    sid = find(lambda h: "학번" in h, "학번")
    name = find(lambda h: "이름" in h, "이름")
    comment = find(lambda h: "의견" in h, "추가의견", required=False)
    excluded = {x.strip() for x in type_cfg.get("excluded_headers", [])}
    used = {ts, sid, name, comment}
    scores = [i for i, h in enumerate(header)
              if i not in used and str(h or "").strip() and str(h).strip() not in excluded]
    want = int(type_cfg["score_count"])
    if len(scores) != want:
        raise UserError(
            f"{source_name}: 점수 문항이 {len(scores)}개로 확인됩니다(설정상 {want}개). "
            f"점수가 아닌 열(예: 이메일 주소, 학과)이 섞였다면 설정 탭 → 설문 유형 → '문항에서 제외할 열 제목'에 그 제목을 추가하세요. "
            f"문항으로 본 열: {', '.join(f'{col_letter(i)}({first_line(header[i])[:20]})' for i in scores)}")
    return {"ts": ts, "id": sid, "name": name, "comment": comment, "scores": scores,
            "score_titles": [first_line(header[i]) for i in scores],
            "excluded": [col_letter(i) for i, h in enumerate(header) if str(h or "").strip() in excluded]}


def first_line(text) -> str:
    return str(text or "").strip().split("\n")[0].strip()


def col_letter(index0: int) -> str:
    n, s = index0 + 1, ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def build_responses(source_name, source_tz, header, unformatted, formatted, mapping):
    """빈 행은 건너뛰고 원본 행 순서를 유지한다. 값은 고치지 않는다."""
    out, bad_ts = [], []
    width = len(header)
    for i, raw in enumerate(unformatted):
        raw = list(raw) + [None] * (width - len(raw))
        if all(v is None or v == "" for v in raw):
            continue
        fmt = list(formatted[i]) if i < len(formatted) else []
        fmt += [""] * (width - len(fmt))
        cell = lambda j: None if j is None or raw[j] == "" else raw[j]
        ts_raw = raw[mapping["ts"]]
        ts = serial_to_kst(ts_raw, source_tz) if isinstance(ts_raw, (int, float)) and not isinstance(ts_raw, bool) else None
        r = Response(source_name, i + 2, ts, str(fmt[mapping["ts"]] or ts_raw or ""),
                     cell(mapping["id"]), cell(mapping["name"]), cell(mapping["comment"]),
                     [cell(j) for j in mapping["scores"]])
        (out if ts else bad_ts).append(r)
    return out, bad_ts


# ---------------------------------------------------------------- 수업(응답 묶음) 선택
def session_threshold(cfg: dict, roster_size: int) -> int:
    return max(int(cfg.get("min_session_count") or 10),
               math.ceil(float(cfg.get("min_session_ratio") or 0.3) * roster_size))


def group_responses(sources: dict, threshold: int):
    """(설문, 한국 날짜)별 묶음. 기준 건수 이상이면 수업 응답 묶음으로 본다."""
    groups = defaultdict(list)
    for name, src in sources.items():
        for r in src["responses"]:
            groups[(name, r.ts.date())].append(r)
    summary = []
    for (name, d), rs in groups.items():
        times = sorted(r.ts for r in rs)
        summary.append({"source": name, "type": sources[name]["type"], "date": d.isoformat(),
                        "count": len(rs), "first": times[0].strftime("%H:%M"), "last": times[-1].strftime("%H:%M"),
                        "is_session": len(rs) >= threshold})
    summary.sort(key=lambda g: (g["date"], g["source"]))
    return groups, summary


def select_session(sources: dict, threshold: int, history_sessions: dict, requested: dict | None = None,
                   confirm_reprocess: bool = False):
    """반환 dict의 status: ok | ambiguous | waiting | no_session | no_data | confirm_reprocess"""
    groups, summary = group_responses(sources, threshold)
    requested = requested or {}
    req_date, req_source = requested.get("date"), requested.get("source")

    if req_date:
        d = req_date
    else:
        dates = [g["date"] for g in summary if g["is_session"]]
        if not dates:
            return {"status": "no_session", "groups": summary[-20:], "threshold": threshold,
                    "message": f"수업 응답 묶음(한 설문·같은 날 {threshold}건 이상)을 찾지 못했습니다. 설문이 아직 진행되지 않았을 수 있습니다."}
        d = max(dates)

    on_date = [g for g in summary if g["date"] == d]
    if req_source:
        chosen = [g for g in on_date if g["source"] == req_source]
        if not chosen:
            return {"status": "no_data", "groups": on_date, "message": f"{d} {req_source} 응답이 없습니다."}
    else:
        stored = (history_sessions.get(d) or {}).get("source")
        chosen = [g for g in on_date if g["source"] == stored] if stored else []
        if not chosen:
            chosen = [g for g in on_date if g["is_session"]]
        if len(chosen) != 1:
            if not on_date:
                return {"status": "no_data", "groups": [], "message": f"{d} 수업의 응답이 없습니다."}
            return {"status": "ambiguous", "date": d, "choices": on_date, "threshold": threshold,
                    "message": f"{d}에 사용할 설문을 확정할 수 없습니다. 이 수업의 설문을 선택해 주세요."}
    chosen = chosen[0]

    newer = [g for g in summary if g["date"] > d]
    if d in history_sessions and history_sessions[d].get("runs") and not confirm_reprocess:
        if newer and not req_date:
            # 이미 처리한 수업 뒤에 기준 미만 응답이 있다 → 진행 중인 새 수업일 수 있으므로 이전 수업에 적용하지 않는다
            return {"status": "waiting", "date": d, "choices": newer + [chosen], "threshold": threshold,
                    "message": f"{d} 수업({chosen['source']})은 이미 처리되었습니다. 그 뒤의 응답("
                               + ", ".join(f"{g['date']} {g['source']} {g['count']}건" for g in newer)
                               + f")은 수업 응답 묶음 기준({threshold}건)에 못 미칩니다. 설문이 진행 중이면 잠시 후 다시 실행하고, "
                                 "이 응답이 새 수업이 맞으면 아래에서 직접 선택하세요."}
        prev = history_sessions[d]
        return {"status": "confirm_reprocess", "date": d, "source": chosen["source"], "newer": newer,
                "previous": {"direct_absent_ids": prev.get("direct_absent_ids", []), "source": prev.get("source"),
                             "unknown": bool(prev.get("direct_absent_unknown"))},
                "message": f"{d} 수업({chosen['source']})은 이미 처리되었습니다."
                           + ("" if newer else " 그 이후의 설문 응답은 아직 없습니다.")}

    session_date = date.fromisoformat(d)
    batch = sorted(groups[(chosen["source"], session_date)], key=lambda r: r.row)
    window_end = session_date + timedelta(days=6)
    strays = []
    for (name, gd), rs in groups.items():
        if (name, gd) == (chosen["source"], session_date) or not (session_date <= gd <= window_end):
            continue
        g = next(x for x in summary if x["source"] == name and x["date"] == gd.isoformat())
        if g["is_session"] and gd != session_date:
            continue  # 다른 수업 회차
        strays.extend(rs)
    strays.sort(key=lambda r: r.ts)
    return {"status": "ok", "date": d, "source": chosen["source"], "type": chosen["type"], "group": chosen,
            "batch": batch, "strays": strays, "newer": newer, "summary": summary, "threshold": threshold}


def hourly_distribution(batch):
    c = Counter(r.ts.hour for r in batch)
    return [{"hour": h, "count": c[h]} for h in sorted(c)]


# ---------------------------------------------------------------- 출결 판정
def compute_attendance(roster: list[Student], batch: list[Response], direct_ids: list[str], exception_ids: list[str]):
    """엑셀 수식(K: 제출 여부, R: OR(K=결석, P=ㅇ))과 같은 판정을 파이썬으로 계산한다."""
    by_id = {s.id: s for s in roster}
    submitted = {s.row for s in roster if any(excel_equal(r.sid, s.id_value) for r in batch)}
    direct = {by_id[i].row for i in direct_ids}
    exc_rows = {by_id[i].row for i in exception_ids if i in by_id}
    final = {s.row for s in roster if s.row in direct or (s.row not in submitted and s.row not in exc_rows)}
    return {"submitted": submitted, "direct": direct, "exceptions": exc_rows,
            "effective_exceptions": {r for r in exc_rows if r not in submitted and r not in direct},
            "final": final, "additional": final - direct}


def response_checks(roster: list[Student], batch: list[Response]):
    """중복 응답, 명단에 없는 학번(오타 의심), 이름 불일치. 아무것도 자동 교정하지 않는다."""
    blank = [r.brief() for r in batch if not id_text(r.sid).strip()]
    counts = Counter(id_text(r.sid) for r in batch if id_text(r.sid).strip())
    duplicates = [{"id": k, "count": v, "rows": [r.row for r in batch if id_text(r.sid) == k]}
                  for k, v in counts.items() if v > 1]
    by_name = defaultdict(list)
    for s in roster:
        by_name[s.name.strip()].append(s)
    unknown, name_mismatch = [], []
    for r in batch:
        if not id_text(r.sid).strip():
            continue
        match = next((s for s in roster if excel_equal(r.sid, s.id_value)), None)
        name = "" if r.name is None else str(r.name)
        if match is None:
            same_name = by_name.get(name.strip(), [])
            text = id_text(r.sid)
            stripped = text.strip()
            hint = ""
            if any(s.id == stripped for s in roster) and stripped != text:
                hint = "학번 앞뒤에 공백 등이 있어 일치하지 않습니다"
            elif isinstance(r.sid, str) and any(s.id == stripped for s in roster):
                hint = "학번이 문자 형식으로 저장되어 일치하지 않습니다"
            elif same_name:
                hint = "같은 이름의 수강생: " + ", ".join(f"{s.id} {s.name}" for s in same_name)
            unknown.append({**r.brief(), "hint": hint, "suspect_ids": [s.id for s in same_name]})
        elif name.strip() != match.name.strip():
            name_mismatch.append({**r.brief(), "roster_name": match.name})
    return {"response_count": len(batch), "unique_ids": len(counts), "duplicates": duplicates,
            "unknown_ids": unknown, "name_mismatch": name_mismatch, "blank_ids": blank}


# ---------------------------------------------------------------- 설문 통계
def survey_stats(batch: list[Response], titles: list[str], smin: int = 1, smax: int = 5):
    """유효 점수: smin~smax 사이 정수 숫자. 빈칸은 제외, 그 밖의 값은 '비정상'으로 표시하고 평균에서 제외."""
    questions, all_valid = [], []
    for qi, title in enumerate(titles):
        dist = {v: 0 for v in range(smin, smax + 1)}
        blank, invalid, valid = 0, [], []
        for r in batch:
            v = r.scores[qi] if qi < len(r.scores) else None
            if v is None or (isinstance(v, str) and not v.strip()):
                blank += 1
            elif isinstance(v, (int, float)) and not isinstance(v, bool) and float(v).is_integer() and smin <= v <= smax:
                dist[int(v)] += 1
                valid.append(float(v))
            else:
                invalid.append({"row": r.row, "id": id_text(r.sid), "value": v})
        all_valid += valid
        questions.append({"no": qi + 1, "title": title, "valid": len(valid), "blank": blank, "invalid": invalid,
                          "mean": round(sum(valid) / len(valid), 3) if valid else None,
                          "distribution": [{"score": k, "count": c} for k, c in dist.items()]})
    comments = [{**r.brief(), "comment": str(r.comment)} for r in batch
                if r.comment is not None and str(r.comment).strip()]
    return {"questions": questions,
            "overall_mean": round(sum(all_valid) / len(all_valid), 3) if all_valid else None,
            "valid_cells": len(all_valid), "comments": comments,
            "rule": f"유효 점수는 {smin}~{smax} 사이의 정수 숫자입니다. 빈칸은 집계에서 제외하고, 문자·범위 밖·소수 값은 '비정상'으로 표시하며 평균에서 제외합니다."}


# ---------------------------------------------------------------- 공지문
PLACEHOLDER_CONTACT = ("example.com", "010-0000-0000", "홍길동")


def notice_contact_problem(cfg: dict) -> str | None:
    """공지문 연락처·서명이 비었거나 예시 값이면 안내 문구(후임자가 바꾸지 않고 쓰는 일 방지)."""
    values = [str(cfg.get(k) or "").strip() for k in ("email", "phone", "signature")]
    if not all(values):
        return "공지문 연락처(이메일·전화)·서명이 비어 있습니다"
    if any(p in v for v in values for p in PLACEHOLDER_CONTACT):
        return "공지문 연락처·서명이 예시 값(example.com, 010-0000-0000, 홍길동)입니다"
    return None


def ko_time(dt: datetime) -> str:
    ampm = "오전" if dt.hour < 12 else "오후"
    h = dt.hour % 12 or 12
    return f"{ampm} {h}시" + (f" {dt.minute}분" if dt.minute else "")


def ko_date(d: date) -> str:
    return f"{d.month}월 {d.day}일({WEEKDAYS[d.weekday()]})"


def saint_deadline(class_date: date, weekday: int = 4, hhmm: str = "13:30", override: str | None = None) -> datetime:
    """수업 주 금요일 13:30(설정값). override('YYYY-MM-DD HH:MM')가 있으면 우선."""
    if override:
        return datetime.strptime(override.strip(), "%Y-%m-%d %H:%M").replace(tzinfo=KST)
    d = class_date + timedelta(days=(weekday - class_date.weekday()) % 7)
    h, m = (int(x) for x in hhmm.split(":"))
    return datetime.combine(d, time(h, m), KST)


def make_notice(class_date: date, absentees: list[tuple[str, str]], now: datetime, cfg: dict,
                deadline_override: str | None = None) -> dict:
    """absentees: (학번, 이름) — R열 최종결석 기준. 이름 가나다순, 한 줄에 한 명."""
    deadline = saint_deadline(class_date, int(cfg.get("deadline_weekday", 4)), cfg.get("deadline_time", "13:30"),
                              deadline_override)
    when = f"{ko_date(deadline.date())} {ko_time(deadline)}"
    people = sorted(absentees, key=lambda p: (p[1], p[0]))
    names = "\n".join(f"{sid} {name}" for sid, name in people) or "해당 수업의 결석자는 없습니다."
    past = now >= deadline
    if past:
        schedule = (f"해당 주 출결은 {when}에 SAINT에 반영할 예정이었습니다.\n\n"
                    f"출결에 오류가 있는 경우 아래 연락처로 문의해 주시기 바랍니다.")
    else:
        schedule = (f"해당 주 출결은 {when}에 SAINT에 반영할 예정입니다.\n\n"
                    f"SAINT 반영 이후에는 수정이 어려우므로, 출결에 오류가 있는 경우 {when}까지 아래 연락처로 문의해 주시기 바랍니다.")
    text = (f"안녕하세요.\n{class_date.month}월 {class_date.day}일 {cfg.get('class_label', '대면수업')} 결석자 명단입니다.\n\n"
            f"{names}\n\n{schedule}\n\n"
            f"문의 연락처\n이메일: {cfg.get('email', '')}\n전화번호: {cfg.get('phone', '')}\n\n"
            "출석 확인 시 아래 사항을 유의해 주세요.\n\n"
            "1. 매 수업마다 QR코드가 다르므로 해당 수업의 QR코드로 응답해 주세요. 설문 미제출 시 결석 처리됩니다.\n"
            "2. 수업 종료 후 15분 이내에 설문을 제출해 주세요.\n"
            "3. 학번 8자리를 정확하게 입력해 주세요.\n"
            "4. 다른 학생을 대신하여 QR 설문에 응답하지 마세요.\n\n"
            f"감사합니다.\n{cfg.get('signature', '')}")
    return {"text": text, "deadline": deadline.strftime("%Y-%m-%d %H:%M"), "deadline_passed": past,
            "count": len(people)}


def output_stem(class_date: date, existing_year: int | None) -> str:
    """기본 MMDD. 같은 MMDD 파일이 다른 연도 것이면 YYYYMMDD."""
    mmdd = class_date.strftime("%m%d")
    if existing_year is not None and existing_year != class_date.year:
        return class_date.strftime("%Y%m%d")
    return mmdd
