"""처리 흐름: 입력 확인 → 명단 → 설문 읽기 → 수업 선택 → Excel 작성 → 검증 → 백업 후 반영 → 공지문 → 이력."""
from __future__ import annotations

import hashlib
import os
import shutil
import tempfile
import threading
import time
import traceback
from datetime import date, datetime
from pathlib import Path

import core
import excel_io as xio
from core import EXCEPTION_MARK, KST, QR_ABSENT, UserError
from store import DATA_DIR, History, rel, resolve, seed_history

LOCK = threading.RLock()  # 동시 처리 방지(중복 클릭). 같은 스레드의 정정→재처리만 재진입 허용


def fetch_all(settings: dict, google) -> dict:
    """설정된 모든 설문 원본을 매번 새로 읽는다. 하나라도 실패하면 처리하지 않는다(0건으로 취급하지 않음)."""
    out = {}
    for src in settings["sources"]:
        if src.get("enabled", True) is False:
            continue
        tcfg = settings["survey_types"].get(src["type"])
        if not tcfg:
            raise UserError(f"{src['name']}: 알 수 없는 설문 유형 '{src['type']}'")
        try:
            data = google.fetch(src["url"], src.get("sheet", ""))
        except UserError as e:
            raise UserError(f"설문 원본 '{src['name']}'을(를) 읽지 못했습니다. 결석 판정을 하지 않았습니다. {e}")
        if not data["values"]:
            raise UserError(f"'{src['name']}' 시트에 헤더가 없습니다.")
        header = data["values"][0]
        mapping = core.map_columns(header, tcfg, src["name"])
        responses, bad = core.build_responses(src["name"], data["timezone"], header, data["values"][1:],
                                              data["formatted"][1:], mapping)
        out[src["name"]] = {"type": src["type"], "title": data["title"], "timezone": data["timezone"],
                            "sheet": data["sheet"], "url": src["url"], "mapping": mapping,
                            "responses": responses, "bad_ts": bad}
    if not out:
        raise UserError("사용할 설문 원본이 없습니다. 설정 탭 → 설문 원본 → [원본 추가]로 Google 설문 응답 시트 주소를 넣어 주세요.")
    return out


def process(req: dict, settings: dict, history: History, fetch, now: datetime | None = None) -> dict:
    if not LOCK.acquire(blocking=False):
        return {"status": "busy", "message": "이미 처리 중입니다. 현재 작업이 끝난 뒤 다시 시도해 주세요."}
    try:
        return _process(req, settings, history, fetch, now or datetime.now(KST))
    except UserError as e:
        return {"status": "error", "message": str(e)}
    except Exception as e:  # 예상하지 못한 오류: 기존 결과는 건드리지 않은 상태
        log = DATA_DIR / "logs"
        log.mkdir(parents=True, exist_ok=True)
        (log / "error.log").open("a", encoding="utf-8").write(f"\n[{datetime.now()}]\n{traceback.format_exc()}")
        return {"status": "error", "message": f"예상하지 못한 오류로 처리를 중단했습니다(기존 결과 보존): {e!r}"}
    finally:
        LOCK.release()


def _sha(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def _process(req, s, history: History, fetch, now):
    no_absent = bool(req.get("no_absent"))
    mode_in = req.get("reprocess_mode") or "replace"   # replace | merge | keep
    ids, problems, dups = ([], [], []) if no_absent or mode_in == "keep" else core.parse_id_input(req.get("ids_text", ""))
    if not no_absent and mode_in != "keep" and not ids and not problems:
        return {"status": "input_error", "message": "결석자 학번이 입력되지 않았습니다. 결석자가 없는 수업이면 "
                                                     "[결석자 없음으로 처리] 버튼을 사용해 주세요.", "items": []}
    work = Path(tempfile.mkdtemp(prefix="attendance-"))
    try:
        template = resolve(s, s["template_path"])
        if not template.exists():
            raise UserError(f"출결 원본 양식을 찾을 수 없습니다: {template}")
        tpl_bytes = xio.read_shared(template)
        tpl = work / "template.xlsx"
        tpl.write_bytes(tpl_bytes)
        layout = xio.inspect_template(tpl, s["roster_sheet"], s["today_sheet"])
        if not history.exists:
            seed_history(s, history, layout, s["today_sheet"])
        by_id = {st.id: st for st in layout.students}
        by_row = {st.row: st for st in layout.students}

        unknown = [i for i in ids if i not in by_id]
        if problems or unknown:
            items = problems + [{"token": i, "reason": "수강생 명단에 없는 학번입니다"} for i in unknown]
            return {"status": "input_error", "items": items, "valid_count": len(ids) - len(unknown),
                    "message": f"확인이 필요한 입력 {len(items)}건이 있어 처리하지 않았습니다. 해당 항목을 고친 뒤 다시 실행해 주세요."}

        sources = fetch(s)
        threshold = core.session_threshold(s, len(layout.students))
        sel = core.select_session(sources, threshold, history.sessions, req.get("session"),
                                  bool(req.get("confirm_reprocess")) or mode_in == "keep")
        if sel["status"] != "ok":
            sel.pop("batch", None)
            sel.pop("strays", None)
            sel["input_count"] = len(ids)
            return sel
        d = sel["date"]
        cdate = date.fromisoformat(d)
        prev = history.sessions.get(d) or {}
        if mode_in == "keep":
            ids = list(prev.get("direct_absent_ids", []))
        elif mode_in == "merge":
            ids = list(dict.fromkeys(list(prev.get("direct_absent_ids", [])) + ids))
        missing = [i for i in ids if i not in by_id]
        if missing:
            raise UserError(f"이전 기록의 학번이 현재 명단에 없습니다: {', '.join(missing)}")

        src = sources[sel["source"]]
        tcfg = s["survey_types"][sel["type"]]
        special = tcfg.get("output") == "special_file"
        batch = sel["batch"]
        exc = history.exceptions(d)
        att = core.compute_attendance(layout.students, batch, ids, list(exc))
        checks = core.response_checks(layout.students, batch)
        stats = core.survey_stats(batch, src["mapping"]["score_titles"], tcfg["score_min"], tcfg["score_max"])

        # ---- 저장 위치
        att_dir = resolve(s, s["attendance_dir"])
        prev_files = next((r.get("files") for r in reversed(prev.get("runs", [])) if r.get("files", {}).get("attendance")), None)
        if prev_files:
            stem = Path(prev_files["attendance"]).stem
        else:
            mmdd = att_dir / f"{cdate:%m%d}.xlsx"
            # 같은 MMDD 파일을 다른 수업일(=다른 연도)의 이력이 쓰고 있으면 연도 포함 이름
            owned = any(r.get("files", {}).get("attendance") and resolve(s, r["files"]["attendance"]).resolve() == mmdd.resolve()
                        for sd, ss in history.sessions.items() if sd != d for r in ss.get("runs", []))
            stem = (f"{cdate:%Y%m%d}" if owned else
                    core.output_stem(cdate, xio.year_of_existing(mmdd, s["today_sheet"]) if mmdd.exists() else None))
        targets = {"attendance": att_dir / f"{stem}.xlsx"}
        if special:
            targets["special"] = resolve(s, tcfg["special_file"])
            if not targets["special"].exists():
                raise UserError(f"특강 사후설문 결과 파일이 없습니다: {targets['special']} (설정에서 지정 결과 파일 확인)")
        else:
            targets["survey"] = resolve(s, s["survey_dir"]) / f"{stem}_.xlsx"
        notice_path = resolve(s, s["notice_dir"]) / f"{stem}_결석공지.txt"
        for p in targets.values():
            xio.ensure_writable(p)
            p.parent.mkdir(parents=True, exist_ok=True)

        # ---- 쓸 값
        if special:
            today_rows = []
            k_values = {st.row: (st.id_value if st.row in att["submitted"] else
                                 EXCEPTION_MARK if st.row in att["effective_exceptions"] else QR_ABSENT)
                        for st in layout.students}
            special_rows = [[r.ts_text, r.sid, r.name, *r.scores, r.comment] for r in batch]
        else:
            today_rows = [[r.ts_text, *r.scores, r.sid, r.name, r.comment] for r in batch]
            k_values = {row: EXCEPTION_MARK for row in att["effective_exceptions"]}
            special_rows = None

        # ---- Excel 작성(임시 폴더) → 새 인스턴스에서 열기·재계산·저장 → 독립 검증
        out = work / "out"
        out.mkdir()
        tmp = {k: out / p.name for k, p in targets.items()}
        special_info = {}
        for attempt in range(3):  # Excel이 계속 '바쁨'으로 거부하면 Excel 단계만 처음부터 다시
            try:
                with xio.Excel() as xl:
                    xio.build_attendance(xl, tpl, tmp["attendance"], layout, att["direct"], today_rows, k_values,
                                         s.get("today_timestamp_width"))
                    if special:
                        before = work / "special_before.xlsx"
                        before.write_bytes(xio.read_shared(targets["special"]))
                        sl = xio.inspect_special(before, tcfg["score_count"], tcfg.get("special_sheet", ""))
                        special_info = xio.build_special(xl, before, tmp["special"], sl, special_rows)
                    else:
                        xio.export_today_only(xl, tmp["attendance"], layout.today_sheet, tmp["survey"])
                xio.excel_reopen_check(list(tmp.values()))
                break
            except Exception as e:
                if not xio.is_busy(e) or attempt == 2:
                    raise
                time.sleep(3)

        problems, vinfo = xio.verify_attendance(tpl, tmp["attendance"], layout, att["direct"], today_rows, k_values,
                                                att["final"], s.get("today_timestamp_width"))
        if special:
            problems += xio.verify_special(before, tmp["special"], sl, special_rows, special_info["inserted_rows"])
        else:
            problems += xio.verify_survey_copy(tmp["attendance"], tmp["survey"], layout.today_sheet)
        if xio.read_shared(template) != tpl_bytes:
            problems.append("원본 양식이 처리 중에 바뀌었습니다")
        if problems:
            return {"status": "verify_failed", "date": d, "problems": problems,
                    "message": "검증에서 문제가 발견되어 결과 파일을 반영하지 않았습니다(기존 파일 보존)."}

        # ---- 공지문(검증된 파일의 R열 기준)
        # 화면에서 보낸 값이 있으면 그 값(빈칸 = 기본 금요일). 정정 재처리처럼 보내지 않으면 저장된 값 유지
        deadline_override = (req.get("deadline_override") or None) if "deadline_override" in req else prev.get("deadline_override")
        notice = core.make_notice(cdate, vinfo["final"], now, s["notice"], deadline_override)
        notice_tmp = out / notice_path.name
        notice_tmp.write_text(notice["text"], encoding="utf-8-sig")
        targets["notice"], tmp["notice"] = notice_path, notice_tmp

        backups = _place(tmp, targets, s["backup_subdir"], now)

        # 여기부터는 파일이 이미 반영된 상태: 실패해도 '보존'이라고 하지 않고 반영 사실을 알린다
        try:
            result = _result(s, sel, src, tcfg, layout, by_row, ids, dups, att, checks, stats, exc, vinfo, notice,
                             targets, backups, special, special_info, no_absent, now)
        except Exception as e:
            return {"status": "error", "message": f"결과 파일은 검증 후 저장했지만 결과 화면을 만들지 못했습니다: {e!r}. "
                                                  f"저장 위치: {', '.join(str(v) for v in targets.values())}"}
        seed = (history.data or {}).pop("seed_warnings", None)
        if seed:
            result["warnings"].append("기존 결과 파일 가져오기 중 읽지 못한 파일(처리된 수업으로만 기록): " + "; ".join(seed))
        try:
            history.record_run(d, {"date": d, "source": sel["source"], "type": sel["type"], "direct_absent_ids": ids,
                                   "direct_absent_unknown": False, "deadline_override": deadline_override},
                               {"at": now.isoformat(timespec="seconds"), "files": {k: rel(s, v) for k, v in targets.items()},
                                "backups": [rel(s, b) for b in backups], "counts": result["counts"], "excel_verified": True,
                                "responses": len(batch)}, result)
            history.save()
        except Exception as e:
            result["warnings"].insert(0, f"결과 파일은 저장했지만 처리 이력(history.json)을 저장하지 못했습니다: {e!r}. "
                                         "같은 수업을 다시 처리하면 재처리 확인 없이 진행될 수 있으니 주의하세요.")
        return result
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _place(tmp: dict, targets: dict, backup_subdir: str, now: datetime) -> list[str]:
    """기존 파일 백업 → 교체. 중간 실패 시 이미 바꾼 파일을 백업에서 되돌린다."""
    for p in targets.values():
        xio.ensure_writable(p)
        p.parent.mkdir(parents=True, exist_ok=True)
    stamp = now.strftime("%Y%m%d_%H%M%S")
    backups, done = {}, []
    for k, p in targets.items():
        if p.exists():
            b = p.parent / backup_subdir / f"{p.stem}_수정전_{stamp}{p.suffix}"
            b.parent.mkdir(parents=True, exist_ok=True)
            b.write_bytes(xio.read_shared(p))
            backups[k] = b
    try:
        for k, p in targets.items():
            staged = p.with_name(p.name + ".new")  # 같은 폴더에 먼저 쓰고 확인한 뒤 한 번에 교체
            shutil.copyfile(tmp[k], staged)
            if _sha(staged.read_bytes()) != _sha(tmp[k].read_bytes()):
                staged.unlink(missing_ok=True)
                raise UserError(f"{p.name} 저장 확인 실패")
            os.replace(staged, p)
            done.append(k)
    except Exception as e:
        failed = []
        for k, p in targets.items():
            p.with_name(p.name + ".new").unlink(missing_ok=True)
            if k not in done:
                continue
            try:
                if k in backups:
                    shutil.copyfile(backups[k], p)
                else:
                    p.unlink(missing_ok=True)
            except Exception as e2:
                failed.append(f"{p.name}({e2})")
        if failed:
            raise UserError(f"결과 파일 저장 중 오류: {e}. 일부 파일을 되돌리지 못했습니다: {', '.join(failed)} — 백업 폴더의 파일을 확인하세요.")
        raise UserError(f"결과 파일을 저장하지 못했습니다(이전 상태로 되돌림): {e}")
    return [str(b) for b in backups.values()]


def _result(s, sel, src, tcfg, layout, by_row, ids, dups, att, checks, stats, exc, vinfo, notice, targets, backups,
            special, special_info, no_absent, now):
    batch = sel["batch"]
    person = lambda row: {"id": by_row[row].id, "name": by_row[row].name}
    stray_ids = {}
    for r in sel["strays"]:
        stray_ids.setdefault(core.id_text(r.sid).strip(), []).append(r)
    unknown_by_suspect = {}
    for u in checks["unknown_ids"]:
        for sid in u["suspect_ids"]:
            unknown_by_suspect.setdefault(sid, []).append(u)

    def notes(row):
        st, out = by_row[row], []
        for r in stray_ids.get(st.id, []):
            out.append(f"{r.source} {r.ts:%m/%d %H:%M} 응답 있음(이번 수업 응답에 포함 안 됨)")
        for u in unknown_by_suspect.get(st.id, []):
            out.append(f"학번 오타 의심 응답: {u['id']} {u['name']} ({u['time']})")
        return out

    warnings = []
    if dups:
        warnings.append(f"중복 입력된 학번 {len(dups)}개는 한 번만 처리했습니다: {', '.join(dups)}")
    sub_direct = sorted(att["direct"] & att["submitted"])
    if sub_direct:
        warnings.append("직접 결석으로 입력했지만 이번 수업 설문을 제출한 학생: "
                        + ", ".join(f"{by_row[r].id} {by_row[r].name}" for r in sub_direct) + " (입력대로 결석 처리)")
    if checks["unknown_ids"]:
        warnings.append(f"명단과 일치하지 않는 응답 학번 {len(checks['unknown_ids'])}건(자동 교정·출석 처리하지 않음). 아래 '설문 확인 사항' 참고")
    contact = core.notice_contact_problem(s["notice"])
    if contact:
        warnings.insert(0, f"{contact}. 공지문을 쓰기 전에 설정 탭 → 공지문에서 본인 연락처·서명을 입력하세요.")
    if checks["blank_ids"]:
        warnings.append(f"학번이 비어 있는 응답 {len(checks['blank_ids'])}건(고유 응답자 수에서 제외, 원본 그대로 저장)")
    if checks["duplicates"]:
        warnings.append(f"같은 학번의 중복 응답 {len(checks['duplicates'])}명(원본 그대로 보존)")
    if checks["name_mismatch"]:
        warnings.append(f"학번은 맞지만 이름이 명단과 다른 응답 {len(checks['name_mismatch'])}건")
    if sel["strays"]:
        warnings.append(f"이번 수업 응답에 포함하지 않은 다른 설문·늦은 응답 {len(sel['strays'])}건(아래 목록 참고)")
    small_newer = [g for g in sel["newer"] if not g["is_session"]]
    if small_newer:
        warnings.append("더 최근 응답이 있지만 수업 응답 묶음 기준에 못 미쳐 사용하지 않았습니다: "
                        + ", ".join(f"{g['source']} {g['date']} {g['count']}건" for g in small_newer))
    if src["bad_ts"]:
        warnings.append(f"{sel['source']}에 타임스탬프를 읽을 수 없는 행 {len(src['bad_ts'])}개(제외)")
    tz_offset = datetime.now(core.ZoneInfo(src["timezone"])).utcoffset()
    if tz_offset != datetime.now(KST).utcoffset():
        warnings.append(f"설문 원본 시간대가 {src['timezone']}(한국과 다름)입니다. 한국 시간으로 변환해 수업일을 판단했습니다.")
    for eid, info in exc.items():
        st = next((x for x in layout.students if x.id == eid), None)
        if st is None:
            warnings.append(f"출석 예외 학번 {eid}가 명단에 없습니다")
        elif st.row in att["direct"]:
            warnings.append(f"출석 예외 {eid} {st.name}은(는) 직접 결석으로 입력되어 결석이 유지됩니다")
    invalid = sum(len(q["invalid"]) for q in stats["questions"])
    if invalid:
        warnings.append(f"비정상 점수 {invalid}개(평균에서 제외, 원본 그대로 저장)")
    if notice["deadline_passed"]:
        warnings.append(f"SAINT 반영 예정 시각({notice['deadline']})이 지났습니다. 공지문은 '예정이었습니다'로 작성했고 반영 완료 여부는 확인하지 않았습니다.")
    if special:
        warnings.append(f"특강 사후설문 유형: 출결 파일 today는 비우고, K열(제출 판정)을 사후설문 응답 기준 값으로 기록했습니다(수식 대체 {len(layout.students)}칸).")
        if special_info.get("inserted_rows"):
            warnings.append(f"사후설문 파일 응답 칸이 부족해 {special_info['inserted_rows']}행을 추가했습니다(집계 범위 자동 확장).")
    elif att["effective_exceptions"]:
        warnings.append(f"출석 예외 {len(att['effective_exceptions'])}명은 K열에 '{EXCEPTION_MARK}'로 기록했습니다(R열 수식 유지).")

    def show(v):
        return "" if v is None else core.id_text(v) if not isinstance(v, str) else v

    return {
        "status": "done", "processed_at": now.strftime("%Y-%m-%d %H:%M:%S"),
        "date": sel["date"], "date_label": core.ko_date(date.fromisoformat(sel["date"])),
        "mode": sel["type"], "mode_label": tcfg["label"], "no_absent": no_absent,
        "source": {"name": sel["source"], "title": src["title"], "sheet": src["sheet"], "timezone": src["timezone"],
                   "url": src["url"], "first": sel["group"]["first"], "last": sel["group"]["last"],
                   "rows": [batch[0].row, batch[-1].row] if batch else [],
                   "excluded_columns": src["mapping"]["excluded"]},
        "counts": {"roster": len(layout.students), "direct": len(att["direct"]), "additional": len(att["additional"]),
                   "final": len(vinfo["final"]), "present": len(layout.students) - len(vinfo["final"]),
                   "exceptions": len(att["effective_exceptions"]), "responses": len(batch),
                   "unique_ids": checks["unique_ids"], "matched_students": len(att["submitted"])},
        "direct": [person(r) | {"submitted": r in att["submitted"]} for r in sorted(att["direct"], key=lambda r: by_row[r].name)],
        "additional": [person(r) | {"notes": notes(r)} for r in sorted(att["additional"], key=lambda r: by_row[r].name)],
        "final": [{"id": i, "name": n} for i, n in sorted(vinfo["final"], key=lambda p: (p[1], p[0]))],
        "exceptions": [{"id": eid, "name": info.get("name", ""), "note": info.get("note", ""),
                        "added_at": info.get("added_at", ""),
                        "effective": any(by_row[r].id == eid for r in att["effective_exceptions"])}
                       for eid, info in exc.items()],
        "survey": {**checks, "stats": stats, "hourly": core.hourly_distribution(batch),
                   "matched_students": len(att["submitted"]),
                   "raw": [{"row": r.row, "time": r.ts_text, "id": show(r.sid), "name": show(r.name),
                            "scores": [show(v) for v in r.scores], "comment": show(r.comment)} for r in batch]},
        "strays": [r.brief() for r in sel["strays"]],
        "notice": {**notice, "path": rel(s, targets["notice"])},
        "files": {k: rel(s, v) for k, v in targets.items()},
        "backups": [rel(s, b) for b in backups],
        "verification": {
            "excel": "Microsoft Excel에서 복구 없이 열기·전체 재계산·저장 확인",
            "checks": [
                f"P열 'ㅇ' {len(att['direct'])}명 = 입력 학번과 일치",
                f"R열 최종결석 {len(vinfo['final'])}명 = 직접 결석 + 설문 미제출 − 출석 예외 계산과 일치",
                "공지문 명단 = 검증한 R열 최종결석",
                "수식·시트·다른 열 값·병합·인쇄 설정 보존, 새 수식 오류 없음",
                ("today 비움 + 사후설문 파일에 " + str(len(batch)) + "건 저장(집계 수식·차트 유지)") if special else
                f"today {len(batch)}건 = 원본 순서·값 그대로, 설문 파일은 today 시트만·내용 동일",
                "원본 양식 변경 없음",
            ],
            "errors": {"pre_existing": len(vinfo["errors"]["pre_existing"]),
                       "lookup_no_match": vinfo["errors"]["lookup_no_match"], "new": 0},
        },
        "warnings": warnings,
    }


def set_exceptions(req: dict, settings: dict, history: History, fetch, now=None) -> dict:
    """출석 정정: 해당 수업일·학번에만 예외를 기록하고 파일을 다시 만든다. 실패하면 기록을 되돌린다."""
    if not LOCK.acquire(blocking=False):
        return {"status": "busy", "message": "이미 처리 중입니다. 현재 작업이 끝난 뒤 다시 시도해 주세요."}
    try:
        return _set_exceptions(req, settings, history, fetch, now)
    finally:
        LOCK.release()


def _set_exceptions(req, settings, history, fetch, now):
    d = req.get("date")
    sess = history.sessions.get(d)
    if not sess:
        return {"status": "error", "message": f"{d} 처리 이력이 없습니다."}
    add = req.get("action", "add") == "add"
    ids = [i for i in req.get("ids", []) if i]
    if not ids:
        return {"status": "error", "message": "정정할 학생이 없습니다."}
    before = {k: dict(v) for k, v in history.exceptions(d).items()}
    log_len = len(history.data["exception_log"])
    names = {p["id"]: p["name"] for p in (sess.get("last_result") or {}).get("additional", [])}
    names |= {e["id"]: e["name"] for e in (sess.get("last_result") or {}).get("exceptions", [])}
    for sid in ids:
        history.set_exception(d, sid, add, req.get("note", "") or ("결과 화면에서 출석 정정" if add else "출석 정정 취소"),
                              names.get(sid, ""))
    result = process({"session": {"date": d, "source": sess.get("source")}, "reprocess_mode": "keep",
                      "confirm_reprocess": True}, settings, history, fetch, now)
    if result.get("status") != "done":
        history.data["exceptions"][d] = before
        if not before:
            history.data["exceptions"].pop(d, None)
        del history.data["exception_log"][log_len:]
    history.save()
    return result
