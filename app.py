"""로컬 웹앱(이 컴퓨터에서만 접속): http://127.0.0.1:8765 (포트는 설정에서 변경)

실행: 출결 프로그램 실행.bat  (또는  python app.py [--no-browser])
"""
from __future__ import annotations

import html
import json
import mimetypes
import os
import secrets
import sys
import tempfile
import threading
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import core
import engine
import excel_io as xio
from core import KST, UserError
from google_sheets import Google
from store import APP_DIR, SECRET_DIR, History, load_settings, resolve, save_settings, validate_settings

SERVER_NAME = "AttendanceHelper"
TOKEN = secrets.token_urlsafe(24)
GOOGLE = Google(SECRET_DIR)
HISTORY_LOCK = threading.Lock()


def settings():
    return load_settings()


def redirect_uri(port):
    return f"http://127.0.0.1:{port}/"


def fetcher(s):
    return engine.fetch_all(s, GOOGLE)


def enabled_sources(s):
    return [x for x in s.get("sources", []) if x.get("enabled", True) is not False]


def setup_todo(s) -> list[str]:
    """처음 쓰는 사람이 아직 하지 않은 설정(빠른 확인만, Excel·Google 호출 없음)."""
    todo = []
    root = Path(s["project_root"])
    tpl = resolve(s, s["template_path"])
    if not root.exists():
        todo.append(f"프로젝트 폴더가 없습니다: {root} — 설정 탭의 '프로젝트 루트'를 확인하세요.")
    elif not tpl.exists():
        todo.append(f"출결 원본 양식이 없습니다: {tpl} — 이번 학기 양식을 이 위치에 두거나 설정 탭에서 경로를 바꾸세요.")
    if not enabled_sources(s):
        todo.append("설문 원본(Google 설문 응답 시트 주소)이 없습니다 — 설정 탭 → 설문 원본 → [원본 추가].")
    g = GOOGLE.status()
    if not g["client"]:
        todo.append("Google OAuth 클라이언트 JSON이 등록되지 않았습니다 — 설정 탭 → Google 연결(README 3장).")
    elif not g["connected"]:
        todo.append("Google 계정이 연결되지 않았습니다 — 설정 탭 → [Google 연결].")
    problem = core.notice_contact_problem(s["notice"])
    if problem:
        todo.append(problem + " — 설정 탭 → 공지문.")
    return todo


def history_summary(h: History):
    rows = []
    for d, sess in sorted(h.sessions.items(), reverse=True):
        last = sess["runs"][-1] if sess.get("runs") else {}
        res = sess.get("last_result") or {}
        rows.append({"date": d, "source": sess.get("source") or "", "type": sess.get("type") or "",
                     "direct": len(sess.get("direct_absent_ids", [])),
                     "final": (res.get("counts") or {}).get("final"), "runs": len(sess.get("runs", [])),
                     "last_at": last.get("at", ""), "imported": bool(last.get("imported")),
                     "files": last.get("files", {}), "has_result": bool(res),
                     "exceptions": len(h.exceptions(d))})
    return {"sessions": rows, "exception_log": list(reversed((h.data or {}).get("exception_log", [])))}


def allowed_path(p: str) -> Path:
    """열기·다운로드는 프로젝트 폴더 안의 결과 파일만. 이력의 상대 경로는 프로젝트 루트 기준."""
    s = settings()
    root = Path(s["project_root"]).resolve()
    path = resolve(s, p).resolve()
    if root not in path.parents and path != root:
        raise UserError("프로젝트 폴더 밖의 파일은 열 수 없습니다.")
    if path.is_file() and path.suffix.lower() not in (".xlsx", ".txt"):
        raise UserError("엑셀·텍스트 결과 파일만 열 수 있습니다.")
    if not path.exists():
        raise UserError(f"파일이 없습니다: {path}")
    return path


def setup_check():
    s = settings()
    out = []

    def item(ok, label, detail=""):
        out.append({"ok": ok, "label": label, "detail": detail})
    tpl = resolve(s, s["template_path"])
    if not tpl.exists():
        item(False, "출결 원본 양식", f"파일이 없습니다: {tpl} (설정 탭의 프로젝트 루트·양식 경로 확인)")
    else:
        try:
            with tempfile.TemporaryDirectory() as td:
                copy = Path(td) / "t.xlsx"
                copy.write_bytes(xio.read_shared(tpl))
                lay = xio.inspect_template(copy, s["roster_sheet"], s["today_sheet"])
            item(True, "출결 원본 양식", f"{tpl.name}: '{lay.roster_sheet}' 시트, 학생 {len(lay.students)}명 "
                 f"({lay.first_row}~{lay.last_row}행), 판정 열 K={lay.qr_col}, P={lay.direct_col}, R={lay.final_col}")
        except Exception as e:
            item(False, "출결 원본 양식", str(e))
    for key, label in (("attendance_dir", "출결 저장 폴더"), ("survey_dir", "설문 저장 폴더"), ("notice_dir", "공지문 폴더")):
        p = resolve(s, s[key])
        item(True, label, str(p) + ("" if p.exists() else " (처음 처리할 때 자동으로 만듭니다)"))
    sources = enabled_sources(s)
    used_types = {x["type"] for x in sources}
    for name, t in s["survey_types"].items():
        if t.get("output") == "special_file" and name in used_types:
            p = resolve(s, t["special_file"])
            item(p.exists(), f"특강 사후설문 결과 파일({t['label']})", str(p) + ("" if p.exists() else " — 이 유형의 설문을 처리하려면 필요합니다"))
    problem = core.notice_contact_problem(s["notice"])
    n = s["notice"]
    item(not problem, "공지문 연락처·서명", problem or f"{n['signature']} / {n['email']} / {n['phone']}")
    try:
        with xio.Excel() as xl:
            item(True, "Microsoft Excel", f"버전 {xl.app.Version}")
    except Exception as e:
        item(False, "Microsoft Excel", str(e))
    st = GOOGLE.status()
    item(st["client"], "Google OAuth 클라이언트 등록", st["secret_dir"] if st["client"] else "설정 탭에서 클라이언트 JSON을 등록하세요(README 3장).")
    if not sources:
        item(False, "설문 원본", "설정 탭 → 설문 원본에 Google 설문 응답 시트 주소를 추가하세요.")
    if not st["connected"]:
        item(False, "Google 계정 연결", "설정 탭에서 [Google 연결]을 눌러 주세요.")
    else:
        for src in sources:
            try:
                d = GOOGLE.fetch(src["url"], src.get("sheet", ""))
                item(True, f"설문 원본 '{src['name']}'", f"{d['title']} / {d['sheet']} / 시간대 {d['timezone']} / 행 {len(d['values'])}")
            except Exception as e:
                item(False, f"설문 원본 '{src['name']}'", str(e))
    return out


class Handler(BaseHTTPRequestHandler):
    server_version = SERVER_NAME + "/1.0"

    def log_message(self, fmt, *args):  # 콘솔을 조용히
        pass

    def _host_ok(self):
        return self.headers.get("Host", "").split(":")[0] in ("127.0.0.1", "localhost")

    def _send(self, code, body: bytes, ctype="application/json; charset=utf-8", extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, data, code=200):
        self._send(code, json.dumps(data, ensure_ascii=False, default=str).encode("utf-8"))

    def _page(self, text, code=200):
        self._send(code, text.encode("utf-8"), "text/html; charset=utf-8")

    def do_GET(self):
        if not self._host_ok():
            return self._send(403, b"forbidden", "text/plain")
        url = urllib.parse.urlparse(self.path)
        q = dict(urllib.parse.parse_qsl(url.query))
        if url.path == "/":
            if "code" in q or "error" in q:  # Google OAuth 리디렉션
                try:
                    if "error" in q:
                        raise UserError(q["error"] + (" — 이 Google 계정이 Cloud 프로젝트의 테스트 사용자인지 확인하세요."
                                                      if q["error"] == "access_denied" else ""))
                    GOOGLE.finish(q["code"], q.get("state", ""))
                    msg = "Google 연결이 완료되었습니다. 이 창을 닫고 프로그램 화면으로 돌아가세요."
                except Exception as e:
                    msg = f"Google 연결 실패: {e}"
                return self._page(f"<meta charset=utf-8><body style='font-family:sans-serif;padding:40px'>"
                                  f"<h2>{html.escape(msg)}</h2><p><a href='/'>프로그램으로 돌아가기</a></p></body>")
            page = (APP_DIR / "static" / "index.html").read_text(encoding="utf-8").replace("__TOKEN__", TOKEN)
            return self._page(page)
        if url.path.startswith("/api/") and q.get("token") != TOKEN and self.headers.get("X-App-Token") != TOKEN:
            return self._json({"status": "error", "message": "잘못된 요청"}, 403)
        try:
            if url.path == "/api/state":
                with HISTORY_LOCK:
                    h = History()
                s = settings()
                return self._json({"settings": s, "google": GOOGLE.status(), "history": history_summary(h),
                                   "redirect_uri": redirect_uri(self.server.server_port), "todo": setup_todo(s)})
            if url.path == "/api/result":
                with HISTORY_LOCK:
                    sess = History().sessions.get(q.get("date", "")) or {}
                res = sess.get("last_result")
                if not res:
                    return self._json({"status": "error", "message": "저장된 결과가 없습니다."})
                # 지난 결과를 다시 볼 때도 '지금' 기준으로 마감 문구를 다시 만든다(지난 마감을 미래처럼 쓰지 않음)
                n = core.make_notice(date.fromisoformat(res["date"]), [(p["id"], p["name"]) for p in res["final"]],
                                     datetime.now(KST), settings()["notice"], sess.get("deadline_override"))
                if n["text"] != res["notice"]["text"]:
                    res["notice"] = {**res["notice"], **n,
                                     "regenerated": "현재 시각·현재 설정 기준으로 공지문을 다시 만들었습니다(저장된 txt 파일은 처리 당시 내용)."}
                return self._json(res)
            if url.path == "/api/download":
                p = allowed_path(q.get("path", ""))
                if not p.is_file():
                    raise UserError("파일만 내려받을 수 있습니다.")
                name = urllib.parse.quote(p.name)
                ctype = mimetypes.guess_type(p.name)[0] or "application/octet-stream"
                return self._send(200, xio.read_shared(p), ctype,
                                  {"Content-Disposition": f"attachment; filename*=UTF-8''{name}"})
        except UserError as e:
            return self._json({"status": "error", "message": str(e)}, 400)
        except Exception as e:
            return self._json({"status": "error", "message": f"오류: {e!r}"}, 500)
        self._send(404, b"not found", "text/plain")

    def do_POST(self):
        if not self._host_ok() or self.headers.get("X-App-Token") != TOKEN:
            return self._json({"status": "error", "message": "잘못된 요청"}, 403)
        length = int(self.headers.get("Content-Length") or 0)
        body = json.loads(self.rfile.read(length).decode("utf-8") or "{}") if length else {}
        path = urllib.parse.urlparse(self.path).path
        try:
            if path == "/api/process":
                with HISTORY_LOCK:
                    h = History()
                return self._json(engine.process(body, settings(), h, fetcher))
            if path == "/api/exceptions":
                with HISTORY_LOCK:
                    h = History()
                return self._json(engine.set_exceptions(body, settings(), h, fetcher))
            if path == "/api/groups":
                return self._json(groups())
            if path == "/api/settings":
                s = body.get("settings") or {}
                validate_settings(s)
                save_settings(s)
                return self._json({"status": "ok"})
            if path == "/api/check":
                return self._json({"status": "ok", "items": setup_check()})
            if path == "/api/google/client":
                GOOGLE.save_client(body.get("json", ""))
                return self._json({"status": "ok"})
            if path == "/api/google/auth":
                return self._json({"status": "ok", "url": GOOGLE.auth_url(redirect_uri(self.server.server_port))})
            if path == "/api/google/disconnect":
                GOOGLE.disconnect()
                return self._json({"status": "ok"})
            if path == "/api/open":
                p = allowed_path(body.get("path", ""))
                os.startfile(str(p.parent if body.get("folder") else p))
                return self._json({"status": "ok"})
        except UserError as e:
            return self._json({"status": "error", "message": str(e)})
        except Exception as e:
            return self._json({"status": "error", "message": f"오류: {e!r}"})
        self._json({"status": "error", "message": "알 수 없는 요청"}, 404)


def groups():
    """고급 옵션: 최근 응답 묶음 목록(수업 직접 선택용)."""
    s = settings()
    sources = engine.fetch_all(s, GOOGLE)
    with tempfile.TemporaryDirectory() as td:
        copy = Path(td) / "t.xlsx"
        copy.write_bytes(xio.read_shared(resolve(s, s["template_path"])))
        n = len(xio.inspect_template(copy, s["roster_sheet"], s["today_sheet"]).students)
    threshold = core.session_threshold(s, n)
    _, summary = core.group_responses(sources, threshold)
    return {"status": "ok", "threshold": threshold, "groups": list(reversed(summary))[:40]}


def port_owner(port: int) -> str | None:
    """포트를 쓰는 프로그램: 'self'(이 프로그램), 'other', 비어 있으면 None."""
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/", timeout=3) as r:
            return "self" if (r.headers.get("Server") or "").startswith(SERVER_NAME) else "other"
    except urllib.error.HTTPError as e:
        return "self" if (e.headers.get("Server") or "").startswith(SERVER_NAME) else "other"
    except (urllib.error.URLError, OSError):
        return None


def main():
    port = int(settings().get("port") or 8765)
    url = f"http://127.0.0.1:{port}/"
    browser = "--no-browser" not in sys.argv
    owner = port_owner(port)
    if owner == "self":
        print(f"이미 실행 중입니다: {url}")
        if browser:
            webbrowser.open(url)
        return
    if owner == "other":
        print(f"포트 {port}을(를) 다른 프로그램이 사용 중입니다. 출결자동화\\data\\settings.json에 "
              f'"port": {port + 1} 처럼 다른 번호를 적은 뒤 다시 실행하세요.')
        sys.exit(1)
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    print(f"글쓰기센터 출결 처리 프로그램: {url}\n이 창을 닫으면 프로그램이 종료됩니다.")
    if browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
