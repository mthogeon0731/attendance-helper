"""Google Sheets 읽기 전용 연결(OAuth 데스크톱 앱 방식, 표준 라이브러리만 사용).

인증정보(클라이언트 JSON, 토큰)는 소스 코드가 아닌 SECRET_DIR에 저장한다.
범위는 spreadsheets.readonly 하나뿐이므로 원본을 수정할 수 없다.
"""
from __future__ import annotations

import base64
import hashlib
import json
import re
import secrets
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

from core import UserError

SCOPE = "https://www.googleapis.com/auth/spreadsheets.readonly"
AUTH_URI = "https://accounts.google.com/o/oauth2/v2/auth"
TOKEN_URI = "https://oauth2.googleapis.com/token"
API = "https://sheets.googleapis.com/v4/spreadsheets/"


class GoogleHTTPError(UserError):
    def __init__(self, msg, code, error=""):
        super().__init__(msg)
        self.code, self.error = code, error


class Google:
    def __init__(self, secret_dir: Path):
        self.dir = secret_dir
        self.client_path = secret_dir / "google_client.json"
        self.token_path = secret_dir / "google_token.json"
        self._pending = {}

    # ---- 설정
    def save_client(self, text: str):
        try:
            data = json.loads(text)
        except ValueError:
            raise UserError("Google OAuth 클라이언트 JSON 형식이 아닙니다.")
        info = data.get("installed")
        if not info or not info.get("client_id") or not info.get("client_secret"):
            raise UserError("'데스크톱 앱' 유형의 OAuth 클라이언트 JSON이 필요합니다(installed 항목).")
        self.dir.mkdir(parents=True, exist_ok=True)
        self.client_path.write_text(json.dumps(data), encoding="utf-8")

    def status(self) -> dict:
        return {"client": self.client_path.exists(), "connected": self.token_path.exists(),
                "secret_dir": str(self.dir)}

    def _client(self) -> dict:
        if not self.client_path.exists():
            raise UserError("Google 연결 설정이 없습니다. 설정 탭에서 OAuth 클라이언트 JSON을 등록해 주세요.")
        return json.loads(self.client_path.read_text(encoding="utf-8"))["installed"]

    # ---- OAuth (루프백 + PKCE)
    def auth_url(self, redirect_uri: str) -> str:
        c = self._client()
        state = secrets.token_urlsafe(24)
        verifier = secrets.token_urlsafe(64)
        challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
        self._pending[state] = (verifier, redirect_uri)
        return AUTH_URI + "?" + urllib.parse.urlencode({
            "client_id": c["client_id"], "redirect_uri": redirect_uri, "response_type": "code", "scope": SCOPE,
            "access_type": "offline", "prompt": "consent", "state": state,
            "code_challenge": challenge, "code_challenge_method": "S256"})

    def finish(self, code: str, state: str):
        if state not in self._pending:
            raise UserError("Google 연결 요청이 만료되었습니다. 설정에서 다시 연결해 주세요.")
        verifier, redirect = self._pending.pop(state)
        c = self._client()
        tok = self._post(TOKEN_URI, {"code": code, "client_id": c["client_id"], "client_secret": c["client_secret"],
                                     "redirect_uri": redirect, "grant_type": "authorization_code",
                                     "code_verifier": verifier})
        if "refresh_token" not in tok:
            raise UserError("Google이 갱신 토큰을 주지 않았습니다. 다시 연결해 주세요.")
        tok["expires_at"] = time.time() + tok.get("expires_in", 3600) - 60
        self.token_path.write_text(json.dumps(tok), encoding="utf-8")

    def disconnect(self):
        """Google 쪽 권한도 취소(가능하면)하고 이 컴퓨터의 토큰을 지운다. 인수인계 전 전임자가 실행."""
        if self.token_path.exists():
            try:
                tok = json.loads(self.token_path.read_text(encoding="utf-8"))
                self._post("https://oauth2.googleapis.com/revoke", {"token": tok.get("refresh_token") or tok.get("access_token", "")})
            except Exception:
                pass  # 이미 만료·취소된 경우 등: 로컬 삭제는 계속
        self.token_path.unlink(missing_ok=True)

    def _token(self) -> str:
        if not self.token_path.exists():
            raise UserError("Google 계정이 연결되지 않았습니다. 설정 탭에서 'Google 연결'을 눌러 주세요.")
        tok = json.loads(self.token_path.read_text(encoding="utf-8"))
        if tok.get("expires_at", 0) > time.time():
            return tok["access_token"]
        c = self._client()
        try:
            new = self._post(TOKEN_URI, {"client_id": c["client_id"], "client_secret": c["client_secret"],
                                         "refresh_token": tok["refresh_token"], "grant_type": "refresh_token"})
        except GoogleHTTPError as e:
            if e.code in (400, 401):  # invalid_grant 등: 토큰 만료·취소
                raise UserError(f"Google 인증이 만료되었습니다. 설정 탭에서 'Google 연결'을 다시 눌러 주세요. ({e})")
            raise
        tok.update(new)
        tok["expires_at"] = time.time() + new.get("expires_in", 3600) - 60
        self.token_path.write_text(json.dumps(tok), encoding="utf-8")
        return tok["access_token"]

    # ---- HTTP
    def _post(self, url, form):
        req = urllib.request.Request(url, urllib.parse.urlencode(form).encode(), method="POST")
        return self._send(req)

    def _get(self, url, params):
        req = urllib.request.Request(url + "?" + urllib.parse.urlencode(params, doseq=True),
                                     headers={"Authorization": "Bearer " + self._token()})
        return self._send(req)

    @staticmethod
    def _send(req):
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                return json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            err = ""
            try:
                body = json.loads(e.read().decode("utf-8"))
                err = body.get("error") if isinstance(body.get("error"), str) else ""
                msg = body.get("error_description") or (body.get("error") or {}).get("message") or body.get("error")
            except Exception:
                msg = e.reason
            hint = " (이 Google 계정에 해당 시트 보기 권한이 있는지 확인)" if e.code in (403, 404) else ""
            raise GoogleHTTPError(f"Google 응답 오류 {e.code}: {msg}{hint}", e.code, err)
        except urllib.error.URLError as e:
            raise UserError(f"Google에 연결할 수 없습니다(인터넷 연결 확인): {e.reason}")

    # ---- 시트 읽기(매번 최신)
    def fetch(self, url_or_id: str, sheet: str = "") -> dict:
        m = re.search(r"/d/([A-Za-z0-9_-]+)", url_or_id)
        sid = m[1] if m else url_or_id.strip()
        meta = self._get(API + sid, {"fields": "properties(title,timeZone),sheets(properties(title,index))"})
        titles = [s["properties"]["title"] for s in sorted(meta["sheets"], key=lambda s: s["properties"]["index"])]
        title = sheet or titles[0]
        if title not in titles:
            raise UserError(f"'{meta['properties']['title']}'에 '{title}' 시트가 없습니다. 시트: {', '.join(titles)}")
        rng = "'" + title.replace("'", "''") + "'"
        common = {"majorDimension": "ROWS"}
        raw = self._get(API + sid + "/values/" + urllib.parse.quote(rng, safe=""),
                        {**common, "valueRenderOption": "UNFORMATTED_VALUE", "dateTimeRenderOption": "SERIAL_NUMBER"})
        fmt = self._get(API + sid + "/values/" + urllib.parse.quote(rng, safe=""),
                        {**common, "valueRenderOption": "FORMATTED_VALUE"})
        return {"id": sid, "title": meta["properties"]["title"], "timezone": meta["properties"]["timeZone"],
                "sheet": title, "values": raw.get("values", []), "formatted": fmt.get("values", [])}
