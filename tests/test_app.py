"""로컬 웹 서버의 Google 연결 복귀 화면·보안 확인(Excel·Google 없이 실행)."""
import sys
import threading
import unittest
import urllib.error
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import app


class LocalServer(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.server = ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        cls.base = f"http://127.0.0.1:{cls.server.server_port}"
        threading.Thread(target=cls.server.serve_forever, daemon=True).start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()

    def get(self, path, headers=None):
        req = urllib.request.Request(self.base + path, headers=headers or {})
        try:
            with urllib.request.urlopen(req, timeout=10) as r:
                return r.status, r.read().decode("utf-8"), r.headers
        except urllib.error.HTTPError as e:
            with e:
                return e.code, e.read().decode("utf-8"), e.headers

    def test_main_page_has_token_and_server_name(self):
        code, body, headers = self.get("/")
        self.assertEqual(code, 200)
        self.assertIn(app.TOKEN, body)
        self.assertTrue(headers["Server"].startswith(app.SERVER_NAME))

    def test_oauth_return_page_escapes_and_explains(self):
        code, body, _ = self.get("/?error=%3Cscript%3Ealert(1)%3C/script%3E")
        self.assertEqual(code, 200)
        self.assertNotIn("<script>alert(1)", body)
        self.assertIn("&lt;script&gt;", body)
        code, body, _ = self.get("/?error=access_denied")
        self.assertIn("테스트 사용자", body)
        code, body, _ = self.get("/?code=x&state=wrong")
        self.assertEqual(code, 200)
        self.assertIn("Google 연결 실패", body)

    def test_api_requires_token(self):
        code, _, _ = self.get("/api/state")
        self.assertEqual(code, 403)
        code, body, _ = self.get("/api/state", {"X-App-Token": app.TOKEN})
        self.assertEqual(code, 200)
        self.assertIn('"todo"', body)

    def test_port_owner_detects_this_program(self):
        self.assertEqual(app.port_owner(self.server.server_port), "self")


if __name__ == "__main__":
    unittest.main()
