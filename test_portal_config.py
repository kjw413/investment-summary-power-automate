"""실제 그룹웨어와 연결하지 않는 빌드 설정 검사."""
import json
import re
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from portal_config import load_portal, render_helpers, set_host


class PortalConfigTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.settings = self.root / "portal.local.json"

    def configure(self, host="portal.example.invalid", title="테스트 포털", **extra):
        data = {"host": host, "title": title, **extra}
        self.settings.write_text(json.dumps(data), encoding="utf-8-sig")
        return load_portal(self.root)

    def test_missing_and_invalid(self):
        with self.assertRaises(FileNotFoundError):
            load_portal(self.root)
        for host in ("*.invalid", "https://site.invalid", "site.invalid/x", "site.invalid:80",
                     "one..invalid", "name-.invalid", "site.invalid\n", "127.0.0.1", 10):
            with self.subTest(host=host), self.assertRaises(ValueError):
                self.configure(host)
        for title in ("", " *", "포털*", "제목\nSET", "'''", "%변수%", None):
            with self.subTest(title=title), self.assertRaises(ValueError):
                self.configure(title=title)
        with self.assertRaises(ValueError):
            self.configure(extra_key="unexpected")

    def test_template_values(self):
        host, title = self.configure()
        self.assertEqual(title, "테스트 포털")
        self.assertEqual(set_host("__PORTAL_HOST__", host), host)
        rx = set_host("__PORTAL_HOST_RE__", host)
        self.assertTrue(re.fullmatch(rx, host))
        self.assertFalse(re.fullmatch(rx, host.replace(".", "x")))

    def test_helpers_follow_domain_change(self):
        (self.root / "목록읽기").mkdir()
        files = ("자동입력.ps1", "목록읽기/start.js", "목록읽기/collector.js", "목록읽기/manifest.json")
        for name in files:
            src = Path(__file__).parent / (name + ".in")
            (self.root / (name + ".in")).write_bytes(src.read_bytes())
        for host in ("old.example.invalid", "new-site.example.invalid"):
            render_helpers(self.root, host)
            manifest = json.loads((self.root / files[-1]).read_bytes())
            self.assertEqual(manifest["host_permissions"], [f"https://{host}/*", f"http://{host}/*"])
            for name in files[:-1]:
                text = (self.root / name).read_text(encoding="utf-8")
                self.assertIn(re.escape(host), text)
                self.assertNotIn("__PORTAL_", text)
            self.assertTrue((self.root / files[0]).read_bytes().startswith(b"\xef\xbb\xbf"))
