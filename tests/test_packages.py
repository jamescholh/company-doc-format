"""Check the downloads linked from README against their unpacked sources."""
import contextlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock
from zipfile import ZipFile

from tools import package
from tools.package import BUNDLES, FILES, ROOT


class PackageTests(unittest.TestCase):
    def test_downloads_match_sources(self):
        readme = (ROOT / "README.md").read_text(encoding="utf-8")
        for filename, prefix in BUNDLES.items():
            with self.subTest(filename=filename):
                self.assertIn(f"/dist/{filename}", readme)
                with ZipFile(ROOT / "dist" / filename) as bundle:
                    self.assertCountEqual(bundle.namelist(), [prefix + f for f in FILES])
                    self.assertIsNone(bundle.testzip())
                    for name in FILES:
                        actual = bundle.read(prefix + name)
                        expected = (ROOT / name).read_bytes()
                        if not name.endswith(".docx"):
                            actual = actual.replace(b"\r\n", b"\n")
                            expected = expected.replace(b"\r\n", b"\n")
                        self.assertEqual(actual, expected, f"請執行 tools/package.py 更新 {name}")

    def test_company_settings_stay_private(self):
        ignored = (ROOT / ".gitignore").read_text(encoding="utf-8").split()
        self.assertIn("company.json", ignored)
        self.assertIn("*.skill", ignored)
        self.assertNotIn("company.json", FILES)

    def test_names_are_ascii(self):
        for name in FILES:
            self.assertTrue(name.isascii(), name)

    def test_private_package_and_install(self):
        """公司版只比公開版多一個 company.json，安裝後的版本碼相同，舊檔只列出不刪除。"""
        with tempfile.TemporaryDirectory() as tmp:
            root, out, skill = Path(tmp)/"src", Path(tmp)/"out", Path(tmp)/"skill"
            for name in FILES:
                (root/name).parent.mkdir(parents=True, exist_ok=True)
                (root/name).write_bytes((ROOT/name).read_bytes())
            (root/"company.json").write_text(json.dumps({"group_name": "範例集團"}, ensure_ascii=False), encoding="utf-8")
            skill.mkdir()
            (skill/"old.md").write_text("舊檔", encoding="utf-8")
            log = io.StringIO()
            done = subprocess.CompletedProcess([], 0, stdout=package.version() + "\n")
            with (mock.patch.object(package, "ROOT", root), mock.patch.object(subprocess, "run", return_value=done),
                  contextlib.redirect_stdout(log)):
                package.package(out)
                package.install(skill)
            for name in BUNDLES:
                with ZipFile(out/name) as z:
                    self.assertFalse([n for n in z.namelist() if n.endswith("company.json")])
            with ZipFile(out/package.PRIVATE) as z:
                self.assertCountEqual(z.namelist(), ["company-doc-format/" + n for n in FILES + ("company.json",)])
            self.assertTrue((skill/"old.md").is_file())
            self.assertIn("old.md", log.getvalue())
            self.assertTrue((skill/"company.json").is_file())
