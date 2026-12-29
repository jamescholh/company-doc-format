"""Check the downloads linked from README against their unpacked sources."""
import unittest
from zipfile import ZipFile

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
