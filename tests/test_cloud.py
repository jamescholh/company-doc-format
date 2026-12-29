"""Run from repository root with python -B -m unittest discover -s tests, then repeat with -B -S."""
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from scripts import cloud, basic, build
from scripts.basic import W

BASE = "範例事業集團\n文件管理規範－第二版\n2026年03月4日\n壹、目的\n內文不可出現在摘要裡。\n一、檢查\n"


def block_external(event, args):
    if event.startswith(("socket.", "subprocess.", "os.system", "os.spawn", "os.exec")):
        raise AssertionError("不應啟動外部程式或網路連線 " + event)


sys.addaudithook(block_external)


class CloudTests(unittest.TestCase):
    def setUp(self):
        area = tempfile.TemporaryDirectory()
        self.addCleanup(area.cleanup)
        self.root = Path(area.name)
        self.src = self.root / "sample.txt"
        self.out = self.root / "out"
        self.src.write_text(BASE, encoding="utf-8-sig")

    def run_both(self, src, fixes=None):
        original = src.read_bytes()
        r = cloud.run(src, self.out, fixes=fixes)
        self.assertFalse(list(self.out.glob("*.docx")))
        self.assertTrue(Path(r["review"]).is_file())
        res = cloud.run(src, self.out, r["token"], fixes)
        self.assertTrue(res["verified"])
        self.assertEqual(original, src.read_bytes())
        self.assertTrue(Path(res["report"]).is_file())
        self.assertIsNone(res["pdf_preview"])
        self.assertFalse(list(self.out.glob("*.json")))
        return r, res

    def xml(self, result, part="word/document.xml"):
        with ZipFile(result["docx"]) as z:
            return ET.fromstring(z.read(part))

    def test_text_and_date(self):
        r, res = self.run_both(self.src)
        self.assertEqual((r["doc_type"], r["paragraphs"], res["issues"]), ("規範類", 6, 1))
        self.assertNotIn("範例事業", json.dumps(r, ensure_ascii=False))
        self.assertNotIn("目的", json.dumps(r, ensure_ascii=False))
        self.assertNotIn("內文不可", Path(r["review"]).read_text())
        self.assertIn("目的", Path(r["review"]).read_text())
        body = self.xml(res)
        # 原引擎會保留空白頁尾，僅檢查單頁不顯示頁碼。
        if body.find(".//"+W+"footerReference") is not None:
            footer = self.xml(res, "word/footer1.xml")
            self.assertEqual(list(footer.iter(W+"instrText")), [])
            self.assertEqual(list(footer.iter(W+"t")), [])
        self.assertEqual([e.get(W+"val") for e in body.iter(W+"pStyle")],
                         ["doctitle", "doctitle", "docdate", "lvl1", "body1", "lvl2"])
        if build.Document:
            self.assertTrue(build.Document(res["docx"]).paragraphs[4].text.startswith("內文不可"))

    def test_company_template(self):
        r, res = self.run_both(basic.TEMPLATE, {"T1": "2"})
        self.assertEqual((r["paragraphs"],r["tables"]),(28,1))
        xml = self.xml(res)
        self.assertEqual(len(list(xml.iter(W+"tblHeader"))),2)
        self.assertIsNotNone(xml.find(".//"+W+"footerReference"))
        self.assertFalse(any("表格內文" in str(t) for t in r["rows"]))
        self.assertIn("lvl5", [e.get(W+"val") for e in xml.iter(W+"pStyle")])

    def test_100_items(self):
        self.src.write_text(BASE+"".join(f"{i}. 檢查\n" for i in range(1,101)))
        r,res = self.run_both(self.src)
        self.assertEqual(len(r["rows"]),24)
        self.assertEqual(len(list(self.xml(res).iter(W+"p"))),106)
        self.assertEqual(build.int2label(4,100),"100.")
        self.assertEqual(build.int2label(2,100),"一百、")
        self.assertTrue(cloud.run(self.src, self.out, page=2)["rows"])

    def test_stale_input(self):
        r = cloud.run(self.src,self.out)
        self.src.write_text(BASE+"額外一行")
        with self.assertRaisesRegex(ValueError,"變更"):
            cloud.run(self.src,self.out,r["token"])
        self.assertFalse(list(self.out.glob("*.docx")))

    def test_fix_and_no_overwrite(self):
        r = cloud.run(self.src,self.out)
        f = {"P6":"h3"}
        with self.assertRaisesRegex(ValueError,"變更"):
            cloud.run(self.src,self.out,r["token"],f)
        r,res = self.run_both(self.src,f)
        self.assertIn("lvl3", [e.get(W+"val") for e in self.xml(res).iter(W+"pStyle")])
        with self.assertRaisesRegex(ValueError,"已存在"):
            cloud.run(self.src,self.out,r["token"],f)

    def test_reject_bad_fixes(self):
        for key, role in [("P0","title"), ("P4","skip"), ("P3","h7"), ("T2","1")]:
            with self.assertRaises(ValueError):
                cloud.run(self.src,self.out,fixes={key:role})
        with self.assertRaises(ValueError):
            cloud.run(basic.TEMPLATE,self.out,fixes={"T1":"99"})

    def test_legacy(self):
        old = self.root/"old.doc"
        old.write_text("Word 97")
        with self.assertRaisesRegex(ValueError,"另存"):
            cloud.run(old,self.out)

    def test_attachments(self):
        self.src.write_text(BASE+"附件一　核對表\n已確認")
        if build.Document:
            _,res = self.run_both(self.src)
            self.assertEqual(len(list(self.xml(res).iter(W+"sectPr"))),2)
        else:
            r=cloud.run(self.src,self.out)
            with self.assertRaisesRegex(ValueError,"附件"):
                cloud.run(self.src,self.out,r["token"])
            self.assertFalse(list(self.out.glob("*.docx")))

    def test_unsupported(self):
        src=self.root/"unsupported.docx"
        with ZipFile(basic.TEMPLATE) as z, ZipFile(src,"w") as out:
            for key in z.namelist():
                blob=z.read(key)
                if key=="word/document.xml":
                    blob=blob.replace(b"<w:body>",b"<w:body><w:sdt/>",1)
                out.writestr(key,blob)
        with self.assertRaisesRegex(ValueError,"區塊"):
            cloud.run(src,self.out)

    def test_no_written_fulltext(self):
        self.src.write_text(BASE+"不可輸出的識別碼\n"*501)
        r = cloud.run(self.src,self.out)
        self.assertEqual((r["paragraphs"],r["review_rows"]),(507,5))
        self.assertNotIn("不可輸出",json.dumps(r,ensure_ascii=False))
        self.assertEqual(len(list(self.out.iterdir())),1)
        self.assertNotIn("不可輸出",Path(r["review"]).read_text())

    def test_reject_missing_tables(self):
        data=io.BytesIO(basic.TEMPLATE.read_bytes())
        with self.assertRaisesRegex(ValueError,"表格數量"):
            cloud.verify(data.getvalue(),{"blocks":[]},{"paragraphs":[]})


if __name__=="__main__":
    unittest.main()
