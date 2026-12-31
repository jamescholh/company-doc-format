"""Run from repository root with python -B -m unittest discover -s tests, then repeat with -B -S."""
import io
import json
import re
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from scripts import cloud, basic, build
from scripts.basic import W

BASE = "範例事業集團\n文件管理規範－第二版\n2026年03月4日\n壹、目的\n內文不可出現在摘要裡。\n一、檢查\n"


HAS_OFFICE = bool(build.Document) and build.can_count_pages()
ALLOW_OFFICE = False    # 只有 LibreOffice 算頁測試可以啟動外部程式


def block_external(event, args):
    if ALLOW_OFFICE and not event.startswith("socket."):
        return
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
        office = mock.patch.object(build, "soffice_available", return_value=False)
        office.start()
        self.addCleanup(office.stop)
        name = mock.patch.object(build, "group_name", return_value="")   # 測試結果不受本機 company.json 影響
        name.start()
        self.addCleanup(name.stop)

    def roles(self, text, fixes=None):
        """回傳 ({段號: (判定, 說明)}, 摘要)，未列出的段落就是內文。"""
        self.src.write_text(text, encoding="utf-8")
        r = cloud.run(self.src, self.out, fixes=fixes)
        return {k: (role, why) for k, role, why in r["rows"]}, r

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
        self.assertNotIn("內文不可", Path(r["review"]).read_text(encoding="utf-8"))
        self.assertIn("目的", Path(r["review"]).read_text(encoding="utf-8"))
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
        self.src.write_text(BASE+"".join(f"{i}. 檢查\n" for i in range(1,101)), encoding="utf-8")
        r,res = self.run_both(self.src)
        self.assertEqual(len(r["rows"]),24)
        self.assertEqual(len(list(self.xml(res).iter(W+"p"))),106)
        self.assertEqual(build.int2label(4,100),"100.")
        self.assertEqual(build.int2label(2,100),"一百、")
        self.assertTrue(cloud.run(self.src, self.out, page=2)["rows"])

    def test_stale_input(self):
        r = cloud.run(self.src,self.out)
        self.src.write_text(BASE+"額外一行", encoding="utf-8")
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
        old.write_text("Word 97", encoding="utf-8")
        with self.assertRaisesRegex(ValueError,"另存"):
            cloud.run(old,self.out)

    @unittest.skipUnless(HAS_OFFICE, "需要 LibreOffice、python-docx 和 pypdf")
    def test_legacy_doc_is_converted(self):
        global ALLOW_OFFICE
        mock.patch.stopall()
        src = self.root/"舊檔.docx"
        doc = build.Document()
        for line in BASE.splitlines():
            doc.add_paragraph(line)
        doc.save(src)
        ALLOW_OFFICE = True
        try:
            cloud.subprocess.run([build.find_soffice(), "--headless", "--convert-to", "doc", "--outdir", str(self.root), str(src)],
                                 check=True, capture_output=True, timeout=180)
            old = self.root/"舊檔.doc"
            r = cloud.run(old, self.out, estimate=True)
            res = cloud.run(old, self.out, r["token"], estimate=True)
        finally:
            ALLOW_OFFICE = False
        self.assertEqual(r["doc_type"], "規範類")
        self.assertTrue(res["verified"])
        self.assertTrue(res["docx"].endswith("舊檔_排版.docx"))

    def test_must_confirm_only_when_unsure(self):
        def ask(text):
            self.src.write_text(text, encoding="utf-8")
            return cloud.run(self.src, self.out)["must_confirm"]
        basic_only = [] if build.Document else ["基本模式會取消部分格式"]
        self.assertEqual(ask(BASE), basic_only)
        self.assertIn("1 個段落需確認", ask(BASE + "適用範圍\n本公司全體同仁。"))
        # 只靠位置猜的集團名稱與文件名稱要先問
        self.assertIn("2 個段落需確認", ask("各位同仁\n年終聚餐\n2026/12/5\n壹、時間\n一、週五晚上"))
        self.assertIn("1 個表格的標題列數由程式假設", cloud.run(basic.TEMPLATE, self.out)["must_confirm"])

    def test_footer_text(self):
        """只有頁碼的頁尾不用問，有其他文字才先確認。"""
        w = 'xmlns:w="%s"' % W[1:-1]
        for text, asks in (("第1頁，共3頁", False), ("附件1-2", False), ("Page 1 of 3", False), ("機密文件 第1頁", True)):
            src = self.root/"footer.docx"
            with ZipFile(basic.TEMPLATE) as z, ZipFile(src, "w") as out:
                for key in z.namelist():
                    blob = z.read(key)
                    if key.startswith("word/footer"):
                        blob = f"<w:ftr {w}><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:ftr>".encode()
                    out.writestr(key, blob)
            got = cloud.run(src, self.out)["must_confirm"]
            self.assertEqual(any("頁尾" in g for g in got), asks, text)

    def test_company_file(self):
        mock.patch.stopall()
        with mock.patch.object(build, "COMPANY_FILE", str(self.root/"company.json")):
            self.assertEqual(build.group_name(), "")
            (self.root/"company.json").write_text('{"group_name": "範例事業集團"}', encoding="utf-8-sig")
            self.assertEqual(build.group_name(), "範例事業集團")
            self.src.write_text(BASE.replace("範例事業集團", "範例集團"), encoding="utf-8")
            with mock.patch.object(build, "soffice_available", return_value=False):
                r = cloud.run(self.src, self.out)
            self.assertIn("應為「範例事業集團」", Path(r["review"]).read_text(encoding="utf-8"))
            (self.root/"company.json").write_text("{}", encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "company.json"):
                build.group_name()

    def test_version(self):
        got = cloud.version()
        self.assertRegex(got, r"^\d{4}-\d\d-\d\d-[0-9a-f]{8}$")
        with tempfile.TemporaryDirectory() as tmp:
            for name in cloud.FILES:
                (Path(tmp)/name).parent.mkdir(parents=True, exist_ok=True)
                data = (cloud.HOME/name).read_bytes()
                (Path(tmp)/name).write_bytes(data if name.endswith(".docx") else data.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n"))
            with mock.patch.object(cloud, "HOME", Path(tmp)):
                self.assertEqual(cloud.version(), got)
                (Path(tmp)/"SKILL.md").write_bytes(b"changed")
                self.assertNotEqual(cloud.version(), got)

    def test_attachments(self):
        self.src.write_text(BASE+"附件一　核對表\n已確認", encoding="utf-8")
        if build.Document:
            _,res = self.run_both(self.src)
            self.assertEqual(len(list(self.xml(res).iter(W+"sectPr"))),2)
        else:
            r=cloud.run(self.src,self.out)
            with self.assertRaisesRegex(ValueError,"附件"):
                cloud.run(self.src,self.out,r["token"])
            self.assertFalse(list(self.out.glob("*.docx")))

    def test_body_starting_with_date(self):
        rows, _ = self.roles("範例事業集團\n文件管理規範\n制定日期：2026/12/5　修訂日期：2026/12/18\n壹、目的\n"
                             "2026年3月1日起，各單位應依本規範辦理。\n115年3月1日董事會決議事項\n說明文字。\n2026/12/6\n結尾。")
        self.assertEqual(rows["P3"], ("制定／修訂日期", "日期候選"))
        self.assertNotIn("P5", {k for k, v in rows.items() if v[0] == "制定／修訂日期"})
        self.assertEqual(rows["P6"][0], "內文")
        self.assertIn("需確認", rows["P6"][1])
        self.assertIn("需確認", rows["P8"][1])
        for line in ("2026年03月4日", "中華民國115年12月5日", "115.12.5 修訂", "制定日期：2026/12/5（第二版）", "2026/12/5 第3次修訂"):
            self.assertTrue(cloud.is_date_line(line), line)

    def test_attachment_mentions_and_lists(self):
        rows, _ = self.roles(BASE + "附件一、二為借用單及歸還單。\n附件一：借用單\n附件二：歸還單\n"
                             "附件一　借用單\n借用人\n附件二　歸還單\n歸還人")
        self.assertEqual({k for k, v in rows.items() if v[0] == "附件標題"}, {"P10", "P12"})
        for key in ("P7", "P8", "P9"):
            self.assertEqual(rows[key][0], "內文")
            self.assertIn("需確認", rows[key][1])
        rows, _ = self.roles(BASE + "附件一：借用單\n附件二：歸還單")
        self.assertFalse([k for k, v in rows.items() if v[0] == "附件標題"])
        rows, _ = self.roles(BASE + "附件一：借用單\n附件二：歸還單", {"P7": "att_title"})
        self.assertEqual(rows["P7"][0], "附件標題")

    def test_unnumbered_headings(self):
        rows, r = self.roles("範例事業集團\n文件管理規範\n2026/12/5\n目的\n為統一管理方式，訂定本規範。\n"
                             "會議討論重點：\n1.安置與支持\n聯絡人：王先生\n說明如下：\n1.甲")
        for key in ("P4", "P6"):
            self.assertEqual(rows[key], ("內文", "需確認，可能是未編號標題，暫作內文"))
        self.assertNotIn("P8", rows)
        self.assertNotIn("P9", rows)
        self.assertGreaterEqual(r["need_confirm"], 2)

    def test_confirm_items_come_first(self):
        rows, r = self.roles(BASE + "".join(f"{i}. 檢查\n" for i in range(1, 41)) + "適用範圍\n本公司全體同仁。")
        self.assertIn("P47", rows)
        self.assertEqual((r["page"], r["pages"]), (1, 2))

    def test_bookmarks_between_paragraphs(self):
        src = self.root/"bookmark.docx"
        with ZipFile(basic.TEMPLATE) as z, ZipFile(src, "w") as out:
            for key in z.namelist():
                blob = z.read(key)
                if key == "word/document.xml":
                    blob = blob.replace(b"<w:body>", b'<w:body><w:bookmarkStart w:id="0" w:name="_GoBack"/>'
                                                     b'<w:bookmarkEnd w:id="0"/><w:proofErr w:type="spellStart"/>', 1)
                out.writestr(key, blob)
        r, _ = self.run_both(src)
        self.assertEqual((r["paragraphs"], r["tables"]), (28, 1))

    def test_theme_fonts_follow_spec(self):
        """主題字型也要是規範字型，之後在 Word 編輯時才不會變回新細明體。"""
        _, r = self.run_both(self.src)
        with ZipFile(r["docx"]) as z:
            theme, settings = z.read("word/theme/theme1.xml").decode(), z.read("word/settings.xml").decode()
        ET.fromstring(theme)
        for kind in ("major", "minor"):
            fonts = re.search(rf"<a:{kind}Font>.*?</a:{kind}Font>", theme, re.S)[0]
            self.assertIn('<a:latin typeface="Times New Roman"', fonts)
            self.assertIn('<a:ea typeface="標楷體"', fonts)
            self.assertIn('script="Hant" typeface="標楷體"', fonts)
        self.assertNotIn("新細明體", theme)
        self.assertRegex(settings, r'<w:themeFontLang [^>]*w:eastAsia="zh-TW"')

    def test_table_text_is_uniform(self):
        """原稿字級、段距不一時，表格文字一律由樣式決定（12 號、段後 0 行），兩種模式一致。"""
        def cell(*texts):
            return "<w:tc><w:tcPr/>" + "".join(
                f'<w:p><w:pPr><w:spacing w:after="120" w:afterLines="50"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/>'
                f"</w:rPr><w:t>{t}</w:t></w:r></w:p>" for t in texts) + "</w:tc>"
        rows = "".join(f"<w:tr>{c}</w:tr>" for c in (cell("標題"), cell("一", "二"), cell("一", "二", "三")))
        xml = f'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9638"/></w:tblGrid>{rows}</w:tbl>'.encode()
        src = self.root/"cells.docx"
        with ZipFile(basic.TEMPLATE) as z, ZipFile(src, "w") as out:
            for key in z.namelist():
                blob = z.read(key)
                if key == "word/document.xml":
                    blob = re.sub(rb"<w:tbl>.*?</w:tbl>", xml, blob, count=1, flags=re.S)
                out.writestr(key, blob)
        _, r = self.run_both(src)
        with ZipFile(r["docx"]) as z:
            text, styles = z.read("word/document.xml").decode(), z.read("word/styles.xml").decode()
        table = re.search(r"<w:tbl>.*?</w:tbl>", text, re.S)[0]
        self.assertEqual(re.findall(r'<w:pStyle w:val="(\w+)"', table), ["tblhead"] + ["tblbody"]*5)
        self.assertNotIn("<w:sz ", table)
        self.assertNotIn("<w:spacing ", table)
        for sid in ("tblhead", "tblbody"):
            style = re.search(rf'<w:style [^>]*w:styleId="{sid}".*?</w:style>', styles, re.S)[0]
            self.assertIn('w:afterLines="0"', style)
            self.assertIn('<w:sz w:val="24"', style)

    @unittest.skipUnless(build.Document, "巢狀表格需要 python-docx")
    def test_wrapped_and_nested_table_text(self):
        from docx import Document
        from docx.oxml import OxmlElement
        from docx.shared import Pt
        doc = Document()
        for line in BASE.splitlines():
            doc.add_paragraph(line)
        t = doc.add_table(3, 1)
        t.cell(0, 0).text = "標題"
        run = t.cell(1, 0).paragraphs[0].add_run("智慧標籤")
        run.font.size = Pt(10)
        tag = OxmlElement("w:smartTag")
        run._r.addprevious(tag)
        tag.append(run._r)
        run = t.cell(2, 0).add_table(1, 1).cell(0, 0).paragraphs[0].add_run("巢狀")
        run.font.size = Pt(10)
        src = self.root/"wrapped.docx"
        doc.save(src)
        _, r = self.run_both(src)
        table = Document(r["docx"]).tables[0]._tbl
        self.assertEqual(table.xpath(".//w:sz"), [])
        self.assertEqual({p.xpath("string(w:pPr/w:pStyle/@w:val)") for p in table.xpath(".//w:p")}, {"tblhead", "tblbody"})

    @unittest.skipUnless(HAS_OFFICE, "需要 LibreOffice、python-docx 和 pypdf")
    def test_pages_from_libreoffice(self):
        global ALLOW_OFFICE
        mock.patch.stopall()
        self.src.write_text(BASE + "各單位應確實遵守。\n"*80, encoding="utf-8")
        ALLOW_OFFICE = True
        try:
            r = cloud.run(self.src, self.out)
            res = cloud.run(self.src, self.out, r["token"])
        finally:
            ALLOW_OFFICE = False
        self.assertIsNone(res["degraded"])
        self.assertGreater(res["main_pages"], 1)
        self.assertTrue(Path(res["pdf_preview"]).read_bytes().startswith(b"%PDF"))
        self.assertEqual(len(list(self.out.iterdir())), 4)
        est = cloud.run(self.src, self.root/"est", estimate=True)
        res = cloud.run(self.src, self.root/"est", est["token"], estimate=True)
        self.assertIsNone(res["pdf_preview"])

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
        self.src.write_text(BASE+"不可輸出的識別碼\n"*501, encoding="utf-8")
        r = cloud.run(self.src,self.out)
        self.assertEqual((r["paragraphs"],r["review_rows"]),(507,5))
        self.assertNotIn("不可輸出",json.dumps(r,ensure_ascii=False))
        self.assertEqual(len(list(self.out.iterdir())),1)
        self.assertNotIn("不可輸出",Path(r["review"]).read_text(encoding="utf-8"))

    def test_reject_missing_tables(self):
        data=io.BytesIO(basic.TEMPLATE.read_bytes())
        with self.assertRaisesRegex(ValueError,"表格數量"):
            cloud.verify(data.getvalue(),{"blocks":[]},{"paragraphs":[]})


if __name__=="__main__":
    unittest.main()
