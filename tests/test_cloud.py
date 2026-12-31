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

from scripts import cloud, basic, build, extract, track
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
        self.count = getattr(self, "count", 0) + 1
        r = cloud.run(self.src, self.root/f"check{self.count}", fixes=fixes, check=True)
        table = Path(r["report"]).read_text(encoding="utf-8").split("|---|---|---|---|\n")[1]
        rows = [[c.replace("\\", "") for c in line.strip("|").split("|")] for line in table.splitlines()]
        return {k: (role, why) for k, _, role, why in rows}, r

    def make(self, src, fixes=None):
        """排版一次。原檔不變，並回傳接受所有修訂後的 Word 檔，供檢查成品。"""
        original = src.read_bytes()
        r = cloud.run(src, self.out, fixes=fixes)
        self.assertTrue(r["verified"])
        self.assertEqual(original, src.read_bytes())
        self.assertTrue(Path(r["report"]).is_file())
        self.assertIsNone(r["pdf_preview"])
        self.assertEqual(len(list(self.out.iterdir())), 2)
        return r, dict(docx=self.settled(r["docx"], True))

    def settled(self, path, accept):
        files = track.unpack(Path(path).read_bytes())
        out = self.root/f"{'accept' if accept else 'reject'}.docx"
        with ZipFile(out, "w") as z:
            for name, blob in files.items():
                if re.match(r"word/(document|styles|footer\d+)\.xml$", name):
                    root, ns = track.parse(blob)
                    blob = track.dump(track.settle(root, accept), ns)
                z.writestr(name, blob)
        return out

    def xml(self, result, part="word/document.xml"):
        with ZipFile(result["docx"]) as z:
            return ET.fromstring(z.read(part))

    def test_text_and_date(self):
        r, res = self.make(self.src)
        self.assertEqual((r["doc_type"], r["paragraphs"], r["issues"]), ("規範類", 6, 1))
        self.assertNotIn("範例事業", json.dumps(r, ensure_ascii=False))
        self.assertNotIn("目的", json.dumps(r, ensure_ascii=False))
        self.assertNotIn("內文不可", Path(r["report"]).read_text(encoding="utf-8"))
        self.assertIn("目的", Path(r["report"]).read_text(encoding="utf-8"))
        body = self.xml(res)
        # 單頁不顯示頁碼
        if body.find(".//"+W+"footerReference") is not None:
            footer = self.xml(res, "word/footer1.xml")
            self.assertEqual(list(footer.iter(W+"instrText")), [])
            self.assertEqual(list(footer.iter(W+"t")), [])
        self.assertEqual([e.get(W+"val") for e in body.iter(W+"pStyle")],
                         ["doctitle", "doctitle", "docdate", "lvl1", "body1", "lvl2"])
        self.assertEqual([build.para_text(p) for p in body.iter(W+"p")][3:], ["目的", "內文不可出現在摘要裡。", "檢查"])

    def test_company_template_is_already_formatted(self):
        """已經照規範排好的文件再排一次，不應該出現任何修訂。"""
        r, res = self.make(basic.TEMPLATE)
        self.assertEqual((r["paragraphs"], r["tables"], r["need_confirm"]), (28, 1, 0))
        for name, blob in track.unpack(Path(r["docx"]).read_bytes()).items():
            if name.endswith(".xml"):
                self.assertIsNone(re.search(rb"<w:(\w+Change|ins|del) ", blob), name)
        self.assertNotIn("表格內文", json.dumps(r, ensure_ascii=False))

    def test_table_header_rows(self):
        _, res = self.make(basic.TEMPLATE, {"T1": "2"})
        xml = self.xml(res)
        self.assertEqual(len(list(xml.iter(W+"tblHeader"))), 2)
        self.assertIsNotNone(xml.find(".//"+W+"footerReference"))
        self.assertIn("lvl5", [e.get(W+"val") for e in xml.iter(W+"pStyle")])

    def test_100_items(self):
        self.src.write_text(BASE+"".join(f"{i}. 檢查\n" for i in range(1,101)), encoding="utf-8")
        _, res = self.make(self.src)
        self.assertEqual(len(list(self.xml(res).iter(W+"p"))),106)
        self.assertEqual(build.int2label(4,100),"100.")
        self.assertEqual(build.int2label(2,100),"一百、")

    def test_fix_and_no_overwrite(self):
        _, res = self.make(self.src, {"P6": "h3"})
        self.assertIn("lvl3", [e.get(W+"val") for e in self.xml(res).iter(W+"pStyle")])
        with self.assertRaisesRegex(ValueError,"已存在"):
            cloud.run(self.src, self.out)

    def test_check_only(self):
        r = cloud.run(self.src, self.out, check=True)
        self.assertIsNone(r["docx"])
        self.assertEqual([p.suffix for p in self.out.iterdir()], [".md"])

    def test_reject_bad_fixes(self):
        for key, role in [("P0","title"), ("P4","skip"), ("P3","h7"), ("T2","1")]:
            with self.assertRaises(ValueError):
                cloud.run(self.src,self.out,fixes={key:role})
        with self.assertRaises(ValueError):
            cloud.run(basic.TEMPLATE,self.out,fixes={"T1":"99"})

    # ---- 追蹤修訂 ----

    def test_revisions_can_be_rejected(self):
        """全部拒絕會回到原稿的文字與格式，全部接受等於排版結果。"""
        r, res = self.make(self.src)
        tracked = track.unpack(Path(r["docx"]).read_bytes())["word/document.xml"].decode()
        self.assertRegex(tracked, "<w:delText [^>]*>壹、</w:delText>")
        self.assertIn(f'w:author="{track.AUTHOR}"', tracked)
        rejected = self.xml(dict(docx=self.settled(r["docx"], False)))
        self.assertEqual([build.para_text(p) for p in rejected.iter(W+"p")], BASE.splitlines())
        self.assertEqual(list(rejected.iter(W+"pStyle")), [])
        accepted = ET.tostring(self.xml(res), encoding="unicode")
        for tag in ("Change ", "<w:ins ", "<w:del "):
            self.assertNotIn(tag, accepted)

    def test_markers_around_typed_numbers(self):
        """真實文件的編號常被切成好幾段，中間夾著換頁位置等標記，順序要保持不變。"""
        mark, t = b"<w:lastRenderedPageBreak/>", lambda x: b'<w:t xml:space="preserve">' + x.encode() + b"</w:t>"
        plain = b"<w:p><w:r>" + t("壹、目的")
        for n, runs in enumerate((mark + t("壹、目的"), t("壹") + mark + t("、目的"), t("壹、") + mark + t("目的"),
                                  t("壹") + b"</w:r><w:proofErr w:type=\"spellStart\"/><w:r>" + mark + t("、 ") + (b"<w:noBreakHyphen/>" if build.Document else b"") + t("目的"))):
            src = self.patched("markers.docx", [("word/document.xml", plain, b"<w:p><w:r>" + runs)], basic.text_docx(BASE))
            r = cloud.run(src, self.root/f"markers{n}")
            texts = [build.para_text(p) for p in self.xml(dict(docx=self.settled(r["docx"], True))).iter(W+"p")]
            self.assertEqual(texts[3], "目的")

    def test_check_names_the_paragraph(self):
        source, other = basic.text_docx(BASE), basic.text_docx(BASE.replace("檢查", "檢驗"))
        with mock.patch.object(track, "looks", return_value=[]), self.assertRaisesRegex(ValueError, "共 1 處：P6"):
            track.check(source, source, other)

    def test_check_blocks_wrong_result(self):
        """修訂檔和原稿或排版結果對不起來時不交付。"""
        source = basic.text_docx(BASE)
        with self.assertRaisesRegex(ValueError, "接受修訂後"):
            track.check(source, source, basic.text_docx(BASE + "多一段"))
        with self.assertRaisesRegex(ValueError, "拒絕修訂後"):
            track.check(source, basic.text_docx(BASE + "多一段"), basic.text_docx(BASE + "多一段"))

    def test_existing_revisions_are_refused(self):
        r = cloud.run(self.src, self.out)
        with self.assertRaisesRegex(ValueError, "已有追蹤修訂"):
            cloud.run(r["docx"], self.root/"again")

    def test_empty_paragraphs_and_leading_spaces(self):
        self.src.write_text(BASE.replace("內文不可", "　　內文不可") + "\n\n結尾。\n\n", encoding="utf-8")
        _, res = self.make(self.src)
        texts = [build.para_text(p) for p in self.xml(res).iter(W+"p")]
        self.assertEqual(texts[4:], ["內文不可出現在摘要裡。", "檢查", "結尾。", ""])

    def test_tab_stops_are_not_text(self):
        files = track.unpack(basic.text_docx(BASE))
        files["word/document.xml"] = files["word/document.xml"].replace(
            b"<w:p><w:r><w:t xml:space=\"preserve\">" + "一、檢查".encode(),
            b'<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="1701"/><w:tab w:val="left" w:pos="3402"/></w:tabs></w:pPr>'
            b"<w:r><w:t xml:space=\"preserve\">" + "一、檢查".encode())
        self.assertIn(b"w:tabs", files["word/document.xml"])
        src = self.root/"tabs.docx"
        with ZipFile(src, "w") as z:
            for name, blob in files.items():
                z.writestr(name, blob)
        _, res = self.make(src)
        self.assertEqual(build.para_text(list(self.xml(res).iter(W+"p"))[-1]), "檢查")

    def test_comments_and_same_name_styles(self):
        """拿不準的地方標成註解。原檔的內文樣式改成規範格式，並附上原設定。"""
        self.src.write_text(BASE + "適用範圍\n本公司全體同仁。", encoding="utf-8")
        r, _ = self.make(self.src)
        files = track.unpack(Path(r["docx"]).read_bytes())
        self.assertIn("可能是未編號標題", files["word/comments.xml"].decode())
        self.assertIn(b"commentReference", files["word/document.xml"])
        self.assertEqual(r["need_confirm"], 1)

    @unittest.skipUnless(build.Document, "需要 python-docx")
    def test_rich_source(self):
        """圖片以外的常見內容：頁碼控制項、首頁不同、橫向分節、註解、超連結、相鄰表格。"""
        from docx import Document
        from docx.enum.section import WD_ORIENT, WD_SECTION
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls
        doc = Document()
        for line in BASE.splitlines():
            doc.add_paragraph(line)
        doc.add_comment(doc.paragraphs[4].runs, text="原註解", author="甲", initials="甲")
        link = doc.part.relate_to("https://example.com", track.REL + "hyperlink", is_external=True)
        p = doc.add_paragraph("詳見")
        p._p.append(parse_xml(f'<w:hyperlink {nsdecls("w", "r")} r:id="{link}"><w:r><w:t>網站</w:t></w:r></w:hyperlink>'))
        for _ in range(2):
            doc.add_table(2, 2).cell(0, 0).text = "標題"
            doc.add_paragraph("")
        doc.add_section(WD_SECTION.NEW_PAGE).orientation = WD_ORIENT.LANDSCAPE
        for _ in range(60):
            doc.add_paragraph("各單位應確實遵守本規範之規定辦理。")
        first = doc.sections[0]
        first.different_first_page_header_footer = True
        first.footer.is_linked_to_previous = False
        first.footer._element.insert(0, parse_xml(
            f'<w:sdt {nsdecls("w")}><w:sdtContent><w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
            f'</w:p></w:sdtContent></w:sdt>'))
        src = self.root/"rich.docx"
        doc.save(src)
        r, res = self.make(src)
        body = self.xml(res).find(W+"body")
        self.assertEqual(len(list(body.iter(W+"hyperlink"))), 1)
        self.assertIn("原註解", track.unpack(Path(r["docx"]).read_bytes())["word/comments.xml"].decode())
        order = [c.tag[len(W):] for c in body]
        at = order.index("tbl")
        self.assertEqual(order[at:at+3], ["tbl", "p", "tbl"])
        sizes = {(s.find(W+"pgSz").get(W+"w"), s.find(W+"pgSz").get(W+"orient")) for s in body.iter(W+"sectPr")}
        self.assertEqual(sizes, {("11906", None)})
        self.assertEqual(track.footer_code(self.xml(res, "word/footer1.xml").iter(W+"p")), "第{PAGE}頁，共{NUMPAGES}頁")
        rejected = self.xml(dict(docx=self.settled(r["docx"], False)), "word/footer1.xml")
        self.assertEqual(track.footer_code(rejected.iter(W+"p")), "{PAGE}")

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
            res = cloud.run(self.root/"舊檔.doc", self.out, estimate=True)
        finally:
            ALLOW_OFFICE = False
        self.assertEqual(res["doc_type"], "規範類")
        self.assertTrue(res["verified"])
        self.assertTrue(res["docx"].endswith("舊檔_排版.docx"))

    def test_position_guess_is_flagged(self):
        """只靠位置猜的集團名稱與文件名稱要標出來，有依據的不用。"""
        self.assertEqual(self.roles(BASE)[1]["need_confirm"], 0)
        self.assertEqual(self.roles("各位同仁\n年終聚餐\n2026/12/5\n壹、時間\n一、週五晚上")[1]["need_confirm"], 2)

    def test_footer_text(self):
        """只有頁碼的頁尾不用提醒，有其他文字才提醒。"""
        w = 'xmlns:w="%s"' % W[1:-1]
        for n, (text, asks) in enumerate((("第1頁，共3頁", False), ("附件1-2", False), ("Page 1 of 3", False), ("機密文件 第1頁", True))):
            src = self.root/"footer.docx"
            with ZipFile(basic.TEMPLATE) as z, ZipFile(src, "w") as out:
                for key in z.namelist():
                    blob = z.read(key)
                    if key.startswith("word/footer"):
                        blob = f"<w:ftr {w}><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:ftr>".encode()
                    out.writestr(key, blob)
            got = cloud.run(src, self.root/f"footer{n}")["notes"]
            self.assertEqual(any("頁尾有頁碼以外" in g for g in got), asks, text)

    def test_company_file(self):
        mock.patch.stopall()
        with mock.patch.object(build, "COMPANY_FILE", str(self.root/"company.json")):
            self.assertEqual(build.group_name(), "")
            (self.root/"company.json").write_text('{"group_name": "範例事業集團"}', encoding="utf-8-sig")
            self.assertEqual(build.group_name(), "範例事業集團")
            self.src.write_text(BASE.replace("範例事業集團", "範例集團"), encoding="utf-8")
            with mock.patch.object(build, "soffice_available", return_value=False):
                r = cloud.run(self.src, self.out, check=True)
            self.assertIn("應為「範例事業集團」", Path(r["report"]).read_text(encoding="utf-8"))
            (self.root/"company.json").write_text("{}", encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "company.json"):
                build.group_name()

    def test_version(self):
        got = cloud.version()
        self.assertRegex(got, cloud.VERSION + "-[0-9a-f]{8}$")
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
            _,res = self.make(self.src)
            self.assertEqual(len(list(self.xml(res).iter(W+"sectPr"))),2)
        else:
            with self.assertRaisesRegex(ValueError,"附件"):
                cloud.run(self.src,self.out)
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
        rows, _ = self.roles(BASE + "附件一：借用單\n附件二：歸還單\n\n以上。")          # 清單後面還有短句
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
        self.assertEqual({r[0] for r in r["rows"]} & {"P4", "P6"}, {"P4", "P6"})
        self.assertGreaterEqual(r["need_confirm"], 2)

    def test_bookmarks_between_paragraphs(self):
        src = self.root/"bookmark.docx"
        with ZipFile(basic.TEMPLATE) as z, ZipFile(src, "w") as out:
            for key in z.namelist():
                blob = z.read(key)
                if key == "word/document.xml":
                    blob = blob.replace(b"<w:body>", b'<w:body><w:bookmarkStart w:id="0" w:name="_GoBack"/>'
                                                     b'<w:bookmarkEnd w:id="0"/><w:proofErr w:type="spellStart"/>', 1)
                out.writestr(key, blob)
        r, _ = self.make(src)
        self.assertEqual((r["paragraphs"], r["tables"]), (28, 1))

    def test_theme_fonts_follow_spec(self):
        """主題字型也要是規範字型，之後在 Word 編輯時才不會變回新細明體。"""
        r, _ = self.make(self.src)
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
        _, r = self.make(src)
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
        _, r = self.make(src)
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
            res = cloud.run(self.src, self.out)
        finally:
            ALLOW_OFFICE = False
        self.assertIsNone(res["degraded"])
        self.assertGreater(res["main_pages"], 1)
        self.assertTrue(Path(res["pdf_preview"]).read_bytes().startswith(b"%PDF"))
        self.assertEqual(len(list(self.out.iterdir())), 3)
        res = cloud.run(self.src, self.root/"est", estimate=True)
        self.assertIsNone(res["pdf_preview"])

    def patched(self, name, edits, base=None):
        """改寫範本或指定檔案的內部 XML，存成測試檔。"""
        src = self.root/name
        with ZipFile(io.BytesIO(base) if base else basic.TEMPLATE) as z, ZipFile(src, "w") as out:
            for key in z.namelist():
                blob = z.read(key)
                for part, old, new in edits:
                    if part == key:
                        self.assertIn(old, blob)
                        blob = blob.replace(old, new, 1)
                out.writestr(key, blob)
        return src

    def test_unsupported(self):
        src = self.patched("unsupported.docx", [("word/document.xml", b"<w:body>", b"<w:body><w:p><w:r><w:pict/></w:r></w:p>")])
        with self.assertRaisesRegex(ValueError,"無法處理"):
            cloud.run(src,self.out)

    # ---- 保留原樣的內容 ----

    extra = ()
    TOC = (b'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r>'
           b'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>TOC-1</w:t></w:r></w:p>'
           b'<w:p><w:r><w:t>TOC-2</w:t></w:r></w:p><w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')

    def test_table_of_contents_is_kept(self):
        """自動目錄保留原樣，不當成內文，也不影響其他段落。包在控制項裡或直接放在內文都一樣。"""
        for name, block in (("toc1", b"<w:sdt><w:sdtContent>" + self.TOC + b"</w:sdtContent></w:sdt>"), ("toc2", self.TOC)):
            source = basic.text_docx(BASE)
            src = self.patched(name + ".docx", [("word/document.xml", b"<w:p>", block + b"<w:p>")], source)
            r = cloud.run(src, self.root/name)
            self.assertTrue(r["verified"])
            self.assertTrue(any("目錄" in n for n in r["notes"]))
            self.assertEqual(r["doc_type"], "規範類")
            body = self.xml(dict(docx=self.settled(r["docx"], True))).find(W+"body")
            kept = body.find(W+"sdt/"+W+"sdtContent") if name == "toc1" else body
            self.assertEqual([build.para_text(p) for p in kept.findall(W+"p")][:3], ["TOC-1", "TOC-2", ""])
            self.assertEqual([p.find(W+"pPr") for p in kept.findall(W+"p")][:3], [None]*3)
            self.assertEqual([build.para_text(p) for p in body.findall(W+"p")][-3:], ["目的", "內文不可出現在摘要裡。", "檢查"])

    def test_sentences_stay_out_of_the_contents(self):
        """整句的條列照樣編號，但不列入目錄；短標題要列入。"""
        self.src.write_text(BASE + "(一)每月檢查一次並記錄結果。\n(二)借用\n1.服務對象：\n", encoding="utf-8")
        _, res = self.make(self.src)
        rows = [(build.para_text(p), [e.get(W+"val") for e in p.iter(W+"outlineLvl")]) for p in self.xml(res).iter(W+"p")]
        self.assertEqual(rows[-3:], [("每月檢查一次並記錄結果。", ["9"]), ("借用", []), ("服務對象：", [])])

    # ---- 原稿自己的階層、分頁與封面 ----

    def report(self, name="report.docx"):
        """有封面、過期的目錄、會議紀錄與手動分頁的報告。目錄「貳」的連結跑到「一、範圍」，「一、範圍」還沒進目錄，
        「一、紀錄」在目錄裡還是舊文字。"""
        def p(text="", style="", props="", run="", mark="", page=False):
            style = f'<w:pStyle w:val="{style}"/>' if style else ""
            mark = "".join(f'<w:bookmarkStart w:id="{m}" w:name="_Toc{m}"/><w:bookmarkEnd w:id="{m}"/>' for m in mark)
            page = '<w:br w:type="page"/>' if page else ""
            return f"<w:p><w:pPr>{style}{props}</w:pPr>{mark}<w:r><w:rPr>{run}</w:rPr>{page}<w:t>{text}</w:t></w:r></w:p>"

        def entry(level, number, text, mark, tabs='<w:tabs><w:tab w:val="left" w:pos="1440"/></w:tabs>'):
            return (f'<w:p><w:pPr><w:pStyle w:val="Toc{level}"/>{tabs}</w:pPr><w:hyperlink w:anchor="_Toc{mark}"><w:r><w:t>{number}</w:t></w:r>'
                    f'<w:r><w:tab/></w:r><w:r><w:t>{text}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>9</w:t></w:r></w:hyperlink></w:p>')
        big, center, top = '<w:b/><w:sz w:val="28"/>', '<w:jc w:val="center"/>', "<w:pageBreakBefore/>"
        body = "".join((
            p("示範單位", props=center, run=big), p("期末報告", props=center, run=big), p(page=True),
            "<w:sdt><w:sdtContent>", entry(1, "壹、", "目的", 1), entry(1, "貳、", "附錄", 2), entry(2, "一、", "會議記錄", 3), "</w:sdtContent></w:sdt>",
            p("壹、目的", "Big1", top, mark="1"), p("一、範圍", "Big2", mark="2"), p("說明文字。"),
            p("貳、附錄", "Big1", top), p("一、紀錄", "Big2", mark="3"), p(page=True),
            p("第一次會議紀錄", props=center, run=big), p("壹、主席致詞"), p("第二單元 專家名單"), p("1. 甲案"), p("2. 乙案"),
            p("伍、散會", run="<w:b/>"), p("（簽名處）", props='<w:jc w:val="right"/>'), p(page=True), p("附註文字。")))
        styles = "".join(f'<w:style w:type="paragraph" w:styleId="{i}"><w:name w:val="{n}"/><w:pPr>{x}</w:pPr></w:style>' for i, n, x in (
            ("Toc1", "toc 1", ""), ("Toc2", "toc 2", '<w:spacing w:after="100"/><w:ind w:left="240"/>'),
            ("Big1", "大標", '<w:outlineLvl w:val="0"/>'), ("Big2", "中標", '<w:outlineLvl w:val="1"/>')))
        with ZipFile(io.BytesIO(basic.text_docx("內容"))) as z:
            old = re.search(rb"<w:p>.*?</w:p>", z.read("word/document.xml"), re.S)[0]
        return self.patched(name, [("word/document.xml", old, body.encode()), ("word/styles.xml", b"</w:styles>", styles.encode() + b"</w:styles>")],
                            basic.text_docx("內容"))

    def outline(self, path):
        """[(大綱階層, 標題文字)] 與 [(分頁方式, 分頁後的文字)]。"""
        data = Path(path).read_bytes()
        found = basic.structure(data)
        with ZipFile(io.BytesIO(data)) as z:
            texts = [basic.plain(build.para_text(p)) for p in ET.fromstring(z.read("word/document.xml")).find(W+"body").findall(W+"p")]
        breaks = [(kind, next((t for t in texts[i:] if t), "")) for i, kind in sorted(found["breaks"].items())]
        return [(level, texts[i]) for i, level in sorted(found["levels"].items())], breaks

    def test_contents_decide_the_headings(self):
        """原稿有目錄時，標題與層級照目錄，不用編號或「第N單元」這類字詞猜。"""
        src = self.report()
        r, res = self.make(src)
        want = [(0, "目的"), (1, "範圍"), (0, "附錄"), (1, "紀錄")]
        self.assertEqual(self.outline(src)[0], want)
        self.assertEqual(self.outline(res["docx"])[0], want)
        self.assertEqual(r["need_confirm"], 0)
        self.assertTrue(any("照原稿的目錄，共 4 個標題" in n for n in r["notes"]))
        self.assertTrue(any("少了 1 個標題（P5）" in n for n in r["notes"]))
        self.assertTrue(any("舊的標題文字：P8" in n for n in r["notes"]))
        rows = {build.para_text(p): p for p in self.xml(res).iter(W+"p")}
        number = "" if build.Document else "壹、"
        self.assertEqual(track.style_id(rows[number + "主席致詞"]), "body1")
        self.assertEqual(track.style_id(rows["第二單元 專家名單"]), "body1")
        self.assertEqual(track.style_id(rows["第一次會議紀錄"]), "doctitle")
        self.assertEqual([e.get(W+"val") for e in rows["（簽名處）"].iter(W+"jc")], ["right"])

    def test_page_breaks_are_kept(self):
        """空白段落裡的分頁符號與「段落前分頁」都照原稿。"""
        src = self.report()
        _, res = self.make(src)
        want = [("only", "目的"), ("before", "目的"), ("before", "附錄"), ("only", "第一次會議紀錄"), ("only", "附註文字。")]
        self.assertEqual(self.outline(src)[1], want)
        self.assertEqual(self.outline(res["docx"])[1], want)

    def test_cover_is_kept_and_contents_are_aligned(self):
        src = self.report()
        r, res = self.make(src)
        self.assertIn("封面保留原樣。", r["notes"])
        before, after = (self.xml(dict(docx=x)).find(W+"body") for x in (src, res["docx"]))
        self.assertEqual([track.key(p) for p in before.findall(W+"p")[:3]], [track.key(p) for p in after.findall(W+"p")[:3]])
        styles = {s.get(W+"styleId"): s for s in self.xml(res, "word/styles.xml").findall(W+"style")}
        for sid, left, hang in (("Toc1", 601, 601), ("Toc2", 482, 482)):
            tabs = [(t.get(W+"val"), int(t.get(W+"pos"))) for t in styles[sid].iter(W+"tab")]
            self.assertEqual(tabs, [("left", left), ("right", build.cm2tw(17))])
            self.assertEqual(styles[sid].find(f"{W}pPr/{W}ind").get(W+"hanging"), str(hang))
        self.assertEqual(list(after.find(W+"sdt").iter(W+"tabs")), [])
        self.assertIsNone(styles["Normal"].find(f"{W}pPr/{W}pPrChange"))

    @unittest.skipUnless(build.Document, "內文清單的編號需要 python-docx")
    def test_lists_do_not_disturb_the_headings(self):
        """會議紀錄裡的「壹、伍、」不影響標題計數，標題的編號仍由樣式自動產生。"""
        from docx import Document
        _, res = self.make(self.report())
        doc = Document(res["docx"])
        shown = build.source_numbers(doc)
        rows = {p.text: (shown.get(p._p), p) for p in doc.paragraphs if p.text}
        self.assertEqual([rows[t][0] for t in ("目的", "範圍", "附錄", "紀錄", "主席致詞", "甲案", "乙案", "散會")], [1, 1, 2, 1, 1, 1, 2, 5])
        self.assertEqual([bool(rows[t][1]._p.findall(".//"+build.qn("w:numPr"))) for t in ("目的", "附錄", "主席致詞")], [False, False, True])
        self.assertEqual(len(rows["散會"][1]._p.findall(build.qn("w:pPr")+"/"+build.qn("w:rPr")+"/"+build.qn("w:b"))), 1)

    def test_header_rows_follow_the_source(self):
        """原稿標好標題列的表格照原稿。"""
        table = ("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid>" + "".join(
            f'<w:tr><w:trPr>{"<w:tblHeader/>" * (n < 2)}</w:trPr><w:tc><w:p><w:r><w:t>{n}</w:t></w:r></w:p></w:tc></w:tr>' for n in range(4)) + "</w:tbl>")
        src = self.patched("heads.docx", [("word/document.xml", b"<w:sectPr", table.encode() + b"<w:p/><w:sectPr")], basic.text_docx(BASE))
        r, res = self.make(src)
        self.assertEqual(len(list(self.xml(res).iter(W+"tblHeader"))), 2)
        self.assertFalse(any("假設" in n for n in r["notes"]))

    def test_contents_without_outline_is_reported(self):
        for name, code, asks in (("a", self.TOC, True), ("b", self.TOC.replace(b'1-3"', b'1-3" \\u'), False)):
            src = self.patched(name + ".docx", [("word/document.xml", b"<w:p>", code + b"<w:p>")], basic.text_docx(BASE))
            notes = cloud.run(src, self.root/name)["notes"]
            self.assertEqual(any("重新插入" in n for n in notes), asks)

    def test_header_and_footnotes_are_kept(self):
        note = b'<w:r><w:rPr><w:vertAlign w:val="superscript"/><w:sz w:val="16"/></w:rPr><w:footnoteReference w:id="2"/></w:r></w:p>'
        header = f'<w:hdr xmlns:w="{W[1:-1]}"><w:p><w:r><w:t>頁首文字</w:t></w:r></w:p></w:hdr>'.encode()
        source = basic.text_docx(BASE)
        src = self.patched("kept.docx", [("word/document.xml", b"</w:p>", note)], source)
        with ZipFile(src, "a") as z:
            z.writestr("word/header9.xml", header)
        r = cloud.run(src, self.out)
        files = track.unpack(Path(r["docx"]).read_bytes())
        self.assertEqual(files["word/header9.xml"], header)
        self.assertIn(b'<w:sz w:val="16" /></w:rPr><w:footnoteReference', files["word/document.xml"])
        self.assertTrue(any("頁首" in n for n in r["notes"]))

    def test_large_pictures_are_restored(self):
        """圖片總量超過上限時先用小圖排版，成品裡的圖片要和原檔相同。"""
        picture = b"not really a picture" * 100
        src = self.root/"big.docx"
        src.write_bytes(basic.text_docx(BASE))
        with ZipFile(src, "a") as z:
            z.writestr("word/media/image1.png", picture)
        with mock.patch.object(cloud, "MAX_PICTURES_MB", 0):
            data, pictures = cloud.shrink(src)
            self.assertEqual(pictures, ("word/media/image1.png",))
            self.assertNotIn(picture, data)
            r = cloud.run(src, self.out)
        self.assertEqual(track.unpack(Path(r["docx"]).read_bytes())["word/media/image1.png"], picture)

    # ---- 編號 ----

    def test_auto_level(self):
        for fmt, text, level in (("ideographLegalTraditional", "%1、", "h1"), ("taiwaneseCountingThousand", "%2、", "h2"),
                                 ("chineseCountingThousand", "(%3)", "h3"), ("decimal", "%4.", "h4"), ("decimal", "（%1）", "h5"),
                                 ("taiwaneseCountingThousand", "第%2章", "chapter"), ("decimal", "%1.%2", None),
                                 ("bullet", "\uf06c", None), ("lowerLetter", "%1.", "deeper")):
            self.assertEqual(extract.auto_level(fmt, text), level, (fmt, text))

    def test_numbers_follow_the_source(self):
        """號碼一律照原稿，接不上前面的號碼時才提醒。中間隔了較高層的標題，接著往下編也算接得上。"""
        n = build.Numbering()
        steps = [(2, 1), (2, 2), (2, 1), (2, 2), (2, 3), (4, 1), (3, 1), (4, 2), (2, 4), (4, 3), (2, 9), (4, 8)]
        got = [n.next(level, number) for level, number in steps]
        if build.Document:
            self.assertEqual([x for x, _ in got], [x for _, x in steps])
            self.assertEqual([i for i, (_, broken) in enumerate(got) if broken], [10, 11])
        else:
            self.assertEqual([x for x, _ in got], [1, 2, 3, 4, 5, 1, 1, 1, 6, 1, 7, 1])

    def test_skipped_number_is_reported(self):
        rows, r = self.roles(BASE + "三、漏號\n")
        self.assertEqual(r["need_confirm"], 1)
        self.assertIn("編號不連續，照原稿保留" if build.Document else "編號改變", rows["P7"][1])
        made = cloud.run(self.src, self.root/"skip")
        files = track.unpack(Path(made["docx"]).read_bytes())
        self.assertIn("「三、」" if build.Document else "二、", files["word/comments.xml"].decode())
        self.assertIn(b"commentReference", files["word/document.xml"])

    def test_captions_are_not_headings(self):
        rows, _ = self.roles(BASE + "表1 借用紀錄\n說明文字在這裡結束。\n圖二、流程\n說明文字在這裡結束。")
        self.assertFalse({"P7", "P9"} & set(rows))

    @unittest.skipUnless(build.Document, "需要 python-docx")
    def test_unnumbered_heading_stays_unnumbered(self):
        """原稿套了標題樣式但沒有編號時，保留樣式、不加編號，後面的號碼也不受影響。"""
        from docx import Document
        doc = Document()
        doc.styles.add_style("二級標題", 1)
        for text in ("範例事業集團", "文件管理規範", "2026/3/4", "壹、目的", "一、甲", "沒有編號的標題", "二、乙"):
            doc.add_paragraph(text, style="二級標題" if text.startswith("沒有") else None)
        src = self.root/"styled.docx"
        doc.save(src)
        r, res = self.make(src)
        self.assertEqual(r["need_confirm"], 0)
        self.assertTrue(any("原稿沒有編號" in n for n in r["notes"]))
        out = Document(res["docx"])
        shown = build.source_numbers(out)
        self.assertEqual([(p.style.name, shown.get(p._p)) for p in out.paragraphs[3:]],
                         [("一級標題", 1), ("二級標題", 1), ("二級標題", None), ("二級標題", 2)])
        fixed = cloud.run(src, self.root/"fixed", fixes={"P6": "h2"})
        out = Document(self.settled(fixed["docx"], True))
        self.assertEqual(build.source_numbers(out)[out.paragraphs[5]._p], 2)

    @unittest.skipUnless(build.Document, "自動編號需要 python-docx")
    def test_numbering_is_kept(self):
        """自動編號與手打編號重新從頭開始時，照原稿重新起算，前後層級不受影響。"""
        from docx import Document
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls
        doc = Document()
        numbering = doc.part.numbering_part.element
        first = numbering.find(build.qn("w:num"))
        first.addprevious(parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="70"><w:lvl w:ilvl="0"><w:start w:val="1"/>'
                                    '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>'))
        first.addprevious(parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="80"><w:lvl w:ilvl="0"><w:start w:val="1"/>'
                                    '<w:numFmt w:val="bullet"/><w:lvlText w:val="●"/></w:lvl></w:abstractNum>'))
        numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="81"><w:abstractNumId w:val="80"/></w:num>'))
        for n in (71, 72):
            numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{n}"><w:abstractNumId w:val="70"/><w:lvlOverride w:ilvl="0">'
                                       '<w:startOverride w:val="1"/></w:lvlOverride></w:num>'))
        want = []
        for text, num, label in (("範例事業集團", 0, 0), ("文件管理規範", 0, 0), ("2026/3/4", 0, 0), ("壹、目的", 0, 1), ("一、甲", 0, 1),
                                 ("項目", 71, 1), ("項目", 71, 2), ("說明文字。", 0, 0), ("項目", 72, 1), ("項目", 72, 2), ("二、乙", 0, 2),
                                 ("貳、範圍", 0, 2), ("一、丙", 0, 1), ("一、重新開始", 0, 1), ("二、丁", 0, 2), ("參、附則", 0, 3)) + self.extra:
            p = doc.add_paragraph(text)
            if num:
                p._p.get_or_add_pPr().append(parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="0"/><w:numId w:val="{num}"/></w:numPr>'))
            want.append(label)
        src = self.root/"numbers.docx"
        doc.save(src)
        r, res = self.make(src)
        self.assertEqual(r["need_confirm"], len(self.extra))
        out = Document(res["docx"])
        shown = build.source_numbers(out)
        self.assertEqual([shown.get(p._p, 0) for p in out.paragraphs], want)
        again = cloud.run(res["docx"], self.root/"again")
        marks = track.unpack(Path(again["docx"]).read_bytes())["word/document.xml"]
        self.assertIsNone(re.search(rb"<w:(\w+Change|ins|del) ", marks))

    @unittest.skipUnless(build.Document, "自動編號需要 python-docx")
    def test_bullets_are_kept(self):
        """對不上規範的項目符號保留，加註解提醒。"""
        self.extra = (("符號項目", 81, 1), ("符號項目", 81, 2))
        self.test_numbering_is_kept()

    def test_version_ignores_quotes(self):
        """有的平台儲存 Skill 時會改動說明欄的引號，版本碼不應該因此不同。"""
        got = cloud.version()
        with tempfile.TemporaryDirectory() as tmp:
            for name in cloud.FILES:
                (Path(tmp)/name).parent.mkdir(parents=True, exist_ok=True)
                (Path(tmp)/name).write_bytes((cloud.HOME/name).read_bytes().replace(
                    b"\nname: company-doc-format", b'\nname: "company-doc-format"'))
            with mock.patch.object(cloud, "HOME", Path(tmp)):
                self.assertEqual(cloud.version(), got)

    def test_no_written_fulltext(self):
        self.src.write_text(BASE+"不可輸出的識別碼\n"*501, encoding="utf-8")
        r = cloud.run(self.src,self.out,check=True)
        self.assertEqual(r["paragraphs"],507)
        self.assertNotIn("不可輸出",json.dumps(r,ensure_ascii=False))
        self.assertEqual(len(list(self.out.iterdir())),1)
        self.assertNotIn("不可輸出",Path(r["report"]).read_text(encoding="utf-8"))

    def test_reject_missing_tables(self):
        data=io.BytesIO(basic.TEMPLATE.read_bytes())
        with self.assertRaisesRegex(ValueError,"表格數量"):
            cloud.verify(data.getvalue(),{"blocks":[]},{"paragraphs":[]})


if __name__=="__main__":
    unittest.main()
