"""基本模式：套用隨附的第二版 Word 樣式。只使用 Python 標準函式庫，限文字與簡單表格。"""
import io
import re
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

if __package__:
    from . import build as fmt, extract
else:
    import build as fmt
    import extract

TEMPLATE = Path(__file__).resolve().parent.parent / "assets" / "style-template-v2.docx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
# 段落之間的定位標記，本身沒有內容，重建時略過
MARKERS = {W + n for n in ("bookmarkStart", "bookmarkEnd", "proofErr", "commentRangeStart", "commentRangeEnd")}
PAGE_WORDS = re.compile(r"[第共頁附件\d\s/／,，、.:：\-－–—()（）]|page|of", re.I)   # 頁尾只有這些字詞時，視為單純的頁碼
ET.register_namespace("w", W[1:-1])
ET.register_namespace("r", R[1:-1])


def element(parent, name, **attrs):
    return ET.SubElement(parent, W + name, {W + k: str(v) for k, v in attrs.items()})


def read_xml(data):
    with ZipFile(io.BytesIO(data)) as z:
        if sum(i.file_size for i in z.infolist()) > 96 * 1024 * 1024:
            raise ValueError("解壓後超過 96 MiB，請分卷處理。")
        xml = z.read("word/document.xml")
        if b"<!DOCTYPE" in xml.upper():
            raise ValueError("不支援含 DTD 的文件。")
        body = ET.fromstring(xml).find(W + "body")
        parts = [xml] + [z.read(n) for n in z.namelist() if re.match(r"word/(header|footer|footnotes|endnotes)\d*\.xml$", n)]
        if any(re.search(rb"<w:(ins|del|moveFrom|moveTo|(pPr|rPr|tblPr|trPr|tcPr|sectPr)Change)[ >]", part) for part in parts):
            raise ValueError("原檔已有追蹤修訂。請先在 Word 接受或拒絕全部變更，再重新排版。")
        codes = [t.text or "" for t in (body.iter(W+"instrText") if body is not None else ()) if (t.text or "").split()[:1] == ["TOC"]]
        no_outline = any("\\u" not in c for c in codes)
        kept = [e for e in (body if body is not None else ()) if e.tag == W+"sdt"]      # 目錄、封面等整塊內容保留原樣
        for el in kept + [e for e in (body if body is not None else ()) if e.tag in MARKERS]:
            body.remove(el)
        if body is None or any(el.tag not in (W+"p", W+"tbl", W+"sectPr") for el in body):
            raise ValueError("文件包含無法保留的區塊。請改交一般 Word 段落或純文字。")
        tags = {el.tag.rsplit("}", 1)[-1] for el in body.iter()}
        if kept:
            tags.add("keptBlock")
        if no_outline:
            tags.add("tocWithoutOutline")
        unsupported = tags.intersection({"sdt", "oMath", "oMathPara", "txbxContent",
                                         "object", "chart", "pict", "altChunk"})
        if unsupported:
            raise ValueError("含文字方塊、圖表、公式或其他無法處理的物件，未排版。請改用移除這些內容的副本。")
        for name in z.namelist():
            if re.match(r"word/(header|footer)\d+\.xml$", name):
                text = "".join(t.text or "" for t in ET.fromstring(z.read(name)).iter(W + "t"))
                if name.startswith("word/header") and text.strip():
                    tags.add("headerText")
                if name.startswith("word/footer") and PAGE_WORDS.sub("", text):
                    tags.add("footerText")
            if name == "word/settings.xml" and b"<w:evenAndOddHeaders" in z.read(name):
                tags.add("evenAndOdd")
        return body, tags


def fixed_paragraphs(body, styles):
    """找出目錄、圖表目錄、索引等由 Word 產生的段落，回傳段落元素的清單。這些段落保留原樣，不重新排版。"""
    names = {s.get(W+"styleId"): (s.find(W+"name").get(W+"val") or "").lower() for s in styles.findall(W+"style")
             if s.find(W+"name") is not None}
    result, depth, table = [], 0, None
    for p in body.findall(W+"p"):
        style = p.find(f"{W}pPr/{W}pStyle")
        name = names.get(style.get(W+"val"), "") if style is not None else ""
        inside = table is not None
        for el in p.iter():
            if el.tag == W+"fldChar":
                kind = el.get(W+"fldCharType")
                depth += (kind == "begin") - (kind == "end")
                if table is not None and depth < table:
                    table = None
            elif el.tag == W+"instrText" and table is None and (el.text or "").split()[:1] in (["TOC"], ["INDEX"]):
                table, inside = depth, True
        if inside or re.match(r"toc |table of figures|index ", name):
            result.append(p)
    return result


def inspect(body, tags):
    if tags.intersection({"drawing", "br", "hyperlink", "commentReference", "vMerge",
                          "hMerge", "gridSpan", "sym", "cr", "noBreakHyphen", "softHyphen"}):
        raise ValueError("基本模式不處理圖片、換行物件、連結、註解、合併儲存格或特殊符號。請用已有 python-docx 的工作階段。")
    blocks = []
    pi = ti = 0
    styles = {"chapter": "chapter", "unit": "unit", "section": "section", "docdate": "date",
              **{f"lvl{i}": f"h{i}" for i in range(1, 6)}}
    names = {**{v[1]: v[0] for v in fmt.STRUCT.values()}, **{f"lvl{i}": fmt.HS(i) for i in fmt.LEVELS}}
    for el in body:
        if el.tag == W + "p":
            text = fmt.para_text(el)
            style = el.find(W + "pPr/" + W + "pStyle")
            sid = style.get(W + "val", "") if style is not None else ""
            guess = styles.get(sid, extract.guess_level(text))
            auto = sid in styles and guess != "date"
            cancelled = el.find(f"{W}pPr/{W}numPr/{W}numId")
            unnumbered = cancelled is not None and cancelled.get(W + "val") == "0" and guess.startswith("h")
            if el.find(".//" + W + "numPr") is not None and not unnumbered or sid.lower().startswith("list"):
                auto = True
                if guess == "body":
                    guess = "auto-numbered?"
            blocks.append(dict(kind="p", i=pi, text=text, style=names.get(sid, sid), guess=guess, auto_num=auto, unnumbered=unnumbered,
                               out_of_toc=fmt.leave_out_of_toc(el, names.get(sid, sid), text)))
            pi += 1
        elif el.tag == W + "tbl":
            rows = []
            for row in el.findall(W+"tr"):
                values = []
                for cell in row.findall(W+"tc"):
                    if cell.find(W+"tbl") is not None:
                        raise ValueError("基本模式不支援巢狀表格。")
                    values.append([fmt.para_text(p) for p in cell.findall(W+"p")] or [""])
                rows.append(values)
            if not rows or not rows[0] or any(len(r) != len(rows[0]) for r in rows):
                raise ValueError("基本模式只支援規則的矩形表格。")
            preview = [" | ".join(" ".join(c) for c in r) for r in rows[:3]]
            blocks.append(dict(kind="table", t=ti, rows=len(rows), cols=len(rows[0]),
                               preview=preview, cells=rows))
            ti += 1
    # 原稿已有的換頁分節會保留，估算頁數時要算進去
    breaks = sum((s.find(W+"type") is None or s.find(W+"type").get(W+"val") != "continuous")
                 for s in list(body.iter(W+"sectPr"))[1:])
    return {"blocks": blocks, "breaks": breaks}


def text_docx(text):
    """純文字先轉成沒有格式的 Word 檔，每行一段，之後和一般 Word 檔走同一個流程。"""
    with ZipFile(TEMPLATE) as z:
        files = {k: z.read(k) for k in z.namelist()}
    body = ET.fromstring(files["word/document.xml"]).find(W+"body")
    section = body.find(W+"sectPr")
    for ref in [c for c in section if c.tag in (W+"footerReference", W+"headerReference")]:
        section.remove(ref)
    body.clear()
    for line in text.splitlines():
        paragraph(body, None, line)
    body.append(section)
    return pack(files, body)


def pack(files, body):
    # 使用範本原有根節點，保留 mc:Ignorable 參照的命名空間宣告。
    prefix = files["word/document.xml"].split(b"<w:body>", 1)[0]
    if not prefix.endswith(b">") or b"<w:body>" not in files["word/document.xml"]:
        raise ValueError("Word 範本結構已變更，請使用隨附的第二版。")
    files["word/document.xml"] = prefix + ET.tostring(body, encoding="utf-8") + b"</w:document>"
    output = io.BytesIO()
    with ZipFile(output, "w", compression=ZIP_DEFLATED) as z:
        for k, data in files.items():
            z.writestr(k, fmt.fix_theme(k, data))
    return output.getvalue()


def paragraph(parent, style, text, in_toc=True, numbered=True):
    p = element(parent, "p")
    if style:
        props = element(p, "pPr")
        element(props, "pStyle", val=style)
        if not numbered:
            element(element(props, "numPr"), "numId", val=0)
        if not in_toc:
            element(props, "outlineLvl", val=9)
    r = element(p, "r")
    for j, value in enumerate(text.split("\t")):
        if j:
            element(r, "tab")
        t = element(r, "t")
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = value


def table(parent, block, headers):
    tbl = element(parent, "tbl")
    pr = element(tbl, "tblPr")
    element(pr, "tblStyle", val="TableGrid")
    total = int(fmt.TABLE_WIDTH_CM / 2.54 * 1440)
    element(pr, "tblW", w=total, type="dxa")
    element(pr, "tblLayout", type="fixed")
    grid = element(tbl, "tblGrid")
    width = total // block["cols"]
    for _ in range(block["cols"]):
        element(grid, "gridCol", w=width)
    for j, row in enumerate(block["cells"]):
        tr = element(tbl, "tr")
        head = j < headers
        trpr = element(tr, "trPr")
        if head:
            element(trpr, "tblHeader")
        for cell in row:
            tc = element(tr, "tc")
            props = element(tc, "tcPr")
            element(props, "tcW", w=width, type="dxa")
            if head:
                element(props, "shd", val="clear", color="auto", fill=fmt.TABLE_HEADER_FILL)
            element(props, "vAlign", val="center")
            for text in cell:
                paragraph(tc, "tblhead" if head else "tblbody", text)


def generate(ex, lb, out_path):
    if lb["attachments"]:
        raise ValueError("基本模式不能編排附件獨立頁碼，請改用已有 python-docx 的工作階段。")
    roles = {p["i"]: p["role"] for p in lb["paragraphs"]}
    headers = {t["t"]: t["header_rows"] for t in lb["tables"]}
    level = 1
    ordered = []
    with ZipFile(TEMPLATE) as z:
        files = {k: z.read(k) for k in z.namelist()}
    body = ET.fromstring(files["word/document.xml"]).find(W+"body")
    # 第一節持有頁尾關聯，末節常以連結到前一節繼承。
    last_section = next(body.iter(W+"sectPr"))
    body.clear()
    for b in ex["blocks"]:
        if b["kind"] == "table":
            if len(body) and body[-1].tag == W+"tbl":
                element(body, "p")      # 相鄰的表格之間留一個空白段落，否則會接成一個
            table(body, b, headers[b["t"]])
            continue
        i, text = b["i"], b["text"]
        if not text.strip() or roles[i] == "keep":
            continue
        role = roles[i]
        ordered.append((i, role, text))
        if role in fmt.STRUCT:
            level = 1
            style = role
            text = fmt.STRUCT_RE[role].sub("", text, count=1)
        elif role.startswith("h"):
            level = int(role[1])
            style = f"lvl{level}"
            for pat in fmt.ANY_PREFIX:
                if pat.match(text):
                    text = pat.sub("", text, count=1)
                    break
        else:
            style = {"group": "doctitle", "title": "doctitle", "date": "docdate",
                     "flag": "body5"}.get(role, f"body{level}")
        paragraph(body, style, text.lstrip(" \u3000\t"), not (role.startswith("h") and b["out_of_toc"]),
                  i not in lb.get("unnumbered", ()))
    pages = max(fmt.estimate_main_pages(None, ["main"], False, body=body), 1 + ex.get("breaks", 0))
    if pages == 1:
        for ref in last_section.findall(W+"footerReference"):
            last_section.remove(ref)
    body.append(last_section)
    fmt.report.clear()
    fmt.comments.clear()
    fmt.run_checks(lb["doc_type"], ordered, {})
    with open(out_path, "xb") as f:
        f.write(pack(files, body))
    report = Path(out_path).with_name(Path(out_path).stem + "_檢查報告.md")
    with report.open("x", encoding="utf-8") as f:
        f.write("# 基本模式排版檢查\n\n")
        f.write(f"使用第二版樣式。粗估 {pages} 頁，請在 Word 核對分頁與頁碼。\n\n")
        f.write("表格改為等寬，自動編號從一開始，沒有新增分章換頁，未產生 PDF。\n\n")
        f.write("## 需確認的項目（已同步標成 Word 註解）\n\n")
        for loc, msg in fmt.report:
            f.write(f"- {loc}　{msg}\n")
        if not fmt.report:
            f.write("- 內建檢查沒有標出其他問題。\n")
    return dict(report=str(report), docx=str(out_path), main_pages=pages,
                kept=[i for i, _, _ in ordered], degraded="基本模式，頁數為粗估",
                issues=len(fmt.report), pdf_preview=None)
