"""把 .docx 拆成段落清單，附上層級猜測，供 cloud.py 判定。"""
# ===== 可調整參數 =====
PREVIEW_CHARS = 120          # 每段預覽字數（JSON 內 text 欄位仍保留全文）
# ======================

import re


def qn(tag):
    from docx.oxml.ns import qn as expand
    return expand(tag)

LEVEL_PATTERNS = [
    ("unit", re.compile(r"^\s*第\s*[一二三四五六七八九十百\d]+\s*單元")),
    ("chapter", re.compile(r"^\s*第\s*[一二三四五六七八九十百\d]+\s*章")),
    ("section", re.compile(r"^\s*第\s*[一二三四五六七八九十百\d]+\s*節")),
    ("h1", re.compile(r"^\s*[壹貳參叁肆伍陸柒捌玖拾]+\s*[、.．]")),
    ("h3", re.compile(r"^\s*[（(]\s*[一二三四五六七八九十]+\s*[)）]")),
    ("h2", re.compile(r"^\s*[一二三四五六七八九十]+\s*[、.．]")),
    ("h5", re.compile(r"^\s*[（(]\s*\d+\s*[)）]")),
    ("h4", re.compile(r"^\s*\d+\s*[.．、](?!\d)")),
    ("deeper", re.compile(r"^\s*([a-zA-Z][.．)）]|[（(][a-zA-Z][)）]|[①-⑳]|[A-Z]\s*[、.．])")),
]


def guess_level(text):
    for name, pat in LEVEL_PATTERNS:
        if pat.match(text):
            return name
    return "body" if text.strip() else "empty"


# 公司範本的樣式名稱 → 角色（已排過版的文件再處理時用）
STYLE_ROLES = {"單元標題": "unit", "章標題": "chapter", "節標題": "section",
               "一級標題": "h1", "二級標題": "h2", "三級標題": "h3", "四級標題": "h4", "五級標題": "h5",
               "制定日期": "date", "表格標題": "body", "表格內文": "body"}
STYLE_ROLES.update({f"{c}級內文": "body" for c in "一二三四五"})


# Word 編號格式 → 編號的樣子，用來對應規範的層級
NUM_SAMPLE = {"ideographLegalTraditional": "壹", "taiwaneseCountingThousand": "一", "taiwaneseCounting": "一",
              "chineseCountingThousand": "一", "chineseCounting": "一", "ideographDigital": "一", "japaneseCounting": "一",
              "decimal": "1", "decimalFullWidth": "1", "decimalHalfWidth": "1", "upperLetter": "A", "lowerLetter": "a"}


def auto_level(fmt, text):
    """依自動編號的樣子判斷層級，例如「%1、」配大寫國字是一級。對不上規範的格式回傳 None。"""
    sample = NUM_SAMPLE.get(fmt)
    if sample is None or not text or len(re.findall(r"%\d", text)) != 1:
        return None
    level = guess_level(re.sub(r"%\d", sample, text) + "　")
    return level if level != "body" else None


def _num_props(doc, p):
    """依序找段落直接設定、段落樣式、父樣式（basedOn）的編號設定；回傳 (numPr 元素, 來源) 或 (None, None)。"""
    ppr = p._p.pPr
    numPr = ppr.find(qn("w:numPr")) if ppr is not None else None
    if numPr is not None:
        return numPr, "段落"
    st = p.style.element if p.style is not None else None
    seen = set()
    while st is not None and id(st) not in seen:
        seen.add(id(st))
        sp = st.find(qn("w:pPr"))
        n = sp.find(qn("w:numPr")) if sp is not None else None
        if n is not None:
            return n, "樣式"
        b = st.find(qn("w:basedOn"))
        st = doc.styles.element.find(f'{qn("w:style")}[@{qn("w:styleId")}="{b.get(qn("w:val"))}"]') if b is not None else None
    return None, None


def auto_num_hint(doc, p):
    """來源段落若用 Word 自動編號（含樣式繼承），回傳該層的編號格式與起始值（Claude 判斷層級用）。"""
    numPr, origin = _num_props(doc, p)
    if numPr is None:
        return None, None, None
    try:
        ilvl = numPr.find(qn("w:ilvl"))
        ilvl = ilvl.get(qn("w:val")) if ilvl is not None else "0"
        numId = numPr.find(qn("w:numId")).get(qn("w:val"))
        if numId == "0":           # numId 0 = 取消編號
            return None, None, None
        numbering = doc.part.numbering_part.element
        num = numbering.find(f'{qn("w:num")}[@{qn("w:numId")}="{numId}"]')
        absId = num.find(qn("w:abstractNumId")).get(qn("w:val"))
        absn = numbering.find(f'{qn("w:abstractNum")}[@{qn("w:abstractNumId")}="{absId}"]')
        lvl = absn.find(f'{qn("w:lvl")}[@{qn("w:ilvl")}="{ilvl}"]')
        fmt = lvl.find(qn("w:numFmt")).get(qn("w:val"))
        txt = lvl.find(qn("w:lvlText")).get(qn("w:val"))
        start = lvl.find(qn("w:start"))
        ov = num.find(f'{qn("w:lvlOverride")}[@{qn("w:ilvl")}="{ilvl}"]/{qn("w:startOverride")}')
        st = (ov if ov is not None else start)
        st = f", start={st.get(qn('w:val'))}" if st is not None else ""
        return f"{fmt} {txt} (ilvl={ilvl}{st}, 來自{origin})", auto_level(fmt, txt), (numId, ilvl)
    except Exception:
        return "auto-numbered", None, None


def raw_align(p_el):
    jc = p_el.find(qn("w:pPr") + "/" + qn("w:jc"))
    return jc.get(qn("w:val")) if jc is not None else None


def para_text(p_el):
    out = []
    for node in p_el.iter():
        if node.tag == qn("w:t"):
            out.append(node.text or "")
        elif node.tag == qn("w:tab") and node.get(qn("w:pos")) is None:   # 有位置的是定位點設定，不是文字
            out.append("\t")
    return "".join(out)


def inspect_docx(doc, docx_path, numbers=None):
    """numbers 是 {段落元素: 原稿顯示的自動編號號碼}。"""
    blocks = []
    numbers = numbers or {}
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    i = t = 0
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            p = Paragraph(el, doc)
            text = para_text(el)
            hint, level, ref = auto_num_hint(doc, p)
            g = guess_level(text)
            sname = p.style.name if p.style is not None else None
            unnumbered = False
            if g in ("body", "empty") and text.strip() and sname in STYLE_ROLES:
                g = STYLE_ROLES[sname]        # 公司範本樣式名稱
                unnumbered = g.startswith("h") and not hint
            elif hint and g == "body":
                g = level or "auto-numbered?"
            has_img = bool(el.findall(".//" + qn("w:drawing"))) or bool(el.findall(".//" + qn("w:pict")))
            try:
                bold = any(r.bold for r in p.runs if r.text.strip())
            except Exception:
                bold = None
            blocks.append({"kind": "p", "i": i, "text": text, "preview": text[:PREVIEW_CHARS],
                           "style": p.style.name if p.style is not None else None,
                           "align": raw_align(el),
                           "bold": bold, "auto_num": hint, "auto_no": numbers.get(el),
                           "auto_level": level, "auto_ref": ref, "unnumbered": unnumbered, "guess": g, "has_image": has_img})
            i += 1
        elif el.tag == qn("w:tbl"):
            tb = Table(el, doc)
            prev = []
            for r in tb.rows[:3]:
                try:
                    prev.append(" | ".join(c.text.strip() for c in r.cells))
                except Exception:
                    prev.append("(合併儲存格)")
            blocks.append({"kind": "table", "t": t, "rows": len(tb.rows),
                           "cols": len(tb.columns), "preview": prev})
            t += 1
    # 來源有橫向頁面時提示
    landscape = any(s.orientation == 1 for s in doc.sections)
    return {"source_docx": docx_path, "has_landscape_section": landscape, "blocks": blocks}
