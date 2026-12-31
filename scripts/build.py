"""依段落判定，用公司排版規範排好文件，並產出檢查報告。由 cloud.py 呼叫，排好的結果再由 track.py 寫成原檔上的追蹤修訂。

labels 格式：
{
  "doc_type": "規範類" | "一般書表" | null,
  "paragraphs": [ {"i": 0, "role": "group"}, {"i": 1, "role": "title"}, ... ],
  "tables": [ {"t": 0, "header_rows": 2} ],
  "attachments": [ {"start_i": 40, "no": 1} ]
}
role：group(集團名稱) / title(表單名稱) / att_title(附件標題) / date(制定、修訂日期) / unit(單元) / chapter(章) / section(節) / h1~h5 / body / flag(超過五級等需人工處理)
未列出的段落視為 body；空白段落依 DROP_EMPTY 處理。
"""
# ===================== 可調整參數（依 Excel 排版規則） =====================
FONT_EA = "標楷體"
FONT_LATIN = "Times New Roman"
SIZE_TITLE = 14          # 公司/表單名稱
SIZE_BODY = 12           # 一級標題、內文
SIZE_SMALL = 10          # 制定/修訂日期、頁碼
PAGE_W_CM, PAGE_H_CM = 21.0, 29.7
MARGIN_CM = 2.0
HEADER_FOOTER_CM = 1.5
AFTER_LINES = 0.5        # 與後段距離（行）
TABLE_WIDTH_CM = 17.0
TABLE_HEADER_FILL = "E7E6E6"
DATE_ALIGN = "right"     # 制定日期對齊：left/center/right（Excel 未規定，預設靠右）
DROP_EMPTY = True        # 刪除空白段落（間距改由段後 0.5 行處理）
TOC_CHARS = 40             # 編號段落超過這個字數，或以句號等結尾時，當成條列文句，不列入目錄
COMPANY_FILE = "company.json"   # 公司專用設定，放在技能根目錄，不提交到公開儲存庫；沒有這個檔就不檢查集團名稱
COMMENT_AUTHOR = "排版檢查"
SOFFICE_PATH = ""          # LibreOffice 的 soffice 完整路徑；留空則自動尋找
# 各級：(編號格式, 編號文字, 凸排 cm, 左縮排 cm)  — 一律用公分；左縮排為編號起點，折行對齊在 左縮排 + 凸排
# 數值由規範字元數以 12 號字換算（1 字元 = 0.42 cm）
LEVELS = {
    1: ("ideographLegalTraditional", "%1、", 1.06, 0),
    2: ("taiwaneseCountingThousand", "%2、", 0.85, 0),
    3: ("taiwaneseCountingThousand", "(%3)", 0.85, 0.42),
    4: ("decimal", "%4.", 0.42, 0.85),
    5: ("decimal", "(%5)", 0.64, 1.27),
}
# 編號後接 tab 或直接接文字（編號寬度≥凸排時用 nothing，避免 tab 跳到下一個定位點造成大空白；編號比凸排窄時用 tab 對齊）
LEVEL_SUFFIX = {1: "tab", 2: "nothing", 3: "tab", 4: "tab", 5: "tab"}
BODY_FIRST_LINE_CM = 0.85   # 各級內文首行縮排
HEADING_BOLD = {1: True, 2: False, 3: False, 4: False, 5: False}
# ---- 第二版新增 ----
# 單元＞章＞節：三層都預先設好樣式與編號，原文有才套用；原文沒有時最上層仍是「壹」
# 角色: (樣式名稱, 樣式 id, 編號文字, 字級, 粗體, 行距種類, 是否在前面分節)
# 編號後接全形空白；章在每個單元內、節在每章內重新起算；原文第一個單元／章／節不是「一」時沿用原起號
STRUCT = {
    "unit":    ("單元標題", "unit",    "第%1單元　", 12, True, "chapter", True),
    "chapter": ("章標題",   "chapter", "第%2章　",   12, True, "chapter", True),
    "section": ("節標題",   "section", "第%3節　",   12, True, "heading", False),
}
STRUCT_FMT = "taiwaneseCountingThousand"
SIZE_CHAPTER, CHAPTER_BOLD = STRUCT["chapter"][3], STRUCT["chapter"][4]
# 第二個單元／章起前面插入分節符號（頁碼延續、頁尾沿用前一節，不另編）；全文只有 1 頁時改用「接續本頁」不換頁；節不分節、不換頁
CHAPTER_SECTION_BREAK = True
BODY_END_BOOKMARK = "_BodyEnd"   # 有附件時，本文「共Y頁」= 此書籤所在頁碼
# 行距（第二版第 5 節）：(行距規則, 行距值, 段前行數, 段後行數)；規則 atLeast=最小行高(值為點)、auto=倍數
SPACING = {
    "title":   ("atLeast", 0,   0,   0),    # 公司/表單名稱、制定日期
    "chapter": ("auto",    1.5, 0,   0),    # 單元標題、章標題
    "heading": ("auto",    1.0, 0,   0.5),  # 節標題、一～五級標題（2026-12-18 起段前 0 行）
    "body":    ("auto",    1.0, 0,   0.5),  # 各級內文
    "table":   ("auto",    1.0, 0,   0),    # 表格標題、表格內文：單行間距
}
# ========================================================================

import copy, io, json, os, re, tempfile

try:
    from docx import Document
    from docx.shared import Cm, Pt
    from docx.oxml import parse_xml
    from docx.oxml.ns import qn as _qn, nsdecls
except ImportError:
    Document = None

_EXTRA_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
             "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
             "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}


def qn(tag):
    p, t = tag.split(":")
    return "{%s}%s" % (_EXTRA_NS[p], t) if p in _EXTRA_NS else _qn(tag)

def find_soffice():
    """找 LibreOffice 執行檔：先看 SOFFICE_PATH 參數，再看系統路徑，最後找 Windows／macOS 常見安裝位置。"""
    import shutil
    cands = [SOFFICE_PATH] if SOFFICE_PATH else []
    cands += [shutil.which("soffice"), shutil.which("libreoffice"),
              r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    for c in cands:
        if c and os.path.exists(c):
            return c
    raise SystemExit("找不到 LibreOffice（soffice）。請先安裝 LibreOffice，或在程式開頭的 SOFFICE_PATH 填入 soffice 的完整路徑。")


def group_name():
    """規範類文件第一行應有的集團全名，取自 company.json 的 group_name；沒有設定時回傳空字串。"""
    path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), COMPANY_FILE)
    if not os.path.isfile(path):
        return ""
    with open(path, encoding="utf-8-sig") as f:
        try:
            name = json.load(f)["group_name"]
        except (ValueError, KeyError, TypeError):
            name = None
    if not isinstance(name, str) or not name.strip():
        raise ValueError(COMPANY_FILE + ' 格式有誤，應為 {"group_name": "集團全名"}。')
    return name.strip()


def cm2tw(cm):
    """公分轉 Word 內部單位 twips（1 cm = 567 twips）。"""
    return int(round(cm * 1440 / 2.54))
NUM_ID = 90
ABS_ID = 90
LIST_ID = 89         # 內文清單用另一份編號，不和標題混在一起計數
report = []          # (段落位置描述, 訊息)
comments = []        # (paragraph obj, 訊息)

# ---------------- 樣式 ----------------

def _replace(style_el, tag, xml):
    old = style_el.find(qn(tag))
    if old is not None:
        style_el.remove(old)
    if xml:
        new = parse_xml(xml)
        # pPr 必須在 rPr 之前
        if tag == "w:pPr" and style_el.find(qn("w:rPr")) is not None:
            style_el.find(qn("w:rPr")).addprevious(new)
        else:
            style_el.append(new)


def rpr(size=None, bold=None):
    x = f'<w:rPr {nsdecls("w")}><w:rFonts w:ascii="{FONT_LATIN}" w:hAnsi="{FONT_LATIN}" w:eastAsia="{FONT_EA}" w:cs="{FONT_LATIN}"/>'
    if bold:
        x += "<w:b/><w:bCs/>"
    elif bold is False:
        x += '<w:b w:val="0"/><w:bCs w:val="0"/>'
    x += '<w:color w:val="000000"/>'
    if size:
        x += f'<w:sz w:val="{int(size*2)}"/><w:szCs w:val="{int(size*2)}"/>'
    return x + "</w:rPr>"


def sp2(kind):
    rule, val, bl, al = SPACING[kind]
    line = int(val * 20) if rule == "atLeast" else int(val * 240)
    return (f'<w:spacing w:before="{int(bl*240)}" w:beforeLines="{int(bl*100)}" '
            f'w:after="{int(al*240)}" w:afterLines="{int(al*100)}" w:line="{line}" w:lineRule="{rule}"/>')


LV_CN = {1: "一", 2: "二", 3: "三", 4: "四", 5: "五"}
NAME_TITLE, NAME_CHAPTER = "公司/表單名稱", "章標題"


def HS(lv):
    return f"{LV_CN[lv]}級標題"


def BS(lv):
    return f"{LV_CN[lv]}級內文"


def spacing(after_lines=AFTER_LINES):
    al = int(after_lines * 100)
    return f'<w:spacing w:before="0" w:beforeLines="0" w:after="{int(after_lines*240)}" w:afterLines="{al}" w:line="0" w:lineRule="atLeast"/>'


def ind_heading(level):
    # 只用公分（twips），不寫 leftChars/hangingChars；Word 的 left 是折行位置 = 左縮排 + 凸排
    _, _, hang, left = LEVELS[level]
    return f'<w:ind w:left="{cm2tw(left + hang)}" w:hanging="{cm2tw(hang)}"/>'


def ind_body(level):
    left = LEVELS[level][3]
    return f'<w:ind w:left="{cm2tw(left)}" w:firstLine="{cm2tw(BODY_FIRST_LINE_CM)}"/>'


def get_or_add_style(doc, name, style_id):
    from docx.enum.style import WD_STYLE_TYPE
    try:
        return doc.styles[name]
    except KeyError:
        st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.element.set(qn("w:styleId"), style_id)
        return st


def set_style(st, ppr_inner, rpr_xml, based_on="Normal", next_id=None):
    el = st.element
    for tag in ("w:basedOn", "w:next", "w:link"):
        o = el.find(qn(tag))
        if o is not None:
            el.remove(o)
    name_el = el.find(qn("w:name"))
    if based_on:
        name_el.addnext(parse_xml(f'<w:basedOn {nsdecls("w")} w:val="{based_on}"/>'))
    if next_id:
        el.find(qn("w:basedOn") if based_on else qn("w:name")).addnext(
            parse_xml(f'<w:next {nsdecls("w")} w:val="{next_id}"/>'))
    _replace(el, "w:rPr", rpr_xml)
    _replace(el, "w:pPr", f'<w:pPr {nsdecls("w")}>{ppr_inner}</w:pPr>')
    if el.find(qn("w:qFormat")) is None:
        anchor = el.find(qn("w:rsid"))
        if anchor is None:
            anchor = el.find(qn("w:pPr"))
        anchor.addprevious(parse_xml(f'<w:qFormat {nsdecls("w")}/>'))


def fix_theme(name, blob):
    """佈景主題字型改成規範字型，亞洲語言改成繁體中文。
    內建範本的主題字型是新細明體，之後在 Word 套用內建標題、插入目錄標題或貼上使用主題字型的文字時會變成新細明體。"""
    if name.endswith("theme/theme1.xml"):
        def one(m):
            s = re.sub(r'(<a:latin typeface=")[^"]*', rf"\g<1>{FONT_LATIN}", m[0])
            s = re.sub(r'(<a:ea typeface=")[^"]*', rf"\g<1>{FONT_EA}", s)
            return re.sub(r'(<a:font script="Hant" typeface=")[^"]*', rf"\g<1>{FONT_EA}", s)
        text = re.sub(r"<a:(major|minor)Font>.*?</a:\1Font>", one, blob.decode("utf-8"), flags=re.S)
    elif name.endswith("word/settings.xml"):
        text = re.sub(r"<w:themeFontLang[^>]*/>", '<w:themeFontLang w:val="en-US" w:eastAsia="zh-TW"/>', blob.decode("utf-8"))
    else:
        return blob
    return text.encode("utf-8")


def setup_document():
    doc = Document()
    for part in doc.part.package.iter_parts():
        if part.partname.endswith("theme/theme1.xml"):
            part._blob = fix_theme(part.partname, part.blob)
    lang = doc.settings.element.find(qn("w:themeFontLang"))
    if lang is not None:
        lang.set(qn("w:eastAsia"), "zh-TW")
    body = doc.element.body
    for ch in list(body):
        if ch.tag != qn("w:sectPr"):
            body.remove(ch)
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(PAGE_W_CM), Cm(PAGE_H_CM)
    for side in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(sec, side, Cm(MARGIN_CM))
    sec.header_distance = sec.footer_distance = Cm(HEADER_FOOTER_CM)
    grid = sec._sectPr.find(qn("w:docGrid"))
    grid.set(qn("w:type"), "lines")
    grid.set(qn("w:linePitch"), "360")

    zoom = doc.settings.element.find(qn("w:zoom"))
    if zoom is not None and zoom.get(qn("w:percent")) is None:
        zoom.set(qn("w:percent"), "100")
    # 文件預設字型
    rpd = doc.styles.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault"))
    _replace(rpd, "w:rPr", rpr(SIZE_BODY))

    st = doc.styles
    set_style(st["Normal"], f'<w:widowControl w:val="0"/>{sp2("body")}', rpr(SIZE_BODY), based_on=None)
    set_style(get_or_add_style(doc, NAME_TITLE, "doctitle"), f'{sp2("title")}<w:jc w:val="center"/>', rpr(SIZE_TITLE, bold=True))
    for lv in LEVELS:
        b = get_or_add_style(doc, BS(lv), f"body{lv}")
        set_style(b, sp2("body") + ind_body(lv), rpr(SIZE_BODY))
    for lv in LEVELS:
        h = get_or_add_style(doc, HS(lv), f"lvl{lv}")
        set_style(h, f'<w:numPr><w:ilvl w:val="{lv + 2}"/><w:numId w:val="{NUM_ID}"/></w:numPr>'
                     f'{sp2("heading")}{ind_heading(lv)}<w:jc w:val="both"/><w:outlineLvl w:val="{lv}"/>',
                  rpr(SIZE_BODY, bold=HEADING_BOLD[lv]), next_id=f"body{lv}")
    for k, (name, sid, _, size, bold, spk, _) in STRUCT.items():
        ilvl = list(STRUCT).index(k)
        set_style(get_or_add_style(doc, name, sid),
                  f'<w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{NUM_ID}"/></w:numPr>'
                  f'{sp2(spk)}<w:ind w:left="0" w:hanging="0"/><w:outlineLvl w:val="0"/>',
                  rpr(size, bold=bold), next_id="body1")
    d = get_or_add_style(doc, "制定日期", "docdate")
    set_style(d, f'{sp2("title")}<w:jc w:val="{ {"left":"left","center":"center","right":"right"}[DATE_ALIGN] }"/>',
              rpr(SIZE_SMALL))
    th = get_or_add_style(doc, "表格標題", "tblhead")
    set_style(th, f'{sp2("table")}<w:jc w:val="center"/>', rpr(SIZE_BODY, bold=True))
    tb = get_or_add_style(doc, "表格內文", "tblbody")
    set_style(tb, f'{sp2("table")}<w:jc w:val="left"/>', rpr(SIZE_BODY))
    set_style(st["Footer"], f'<w:tabs><w:tab w:val="center" w:pos="4819"/></w:tabs>{spacing(0)}<w:jc w:val="center"/>',
              rpr(SIZE_SMALL))

    # 分節符號專用空段落：1 點固定行高、段距 0，避免分節符號放在內容段落造成最後一行被左右對齊撐開
    sb = get_or_add_style(doc, "分節段落", "secbreak")
    set_style(sb, '<w:spacing w:before="0" w:beforeLines="0" w:after="0" w:afterLines="0" w:line="20" w:lineRule="exact"/>',
              rpr(1))
    # 樣式庫只留規範樣式：其他內建樣式取消「快速樣式」（不刪除）
    keep = {"Normal", NAME_TITLE, "制定日期", "表格標題", "表格內文"} | {v[0] for v in STRUCT.values()} | \
           {HS(lv) for lv in LEVELS} | {BS(lv) for lv in LEVELS}
    for s_ in st:
        q = s_.element.find(qn("w:qFormat"))
        if q is not None and s_.name not in keep:
            s_.element.remove(q)

    # 多層次自動編號（各級綁定標題樣式，下級在上級後重新起算）
    lvls = ""
    for ilvl, (name, sid, txt, *_ ) in enumerate(STRUCT.values()):
        lvls += (f'<w:lvl w:ilvl="{ilvl}"><w:start w:val="1"/><w:numFmt w:val="{STRUCT_FMT}"/>'
                 f'<w:pStyle w:val="{sid}"/><w:suff w:val="nothing"/>'
                 f'<w:lvlText w:val="{txt}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="0" w:hanging="0"/></w:pPr>'
                 f'<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr></w:lvl>')
    for lv, (fmt, txt, hang, left) in LEVELS.items():
        txt = re.sub(r"%(\d)", lambda m: "%" + str(int(m.group(1)) + 3), txt)
        lvls += (f'<w:lvl w:ilvl="{lv + 2}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>'
                 f'<w:pStyle w:val="lvl{lv}"/><w:suff w:val="{LEVEL_SUFFIX[lv]}"/>'
                 f'<w:lvlText w:val="{txt}"/><w:lvlJc w:val="left"/><w:pPr>{ind_heading(lv)}</w:pPr>'
                 f'<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr></w:lvl>')
    numbering = doc.part.numbering_part.element
    absn = parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{ABS_ID}">'
                     f'<w:multiLevelType w:val="multilevel"/>{lvls}</w:abstractNum>')
    items = ""
    for lv, (fmt, txt, _, _) in LEVELS.items():        # 內文清單：字形和位置相同，不綁標題樣式
        items += (f'<w:lvl w:ilvl="{lv - 1}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:suff w:val="{LEVEL_SUFFIX[lv]}"/>'
                  f'<w:lvlText w:val="{txt}"/><w:lvlJc w:val="left"/><w:pPr>{ind_heading(lv)}</w:pPr>'
                  f'<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr></w:lvl>')
    lists = parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{LIST_ID}">'
                      f'<w:multiLevelType w:val="multilevel"/>{items}</w:abstractNum>')
    first_num = numbering.find(qn("w:num"))
    for el in (lists, absn):
        first_num.addprevious(el) if first_num is not None else numbering.append(el)
    for num, abstract in ((LIST_ID, LIST_ID), (NUM_ID, ABS_ID)):
        numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{num}"><w:abstractNumId w:val="{abstract}"/></w:num>'))
    return doc

# ---------------- 內容複製 ----------------

KEEP_RPR = {"w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:strike", "w:dstrike", "w:vertAlign",
            "w:highlight", "w:color", "w:caps", "w:smallCaps", "w:shd"}
KEEP_RPR = {qn(t) for t in KEEP_RPR}
CONTAINERS = {qn(t) for t in ("w:hyperlink", "w:ins", "w:smartTag", "w:sdt", "w:sdtContent",
                              "w:fldSimple", "w:customXml")}


def gather_runs(el, out, flags):
    for ch in el:
        if ch.tag == qn("w:r"):
            out.append(ch)
        elif ch.tag in CONTAINERS:
            gather_runs(ch, out, flags)


def clean_run(r, drop_bold):
    r = copy.deepcopy(r)
    rp = r.find(qn("w:rPr"))
    if rp is not None:
        for c in list(rp):
            if c.tag not in KEEP_RPR or (drop_bold and c.tag in (qn("w:b"), qn("w:bCs"))):
                rp.remove(c)
        c_auto = rp.find(qn("w:color"))
        if c_auto is not None and c_auto.get(qn("w:val")) in ("auto", "000000"):
            rp.remove(c_auto)
    return r


def fix_media(el, src_doc, dst_doc, flags):
    """把圖片從來源搬到新文件；無法搬的移除並回報。"""
    ok = True
    for tag in ("w:footnoteReference", "w:endnoteReference", "w:commentReference",
                "w:commentRangeStart", "w:commentRangeEnd"):
        for n in el.findall(".//" + qn(tag)):
            n.getparent().remove(n)
    for blip in el.iter(qn("a:blip")):
        rid = blip.get(qn("r:embed"))
        try:
            part = src_doc.part.related_parts[rid]
            new_rid, _ = dst_doc.part.get_or_add_image(io.BytesIO(part.blob))
            blip.set(qn("r:embed"), new_rid)
        except Exception:
            ok = False
    for tag in ("w:pict", "w:object", "mc:AlternateContent"):
        for n in el.findall(".//" + qn(tag)):
            if tag == "mc:AlternateContent":
                fb = n.find(qn("mc:Fallback"))
                if fb is not None:
                    n.remove(fb)
                ch = n.find(qn("mc:Choice"))
                if ch is not None and ch.findall(".//" + qn("a:blip")):
                    continue
            n.getparent().remove(n)
            flags.add("文字方塊／舊式圖形／嵌入物件已移除，需手動補回")
    for n in el.findall(".//" + qn("c:chart")):
        flags.add("圖表無法搬移，需手動補回")
        ok = False
    if not ok:
        for d in el.findall(".//" + qn("w:drawing")):
            if d.findall(".//" + qn("c:chart")):
                d.getparent().remove(d)
    return el


def strip_prefix(p_el, n):
    """從段落開頭刪掉 n 個字元（手打編號），再去掉開頭空白與 tab。"""
    for r in p_el.findall(qn("w:r")):
        for t in list(r):
            if n <= 0:
                break
            if t.tag == qn("w:t"):
                s = t.text or ""
                take = min(n, len(s))
                t.text = s[take:]
                n -= take
            elif t.tag == qn("w:tab"):
                r.remove(t); n -= 1
    # 去掉開頭空白
    for r in p_el.findall(qn("w:r")):
        stop = False
        for t in list(r):
            if t.tag == qn("w:tab"):
                r.remove(t); continue
            if t.tag == qn("w:t"):
                s = (t.text or "").lstrip(" 　")
                t.text = s
                if s:
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    stop = True; break
            elif t.tag != qn("w:rPr"):
                stop = True; break
        if stop:
            break


PREFIX = {
    1: re.compile(r"^\s*([壹貳參叁肆伍陸柒捌玖拾佰]+)\s*[、.．]\s*"),
    2: re.compile(r"^\s*([一二三四五六七八九十百]+)\s*[、.．]\s*"),
    3: re.compile(r"^\s*[（(]\s*([一二三四五六七八九十百]+)\s*[)）]\s*[、.．]?\s*"),
    4: re.compile(r"^\s*(\d+)\s*[.．、](?!\d)\s*"),
    5: re.compile(r"^\s*[（(]\s*(\d+)\s*[)）]\s*[、.．]?\s*"),
}
STRUCT_RE = {k: re.compile(r"^\s*第\s*([一二三四五六七八九十百零〇\d]+)\s*" + w + r"\s*[、.．：:]?\s*")
             for k, w in (("unit", "單元"), ("chapter", "章"), ("section", "節"))}
ANY_PREFIX = [PREFIX[k] for k in (1, 3, 2, 5, 4)]


def cn2int(s):
    m = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9,
         "壹": 1, "貳": 2, "參": 3, "叁": 3, "肆": 4, "伍": 5, "陸": 6, "柒": 7, "捌": 8, "玖": 9}
    if s.isdigit():
        return int(s)
    total, cur = 0, 0
    for ch in s:
        if ch in m:
            cur = m[ch]
        elif ch in "十拾":
            total += (cur or 1) * 10; cur = 0
        elif ch in "百佰":
            total += (cur or 1) * 100; cur = 0
    return total + cur


def int2label(level, n):
    small = "零一二三四五六七八九"
    big = "零壹貳參肆伍陸柒捌玖"
    if level in (4, 5):
        return f"{n}." if level == 4 else f"({n})"

    def cn(n, digits, ten):
        if n >= 10000:
            return str(n)
        for unit, word in ((1000, "仟" if ten == "拾" else "千"),
                           (100, "佰" if ten == "拾" else "百")):
            if n >= unit:
                hi, lo = divmod(n, unit)
                prefix = digits[hi] + word
                if not lo:
                    return prefix
                gap = digits[0] if lo < unit // 10 else ""
                one = digits[1] if 10 <= lo < 20 else ""
                return prefix + gap + one + cn(lo, digits, ten)
        if n < 10: return digits[n]
        if n < 20: return ten + (digits[n % 10] if n % 10 else "")
        return digits[n // 10] + ten + (digits[n % 10] if n % 10 else "")
    return {1: cn(n, big, "拾") + "、", 2: cn(n, small, "十") + "、", 3: f"({cn(n, small, '十')})",
            4: f"{n}.", 5: f"({n})"}[level]


def is_sentence(text):
    """編號後面是整句說明而不是標題。這種段落照樣編號，但不列入目錄和導覽窗格。"""
    text = text.strip()
    return len(text) > TOC_CHARS or text.endswith(("。", "；", "，", ";"))


def style_of(el):
    s = el.find(qn("w:pPr") + "/" + qn("w:pStyle"))
    return s.get(qn("w:val")) if s is not None else None


ITEMS = {f"l{lv}": lv for lv in LEVELS}      # 內文清單：有編號，但原稿不是標題


def outline_of(roles):
    """各種標題樣式的大綱階層。只算實際出現的層級，沒有單元、章、節時「壹」是最上層。"""
    roles = set(roles)
    present = [k for k in STRUCT if k in roles]
    return {**{k: present.index(k) if k in present else 0 for k in STRUCT},
            **{f"h{lv}": len(present) + lv - 1 for lv in LEVELS}}


def leave_out_of_toc(el, style_name, text):
    """已經套過規範標題樣式的段落照原設定，其餘依文字判斷。"""
    if style_name in {HS(lv) for lv in LEVELS}:
        level = el.find(qn("w:pPr") + "/" + qn("w:outlineLvl"))
        return level is not None and level.get(qn("w:val")) == "9"
    return is_sentence(text)


class Numbering:
    """決定各級標題的號碼。號碼一律照原稿，只在接不上前面的號碼時提醒；原稿沒有號碼時依序遞增。
    基本模式不能指定起號，一律依序遞增。"""

    def __init__(self):
        self.reset()

    def reset(self):
        self.last, self.seen, self.before = [0] * 6, [set() for _ in range(6)], [0] * 6

    def next(self, level, original):
        """回傳 (號碼, 是否接不上前面)。接得上是指：從 1 開始、比同一層前面出現過的號碼多 1，
        或比上一段同層的最後一個號碼多 1（中間隔了較高層的標題）。"""
        natural = self.last[level] + 1
        keep = original and Document is not None
        number = original if keep else natural
        follows = number in (1, natural) or number - 1 in self.seen[level] or number - 1 == self.before[level]
        self.last[level] = number
        self.seen[level].add(number)
        for lower in range(level + 1, 6):
            self.before[lower] = self.last[lower] or self.before[lower]
            self.last[lower], self.seen[lower] = 0, set()
        return number, bool(keep and not follows)


PPR_ORDER = ("pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs "
             "suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd "
             "snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment "
             "textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange").split()
PPR_ORDER = {"{%s}%s" % (_EXTRA_NS["w"], t): n for n, t in enumerate(PPR_ORDER)}


def put(p_el, xml):
    """把一項段落設定放進 pPr，取代原有的同一項，順序依 Word 規格。"""
    pPr = p_el.get_or_add_pPr()
    new = parse_xml(re.sub(r"^<([\w:]+)", rf"<\1 {nsdecls('w')}", xml, count=1))
    for old in pPr.findall(new.tag):
        pPr.remove(old)
    after = next((c for c in pPr if PPR_ORDER.get(c.tag, 99) > PPR_ORDER[new.tag]), None)
    after.addprevious(new) if after is not None else pPr.append(new)


def norm_fmt(fmt, txt):
    """編號格式正規化：忽略全半形括號、層級數字，只比字形種類與樣式。"""
    txt = re.sub(r"%\d", "%", txt).replace("（", "(").replace("）", ")").replace("．", ".")
    return ("taiwaneseCountingThousand" if fmt.startswith(("chineseCounting", "taiwaneseCounting")) else fmt, txt)


def src_num_format(src_doc, p_el):
    """取得來源段落 Word 自動編號的格式；沒有自動編號或無法解析時回傳 None。"""
    numPr = p_el.find(qn("w:pPr") + "/" + qn("w:numPr"))
    if numPr is None:
        return None
    try:
        ilvl = numPr.find(qn("w:ilvl"))
        ilvl = ilvl.get(qn("w:val")) if ilvl is not None else "0"
        numId = numPr.find(qn("w:numId")).get(qn("w:val"))
        nb = src_doc.part.numbering_part.element
        num = nb.find(f'{qn("w:num")}[@{qn("w:numId")}="{numId}"]')
        absId = num.find(qn("w:abstractNumId")).get(qn("w:val"))
        absn = nb.find(f'{qn("w:abstractNum")}[@{qn("w:abstractNumId")}="{absId}"]')
        lvl = absn.find(f'{qn("w:lvl")}[@{qn("w:ilvl")}="{ilvl}"]')
        return norm_fmt(lvl.find(qn("w:numFmt")).get(qn("w:val")), lvl.find(qn("w:lvlText")).get(qn("w:val")))
    except Exception:
        return ("unknown", "")


def para_text(el):
    """段落文字。段落設定裡的定位點也叫 w:tab，但有位置屬性，不算文字。"""
    return "".join((n.text or "") if n.tag == qn("w:t") else "\t" for n in el.iter()
                   if n.tag == qn("w:t") or n.tag == qn("w:tab") and n.get(qn("w:pos")) is None)


def add_para(doc, style, src_el, src_doc, drop_bold, flags):
    p = doc.add_paragraph(style=style)
    runs = []
    gather_runs(src_el, runs, flags)
    for r in runs:
        p._p.append(clean_run(r, drop_bold))
    fix_media(p._p, src_doc, doc, flags)
    return p

# ---------------- 表格 ----------------

def unwrap_runs(p, flags):
    """取出超連結、內容控制項、智慧標籤等外層標記裡的文字，才能一起清除原字級。"""
    wrapped = [c for c in p if c.tag in CONTAINERS]
    while wrapped:
        for c in wrapped:
            inner = c.find(qn("w:sdtContent")) if c.tag == qn("w:sdt") else c
            for child in list(inner if inner is not None else []):
                c.addprevious(child)
            p.remove(c)
        wrapped = [c for c in p if c.tag in CONTAINERS]


def format_cell(tc, is_head, flags):
    """每一段都套用表格標題／表格內文樣式（12 號、段後 0 行）並清除原字級與段距，巢狀表格裡的文字也一併處理。"""
    for p in tc.findall(qn("w:p")):
        pPr = p.find(qn("w:pPr"))
        if pPr is not None:
            p.remove(pPr)
        p.insert(0, parse_xml(f'<w:pPr {nsdecls("w")}><w:pStyle w:val="{"tblhead" if is_head else "tblbody"}"/></w:pPr>'))
        unwrap_runs(p, flags)
        for r in p.findall(qn("w:r")):
            p.replace(r, clean_run(r, drop_bold=is_head))
    for inner in tc.findall(qn("w:tbl")):
        for cell in inner.findall(qn("w:tr") + "/" + qn("w:tc")):
            format_cell(cell, False, flags)


def format_table(tbl, header_rows, doc, src_doc, flags):
    tbl = copy.deepcopy(tbl)
    if tbl.findall(".//" + qn("w:tbl")):
        flags.add("表格內有巢狀表格，格式需人工確認")
    total = int(TABLE_WIDTH_CM / 2.54 * 1440)
    tblPr = tbl.find(qn("w:tblPr"))
    for tag in ("w:tblStyle", "w:tblW", "w:tblInd", "w:jc", "w:tblLayout", "w:tblLook"):
        o = tblPr.find(qn(tag))
        if o is not None:
            tblPr.remove(o)
    tblPr.insert(0, parse_xml(f'<w:tblStyle {nsdecls("w")} w:val="TableGrid"/>'))
    tblPr.insert(1, parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total}" w:type="dxa"/>'))
    lay = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
    after = tblPr.find(qn("w:tblCellMar"))
    if after is None:
        after = tblPr.find(qn("w:tblCaption")) or tblPr.find(qn("w:tblDescription"))
    after.addprevious(lay) if after is not None else tblPr.append(lay)
    grid = tbl.find(qn("w:tblGrid"))
    cols = grid.findall(qn("w:gridCol")) if grid is not None else []
    old = [int(c.get(qn("w:w")) or 0) for c in cols]
    s = sum(old) or 1
    scale = total / s
    new = [int(w * scale) for w in old] if sum(old) else [total // max(len(cols), 1)] * len(cols)
    for c, w in zip(cols, new):
        c.set(qn("w:w"), str(w))
    for ri, tr in enumerate(tbl.findall(qn("w:tr"))):
        is_head = ri < header_rows
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = parse_xml(f'<w:trPr {nsdecls("w")}/>')
            tblPrEx = tr.find(qn("w:tblPrEx"))
            (tblPrEx.addnext if tblPrEx is not None else lambda e: tr.insert(0, e))(trPr)
        for tag in ("w:trHeight", "w:tblHeader"):
            for o in trPr.findall(qn(tag)):
                trPr.remove(o)
        if is_head:
            trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
        gi = 0
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = parse_xml(f'<w:tcPr {nsdecls("w")}/>'); tc.insert(0, tcPr)
            span = tcPr.find(qn("w:gridSpan"))
            span = int(span.get(qn("w:val"))) if span is not None else 1
            for tag in ("w:tcW", "w:shd", "w:vAlign"):
                o = tcPr.find(qn(tag))
                if o is not None:
                    tcPr.remove(o)
            tcPr.insert(0, parse_xml(f'<w:tcW {nsdecls("w")} w:w="{sum(new[gi:gi+span])}" w:type="dxa"/>'))
            gi += span
            if is_head:
                tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{TABLE_HEADER_FILL}"/>'))
            tcPr.append(parse_xml(f'<w:vAlign {nsdecls("w")} w:val="center"/>'))
            format_cell(tc, is_head, flags)
    fix_media(tbl, src_doc, doc, flags)
    # 修正 python-docx 新增樣式的 styleId（tblhead/tblbody）
    return tbl

# ---------------- 檢查 ----------------

DATE_RE = re.compile(r"(\d{2,4})\s*[/.\-年]\s*(\d{1,2})\s*[/.\-月]\s*(\d{1,2})")


def check_date(text):
    msgs = []
    m = DATE_RE.search(text)
    if not m:
        return ["找不到日期，或日期格式無法辨識（應為西元日期）"]
    y, mo, d = m.groups()
    if int(y) < 1911:
        msgs.append(f"日期「{m.group(0)}」看起來是民國年，規範要求西元日期")
    if (len(mo) == 2 and mo.startswith("0")) or (len(d) == 2 and d.startswith("0")):
        msgs.append(f"日期「{m.group(0)}」月或日補了 0，規範要求中間不補 0")
    return msgs


def loc_label(i, texts):
    t = (texts.get(i) or "").strip().replace("\t", " ")
    return f"第 {i+1} 段「{t[:15]}{'…' if len(t) > 15 else ''}」"


def run_checks(doc_type, ordered, flags_by_i, source=None):
    """source 是原稿自己的階層與封面。有封面時不檢查第一行的名稱與日期。"""
    source = source or {}
    roles = [r for _, r, _ in ordered]
    texts = {i: t for i, _, t in ordered}
    def note(i, msg):
        report.append((loc_label(i, texts) if i is not None else "全文", msg)); comments.append((i, msg))
    groups = [(i, t) for i, r, t in ordered if r == "group"]
    titles = [(i, t) for i, r, t in ordered if r == "title"]
    dates = [(i, t) for i, r, t in ordered if r == "date"]
    first_i = ordered[0][0] if ordered else None
    if source.get("cover"):
        pass
    elif not groups:
        note(first_i, "缺少集團名稱（應在第一行）")
    elif ordered[0][1] != "group":
        note(groups[0][0], "集團名稱不在第一行")
    if not titles and not source.get("cover"):
        note(first_i, "缺少表單／規範名稱（應在第二行）")
    if doc_type == "規範類":
        full_name = group_name()
        for i, t in groups:
            if full_name and t.strip() != full_name:
                note(i, f"規範類的集團名稱應為「{full_name}」，目前為「{t.strip()}」")
        for i, t in titles:
            main, sub = re.split(r"[－\-—–]", t, maxsplit=1) if re.search(r"[－\-—–]", t) else (t, None)
            if not main.strip().endswith("規範"):
                note(i, "規範類標題應為「名詞＋動詞＋規範」")
            if sub is not None and "－" not in t:
                note(i, "子標題前的連接號應使用全形「－」")
        if dates and titles:
            pos = [x[0] for x in ordered]
            if pos.index(dates[0][0]) != pos.index(titles[-1][0]) + 1:
                note(dates[0][0], "規範類的制定日期應放在表單名稱的下一列")
    elif doc_type == "一般書表":
        for i, t in titles:
            main = re.split(r"[－\-—–]", t, maxsplit=1)[0].strip()
            if not (main.endswith("表") or main.endswith("單")):
                note(i, "一般書表標題應以「表」（彙整結果、上呈主管）或「單」（填報資料、紀錄過程）結尾")
            if re.search(r"[\-—–]", t) and "－" not in t:
                note(i, "子標題前的連接號應使用全形「－」")
        if dates and ordered[-1][0] != dates[-1][0]:
            note(dates[-1][0], "一般書表的制定日期應放在表單最下方")
    if not dates and not source.get("cover"):
        note(first_i, "缺少制定／修訂日期")
    for i, t in dates:
        for m in check_date(t):
            note(i, m)
    # 層級跳級
    last = 0
    for i, r, t in ordered:
        if r in STRUCT:
            last = 0
        if r.startswith("h"):
            lv = int(r[1])
            if lv > last + 1:
                note(i, f"層級跳級：前一個標題是{last}級，這裡直接到{lv}級")
            last = lv
        if r == "flag":
            note(i, "超過五級或無法判斷層級，請人工處理（暫以五級內文排版，原有的 Word 編號或項目符號保留）")
    for i, fl in flags_by_i.items():
        for f in sorted(fl):
            note(i, f)

# ---------------- 頁碼與附件分節 ----------------

def add_field(p, code):
    r = p.add_run()
    r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
    r2 = p.add_run()
    r2._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> {code} </w:instrText>'))
    r3 = p.add_run()
    r3._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
    p.add_run("1")
    r4 = p.add_run()
    r4._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))


def make_sections(doc, starts):
    """在每個附件、第二章起每一章的開頭前插入分節符號。starts: [(element, kind, info)]"""
    base = doc.sections[0]._sectPr
    for el, kind, _ in starts:
        # 一律另建空段落承載分節符號（不放在內容段落上）
        prev = parse_xml(f'<w:p {nsdecls("w")}><w:pPr><w:pStyle w:val="secbreak"/></w:pPr></w:p>')
        el.addprevious(prev)
        pPr = prev.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f'<w:pPr {nsdecls("w")}/>'); prev.insert(0, pPr)
        sp = copy.deepcopy(base)
        for o in sp.findall(qn("w:type")):
            sp.remove(o)
        for o in sp.findall(qn("w:footerReference")) + sp.findall(qn("w:headerReference")):
            sp.remove(o)
        pPr.append(sp)


def set_chapter_break(doc, kinds, val):
    """w:type 寫在「該節自己的」sectPr，描述該節如何開始：章→val，附件→下一頁。"""
    for sec, k in zip(doc.sections, kinds):
        if k == "main":
            continue
        sp = sec._sectPr
        for o in sp.findall(qn("w:type")):
            sp.remove(o)
        sp.insert(0, parse_xml(f'<w:type {nsdecls("w")} w:val="{val if k == "chapter" else "nextPage"}"/>'))


def add_body_end_bookmark(p_el):
    p_el.append(parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="9001" w:name="{BODY_END_BOOKMARK}"/>'))
    p_el.append(parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="9001"/>'))


def set_footers(doc, kinds, infos, main_has_numbers):
    secs = doc.sections
    has_att = "att" in kinds
    for si, sec in enumerate(secs):
        kind = kinds[si] if si < len(kinds) else "main"
        if kind == "chapter":
            sec.footer.is_linked_to_previous = True   # 頁尾與頁碼沿用前一節
            continue
        sec.footer.is_linked_to_previous = False
        ft = sec.footer
        for p in ft.paragraphs[1:]:
            p._p.getparent().remove(p._p)
        p = ft.paragraphs[0]
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        p.style = doc.styles["Footer"]
        if kind == "main":
            if main_has_numbers:
                p.add_run("第")
                add_field(p, "PAGE")
                p.add_run("頁，共")
                add_field(p, f"PAGEREF {BODY_END_BOOKMARK}" if has_att else "NUMPAGES")
                p.add_run("頁")
        else:
            no = infos[si]["no"]
            p.add_run(f"附件{no}-")
            add_field(p, "PAGE")
            sp = sec._sectPr
            for o in sp.findall(qn("w:pgNumType")):
                sp.remove(o)
            sp.append(parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>'))
            # pgNumType 需在 cols 之前
            cols = sp.find(qn("w:cols"))
            if cols is not None:
                cols.addprevious(sp.findall(qn("w:pgNumType"))[-1])


def count_main_pages(path, has_att=False):
    import subprocess
    out = tempfile.mkdtemp()
    subprocess.run([find_soffice(), "--headless", "--convert-to", "pdf", "--outdir", out, path],
                   check=True, capture_output=True, timeout=180)
    pdf = os.path.join(out, os.path.splitext(os.path.basename(path))[0] + ".pdf")
    try:
        from pypdf import PdfReader
    except ImportError:            # 部分沙箱只有舊版 PyPDF2
        from PyPDF2 import PdfReader
    pages = PdfReader(pdf).pages
    if not has_att:                # 沒有附件：全部是本文（內文提到「附件2-1」不影響）
        return len(pages), len(pages), pdf
    att_re = re.compile(r"附件\s*\d+\s*-\s*\d+")
    bottom = MARGIN_CM / 2.54 * 72        # 頁尾在下邊界區域內（距頁面底部 2 cm 以內）
    def is_att(pg):                # 有附件：依文字座標只看頁尾區域有沒有「附件Z-X」
        parts = []
        def v(text, cm, tm, *_):
            if text.strip() and tm[4] * cm[1] + tm[5] * cm[3] + cm[5] < bottom:
                parts.append(text)
        try:
            pg.extract_text(visitor_text=v)
            if parts:
                return bool(att_re.search("".join(parts)))
        except Exception:
            pass
        # 拿不到座標時退回：某一行只有「附件Z-X」（內文引用附件不會整行只有編號）
        lines = (pg.extract_text() or "").splitlines()
        return any(re.fullmatch(r"\s*附件\s*\d+\s*-\s*\d+\s*", l) for l in lines)
    main = sum(1 for pg in pages if not is_att(pg))
    return main, len(pages), pdf

def soffice_available():
    try:
        find_soffice()
        return True
    except SystemExit:
        return False


def can_count_pages():
    """有 LibreOffice 和 PDF 讀取套件，可以實際轉檔算頁數。"""
    from importlib.util import find_spec
    return soffice_available() and any(find_spec(n) for n in ("pypdf", "PyPDF2"))


def text_width(text):
    """估算文字寬度（字元）：全形 1、半形 0.5。"""
    return sum(0.5 if ord(c) < 128 else 1 for c in text)


def estimate_main_pages(path, kinds, chapter_newpage, *, body=None):
    """沒有 LibreOffice 時估算本文頁數：每行以文件格線 18 點計，段距 1 行以 12 點計，依各樣式的縮排、行距、段距與表格列數加總。
    用 4 份測試文件與 LibreOffice 實際頁數校準（6／3／3／1 頁皆一致），只用於決定是否編頁碼與分章是否換頁。"""
    import math
    if body is None:
        body = Document(path).element.body
    line_pt = 18
    page_pt = (PAGE_H_CM - 2 * MARGIN_CM) / 2.54 * 72
    text_cm = PAGE_W_CM - 2 * MARGIN_CM
    sid_info = {"doctitle": ("title", 0), "docdate": ("title", 0)}
    sid_info.update({v[1]: (v[5], 0) for v in STRUCT.values()})
    for lv, (_, _, hang, left) in LEVELS.items():
        sid_info[f"lvl{lv}"] = ("heading", left + hang)
        sid_info[f"body{lv}"] = ("body", left)
    sec_kinds = iter(kinds[1:])
    pages, used = 1, 0.0
    for el in body:
        if el.tag == qn("w:p"):
            ps = el.find(qn("w:pPr") + "/" + qn("w:pStyle"))
            sid = ps.get(qn("w:val")) if ps is not None else "Normal"
            page = el.find(qn("w:pPr") + "/" + qn("w:pageBreakBefore")) is not None or any(
                b.get(qn("w:type")) == "page" for b in el.iter(qn("w:br")))
            if page and used:
                pages, used = pages + 1, 0.0
            if sid == "secbreak" and el.find(qn("w:pPr") + "/" + qn("w:sectPr")) is None:
                continue                       # 只有分頁符號的空白段落
            if sid == "secbreak":
                k = next(sec_kinds, "att")
                if k == "att":
                    break
                if chapter_newpage:
                    pages, used = pages + 1, 0.0
                continue
            kind, indent = sid_info.get(sid, ("body", 0))
            rule, val, bl, al = SPACING[kind]
            lh = line_pt * (val if rule == "auto" else 1)
            cpl = max((text_cm - indent) / 0.42, 1)
            lines = max(1, math.ceil(text_width(para_text(el)) / cpl))
            h = lines * lh + (bl + al) * 12   # 段距的「行」以 12 點計（與 LibreOffice 實測校準）
        elif el.tag == qn("w:tbl"):
            h = 0
            for tr in el.findall(qn("w:tr")):
                tcs = tr.findall(qn("w:tc")) or [None]
                cpl = max(text_cm / len(tcs) / 0.42 - 1, 1)
                n = max([math.ceil(text_width(para_text(tc)) / cpl) if tc is not None else 1 for tc in tcs] + [1])
                h += n * line_pt + 4
        else:
            continue
        used += h
        while used > page_pt:
            pages += 1
            used -= page_pt
    return pages


DEGRADED = []   # 改用估算頁數的原因（空清單 = 用 LibreOffice 實際算頁）


def get_pages(path, kinds, chapter_newpage, estimate_only=False):
    """回傳 (本文頁數, 全部頁數, PDF 預覽路徑)。
    沒有 LibreOffice、沒有 pypdf／PyPDF2、或轉檔失敗時，改用估算頁數且不中斷，PDF 為 None。"""
    reason = None
    if estimate_only:
        reason = "已指定只用程式估算"
    elif not soffice_available():
        reason = "這個環境沒有 LibreOffice"
    else:
        try:
            return count_main_pages(path, "att" in kinds)
        except ImportError:
            reason = "這個環境沒有 pypdf 或 PyPDF2，無法讀取 PDF 頁數"
        except Exception as e:
            reason = f"LibreOffice 轉檔失敗（{type(e).__name__}）"
    if reason not in DEGRADED:
        DEGRADED.append(reason)
    n = estimate_main_pages(path, kinds, chapter_newpage)
    return n, None, None

# ---------------- 單元／章／節 ----------------

def source_numbers(src):
    """模擬 Word 計算來源文件每個自動編號段落顯示的號碼（第幾層的計數）。
    同一份編號定義（abstractNum）共用計數；w:start 為起號；某個 w:num 第一次出現時套用 startOverride；
    上層出現時下層重新起算。回傳 {段落元素: 號碼}。"""
    try:
        numbering = src.part.numbering_part.element
    except Exception:
        return {}
    nums, starts = {}, {}
    for n in numbering.findall(qn("w:num")):
        a = n.find(qn("w:abstractNumId"))
        if a is None:
            continue
        ov = {o.get(qn("w:ilvl")): int(o.find(qn("w:startOverride")).get(qn("w:val")))
              for o in n.findall(qn("w:lvlOverride")) if o.find(qn("w:startOverride")) is not None}
        nums[n.get(qn("w:numId"))] = (a.get(qn("w:val")), ov)
    for a in numbering.findall(qn("w:abstractNum")):
        for lvl in a.findall(qn("w:lvl")):
            s = lvl.find(qn("w:start"))
            starts[(a.get(qn("w:abstractNumId")), lvl.get(qn("w:ilvl")))] = int(s.get(qn("w:val"))) if s is not None else 1
    styles = {s.get(qn("w:styleId")): s for s in src.styles.element.findall(qn("w:style"))}

    def num_of(el):
        pPr = el.find(qn("w:pPr"))
        numPr = pPr.find(qn("w:numPr")) if pPr is not None else None
        ps = pPr.find(qn("w:pStyle")) if pPr is not None else None
        sid, seen = (ps.get(qn("w:val")) if ps is not None else None), set()
        ilvl = numPr.find(qn("w:ilvl")).get(qn("w:val")) if numPr is not None and numPr.find(qn("w:ilvl")) is not None else None
        nid = numPr.find(qn("w:numId")).get(qn("w:val")) if numPr is not None and numPr.find(qn("w:numId")) is not None else None
        while (nid is None or ilvl is None) and sid in styles and sid not in seen:
            seen.add(sid)
            sp = styles[sid].find(qn("w:pPr"))
            sn = sp.find(qn("w:numPr")) if sp is not None else None
            if sn is not None:
                if nid is None and sn.find(qn("w:numId")) is not None:
                    nid = sn.find(qn("w:numId")).get(qn("w:val"))
                if ilvl is None and sn.find(qn("w:ilvl")) is not None:
                    ilvl = sn.find(qn("w:ilvl")).get(qn("w:val"))
            b = styles[sid].find(qn("w:basedOn"))
            sid = b.get(qn("w:val")) if b is not None else None
        if nid in (None, "0") or nid not in nums:
            return None
        return nid, ilvl or "0"

    counters, used, out = {}, set(), {}
    for el in src.element.body.iter(qn("w:p")):
        r = num_of(el)
        if r is None:
            continue
        nid, ilvl = r
        aid, ov = nums[nid]
        c = counters.setdefault(aid, {})
        if nid not in used:
            used.add(nid)
            for lv, v in ov.items():
                c[lv] = v - 1
        c[ilvl] = c.get(ilvl, starts.get((aid, ilvl), 1) - 1) + 1
        for lv in list(c):
            if int(lv) > int(ilvl):
                del c[lv]
        out[el] = c[ilvl]
    return out


def src_has_num(src, el):
    """來源段落是否有 Word 自動編號（段落直接設定或由樣式繼承）。"""
    pPr = el.find(qn("w:pPr"))
    numPr = pPr.find(qn("w:numPr")) if pPr is not None else None
    sid = pPr.find(qn("w:pStyle")).get(qn("w:val")) if pPr is not None and pPr.find(qn("w:pStyle")) is not None else None
    seen = set()
    while numPr is None and sid and sid not in seen:
        seen.add(sid)
        st = src.styles.element.find(f'{qn("w:style")}[@{qn("w:styleId")}="{sid}"]')
        if st is None:
            break
        sp = st.find(qn("w:pPr"))
        numPr = sp.find(qn("w:numPr")) if sp is not None else None
        b = st.find(qn("w:basedOn"))
        sid = b.get(qn("w:val")) if b is not None else None
    if numPr is None:
        return False
    nid = numPr.find(qn("w:numId"))
    return nid is not None and nid.get(qn("w:val")) != "0"

def apply_struct(doc, struct_list, flags_by_i, ordered, para_obj):
    """原文有的單元／章／節：沿用原起號、檢查編號變動、依實際出現的層級設定大綱階層。
    起號：後面沒有上一層時寫在編號定義的 w:start（全文仍只靠樣式編號）；
    後面還有上一層時（例如第二章第三節之後還有第三章），只把第一組（到下一個上一層為止）
    改用另一組帶起號的編號（同一份編號定義），其餘段落仍靠樣式編號。"""
    order = list(STRUCT)
    present = [k for k in order if any(r == k for _, r, _ in struct_list)]
    notes = []
    numbering = doc.part.numbering_part.element
    absn = numbering.find(f'{qn("w:abstractNum")}[@{qn("w:abstractNumId")}="{ABS_ID}"]')
    first_start = {}
    next_num = NUM_ID + 1
    pos = {i: n for n, (i, _, _) in enumerate(ordered)}
    ilvl_of = {k: order.index(k) for k in order}
    ilvl_of.update({f"h{lv}": lv + 2 for lv in LEVELS})
    for k in present:
        rows = [(n, i, x) for n, (i, r, x) in enumerate(struct_list) if r == k]
        first_n, first_i, first_no = rows[0]
        if not first_no or first_no == 1:
            continue
        first_start[k] = first_no
        parents = set(order[:order.index(k)])
        if not any(r in parents for _, r, _ in struct_list[first_n + 1:]):
            absn.find(f'{qn("w:lvl")}[@{qn("w:ilvl")}="{order.index(k)}"]').find(qn("w:start")).set(qn("w:val"), str(first_no))
        else:
            nid = next_num; next_num += 1
            numbering.append(parse_xml(
                f'<w:num {nsdecls("w")} w:numId="{nid}"><w:abstractNumId w:val="{ABS_ID}"/>'
                f'<w:lvlOverride w:ilvl="{order.index(k)}"><w:startOverride w:val="{first_no}"/></w:lvlOverride></w:num>'))
            for i, r, _ in ordered[pos[first_i]:]:
                if r in parents or r == "att_title":
                    break
                if r in ilvl_of and i in para_obj:
                    pPr = para_obj[i]._p.get_or_add_pPr()
                    old = pPr.find(qn("w:numPr"))
                    if old is not None:
                        pPr.remove(old)
                    new = parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{ilvl_of[r]}"/><w:numId w:val="{nid}"/></w:numPr>')
                    ps = pPr.find(qn("w:pStyle"))
                    ps.addnext(new) if ps is not None else pPr.insert(0, new)
        notes.append(f"原文從第{int2cn(first_no)}{STRUCT[k][0][:-2]}開始，已沿用原起號")
    # 依起號與重新起算規則算出新編號，和原編號比對
    cnt = {k: None for k in order}
    for i, r, x in struct_list:
        d = order.index(r)
        cnt[r] = first_start.pop(r, 1) if cnt[r] is None else cnt[r] + 1
        for low in order[d + 1:]:
            cnt[low] = None
        unit_word = STRUCT[r][0][:-2]
        if x and x != cnt[r]:
            flags_by_i.setdefault(i, set()).add(
                f"編號改變：原「第{int2cn(x)}{unit_word}」→ 新「第{int2cn(cnt[r])}{unit_word}」，請確認文中引用")
        elif x is None:
            flags_by_i.setdefault(i, set()).add(f"原文沒有手打「第○{unit_word}」，已自動編為「第{int2cn(cnt[r])}{unit_word}」，請確認")
    # 大綱階層：只算實際出現的層級（沒有單元時章為第 1 層，與原第二版相同）
    for k, level in outline_of(present).items():
        name = STRUCT[k][0] if k in STRUCT else HS(int(k[1]))
        doc.styles[name].element.find(qn("w:pPr")).find(qn("w:outlineLvl")).set(qn("w:val"), str(level))
    return "；".join(notes)


def apply_restarts(doc, ordered, numbers, para_obj, kind="h"):
    """要顯示的號碼和 Word 依序編出來的不同時（例如原稿重新從「一、」開始），從那一段起改用另一組帶起號的編號。
    上層的起號一併寫入，不同軟體計數方式不同時，結果仍然一致。kind 是 h（標題）或 l（內文清單），兩者分開計數。
    回傳重新起算的次數。"""
    numbering = doc.part.numbering_part.element
    abstract, shift = (ABS_ID, 2) if kind == "h" else (LIST_ID, -1)
    next_num = max(int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))) + 1
    shown, total = [0] * 6, 0
    current = None if kind == "h" else LIST_ID            # 標題的編號已綁在樣式上，清單要逐段指定
    for i, role, _ in ordered:
        if role in STRUCT and kind == "h":                # 單元、章、節之後，各級標題自然從頭開始
            shown, current = [0] * 6, None
        if i not in numbers or role[0] != kind:
            continue
        lv, number = int(role[1]), numbers[i]
        # 較低的層級先出現時（例如先「一、」後「壹、」），不同軟體對上一層的算法不同，也寫明起號
        early = not shown[lv] and any(shown[lv+1:])
        if number != shown[lv] + 1 or early:
            current, next_num, total = next_num, next_num + 1, total + (number != shown[lv] + 1)
            starts = [(k, shown[k] + 1) for k in range(1, lv)] + [(lv, number)]
            numbering.append(parse_xml(
                f'<w:num {nsdecls("w")} w:numId="{current}"><w:abstractNumId w:val="{abstract}"/>' + "".join(
                    f'<w:lvlOverride w:ilvl="{k + shift}"><w:startOverride w:val="{v}"/></w:lvlOverride>' for k, v in starts) + "</w:num>"))
        shown[lv] = number
        shown[lv+1:] = [0] * (5 - lv)
        if current is not None:
            put(para_obj[i]._p, f'<w:numPr><w:ilvl w:val="{lv + shift}"/><w:numId w:val="{current}"/></w:numPr>')
    return total


def apply_outline(doc, ordered, para_obj, levels):
    """導覽窗格與目錄裡的標題和原稿一致：每一段的大綱階層照原稿，和樣式不同時直接寫在段落上。"""
    base = outline_of(r for _, r, _ in ordered)
    for i, role, _ in ordered:
        want = levels.get(i, 9)
        if want != base.get(role, 9):
            put(para_obj[i]._p, f'<w:outlineLvl w:val="{want}"/>')


def int2cn(n):
    d = "零一二三四五六七八九"
    if n < 10: return d[n]
    if n < 20: return "十" + (d[n % 10] if n % 10 else "")
    if n < 100: return d[n // 10] + "十" + (d[n % 10] if n % 10 else "")
    return str(n)

# ---------------- 主流程 ----------------

def generate(ex, lb, out_path, *, estimate_only=False):
    """供雲端入口直接傳入記憶體內的擷取結果與標註，無須另存全文。"""
    report.clear()
    comments.clear()
    DEGRADED.clear()
    if os.path.lexists(out_path) or os.path.lexists(os.path.splitext(out_path)[0] + "_檢查報告.md"):
        raise SystemExit("輸出檔案已存在，請選擇新檔名。")
    role_of = {int(x["i"]): x["role"] for x in lb.get("paragraphs", [])}
    head_rows = {int(x["t"]): int(x.get("header_rows", 1)) for x in lb.get("tables", [])}
    attachments = sorted(lb.get("attachments", []), key=lambda a: a["start_i"])
    att_starts = {int(a["start_i"]): a for a in attachments}
    doc_type = lb.get("doc_type")

    para_ids = {b["i"] for b in ex["blocks"] if b["kind"] == "p"}
    table_rows = {b["t"]: b["rows"] for b in ex["blocks"] if b["kind"] == "table"}
    valid = {"body", "group", "title", "att_title", "date", "flag", "skip", "keep", *STRUCT,
             *(f"h{i}" for i in LEVELS), *ITEMS}
    if (len(role_of) != len(lb.get("paragraphs", [])) or not role_of.keys() <= para_ids
            or any(r not in valid for r in role_of.values())):
        raise SystemExit("段落標註重複、超出範圍或角色不明。請重新確認。")
    if (len(head_rows) != len(lb.get("tables", []))
            or any(t not in table_rows or not 0 <= n <= table_rows[t] for t, n in head_rows.items())):
        raise SystemExit("表格編號或標題列數有誤。請重新確認。")
    if (len(att_starts) != len(attachments)
            or set(att_starts) != {i for i, r in role_of.items() if r == "att_title"}
            or any(type(a.get("no")) is not int or a["no"] < 1 for a in attachments)):
        raise SystemExit("附件起始段落或編號有誤。請對照附件標題重新確認。")
    doc = setup_document()
    # 讓自訂樣式 id 與程式內引用一致
    for name, sid in [("表格標題", "tblhead"), ("表格內文", "tblbody"), ("制定日期", "docdate")] + \
                     [(BS(lv), f"body{lv}") for lv in LEVELS]:
        doc.styles[name].element.set(qn("w:styleId"), sid)
    for lv in LEVELS:
        nxt = doc.styles[HS(lv)].element.find(qn("w:next"))
        nxt.set(qn("w:val"), f"body{lv}")

    src = Document(ex["source_docx"])
    src_elems = [e for e in src.element.body.iterchildren() if e.tag in (qn("w:p"), qn("w:tbl"))]
    src_nums = source_numbers(src)
    styled = {s.style_id: s.name for s in src.styles}
    numbering, items = Numbering(), Numbering()
    levels, breaks = ex.get("levels"), ex.get("breaks", {})      # 原稿自己的階層與分頁
    unnumbered = set(lb.get("unnumbered", ()))
    cur_level = 1
    ordered, flags_by_i, para_obj, start_elements, numbers = [], {}, {}, [], {}
    starts, dropped_breaks, in_att = [], [], False
    struct_seen, since_struct = False, 0   # 是否已出現過會分節的單元／章；其後是否已有其他段落
    struct_list = []                       # [(段號, 角色, 原編號或 None)]

    def replaced_break(p_el):
        """要另起一節的單元、章、附件，前面緊接的分頁符號由分節取代，否則會多一頁空白。"""
        before = p_el.getprevious()
        i = next((i for i, q in para_obj.items() if q._p is before), None)
        if i is not None and breaks.get(i) == "only":
            before.getparent().remove(before)
            del para_obj[i]
            ordered[:] = [x for x in ordered if x[0] != i]
            dropped_breaks.append(i)
    pi = ti = 0
    for el in src_elems:
        if el.tag == qn("w:p"):
            i = pi; pi += 1
            text = para_text(el)
            has_content = bool(text.strip() or el.findall(".//" + qn("w:drawing")))
            role = role_of.get(i, "body")
            if role in ("skip", "keep"):
                continue
            if breaks.get(i) == "only":        # 只有分頁符號的空白段落照原稿保留，縮到最小，不會多出空白頁
                para_obj[i] = p = add_para(doc, "分節段落", el, src, False, set())
                strip_prefix(p._p, 0)
                ordered.append((i, role, ""))
                if not el.findall(".//" + qn("w:br")):
                    put(p._p, "<w:pageBreakBefore/>")
                continue
            if DROP_EMPTY and not has_content and role == "body":
                continue
            flags = set()
            if role.startswith("h") and role[1:].isdigit():
                lv = int(role[1:])
                if lv > 5:
                    role = "flag"
            if role.startswith("h") or role in ITEMS:
                heading = role not in ITEMS
                cur_level = lv = int(role[1])
                m = None
                for pat in ([PREFIX[lv]] + ANY_PREFIX):
                    m = pat.match(text)
                    if m:
                        break
                numbered = i not in unnumbered
                if not numbered:
                    m = None                  # 沒有編號，或編號對不上規範五級，文字照原稿
                original = cn2int(m.group(1)) if m and m.re is PREFIX[lv] else None if m else src_nums.get(el)
                if numbered:
                    number, broken = (numbering if heading else items).next(lv, original)
                    numbers[i] = number
                p = add_para(doc, HS(lv) if heading else BS(lv), el, src, heading, flags)
                strip_prefix(p._p, m.end() if m else 0)
                if not numbered:              # 原稿有標題樣式但沒有編號，照原稿不加
                    put(p._p, '<w:numPr><w:numId w:val="0"/></w:numPr>')
                    if i not in lb.get("numbers", {}):
                        put(p._p, f'<w:ind w:left="{cm2tw(LEVELS[lv][3])}" w:firstLine="0"/>')
                if not heading:               # 內文清單：編號和文字的位置同該級標題，樣式是內文
                    put(p._p, ind_heading(lv))
                    texts = [r for r in p._p.iter(qn("w:r")) if any((t.text or "").strip() for t in r.findall(qn("w:t")))]
                    bold = [r.find(qn("w:rPr") + "/" + qn("w:b")) for r in texts]
                    if texts and all(b is not None and b.get(qn("w:val")) not in ("0", "false") for b in bold):
                        put(p._p, "<w:rPr><w:b/></w:rPr>")      # 整段粗體時，編號也用粗體
                if levels is None and heading and leave_out_of_toc(el, styled.get(style_of(el)), text[m.end():] if m else text):
                    put(p._p, '<w:outlineLvl w:val="9"/>')
                src_fmt = src_num_format(src, el) if numbered and heading else None
                if src_fmt is not None and src_fmt != norm_fmt(LEVELS[lv][0], LEVELS[lv][1]):
                    flags.add(f"原 Word 自動編號字形與{lv}級規範不同，已改為「{int2label(lv, number)}」，請確認")
                new_label = int2label(lv, number) if numbered else ""
                if not heading:
                    pass                      # 清單的號碼照原稿，不逐段提醒
                elif broken and numbered:
                    flags.add(f"編號不連續：照原稿保留「{new_label}」，請確認")
                elif m and m.re is PREFIX[lv]:
                    if original != number:
                        flags.add(f"編號改變：原「{m.group(0).strip()}」→ 新「{new_label}」，請確認文中引用")
                elif m:
                    flags.add(f"原編號「{m.group(0).strip()}」與判定的{lv}級格式不同，已改為「{new_label}」")
            elif role in STRUCT:
                cur_level = 1
                numbering.reset()
                m = STRUCT_RE[role].match(text)
                p = add_para(doc, STRUCT[role][0], el, src, True, flags)
                strip_prefix(p._p, m.end() if m else 0)
                if m:
                    x = cn2int(m.group(1))
                elif src_has_num(src, el):
                    x = src_nums.get(el, 0)          # 來源是 Word 自動編號：用實際顯示的號碼
                else:
                    x = None
                struct_list.append((i, role, x))
                if STRUCT[role][6]:
                    # 第二個單元／章起分節；緊接在單元後的章不重複分節
                    if CHAPTER_SECTION_BREAK and struct_seen and since_struct and not in_att:
                        starts.append((p._p, "chapter", None))
                        replaced_break(p._p)
                    struct_seen, since_struct = True, 0
            elif role in ("group", "title", "att_title"):
                p = add_para(doc, NAME_TITLE, el, src, True, flags)
                strip_prefix(p._p, 0)
            elif role == "date":
                p = add_para(doc, "制定日期", el, src, False, flags)
                strip_prefix(p._p, 0)
            else:
                lvl = 5 if role == "flag" else cur_level
                side = ex.get("align", {}).get(i) if role == "body" else None      # 置中、靠右照原稿
                p = add_para(doc, NAME_TITLE if side == "title" else BS(lvl), el, src, side == "title", flags)
                strip_prefix(p._p, 0)
                if side in ("center", "right") or role == "body" and not text.strip():      # 圖片也不縮排
                    put(p._p, '<w:ind w:left="0" w:firstLine="0"/>')
                if side in ("center", "right"):
                    put(p._p, f'<w:jc w:val="{side}"/>')
            if i in att_starts:
                start_elements.append(p._p)
                starts.append((p._p, "att", att_starts[i]))
                replaced_break(p._p)
                in_att = True
                cur_level = 1
                numbering.reset()
            if breaks.get(i) == "before":
                put(p._p, "<w:pageBreakBefore/>")
            ordered.append((i, role, text))
            para_obj[i] = p
            if not (role in STRUCT and STRUCT[role][6]):
                since_struct += 1
            if flags:
                flags_by_i[i] = flags
        else:
            t = ti; ti += 1
            if t < ex.get("cover_tables", 0):
                continue                       # 封面的表格保留原樣
            flags = set()
            new_tbl = format_table(el, head_rows.get(t, 1), doc, src, flags)
            end = doc.element.body.find(qn("w:sectPr"))
            if end.getprevious() is not None and end.getprevious().tag == qn("w:tbl"):
                end.addprevious(parse_xml(f'<w:p {nsdecls("w")}/>'))   # 相鄰的表格之間留一個空白段落，否則會接成一個
            end.addprevious(new_tbl)
            if flags:
                report.append((f"表格{t}", "；".join(sorted(flags))))

    struct_note = apply_struct(doc, struct_list, flags_by_i, ordered, para_obj)
    restarts = apply_restarts(doc, ordered, numbers, para_obj)
    apply_restarts(doc, ordered, numbers, para_obj, "l")
    if levels is not None:
        apply_outline(doc, ordered, para_obj, levels)
    run_checks(doc_type, ordered, flags_by_i, ex)
    kinds, infos = ["main"] + [k for _, k, _ in starts], [None] + [x for _, _, x in starts]
    if starts:
        make_sections(doc, starts)
        set_chapter_break(doc, kinds, "continuous")
    if attachments:
        first_att = next(e for e, k, _ in starts if k == "att")
        end = first_att.getprevious()   # 分節段落
        if end.getprevious() is not None and end.getprevious().tag == qn("w:p"):
            end = end.getprevious()      # 書籤放在本文最後一段，避免 1 點的分節段落單獨落到下一頁
        add_body_end_bookmark(end)
    if dropped_breaks:
        report.append(("全文", f"第 {'、'.join(str(x+1) for x in dropped_breaks)} 段的分頁符號改用分節符號，一樣換到新的一頁"))

    set_footers(doc, kinds, infos, True)
    doc.save(out_path)
    main_pages, total, pdf = get_pages(out_path, kinds, False, estimate_only)   # 先以「接續本頁」估算
    n_ch = kinds.count("chapter")
    main_pages = max(main_pages, 1 + ex.get("sections", 0) + bool(dropped_breaks))      # 原稿的換頁會保留
    if main_pages <= 1:
        # 單頁文件不編頁碼；章節分節維持接續本頁，不刻意換頁
        doc2 = Document(out_path)
        set_footers(doc2, kinds, infos, False)
        doc2.save(out_path)
        _, total, pdf = get_pages(out_path, kinds, False, estimate_only)
        page_note = "本文 1 頁：依規範不編頁碼" + ("；單元／章分節為接續本頁，不換頁" if n_ch else "")
    else:
        if n_ch:
            doc2 = Document(out_path)
            set_chapter_break(doc2, kinds, "nextPage")
            doc2.save(out_path)
            main_pages, total, pdf = get_pages(out_path, kinds, True, estimate_only)
        page_note = f"本文 {main_pages} 頁：頁尾置中「第X頁，共Y頁」" + (
            f"；單元／章 {n_ch} 處分節（下一頁），頁碼延續" if n_ch else "")

    # 報告
    rp = os.path.splitext(out_path)[0] + "_檢查報告.md"
    with open(rp, "w", encoding="utf-8") as f:
        f.write(f"# 排版檢查報告\n\n- 文件類型：{doc_type or '未指定（未檢查用語規則）'}\n")
        if not DEGRADED:
            f.write(f"- 頁數（LibreOffice 估算，Word 可能差 1 頁）：共 {total} 頁；{page_note}\n")
        else:
            f.write(f"- 頁數（{'；'.join(DEGRADED)}，改由程式粗估，可能差 1～2 頁）：{page_note}；未產生 PDF 預覽，"
                    "頁碼、分章換頁請用 Word 開啟確認\n")
        if attachments:
            f.write("- 本文頁尾總頁數＝本文最後一頁的頁碼（PAGEREF 書籤欄位），以 Word 開啟並更新欄位為準\n")
        if attachments:
            f.write(f"- 附件：{', '.join('附件'+str(a['no']) for a in attachments)}，各自獨立編碼「附件Z-X」\n")
        if struct_note:
            f.write(f"- 單元／章／節：{struct_note}\n")
        if restarts:
            f.write(f"- 原稿有 {restarts} 處重新編號，已照原稿重新起算\n")
        if ex.get("has_landscape_section"):
            f.write("- 來源有橫向頁面，已統一改為直向，請確認\n")
        f.write("\n## 需確認的項目（已同步標成 Word 註解）\n\n")
        if not report:
            f.write("- 無\n")
        for loc, msg in report:
            f.write(f"- {loc}：{msg}\n")
    return {"docx": out_path, "report": rp, "pdf_preview": pdf, "pages": total,
                      "main_pages": main_pages, "degraded": "；".join(DEGRADED) or None,
                      "kept": [i for i, _, _ in ordered], "issues": len(report)}

