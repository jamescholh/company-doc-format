"""把排版結果寫成原檔上的 Word 追蹤修訂。只使用 Python 標準函式庫。

以原檔為底，對照程式排好的版本，把段落樣式、字元格式、手打編號、表格、分節與頁尾的差異寫成修訂。
全部接受等於排版結果，全部拒絕會回到原稿的文字與格式。圖片、超連結和原有註解留在原位。
"""
import copy
import io
import re
from datetime import datetime, timezone
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

if __package__:
    from . import build as fmt
    from .basic import W, R, fixed_paragraphs
else:
    import build as fmt
    from basic import W, R, fixed_paragraphs

AUTHOR = "公司文件排版"        # 修訂作者，在 Word 的「校閱」可依作者篩選
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml."
DOC, STYLES, NUMBERING = "word/document.xml", "word/styles.xml", "word/numbering.xml"
RELS = "word/_rels/document.xml.rels"
INLINE = {W + t for t in ("hyperlink", "smartTag", "customXml", "fldSimple", "bdo", "dir")}
REFS = {W + "headerReference", W + "footerReference"}
KEEP_PPR = {W + t for t in ("pStyle", "pageBreakBefore", "numPr", "ind", "jc", "outlineLvl")}     # 排版結果寫在段落上的設定
# 不屬於格式修訂範圍的子項，以及它們要放在前面或後面（依 Word 規格的順序）
OUTSIDE = {"pPr": {W + "rPr", W + "sectPr"}, "sectPr": REFS, "rPr": {W + "ins", W + "del"}}
ORDER = {
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing "
             "tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription",
    "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark",
}
ORDER = {k: {W + t: n for n, t in enumerate(v.split())} for k, v in ORDER.items()}
SPEC_STYLES = {fmt.NAME_TITLE, "制定日期", "表格標題", "表格內文", "分節段落", "footer", "table grid",
               *(v[0] for v in fmt.STRUCT.values()), *map(fmt.HS, fmt.LEVELS), *map(fmt.BS, fmt.LEVELS)}


# ---------------- XML ----------------

def w(tag, *children, **attrs):
    el = ET.Element(W + tag, {W + k: str(v) for k, v in attrs.items()})
    el.extend(children)
    return el


def parse(blob):
    """回傳 (根節點, 根節點宣告的命名空間)。保留原前綴，mc:Ignorable 才找得到對應的宣告。"""
    if b"<!DOCTYPE" in blob[:4096].upper():
        raise ValueError("不支援含 DTD 的文件。")
    root, declared, seen = None, {}, {}
    for event, x in ET.iterparse(io.BytesIO(blob), ("start-ns", "start")):
        if event == "start":
            root = x if root is None else root
            continue
        if root is None:
            declared[x[0]] = x[1]
        seen.setdefault(x[0], x[1])
    for prefix, uri in seen.items():
        if prefix and not re.fullmatch(r"ns\d+", prefix):
            ET.register_namespace(prefix, uri)
    return root, declared


def dump(root, declared):
    head, rest = ET.tostring(root, encoding="unicode").split(">", 1)
    closed = head.endswith("/")
    head = head.rstrip("/")
    for prefix, uri in declared.items():
        if prefix and f" xmlns:{prefix}=" not in head:
            head += f' xmlns:{prefix}="{uri}"'
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + head + ("/>" if closed else ">") + rest).encode()


def key(el):
    """比對用的內容，不計 Word 的編輯紀錄代號。"""
    return (el.tag, tuple(sorted((k, v) for k, v in el.attrib.items() if "rsid" not in k)),
            el.text or "" if el.tag in (W + "t", W + "delText") else (el.text or "").strip(), tuple(map(key, el)))


def unpack(blob):
    with ZipFile(io.BytesIO(blob)) as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


def runs(el):
    """依序列出段落裡的文字片段，含超連結等外層標記裡的，不含已標成刪除的。"""
    for c in list(el):
        if c.tag == W + "r":
            yield el, c
        elif c.tag in INLINE:
            yield from runs(c)


def style_id(p):
    s = p.find(f"{W}pPr/{W}pStyle")
    return s.get(W + "val") if s is not None else None


def style_name(s):
    name = s.find(W + "name")
    return name.get(W + "val", "").lower() if name is not None else ""


def replace(parent, old, new):
    parent[list(parent).index(old)] = new


# ---------------- 寫入修訂 ----------------

class Tracker:
    def __init__(self, source, clean):
        self.files, self.clean = unpack(source), unpack(clean)
        self.root, self.ns = parse(self.files[DOC])
        self.body = self.root.find(W + "body")
        self.target_body = parse(self.clean[DOC])[0].find(W + "body")
        used = [int(v) for v in (e.get(W + "id") for e in self.root.iter()) if v and re.fullmatch(r"\d+", v)]
        self.next_id = max(used, default=0) + 1
        self.date = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.footers_done = {}

    def mark(self, tag, *children):
        el = w(tag, *children, id=self.next_id, author=AUTHOR, date=self.date)
        self.next_id += 1
        return el

    def props(self, name, old, new):
        """建立新的格式設定，和原設定不同時附上原設定，供 Word 拒絕時還原。"""
        outside = OUTSIDE.get(name, set())
        old_items = [c for c in (old if old is not None else ())]
        base = [c for c in old_items if c.tag not in outside]
        rest = [c for c in old_items if c.tag in outside]
        new = [copy.deepcopy(c) for c in new]
        if name in ORDER:
            new.sort(key=lambda c: ORDER[name].get(c.tag, 99))
        el = ET.Element(W + name, old.attrib if old is not None else {})
        el.extend(new + rest if name == "pPr" else rest + new)
        if list(map(key, base)) != list(map(key, new)):
            el.append(self.mark(name + "Change", w(name, *base)))
        return el

    def set_props(self, parent, name, new, at=0):
        old = parent.find(W + name)
        el = self.props(name, old, new)
        if old is not None:
            if len(el):
                replace(parent, old, el)
            else:
                parent.remove(old)
        elif len(el):
            parent.insert(at, el)

    # ---- 段落 ----

    def format_run(self, r, drop_bold):
        old = r.find(W + "rPr")
        if old is None or any(c.tag in (W + "footnoteReference", W + "endnoteReference") for c in r):
            return                                      # 註腳編號要留著上標
        bold = (W + "b", W + "bCs")
        self.set_props(r, "rPr", [
            c for c in old if c.tag in fmt.KEEP_RPR and not (drop_bold and c.tag in bold)
            and not (c.tag == W + "color" and c.get(W + "val") in ("auto", "000000"))])

    def cut(self, p, n):
        """把段落開頭的 n 個字元（手打編號與空白）標成刪除。"""
        for parent, r in list(runs(p)):
            if n <= 0:
                break
            pieces = []                      # 依原順序切成 [(要不要刪除, 內容)]，編號旁的其他標記留在原位
            for c in [c for c in r if c.tag != W + "rPr"]:
                gone = 0 < n and c.tag == W + "tab"
                if n > 0 and c.tag == W + "t":
                    text = c.text or ""
                    take = min(n, len(text))
                    n -= take
                    if 0 < take < len(text):
                        head = w("t")
                        head.text = text[:take]
                        pieces.append((True, head))
                        c.text = text[take:]
                        c.set(SPACE, "preserve")
                    else:
                        gone = take > 0
                elif gone:
                    n -= 1
                pieces.append((gone, c))
            groups = []
            for gone, c in pieces:
                if not groups or groups[-1][0] != gone:
                    groups.append((gone, []))
                groups[-1][1].append(c)
            if not any(gone for gone, _ in groups):
                continue
            new = []
            for gone, children in groups:
                part = self.run_like(r, children)
                if gone:
                    self.delete_text(part)
                new.append(self.mark("del", part) if gone else part)
            at = list(parent).index(r)
            parent[at:at + 1] = new
        if n > 0:
            raise ValueError("手打編號無法標成修訂，未交付排版檔。")

    @staticmethod
    def run_like(r, children):
        props = r.find(W + "rPr")
        el = ET.Element(W + "r", r.attrib)
        el.extend(([copy.deepcopy(props)] if props is not None else []) + children)
        return el

    @staticmethod
    def delete_text(r):
        for c in r:
            c.tag = {W + "t": W + "delText", W + "instrText": W + "delInstrText"}.get(c.tag, c.tag)
            if c.tag == W + "delText":
                c.set(SPACE, "preserve")

    def erase(self, p):
        """把段落裡的內容全部標成刪除。"""
        for parent, r in list(runs(p)):
            self.delete_text(r)
            replace(parent, r, self.mark("del", r))

    def restyle(self, p, new, mark=()):
        """套用段落樣式，並清除段落標記原本的字元格式。mark 是段落標記的新格式，編號的粗體跟著它。"""
        self.set_props(p, "pPr", new)
        props = p.find(W + "pPr")
        if props is not None and (mark or props.find(W + "rPr") is not None):
            self.set_props(props, "rPr", mark, at=len(new))

    def mark_paragraph(self, p, tag):
        """把段落標記標成新增或刪除，接受或拒絕時整段才會消失。"""
        props = p.find(W + "pPr")
        if props is None:
            props = w("pPr")
            p.insert(0, props)
        rpr = props.find(W + "rPr")
        if rpr is None:
            rpr = w("rPr")
            at = next((n for n, c in enumerate(props) if c.tag in (W + "sectPr", W + "pPrChange")), len(props))
            props.insert(at, rpr)
        rpr.insert(0, self.mark(tag))

    def paragraph(self, p, clean, number=None):
        """number 是要保留的原編號 (編號代號, 層)，用在對不上規範五級的編號與項目符號。"""
        source, result = fmt.para_text(p), fmt.para_text(clean)
        if not source.endswith(result):
            raise ValueError("段落文字和排版結果對不起來，未交付排版檔。")
        self.cut(p, len(source) - len(result))
        old_id = style_id(clean)
        props = clean.find(W + "pPr")
        new = [self.mapped(c) for c in props if c.tag in KEEP_PPR and not (number and c.tag == W + "numPr")]
        if number:
            at = sum(c.tag in (W + "pStyle", W + "pageBreakBefore") for c in new)
            new.insert(at, w("numPr", w("ilvl", val=number[1]), w("numId", val=number[0])))
        self.restyle(p, new, clean.findall(f"{W}pPr/{W}rPr/*"))
        heading = old_id in self.bold_from_style
        for _, r in list(runs(p)):
            self.format_run(r, heading)

    def mapped(self, el):
        """把樣式與編號代號換成原檔裡對應的代號。"""
        el = copy.deepcopy(el)
        for e in el.iter():
            v = e.get(W + "val")
            if e.tag in (W + "pStyle", W + "tblStyle", W + "basedOn", W + "next"):
                e.set(W + "val", self.ids.get(v, v))
            elif e.tag == W + "numId":
                e.set(W + "val", self.nums.get(v, v))
        return el

    # ---- 表格 ----

    def table(self, t, clean):
        self.set_props(t, "tblPr", [self.mapped(c) for c in clean.find(W + "tblPr")])
        grid, new_grid = t.find(W + "tblGrid"), clean.find(W + "tblGrid")
        if grid is not None:
            for c in grid.findall(W + "tblGridChange"):
                grid.remove(c)
            if new_grid is not None and key(grid) != key(new_grid):
                new_grid = copy.deepcopy(new_grid)
                new_grid.append(w("tblGridChange", grid, id=self.next_id))
                self.next_id += 1
                replace(t, grid, new_grid)
        rows, clean_rows = t.findall(W + "tr"), clean.findall(W + "tr")
        if len(rows) != len(clean_rows):
            raise ValueError("表格列數和排版結果不同，未交付排版檔。")
        for row, clean_row in zip(rows, clean_rows):
            trpr = clean_row.find(W + "trPr")
            self.set_props(row, "trPr", trpr if trpr is not None else [], at=int(row.find(W + "tblPrEx") is not None))
            cells, clean_cells = row.findall(W + "tc"), clean_row.findall(W + "tc")
            if len(cells) != len(clean_cells):
                raise ValueError("表格欄數和排版結果不同，未交付排版檔。")
            for cell, clean_cell in zip(cells, clean_cells):
                tcpr = clean_cell.find(W + "tcPr")
                self.set_props(cell, "tcPr", tcpr if tcpr is not None else [])
                inner, clean_inner = ([c for c in x if c.tag in (W + "p", W + "tbl")] for x in (cell, clean_cell))
                if [c.tag for c in inner] != [c.tag for c in clean_inner]:
                    raise ValueError("儲存格內容和排版結果不同，未交付排版檔。")
                for a, b in zip(inner, clean_inner):
                    (self.paragraph if a.tag == W + "p" else self.table)(a, b)

    # ---- 樣式與編號 ----

    def merge_styles(self):
        """把規範樣式加進原檔。原檔已有同名樣式時改它的定義，並附上原定義供拒絕。"""
        if STYLES not in self.files:
            self.add_part(STYLES, self.clean[STYLES], "styles", "styles+xml")
        root, ns = parse(self.files[STYLES])
        clean = parse(self.clean[STYLES])[0]

        def default(r):
            return next((s for s in r.findall(W + "style") if s.get(W + "type") == "paragraph"
                         and s.get(W + "default") in ("1", "true", "on")), None)
        have = {(s.get(W + "type"), style_name(s)): s for s in root.findall(W + "style")}
        taken = {s.get(W + "styleId") for s in root.findall(W + "style")}
        normal, clean_normal = default(root), default(clean)
        want, self.ids = [], {}
        for s in clean.findall(W + "style"):
            sid, same = s.get(W + "styleId"), have.get((s.get(W + "type"), style_name(s)))
            if s is clean_normal and normal is not None:
                same = normal
            elif style_name(s) not in {n.lower() for n in SPEC_STYLES}:
                if same is not None:
                    self.ids[sid] = same.get(W + "styleId")
                continue
            new_id = same.get(W + "styleId") if same is not None else sid
            while same is None and new_id in taken:
                new_id += "x"
            taken.add(new_id)
            self.ids[sid] = new_id
            want.append((s, same))
        self.bold_from_style = {s.get(W + "styleId") for s, _ in want if style_name(s) in {
            n.lower() for n in (fmt.NAME_TITLE, "表格標題", *(v[0] for v in fmt.STRUCT.values()), *map(fmt.HS, fmt.LEVELS))}}
        self.merge_numbering([s for s, _ in want], *({s.get(W + "styleId"): style_name(s) for s in r.findall(W + "style")}
                                                     for r in (clean, root)))
        # 封面、目錄等保留原樣的內容多半用「內文」樣式，所以它的段落設定不動，只統一字型。
        # 規範樣式把「內文」的段落設定寫在自己身上，不受原檔影響
        same_base = normal is not None and [key(c) for c in normal.findall(f"{W}pPr/*")] == [key(c) for c in clean_normal.findall(f"{W}pPr/*")]
        inherited = [] if normal is None or same_base else clean_normal.findall(f"{W}pPr/*")
        odd = normal is not None and any(c.tag not in (W + "widowControl", W + "spacing") for c in normal.findall(f"{W}pPr/*"))
        for s, same in want:
            own = s.find(W + "pPr")
            if normal is not None and s is not clean_normal and own is not None and s.get(W + "type") == "paragraph":
                have_tags = {c.tag for c in own}
                own[:] = sorted([*own, *(copy.deepcopy(c) for c in inherited if c.tag not in have_tags)],
                                key=lambda c: fmt.PPR_ORDER.get(c.tag, 99))
            if same is None:
                new = self.mapped(s)
                new.set(W + "styleId", self.ids[s.get(W + "styleId")])
                for c in [c for c in new if c.tag in (W + "basedOn", W + "next", W + "link")]:
                    if c.get(W + "val") not in taken or c.tag == W + "basedOn" and odd:
                        new.remove(c)
                root.append(new)
            elif style_name(s) != "table grid":
                changed = False
                for name in ("rPr",) if s is clean_normal else ("pPr", "rPr"):
                    old, new = same.find(W + name), s.find(W + name)
                    at = next((n for n, c in enumerate(same) if c.tag in (
                        W + "rPr", W + "tblPr", W + "trPr", W + "tcPr", W + "tblStylePr")), len(same))
                    items = [self.mapped(c) for c in new] if new is not None else []
                    changed |= [key(c) for c in (old if old is not None else ())] != list(map(key, items))
                    self.set_props(same, name, items, at=at)
                base, clean_base = same.find(W + "basedOn"), s.find(W + "basedOn")
                if changed and base is not None and clean_base is not None:
                    if odd:
                        same.remove(base)
                    else:
                        base.set(W + "val", self.mapped(clean_base).get(W + "val"))
        # 樣式庫只留規範樣式，其他樣式仍保留在文件裡
        keep = {n.lower() for n in SPEC_STYLES} | {style_name(normal) if normal is not None else "normal"}
        for s in root.findall(W + "style"):
            q = s.find(W + "qFormat")
            if q is not None and style_name(s) not in keep:
                s.remove(q)
        self.files[STYLES] = dump(root, ns)

    def align_contents(self):
        """目錄的編號和標題文字對齊：每一層的起點和文字位置同該級標題，頁碼一律靠右。只改有「編號＋定位點」的層級。
        寫在目錄樣式上，在 Word 更新目錄後仍然有效。"""
        root, ns = parse(self.files[STYLES])
        styles = {s.get(W + "styleId"): s for s in root.findall(W + "style")}
        level = next((int(c.get(W + "val")) for s in styles.values() if style_name(s) == fmt.HS(1)
                      for c in s.findall(f"{W}pPr/{W}outlineLvl")), 0)       # 「壹」在第幾層
        right = fmt.cm2tw(fmt.PAGE_W_CM - 2 * fmt.MARGIN_CM)
        for sid, s in styles.items():
            m = re.fullmatch(r"toc (\d)", style_name(s))
            lv = int(m[1]) - level if m else 0
            if lv not in fmt.LEVELS:
                continue
            entries = [(p, fmt.para_text(p).split("\t")) for p in self.body.iter(W + "p") if style_id(p) == sid]
            numbers = [parts[0].strip() for _, parts in entries if len(parts) > 2]
            if not numbers:
                continue
            _, _, hang, left = fmt.LEVELS[lv]
            start = fmt.cm2tw(left)
            text = start + fmt.cm2tw(max(hang, *(fmt.text_width(n) * 0.4233 for n in numbers)))
            dots = w("tab", val="right", leader="dot", pos=right)
            short = any(len(parts) == 2 and start + fmt.cm2tw(fmt.text_width(parts[0].strip()) * 0.4233) < text + 60
                        for _, parts in entries)       # 沒有編號又很短的標題，會停在文字的定位點，這一層不改
            if short:
                continue
            props = s.find(W + "pPr")
            new = [c for c in (props if props is not None else ()) if c.tag not in (W + "tabs", W + "ind", W + "pPrChange")]
            new += [w("tabs", w("tab", val="left", pos=text), dots), w("ind", left=text, hanging=text - start)]
            new.sort(key=lambda c: fmt.PPR_ORDER.get(c.tag, 99))
            at = next((n for n, c in enumerate(s) if c.tag in (W + "rPr", W + "tblPr")), len(s))
            self.set_props(s, "pPr", new, at=at)
            for p, _ in entries:
                props = p.find(W + "pPr")
                self.set_props(p, "pPr", [c for c in props if c.tag not in (W + "tabs", W + "ind", W + "rPr", W + "sectPr")])
        self.files[STYLES] = dump(root, ns)

    def merge_numbering(self, styles, clean_names, source_names):
        clean = parse(self.clean[NUMBERING])[0]
        if NUMBERING not in self.files:
            self.add_part(NUMBERING, dump(w("numbering"), {}), "numbering", "numbering+xml")
        root, ns = parse(self.files[NUMBERING])
        used = {e.get(W + "val") for x in [*styles, self.target_body] for e in x.iter(W + "numId")} - {"0"}

        def levels(a, names):
            result = []
            for lvl in a.findall(W + "lvl"):
                lvl = copy.deepcopy(lvl)
                lvl.attrib.pop(W + "tplc", None)
                for s in lvl.findall(W + "pStyle"):
                    s.set(W + "val", names.get(s.get(W + "val"), ""))
                result.append(key(lvl))
            return result

        def ident(tag, attr):
            return [int(e.get(W + attr)) for e in root.findall(W + tag)]
        self.nums, abstracts, reused, taken = {}, {}, {}, set()
        for num in clean.findall(W + "num"):
            if num.get(W + "numId") not in used:
                continue
            ref = num.find(W + "abstractNumId").get(W + "val")
            if ref not in abstracts:
                a = next(e for e in clean.findall(W + "abstractNum") if e.get(W + "abstractNumId") == ref)
                same = next((e for e in root.findall(W + "abstractNum")
                             if levels(e, source_names) == levels(a, clean_names)), None)
                if same is not None:
                    abstracts[ref] = same.get(W + "abstractNumId")
                    reused[ref] = next((n.get(W + "numId") for n in root.findall(W + "num")
                                        if n.find(W + "abstractNumId").get(W + "val") == abstracts[ref]
                                        and n.find(W + "lvlOverride") is None), None)
                else:
                    a = self.mapped(a)
                    abstracts[ref] = str(max(ident("abstractNum", "abstractNumId"), default=0) + 1)
                    a.set(W + "abstractNumId", abstracts[ref])
                    for c in [c for c in a if c.tag in (W + "nsid", W + "tmpl")]:
                        a.remove(c)
                    root.insert(next((n for n, c in enumerate(root) if c.tag in (
                        W + "num", W + "numIdMacAtCleanup")), len(root)), a)
            old = num.get(W + "numId")
            if reused.get(ref) and num.find(W + "lvlOverride") is None:
                self.nums[old] = reused[ref]
                continue
            num = copy.deepcopy(num)
            num.find(W + "abstractNumId").set(W + "val", abstracts[ref])
            same = next((n for n in root.findall(W + "num") if n.get(W + "numId") not in taken
                         and list(map(key, n)) == list(map(key, num))), None)
            if same is not None:
                self.nums[old] = same.get(W + "numId")
                taken.add(self.nums[old])
                continue
            self.nums[old] = str(max(ident("num", "numId"), default=0) + 1)
            num.set(W + "numId", self.nums[old])
            taken.add(self.nums[old])
            root.insert(next((n for n, c in enumerate(root) if c.tag == W + "numIdMacAtCleanup"), len(root)), num)
        self.files[NUMBERING] = dump(root, ns)

    # ---- 封裝 ----

    def add_part(self, name, blob, kind, mime):
        """新增檔案內部的組成部分，回傳關聯代號。"""
        self.files[name] = blob
        types = self.files["[Content_Types].xml"].decode("utf-8-sig")
        rels = self.files[RELS].decode("utf-8-sig")
        rid = next(f"rIdFmt{n}" for n in range(1, 10**6) if f'"rIdFmt{n}"' not in rels)
        for key_, text, end, item in (
                ("[Content_Types].xml", types, "</Types>",
                 f'<Override PartName="/{name}" ContentType="{MIME}{mime}"/>'),
                (RELS, rels, "</Relationships>",
                 f'<Relationship Id="{rid}" Type="{REL}{kind}" Target="{name[5:]}"/>')):
            if text.count(end) != 1:
                raise ValueError("Word 檔的內部結構無法辨識，請用 Word 另存新檔後再試。")
            self.files[key_] = text.replace(end, item + end).encode("utf-8")
        return rid

    @staticmethod
    def target(files, rid):
        for e in ET.fromstring(files[RELS]):
            if e.get("Id") == rid:
                t = e.get("Target")
                return t.lstrip("/") if t.startswith("/") else "word/" + t
        raise ValueError("頁尾關聯遺失，請用 Word 另存新檔後再試。")

    # ---- 分節與頁尾 ----

    def section(self, old, k, first):
        """k 是排版結果的節次。原檔自己的分節和換頁方式都照舊，新增的分節段落自己不換頁。"""
        clean = self.sections[k]
        new = [c for c in clean if c.tag not in REFS]
        if not first:
            kind = [w("type", val="continuous")] if old is None else [copy.deepcopy(c) for c in old.findall(W + "type")]
            new = kind + [c for c in new if c.tag not in (W + "type", W + "pgNumType")]
        el = self.props("sectPr", old, new)
        owner = k
        while owner and self.footers[owner] is None:
            owner -= 1                       # 沿用前一節的頁尾
        content = self.footers[owner] or []
        ref = next((r for r in el.findall(W + "footerReference") if r.get(W + "type", "default") == "default"), None)
        if ref is not None:
            name = self.target(self.files, ref.get(R + "id"))
            if name not in self.footers_done:
                self.footers_done[name] = owner
                self.revise_footer(name, content)
            elif self.footers_done[name] != owner:
                ref.set(R + "id", self.new_footer(content))
        elif first and owner == k and content:
            ref = w("footerReference", type="default")
            ref.set(R + "id", self.new_footer(content))
            self.footers_done[self.target(self.files, ref.get(R + "id"))] = owner
            el.insert(sum(c.tag in REFS for c in el), ref)
        return el

    def footer_style(self):
        return [w("pStyle", val=self.ids.get(self.footer_id, self.footer_id))]

    def new_footer(self, content):
        n = next(n for n in range(1, 10**6) if f"word/footer{n}.xml" not in self.files)
        p = w("p", w("pPr", *self.footer_style()))
        if content:
            p.append(self.mark("ins", *copy.deepcopy(content)))
        return self.add_part(f"word/footer{n}.xml", dump(w("ftr", p), {}), "footer", "footer+xml")

    def revise_footer(self, name, content):
        root, ns = parse(self.files[name])
        unwrap(root)
        paragraphs = list(root.iter(W + "p"))
        if footer_code(paragraphs) == footer_code([w("p", *copy.deepcopy(content))]):
            for p in paragraphs:
                if any(True for _ in runs(p)):
                    self.restyle(p, self.footer_style())
                    for _, r in list(runs(p)):
                        self.format_run(r, False)
        else:
            top = [c for c in root if c.tag == W + "p"]
            if not top or root[-1] is not top[-1]:
                top.append(w("p"))
                root.append(top[-1])
            for p in paragraphs:
                self.erase(p)
            for row in root.iter(W + "tr"):
                props = row.find(W + "trPr")
                if props is None:
                    props = w("trPr")
                    row.insert(int(row.find(W + "tblPrEx") is not None), props)
                props.append(self.mark("del"))
            for p in top[:-1]:
                self.mark_paragraph(p, "del")
            self.restyle(top[-1], self.footer_style())
            if content:
                top[-1].append(self.mark("ins", *copy.deepcopy(content)))
        self.files[name] = dump(root, ns)

    # ---- 註解 ----

    def add_comments(self, notes, paragraphs):
        notes = [(paragraphs[i], text) for i, text in notes if i in paragraphs]
        if not notes:
            return
        name = next((self.target(self.files, e.get("Id")) for e in ET.fromstring(self.files[RELS])
                     if e.get("Type", "").endswith("/comments")), None)
        if name is None:
            name = "word/comments.xml"
            self.add_part(name, dump(w("comments"), {}), "comments", "comments+xml")
        root, ns = parse(self.files[name])
        no = max([int(c.get(W + "id")) for c in root], default=-1) + 1
        for p, text in notes:
            t = w("t")
            t.text = text
            root.append(w("comment", w("p", w("r", t)), id=no, author=fmt.COMMENT_AUTHOR, date=self.date, initials="檢"))
            p.insert(int(p.find(W + "pPr") is not None), w("commentRangeStart", id=no))
            p.append(w("commentRangeEnd", id=no))
            p.append(w("r", w("commentReference", id=no)))
            no += 1
        self.files[name] = dump(root, ns)

    # ---- 主流程 ----

    def apply(self, kept, notes, fixed=(), numbers=None, cover=0):
        """kept 是排版結果依序保留的原段落編號，notes 是 [(原段落編號, 註解文字)]，fixed 是保留原樣的段落編號，
        numbers 是 {原段落編號: 要保留的原編號}，cover 是開頭保留原樣的段落與表格總數。"""
        numbers = numbers or {}
        clean_styles = parse(self.clean[STYLES])[0]
        by_name = {style_name(s): s.get(W + "styleId") for s in clean_styles.findall(W + "style")}
        self.footer_id = by_name.get("footer", "Footer")
        break_id = by_name.get("分節段落", "secbreak")
        self.merge_styles()
        break_style = [w("pStyle", val=self.ids[break_id])] if break_id in self.ids else []
        target = [c for c in self.target_body if c.tag == W + "tbl" or c.tag == W + "p" and style_id(c)]
        self.sections = [s for p in target for s in p.findall(f"{W}pPr/{W}sectPr")] + [self.target_body.find(W + "sectPr")]
        self.footers = []
        for s in self.sections:
            ref = next((r for r in s.findall(W + "footerReference") if r.get(W + "type", "default") == "default"), None)
            part = parse(self.clean[self.target(self.clean, ref.get(R + "id"))])[0] if ref is not None else None
            self.footers.append(None if part is None else [r for p in part.iter(W + "p") for _, r in runs(p)])
        for el in list(self.body.iter()):               # 重新處理已排版的文件時，書籤名稱不能重複
            for c in [c for c in el if c.tag == W + "bookmarkStart" and c.get(W + "name") == fmt.BODY_END_BOOKMARK]:
                for e in [e for e in el if e.tag == W + "bookmarkEnd" and e.get(W + "id") == c.get(W + "id")]:
                    el.remove(e)
                el.remove(c)
        kept, paragraphs, items = set(kept), {}, [c for c in self.body if c.tag in (W + "p", W + "tbl")]
        numbered, n = [], 0
        for c in items:
            numbered.append(n if c.tag == W + "p" else None)
            n += c.tag == W + "p"
        k, first, at, spare = 0, True, 0, None          # spare：前面剛好有原檔的空白分節段落，可直接沿用
        for pos, (el, i) in enumerate(zip(items, numbered)):
            if i in fixed or pos < cover:
                pp = el.find(W + "pPr") if el.tag == W + "p" else None
                old = pp.find(W + "sectPr") if pp is not None else None
                if old is not None:
                    replace(pp, old, self.section(old, k, first))
                    first = False
                spare = None
                continue
            if i is not None and i not in kept:
                old = el.find(f"{W}pPr/{W}sectPr")
                last = pos == len(items) - 1
                between = 0 < pos < len(items) - 1 and self.between_tables(items, numbered, kept, pos)
                self.erase(el)
                if old is not None:
                    self.restyle(el, break_style)
                    spare = (el, k, first)
                    replace(el.find(W + "pPr"), el.find(f"{W}pPr/{W}sectPr"), self.section(old, k, first))
                    first = False
                elif last:
                    self.restyle(el, break_style)
                elif between:
                    self.restyle(el, [w("pStyle", val=self.ids["body1"])])
                else:
                    self.mark_paragraph(el, "del")
                continue
            while target[at].find(f"{W}pPr/{W}sectPr") is not None:
                clean = target[at]
                at += 1
                if spare and spare[1] == k:
                    p, _, was_first = spare
                    sect = p.find(f"{W}pPr/{W}sectPr")
                    old = sect.find(W + "sectPrChange")
                    if old is not None:                 # 還原後改用新節次的設定，避免重複標記
                        restored = ET.Element(W + "sectPr", sect.attrib)
                        restored.extend([c for c in sect if c.tag in REFS] + list(old.find(W + "sectPr")))
                        sect = restored
                    pp = p.find(W + "pPr")
                    replace(pp, pp.find(W + "sectPr"), self.section(sect, k, was_first))
                else:
                    p = w("p", w("pPr", *break_style))
                    self.mark_paragraph(p, "ins")
                    p.find(W + "pPr").append(self.section(None, k, first))
                    self.body.insert(list(self.body).index(el), p)
                self.copy_bookmark(clean, p)
                k, first, spare = k + 1, True, None
            spare = None
            clean = target[at]
            at += 1
            if clean.tag != el.tag:
                raise ValueError("段落與表格的順序和排版結果不同，未交付排版檔。")
            if el.tag == W + "tbl":
                self.table(el, clean)
                continue
            old = el.find(f"{W}pPr/{W}sectPr")
            self.paragraph(el, clean, numbers.get(i))
            self.copy_bookmark(clean, el)
            paragraphs[i] = el
            if old is not None:
                pp = el.find(W + "pPr")
                replace(pp, pp.find(W + "sectPr"), self.section(old, k, first))
                first = False
        if at != len(target) or k != len(self.sections) - 1:
            raise ValueError("段落數量和排版結果不同，未交付排版檔。")
        end = self.body.find(W + "sectPr")
        new = self.section(end, k, first)
        replace(self.body, end, new) if end is not None else self.body.append(new)
        self.align_contents()
        self.add_comments(notes, paragraphs)
        self.files[DOC] = dump(self.root, self.ns)
        for name in list(self.files):
            if name.endswith("theme/theme1.xml") or name == "word/settings.xml":
                self.files[name] = fmt.fix_theme(name, self.files[name])
        settings = self.files.get("word/settings.xml")
        if settings:
            self.files["word/settings.xml"] = re.sub(rb"<w:evenAndOddHeaders[^>]*/>", b"", settings)
        out = io.BytesIO()
        with ZipFile(out, "w", ZIP_DEFLATED) as z:
            for name, blob in self.files.items():
                z.writestr(name, blob)
        return out.getvalue()

    @staticmethod
    def between_tables(items, numbered, kept, pos):
        """兩個表格之間的最後一個空白段落要留著，否則 Word 會把兩個表格接成一個。"""
        before = next((c for c, i in zip(reversed(items[:pos]), reversed(numbered[:pos])) if i is None or i in kept), None)
        return before is not None and before.tag == items[pos + 1].tag == W + "tbl"

    def copy_bookmark(self, clean, p):
        if any(b.get(W + "name") == fmt.BODY_END_BOOKMARK for b in clean.iter(W + "bookmarkStart")):
            p.append(w("bookmarkStart", id=self.next_id, name=fmt.BODY_END_BOOKMARK))
            p.append(w("bookmarkEnd", id=self.next_id))
            self.next_id += 1


def unwrap(root):
    """頁尾的頁碼常包在內容控制項或簡易欄位裡，先拆成一般文字與欄位，才能標示修訂。"""
    for parent in list(root.iter()):
        for c in list(parent):
            if c.tag == W + "sdt":
                inner = c.find(W + "sdtContent")
                unwrap(c)
                at = list(parent).index(c)
                parent[at:at + 1] = list(inner) if inner is not None else []
            elif c.tag == W + "fldSimple":
                code = w("instrText")
                code.text = c.get(W + "instr", "")
                code.set(SPACE, "preserve")
                at = list(parent).index(c)
                parent[at:at + 1] = [w("r", w("fldChar", fldCharType="begin")), w("r", code),
                                     w("r", w("fldChar", fldCharType="separate")), *c,
                                     w("r", w("fldChar", fldCharType="end"))]


def footer_code(paragraphs):
    """頁尾的文字與欄位，不計欄位目前顯示的數字。"""
    out = []
    for p in paragraphs:
        for _, r in runs(p):
            for c in r:
                if c.tag == W + "t":
                    out.append(re.sub(r"[\d\s]", "", c.text or ""))
                elif c.tag == W + "instrText":
                    out.append("{" + " ".join((c.text or "").split("\\")[0].split()) + "}")
                elif c.tag not in (W + "rPr", W + "fldChar", W + "lastRenderedPageBreak"):
                    out.append(c.tag)
    return "".join(out)


# ---------------- 核對 ----------------

def settle(root, accept):
    """模擬 Word 的「接受所有變更」或「拒絕所有變更」。"""
    for parent in list(root.iter()):
        for c in list(parent):
            name = c.tag[len(W):] if c.tag.startswith(W) else ""
            if name in ("ins", "del") and parent.tag != W + "rPr" and len(c):
                at = list(parent).index(c)
                keep = accept == (name == "ins")
                parent[at:at + 1] = list(c) if keep else []
                for e in (c.iter() if keep and name == "del" else ()):
                    e.tag = {W + "delText": W + "t", W + "delInstrText": W + "instrText"}.get(e.tag, e.tag)
            elif name.endswith("Change"):
                parent.remove(c)
                if not accept:
                    base = parent.tag[len(W):]
                    rest = [e for e in parent if e.tag in OUTSIDE.get(base, set())]
                    old = list(c.find(parent.tag))
                    parent[:] = old + rest if base == "pPr" else rest + old
    for parent in list(root.iter()):
        for p in [c for c in parent if c.tag == W + "p"]:
            mark = p.find(f"{W}pPr/{W}rPr/{W}" + ("del" if accept else "ins"))
            if mark is not None:
                parent.remove(p)
        for c in [c for c in parent if c.tag in (W + "pPr", W + "rPr")]:
            for e in [e for e in c if e.tag in (W + "ins", W + "del")]:
                c.remove(e)
    return root


def shape(el, comments):
    """文件內容與格式的比對用摘要。修訂把一段文字拆成幾份時，摘要不變。"""
    out = []

    def walk(node, path):
        for c in node:
            if c.tag == W + "r":
                props = c.find(W + "rPr")
                look = tuple(map(key, props)) if props is not None else ()
                for x in c:
                    if x.tag == W + "commentReference" and x.get(W + "id") in comments or x.tag == W + "rPr":
                        continue
                    out.extend((path, look, ch) for ch in x.text or "") if x.tag == W + "t" else out.append((path, look, key(x)))
            elif c.tag in (W + "commentRangeStart", W + "commentRangeEnd") and c.get(W + "id") in comments:
                continue
            elif c.tag in (W + "bookmarkStart", W + "bookmarkEnd", W + "tblGridChange"):
                continue
            elif c.tag == W + "sectPr":
                out.extend((path, c.tag, key(x)) for x in c if x.tag not in REFS)
            elif c.tag in (W + "pPr", W + "rPr", W + "tblPr", W + "trPr", W + "tcPr"):
                out.append((path, c.tag))
                before = len(out)
                walk(c, path + (c.tag,))
                if len(out) == before:          # 空的格式設定等於沒有
                    out.pop()
            elif c.tag in (W + "p", W + "tbl", W + "tr", W + "tc", W + "tblGrid") or c.tag in INLINE:
                out.append((path, c.tag))
                walk(c, path + (c.tag,))
            else:
                out.append((path, key(c)))
    walk(el, ())
    return out


def looks(files, cover=0):
    """依序列出有內容的段落 [(樣式名稱, 文字)]，含表格，不含保留原樣的封面、目錄等內容。"""
    styles = ET.fromstring(files[STYLES])
    names = {s.get(W + "styleId"): style_name(s) for s in styles.findall(W + "style")}
    body = settle(ET.fromstring(files[DOC]), True).find(W + "body")
    front = [e for e in body if e.tag in (W + "p", W + "tbl")][:cover]
    for el in body.findall(W + "sdt") + front + [p for p in fixed_paragraphs(body, styles) if all(p is not e for e in front)]:
        body.remove(el)
    return [(names.get(style_id(p)), fmt.para_text(p)) for p in body.iter(W + "p") if fmt.para_text(p).strip()]


def check(source, clean, data, cover=0):
    """全部接受要等於排版結果，全部拒絕要等於原稿，否則不交付。"""
    before, target, after = map(unpack, (source, clean, data))
    if looks(after, cover) != looks(target):
        raise ValueError("接受修訂後和排版結果不同，未交付排版檔。")
    old, new = ET.fromstring(before[DOC]), ET.fromstring(after[DOC])
    known = {e.get(W + "id") for e in old.iter(W + "commentReference")}
    added = {e.get(W + "id") for e in new.iter(W + "commentReference")} - known
    a, b = blocks(settle(new, False).find(W + "body"), added), blocks(old.find(W + "body"), set())
    if a != b:
        where = [name for (name, x), (_, y) in zip(b, a) if x != y] if len(a) == len(b) else []
        raise ValueError("拒絕修訂後和原稿不同，未交付排版檔。" + (
            f"共 {len(where)} 處：" + "、".join(where[:20]) if where else "段落數量不同。"))


def blocks(body, comments):
    """[(P 段號或 T 表號, 摘要)]，核對不符時可以指出位置。"""
    result, count = [], {"p": 0, "tbl": 0}
    for el in body:
        name = el.tag.replace(W, "")
        if name in count:
            count[name] += 1
        label = {"p": "P", "tbl": "T"}.get(name)
        box = ET.Element("box")
        box.append(el)
        content = shape(box, comments)
        if content:
            result.append((f"{label}{count[name]}" if label else name, content))
    return result


def track(source, clean, kept, notes=(), fixed=(), numbers=None, cover=0):
    data = Tracker(source, clean).apply(kept, notes, set(fixed), numbers, cover)
    check(source, clean, data, cover)
    return data
