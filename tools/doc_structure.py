"""把 Word 檔的結構輸出成 CSV，不含任何原文，供調整排版程式使用。只讀取，不修改原檔。
用法：python -B tools/doc_structure.py "來源.docx" "輸出.csv" """
import collections, csv, re, sys, zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
HAND = [("第N單元", r"第.{1,3}單元"), ("第N章", r"第.{1,3}章"), ("第N節", r"第.{1,3}節"),
        ("壹、", r"[壹貳參叁肆伍陸柒捌玖拾]+\s*[、.．]"), ("一、", r"[一二三四五六七八九十]+\s*[、.．]"),
        ("(一)", r"[（(]\s*[一二三四五六七八九十]+\s*[)）]"), ("1.1", r"\d+[.．]\d+"), ("1.", r"\d+\s*[.．、]"),
        ("(1)", r"[（(]\s*\d+\s*[)）]"), ("a.", r"[a-zA-Z]\s*[.)）]"), ("①", r"[①-⑳]"), ("項目符號", r"[●•◆■□○▪‧·※＊*－–-]"),
        ("圖N", r"圖\s*[\d一二三四五六七八九十]"), ("表N", r"表\s*[\d一二三四五六七八九十]"),
        ("附件", r"附件"), ("附錄", r"附錄"), ("資料來源", r"(資料)?來源|註[：:]")]


def val(el, path):
    x = el.find("/".join(W + t for t in path.split("/"))) if el is not None else None
    return x.get(W + "val") if x is not None else None


def main(src, dst):
    with zipfile.ZipFile(src) as z:
        part = lambda n: ET.fromstring(z.read(n)) if n in z.namelist() else ET.Element("none")
        body, styles, numbering = part("word/document.xml").find(W + "body"), part("word/styles.xml"), part("word/numbering.xml")
    style = {s.get(W + "styleId"): s for s in styles.findall(W + "style")}
    default = next((i for i, s in style.items() if s.get(W + "default") == "1" and s.get(W + "type") == "paragraph"), None)
    levels = {(a.get(W + "abstractNumId"), v.get(W + "ilvl")): v for a in numbering.findall(W + "abstractNum") for v in a.findall(W + "lvl")}
    nums = {n.get(W + "numId"): (val(n, "abstractNumId"), {o.get(W + "ilvl"): val(o, "startOverride") for o in n.findall(W + "lvlOverride")})
            for n in numbering.findall(W + "num")}

    def chain(p):
        """段落設定，接著是樣式與它的上層樣式。"""
        yield p.find(W + "pPr")
        sid, seen = val(p, "pPr/pStyle") or default, set()
        while sid in style and sid not in seen:
            seen.add(sid)
            yield style[sid].find(W + "pPr")
            sid = val(style[sid], "basedOn")

    def first(p, get):
        return next((v for v in map(get, (x for x in chain(p) if x is not None)) if v is not None), None)

    def cm(v):
        return round(int(v) / 567, 2) if v and re.fullmatch(r"-?\d+", v) else ""

    rows, count, used, total = [], {}, set(), collections.Counter()
    pn = tn = 0
    for el in body:
        kind = el.tag.replace(W, "")
        if kind == "tbl":
            tn += 1
            trs = el.findall(W + "tr")
            rows.append([f"T{tn}", "表格", "", "", "", "", "", f"{len(trs)} 列 × {len(el.findall(W + 'tblGrid/' + W + 'gridCol'))} 欄", "", "", "", "", "",
                         "有" if el.find(".//" + W + "drawing") is not None else "",
                         "合併儲存格" if el.find(".//" + W + "vMerge") is not None or el.find(".//" + W + "gridSpan") is not None else ""])
            continue
        if kind != "p":
            if kind not in ("sectPr", "bookmarkStart", "bookmarkEnd", "proofErr"):
                rows.append(["-", kind + " " + (next((e.get(W + "val") for e in el.iter(W + "docPartGallery")), "")), *[""] * 13])
            continue
        pn += 1
        text = "".join(t.text or "" for t in el.iter(W + "t")).strip()
        sid = val(el, "pPr/pStyle") or default
        nid = first(el, lambda x: val(x, "numPr/numId"))
        lvl = first(el, lambda x: val(x, "numPr/ilvl")) or "0"
        fmt = shown = ""
        if nid and nid != "0" and nid in nums and (nums[nid][0], lvl) in levels:
            aid, over = nums[nid]
            v = levels[(aid, lvl)]
            c = count.setdefault(aid, {})
            if nid not in used:
                used.add(nid)
                c.update({k: int(s) - 1 for k, s in over.items() if s})
            c[lvl] = c.get(lvl, int(val(v, "start") or 1) - 1) + 1
            for k in [k for k in c if int(k) > int(lvl)]:
                del c[k]
            fmt, shown = f'{val(v, "numFmt")} {val(v, "lvlText")}', c[lvl]
        ind = first(el, lambda x: x.find(W + "ind"))
        ind = {k.replace(W, ""): v for k, v in ind.attrib.items()} if ind is not None else {}
        runs = [r for r in el.iter(W + "r") if any((t.text or "").strip() for t in r.findall(W + "t"))]
        bold = [r.find(f"{W}rPr/{W}b") is not None and r.find(f"{W}rPr/{W}b").get(W + "val") not in ("0", "false") for r in runs]
        size = "空白" if not text else next(n for top, n in ((10, "1-10"), (20, "11-20"), (40, "21-40"), (10**9, "41 以上")) if len(text) <= top)
        rows.append([f"P{pn}", "段落", val(style.get(sid), "name") or "", fmt, shown, lvl if fmt else "", nid if fmt else "",
                     next((n for n, r in HAND if re.match(r, text)), ""), cm(ind.get("left") or ind.get("start")),
                     cm(ind.get("firstLine")) or (-cm(ind["hanging"]) if cm(ind.get("hanging")) else ""),
                     "全部" if bold and all(bold) else "部分" if any(bold) else "", first(el, lambda x: val(x, "jc")) or "",
                     size + ("。" if text.endswith("。") else "：" if text.endswith(("：", ":")) else ""),
                     "有" if el.find(".//" + W + "drawing") is not None else "",
                     " ".join(sorted({(e.text or "").split()[0] for e in el.iter(W + "instrText") if (e.text or "").split()}))])
        if fmt:
            total[fmt + f"（第 {int(lvl) + 1} 層）"] += 1
    with open(dst, "w", newline="", encoding="utf-8-sig") as f:
        out = csv.writer(f)
        out.writerow("編號 類型 樣式 自動編號格式 目前號碼 層 編號組 手打編號樣式 左縮排cm 首行或凸排cm 粗體 對齊 字數與結尾 圖片 其他".split())
        out.writerows(rows)
    print(f"段落 {pn}、表格 {tn}、自動編號段落 {sum(total.values())}")
    for k, v in total.most_common():
        print(f"{v:5}  {k}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
