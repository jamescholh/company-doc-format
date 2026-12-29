"""免安裝的雲端入口。可從終端執行，或由 Python 工作階段直接呼叫 run()。"""
import argparse
import hashlib
import io
import json
import re
import sys
import tempfile
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

if __package__:
    from . import basic, build as fmt, extract
else:
    import basic
    import build as fmt
    import extract

ROLES = {"group": "集團或單位", "title": "文件名稱", "date": "制定／修訂日期", "body": "內文",
         "unit": "單元", "chapter": "章", "section": "節", "flag": "待判斷", "att_title": "附件標題",
         **{f"h{i}": f"{i} 級標題" for i in range(1, 6)}}
ATT = re.compile(r"^附件\s*([一二三四五六七八九十百零\d]+)(?:[\s、.．：:]|$)")
LIMIT = 24


def read_source(path, data):
    ext = path.suffix.lower()
    if ext in (".txt", ".md"):
        text = data.decode("utf-8-sig")
        if re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", text):
            raise ValueError("輸入文字含 Word 不支援的控制字元。")
        return {"source_docx": None, "blocks": extract.text_blocks(text)}, set()
    if ext != ".docx":
        raise ValueError("雲端版接受 .docx 及 UTF-8 純文字。舊版 .doc 請另存為 .docx。")
    body, tags = basic.read_xml(data)
    if fmt.Document is None:
        ex = basic.inspect(body, tags)
        ex["original_tables"] = table_text(body)
        return ex, tags
    src = fmt.Document(io.BytesIO(data))
    ex = extract.inspect_docx(src, io.BytesIO(data))
    ex["original_tables"] = table_text(body)
    ex["original_images"] = sum(1 for _ in body.iter(basic.W+"drawing"))
    return ex, tags


def doc_type(title):
    main = re.split("[－—–-]", title, maxsplit=1)[0].strip()
    if main.endswith("規範"):
        return "規範類"
    if main.endswith(("表", "單")):
        return "一般書表"
    return None


def guess(b, n):
    text = b["text"].strip()
    g = b["guess"]
    if not text:
        return "body", "圖片或空白"
    if g == "date" or (fmt.DATE_RE.search(text) and
            re.match(r"^((制定|修訂|修正|發布|更新)(日期)?[：: ]*|中華民國|民國)?\d{2,4}\s*[/年.\-]", text)):
        return "date", "日期候選"
    if ATT.match(text):
        return "att_title", "請核對附件起點"
    if g in fmt.STRUCT or g in {"h1", "h2", "h3", "h4", "h5"}:
        return g, "原樣式／自動編號" if b.get("auto_num") else "依編號，請核對層級"
    if g in ("deeper", "auto-numbered?") or b.get("auto_num"):
        return "flag", "自動編號或超過五級，請指定層級"
    if n < 3 and doc_type(text):
        return "title", "標題結尾"
    if n == 1 and len(text) <= 40:
        return "group", "依位置推測，請確認"
    if n == 2 and len(text) <= 60:
        return "title", "依位置推測，請確認"
    if b.get("bold") or b.get("align") == "center" or (b.get("style") or "").lower().startswith("heading"):
        return "body", "可能是未編號標題"
    return "body", ""


def plan(ex, changes):
    labels = dict(paragraphs=[], tables=[], attachments=[], doc_type=None)
    rows, used = [], set()
    n, counters = 0, [0]*6
    for b in ex["blocks"]:
        if b["kind"] == "table":
            key = f'T{b["t"]+1}'
            heads = int(changes.get(key, 1))
            if not 0 <= heads <= b["rows"]:
                raise ValueError(key + " 標題列數超出範圍。")
            labels["tables"].append(dict(t=b["t"], header_rows=heads))
            rows.append([key, " / ".join(b["preview"][:2])[:40], f"標題 {heads} 列", "請確認標題列數"])
            used.add(key)
            continue
        i, text = b["i"], b["text"].strip()
        key = f"P{i+1}"
        if text:
            n += 1
        role, reason = guess(b, n)
        if key in changes:
            role, reason = changes[key], "已修正"
            if role not in ROLES or not text:
                raise ValueError(key + " 角色無效或該段空白。")
        used.add(key)
        if role == "title" and not labels["doc_type"]:
            labels["doc_type"] = doc_type(text)
        if role == "att_title":
            m = ATT.match(text)
            no = fmt.cn2int(m[1]) if m else len(labels["attachments"]) + 1
            if no < 1 or no in [a["no"] for a in labels["attachments"]]:
                raise ValueError(key + " 附件編號有誤或重複，請檢查來源或修正段落角色。")
            labels["attachments"].append(dict(start_i=i, no=no))
            reason = f"附件 {no} 起點"
        if role in fmt.STRUCT or role == "att_title":
            counters = [0]*6
        if role.startswith("h"):
            level = int(role[1])
            counters[level] += 1
            counters[level+1:] = [0]*(5-level)
            expected = fmt.int2label(level, counters[level])
            if not text.startswith(expected) or b.get("auto_num"):
                reason = "需確認，自動編號預計為 " + expected
        if b.get("auto_num") and role not in fmt.STRUCT and not role.startswith("h"):
            reason = "需確認，原自動編號會消失，請指定為標題或確認只留內文"
        if role in fmt.STRUCT:
            reason = "需確認，依單元／章／節重編"
        if role != "body" or (reason and text):
            rows.append([key, text[:15], ROLES[role], reason])
        labels["paragraphs"].append(dict(i=i, role=role))
    if not n and not labels["tables"]:
        raise ValueError("沒有可排版的文字或表格。")
    if not changes.keys() <= used:
        raise ValueError("有找不到的段號或表號。")
    rows.sort(key=lambda r: not ("需確認" in r[3] or r[2] == "待判斷"))
    return labels, rows


def notes_for(ex, lb, tags):
    result = []
    if fmt.Document is None:
        result.append("基本模式只保留文字及簡單等寬表格，取消局部格式，編號自一開始，不做分章換頁或 Word 註解。")
    if "footerReference" in tags:
        result.append("原頁尾會換成公司頁碼，請確認未含重要文字。")
    if "hyperlink" in tags:
        result.append("連結將改為文字。")
    if "commentReference" in tags:
        result.append("原註解會移除，請先確認。")
    if ex.get("has_landscape_section"):
        result.append("橫向頁面會改成直向。")
    if not lb["doc_type"]:
        result.append("文件類型未判定，略過類別用語檢查。")
    result.append("不連網、不安裝套件。頁數粗估，請用 Word 核對頁碼與換頁。")
    return result


def markdown(rows, notes, lb, token, ex):
    def escape(s):
        return re.sub(r"([\\|`*\[\]<>_!])", r"\\\1", " ".join(s.split()))
    lines = ["# 公司文件段落判定", "", f"版本 {token}　{lb['doc_type'] or '未判定類別'}",
             "", *["- " + s for s in notes], "",
             "P 表示原始段落（含空白），T 表示表格，均從 1 起算。未列段落按內文處理，空白段落會刪除。",
             "", "|編號|開頭節錄|判定|依據及待確認事項|", "|---|---|---|---|"]
    lines.extend("|" + "|".join(map(escape, row)) + "|" for row in rows)
    role_map = {p["i"]: p["role"] for p in lb["paragraphs"]}
    ordered = [(b["i"], role_map[b["i"]], b["text"]) for b in ex["blocks"]
               if b["kind"] == "p" and b["text"].strip()]
    fmt.report.clear()
    fmt.comments.clear()
    fmt.run_checks(lb["doc_type"], ordered, {})
    lines.extend(["", "## 初步檢查", "", "依上表檢查標題、日期與層級，不含原檔字型、縮排與實際頁數。", ""])
    lines.extend("- " + escape(loc + "　" + msg) for loc, msg in fmt.report)
    if not fmt.report:
        lines.append("- 以上項目未發現問題。")
    return "\n".join(lines) + "\n"


def write_new(path, data):
    if path.is_symlink() or path.exists():
        raise ValueError("同名檔案已存在，請另選輸出資料夾。")
    with path.open("xb") as f:
        f.write(data)


def table_text(body):
    return [["".join(t.text or "" for t in cell.iter(basic.W+"t"))
             for cell in table.iter(basic.W+"tc")] for table in body.findall(basic.W+"tbl")]


def verify(data, ex, lb):
    with ZipFile(io.BytesIO(data)) as z:
        if z.testzip() is not None:
            raise ValueError("Word 壓縮檔驗證未通過。")
        for key in ("word/styles.xml", "word/numbering.xml", "word/document.xml"):
            root = ET.fromstring(z.read(key))
        body = root.find(basic.W+"body")
        if body is None or len(body.findall(basic.W+"tbl")) != sum(b["kind"]=="table" for b in ex["blocks"]):
            raise ValueError("Word 主體或表格數量異常。")
        if table_text(body) != ex.get("original_tables", []):
            raise ValueError("表格內文改變，未交付排版檔。")
        if sum(1 for _ in body.iter(basic.W+"drawing")) != ex.get("original_images", 0):
            raise ValueError("圖片數量不符，未交付排版檔。")
        roles = {p["i"]: p["role"] for p in lb["paragraphs"]}
        expected = []
        for b in ex["blocks"]:
            if b["kind"] != "p":
                continue
            text = b["text"]
            role = roles[b["i"]]
            if role in fmt.STRUCT:
                text = fmt.STRUCT_RE[role].sub("", text, count=1)
            elif role.startswith("h"):
                for pat in fmt.ANY_PREFIX:
                    if pat.match(text):
                        text = pat.sub("", text, count=1)
                        break
            if text.strip():
                expected.append(text.strip())
        actual = [fmt.para_text(p).strip() for p in body.findall(basic.W+"p")]
        if expected != [t for t in actual if t]:
            raise ValueError("去除手打編號後的段落文字不一致，未交付排版檔。")


def run(source, folder, confirm=None, fixes=None, page=1):
    """未傳 confirm 只產生判定表。傳入已確認版本碼才產生文件。"""
    source, folder = Path(source), Path(folder)
    if source.stat().st_size > 48*1024*1024:
        raise ValueError("檔案超過 48 MiB，請分卷處理。")
    data = source.read_bytes()
    ex, tags = read_source(source, data)
    lb, rows = plan(ex, fixes or {})
    notes = notes_for(ex, lb, tags)
    engine = "python-docx" if fmt.Document else "標準庫＋Word 範本"
    if fmt.Document is None and lb["attachments"]:
        notes.append("此文件含附件，基本模式只產生判定表。編排獨立頁碼需要已有 python-docx 的環境。")
    stable = json.dumps([lb, engine, notes, rows], ensure_ascii=False, sort_keys=True).encode()
    token = hashlib.sha256(data + stable).hexdigest()[:16]
    if confirm is not None and confirm != token:
        raise ValueError("原檔、判定或執行模式已變更，須重新預覽及確認。")
    folder.mkdir(exist_ok=True, parents=True)
    if confirm is None:
        review = folder / f"review-{token}.md"
        content = markdown(rows, notes, lb, token, ex).encode("utf-8")
        if review.is_symlink():
            raise ValueError("請更換輸出資料夾。")
        if not review.exists() or review.read_bytes() != content:
            write_new(review, content)
        if page < 1 or page > max(1, (len(rows)+LIMIT-1)//LIMIT):
            raise ValueError("頁次超出範圍。")
        return dict(engine=engine, review=str(review), token=token, doc_type=lb["doc_type"],
                    paragraphs=len(lb["paragraphs"]), tables=len(lb["tables"]), notes=notes,
                    review_rows=len(rows), check_issues=len(fmt.report), page=page,
                    rows=[[r[0], r[2], r[3]] for r in rows[(page-1)*LIMIT:page*LIMIT]])
    target = folder / (source.stem + "_排版.docx")
    report = folder / (target.stem + "_檢查報告.md")
    if any(p.is_symlink() or p.exists() for p in (target, report)):
        raise ValueError("排版文件或報告已存在，請另選輸出資料夾。")
    with tempfile.TemporaryDirectory(dir=folder) as tmp:
        dest = str(Path(tmp)/target.name)
        result = (fmt.generate(ex, lb, dest, estimate_only=True) if fmt.Document
                  else basic.generate(ex, lb, dest))
        output = Path(dest).read_bytes()
        verify(output, ex, lb)
        summary = Path(result["report"]).read_bytes()
        write_new(target, output)
        write_new(report, summary)
    result.update(docx=str(target), report=str(report), engine=engine, verified=True)
    return result


def cli():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("source")
    p.add_argument("folder")
    p.add_argument("--confirm")
    p.add_argument("--fix", action="append", default=[], metavar="P4=h2")
    p.add_argument("--page", type=int, default=1)
    args = p.parse_args()
    fixes = {}
    for v in args.fix:
        k, sep, r = v.partition("=")
        if not sep or k in fixes:
            p.error("修正格式有誤或重複。")
        fixes[k] = r
    try:
        print(json.dumps(run(args.source, args.folder, args.confirm, fixes, args.page), ensure_ascii=False))
    except (OSError, ValueError, BadZipFile, ET.ParseError, KeyError) as e:
        sys.exit(f"未完成，請核對文件與執行環境。{e}")


if __name__ == "__main__":
    cli()
