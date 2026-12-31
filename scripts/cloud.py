"""排版入口。可從終端執行，或由 Python 工作階段直接呼叫 run()。輸出帶追蹤修訂的 Word 檔與檢查報告。"""
import argparse
import hashlib
import io
import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

if __package__:
    from . import basic, build as fmt, extract, track
else:
    import basic
    import build as fmt
    import extract
    import track

VERSION = "2026-12-31"
HOME = Path(__file__).resolve().parent.parent
# 技能的全部檔案，各平台都用同一份；company.json 是公司自己的設定，不在內
FILES = ("SKILL.md", "spec-summary.md", "sample.txt", "scripts/cloud.py", "scripts/basic.py",
         "scripts/build.py", "scripts/extract.py", "scripts/track.py", "assets/style-template-v2.docx")
ROLES = {"group": "集團或單位", "title": "文件名稱", "date": "制定／修訂日期", "body": "內文",
         "unit": "單元", "chapter": "章", "section": "節", "flag": "待判斷", "att_title": "附件標題",
         **{f"h{i}": f"{i} 級標題" for i in range(1, 6)}}
NUM = "[一二三四五六七八九十百零\\d]+"
ATT = re.compile(rf"^附件\s*({NUM})(?:[\s、.．：:]|$)")
# 「附件一、二為…」「附件一 所列…」是內文提到附件，不是附件標題
ATT_MENTION = re.compile(rf"^((附件\s*)?{NUM}\s*([、及與和至到～~]|為|$)|為|係|所列|所示|所附|之)")
ATT_TITLE_CHARS = 40       # 附件標題（不含編號）超過這個字數就當內文
# 整段去掉日期和下列字詞後沒有剩下文字，才當成制定／修訂日期
DATE_WORDS = re.compile(r"制定|訂定|修訂|修正|發布|公布|更新|核定|施行|實施|生效|日期|最新|中華民國|民國|西元|"
                        rf"第\s*{NUM}\s*[次版]|[日版\s、，,；;：:／/|｜()（）.．]")
DATE_START = re.compile(r"^(中華民國|民國|西元)?\s*\d{2,4}\s*[/年.\-]")
HEADING_CHARS = 20         # 沒有編號、不超過這個字數的短句，才檢查是否像標題
CONFIRM = "需確認，"
LIMIT = 24


def version():
    """版本日期加內容核對碼。兩份技能的這一行相同，就代表檔案內容相同（不計換行格式與 company.json）。"""
    total = hashlib.sha256()
    for name in FILES:
        data = (HOME/name).read_bytes()
        if not name.endswith(".docx"):
            data = data.replace(b"\r\n", b"\n")
        total.update(name.encode() + hashlib.sha256(data).digest())
    return f"{VERSION}-{total.hexdigest()[:8]}"


def from_doc(data):
    """舊版 .doc 用本機的 LibreOffice 轉成 .docx，暫存檔用完即刪。"""
    if not fmt.soffice_available():
        raise ValueError("這個環境沒有 LibreOffice，不能轉換舊版 .doc。請用 Word 另存為 .docx。")
    with tempfile.TemporaryDirectory() as tmp:
        old = Path(tmp)/"source.doc"
        old.write_bytes(data)
        try:
            subprocess.run([fmt.find_soffice(), "--headless", "--convert-to", "docx", "--outdir", tmp, str(old)],
                           check=True, capture_output=True, timeout=180)
            return old.with_suffix(".docx").read_bytes()
        except (OSError, subprocess.SubprocessError):
            raise ValueError("舊版 .doc 轉換失敗。請用 Word 另存為 .docx。") from None


def read_source(path, data):
    """回傳 (段落清單, 用到的 Word 標記, .docx 內容)。.doc 和純文字先轉成 .docx。"""
    ext = path.suffix.lower()
    if ext == ".doc":
        data = from_doc(data)
    elif ext in (".txt", ".md"):
        text = data.decode("utf-8-sig")
        if re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", text):
            raise ValueError("輸入文字含 Word 不支援的控制字元。")
        data = basic.text_docx(text)
    elif ext != ".docx":
        raise ValueError("只接受 .docx、.doc 及 UTF-8 的 .txt、.md。")
    body, tags = basic.read_xml(data)
    if fmt.Document is None:
        ex = basic.inspect(body, tags)
    else:
        ex = extract.inspect_docx(fmt.Document(io.BytesIO(data)), io.BytesIO(data))
        ex["original_images"] = sum(1 for _ in body.iter(basic.W+"drawing"))
    ex["original_tables"] = table_text(body)
    return ex, tags, data


def doc_type(title):
    main = re.split("[－—–-]", title, maxsplit=1)[0].strip()
    if main.endswith("規範"):
        return "規範類"
    if main.endswith(("表", "單")):
        return "一般書表"
    return None


def is_date_line(text):
    return bool(fmt.DATE_RE.search(text)) and not DATE_WORDS.sub("", fmt.DATE_RE.sub("", text))


def att_number(text):
    """像附件標題時回傳附件編號，內文提到附件或不相關時回傳 None。"""
    m = ATT.match(text)
    if not m:
        return None
    rest = text[m.end():].strip()
    if len(rest) > ATT_TITLE_CHARS or rest.endswith(tuple("。；，;,！？!?")) or ATT_MENTION.match(rest):
        return None
    return fmt.cn2int(m[1])


def attachment_starts(blocks, changes):
    """找出附件真正的起點，回傳 ({段落索引: 附件編號}, {段落索引: 改當內文的原因})。
    同一編號出現多次（例如文末先列附件清單）時，取後面有內容的最後一個，其餘當內文。"""
    content = [b for b in blocks if b["kind"] == "table" or b["text"].strip() or b.get("has_image")]
    found = {}
    for b in content:
        if b["kind"] != "p" or b["guess"] == "date":
            continue
        fix = changes.get(f'P{b["i"]+1}')
        text = b["text"].strip()
        m = ATT.match(text) if fix == "att_title" else None
        no = fmt.cn2int(m[1]) if m else att_number(text)
        if fix == "att_title" or (fix is None and no):
            found[b["i"]] = (no, fix is not None)
    filled = {b["i"] for b, after in zip(content, content[1:])
              if b["kind"] == "p" and b["i"] in found and not (after["kind"] == "p" and after["i"] in found)}
    starts, rejected = {}, {}
    fixed = {no for no, by_user in found.values() if by_user and no}
    for i, (no, by_user) in found.items():
        same = [j for j, (k, user) in found.items() if k == no and not user]
        best = max([j for j in same if j in filled] or same, default=None)
        if by_user:
            starts[i] = no
        elif no in fixed or i != best:
            rejected[i] = "附件編號重複，可能是附件清單，暫作內文"
        elif not filled:
            rejected[i] = "後面沒有附件內容，可能是附件清單，暫作內文"
        else:
            starts[i] = no
    return starts, rejected


def heading_like(text, after):
    """沒有編號的短句，後面接著內文、編號或表格時，可能是標題。"""
    if (after is None or not 2 <= len(text) <= HEADING_CHARS or not re.search("[\u4e00-\u9fff]", text)
            or text.endswith(tuple("。；，、;,.！？!?…")) or re.search("[：:]", text.rstrip("：: "))
            or text.rstrip("：: ").endswith(("如下", "如次", "例如"))):
        return False
    if after["kind"] == "table":
        return True
    follow = after["text"].strip()
    return follow.endswith("。") or len(follow) > HEADING_CHARS or after["guess"] in {
        *fmt.STRUCT, "h1", "h2", "h3", "h4", "h5", "deeper", "auto-numbered?"}


def guess(b, n, after=None):
    text = b["text"].strip()
    g = b["guess"]
    if not text:
        return "body", "圖片或空白"
    if g == "date" or is_date_line(text):
        return "date", "日期候選" if n <= 4 or after is None else CONFIRM + "日期不在文件開頭或結尾"
    if g in fmt.STRUCT or g in {"h1", "h2", "h3", "h4", "h5"}:
        return g, "原樣式／自動編號" if b.get("auto_num") else "依編號，請核對層級"
    if g in ("deeper", "auto-numbered?") or b.get("auto_num"):
        return "flag", "自動編號或超過五級，請指定層級"
    if n < 3 and doc_type(text):
        return "title", "標題結尾"
    if n == 1 and len(text) <= 40:
        if text == fmt.group_name() or (after and after["kind"] == "p" and doc_type(after["text"].strip())):
            return "group", "集團名稱相符或下一行是文件名稱"
        return "group", CONFIRM + "依位置推測"
    if n == 2 and len(text) <= 60:
        return "title", CONFIRM + "依位置推測"
    marked = b.get("bold") or b.get("align") == "center" or (b.get("style") or "").lower().startswith("heading")
    if heading_like(text, after) or (marked and len(text) <= ATT_TITLE_CHARS):
        return "body", CONFIRM + "可能是未編號標題，暫作內文"
    if ATT.match(text):
        return "body", CONFIRM + "開頭提到附件，暫作內文"
    if fmt.DATE_RE.search(text) and DATE_START.match(text) and len(text) <= ATT_TITLE_CHARS:
        return "body", CONFIRM + "開頭是日期，暫作內文"
    return "body", "含粗體或置中" if marked else ""


def plan(ex, changes):
    labels = dict(paragraphs=[], tables=[], attachments=[], doc_type=None)
    rows, used = [], set()
    n, counters = 0, [0]*6
    starts, rejected = attachment_starts(ex["blocks"], changes)
    blocks = ex["blocks"]
    for at, b in enumerate(blocks):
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
        after = next((x for x in blocks[at+1:] if x["kind"] == "table" or x["text"].strip()), None)
        role, reason = guess(b, n, after)
        if i in starts:
            role = "att_title"
        elif i in rejected:
            role, reason = "body", CONFIRM + rejected[i]
        if key in changes:
            role, reason = changes[key], "已修正"
            if role not in ROLES or not text:
                raise ValueError(key + " 角色無效或該段空白。")
        used.add(key)
        if role == "title" and not labels["doc_type"]:
            labels["doc_type"] = doc_type(text)
        if role == "att_title":
            no = starts.get(i) or len(labels["attachments"]) + 1
            if no < 1 or no in [a["no"] for a in labels["attachments"]]:
                raise ValueError(key + " 附件編號有誤或重複，請檢查來源或修正段落角色。")
            labels["attachments"].append(dict(start_i=i, no=no))
            reason = ("已修正，" if key in changes else CONFIRM) + f"附件 {no} 起點，會另起一節並獨立編頁碼"
        if role in fmt.STRUCT or role == "att_title":
            counters = [0]*6
        if role.startswith("h"):
            level = int(role[1])
            counters[level] += 1
            counters[level+1:] = [0]*(5-level)
            expected = fmt.int2label(level, counters[level])
            if b.get("style") not in extract.STYLE_ROLES and (b.get("auto_num") or not text.startswith(expected)):
                reason = "需確認，自動編號預計為 " + expected
        if b.get("auto_num") and role not in fmt.STRUCT and not role.startswith("h"):
            reason = "需確認，原自動編號會消失，請指定為標題或確認只留內文"
        if role in fmt.STRUCT and b.get("style") not in extract.STYLE_ROLES:
            reason = "依單元／章／節重新編號"
        if role != "body" or (reason and text):
            rows.append([key, text[:15], ROLES[role], reason])
        labels["paragraphs"].append(dict(i=i, role=role))
    if not n and not labels["tables"]:
        raise ValueError("沒有可排版的文字或表格。")
    if not changes.keys() <= used:
        raise ValueError("有找不到的段號或表號。")
    rows.sort(key=lambda r: not needs_confirm(r))
    return labels, rows


def needs_confirm(row):
    return "需確認" in row[3] or row[2] == "待判斷"


def notes_for(ex, lb, tags, count_pages=False):
    result = []
    if fmt.Document is None:
        result.append("基本模式：表格改為等寬，編號自一開始，不新增分章換頁。")
    if "footerText" in tags:
        result.append("原頁尾有頁碼以外的文字，已用修訂換成公司頁碼。")
    if "evenAndOdd" in tags:
        result.append("奇偶頁不同的頁尾已改成相同，這項設定不能用修訂還原。")
    if ex.get("has_landscape_section"):
        result.append("橫向頁面已用修訂改成直向。")
    if lb["tables"]:
        result.append(f'{len(lb["tables"])} 個表格的標題列數由程式假設為 1 列，請核對。')
    if not lb["doc_type"]:
        result.append("文件類型未判定，略過類別用語檢查。")
    result.append("頁數由 LibreOffice 轉檔計算，並附 PDF 預覽。Word 可能差 1 頁，請核對頁碼與換頁。" if count_pages
                  else "頁數粗估，請用 Word 核對頁碼與換頁。")
    return result


def doubt_comments(blocks, rows):
    """拿不準的判定標成 Word 註解。標題編號的問題已由檢查規則另外標示，不重複。"""
    kinds = {ROLES[r] for r in ("body", "date", "group", "title", "att_title")}
    return [(int(key[1:]) - 1, f"程式判定為「{role}」，請確認：" + reason.replace(CONFIRM, ""))
            for key, _, role, reason in rows if key[0] == "P" and role in kinds and CONFIRM in reason]


def judgement(rows):
    """段落判定表，附在檢查報告後面。"""
    def escape(s):
        return re.sub(r"([\\|`*\[\]<>_!])", r"\\\1", " ".join(s.split()))
    return "\n".join(["", "## 段落判定", "",
                      "P 是原稿的段落編號（含空白段落），T 是表格編號，都從 1 起算。沒列出的段落按內文處理，空白段落刪除。", "",
                      "|編號|開頭節錄|判定|依據|", "|---|---|---|---|",
                      *("|" + "|".join(map(escape, row)) + "|" for row in rows)]) + "\n"


def check_only(ex, lb):
    """只檢查標題、日期與層級，不排版。"""
    role_map = {p["i"]: p["role"] for p in lb["paragraphs"]}
    fmt.report.clear()
    fmt.comments.clear()
    fmt.run_checks(lb["doc_type"], [(b["i"], role_map[b["i"]], b["text"]) for b in ex["blocks"]
                                    if b["kind"] == "p" and b["text"].strip()], {})
    lines = ["# 段落檢查報告", "", f"文件類型：{lb['doc_type'] or '未判定'}。只檢查標題、日期與層級，不含原檔字型、縮排與實際頁數。", ""]
    lines += [f"- {loc}：{msg}" for loc, msg in fmt.report] or ["- 無"]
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


def run(source, folder, fixes=None, check=False, estimate=False):
    """判定段落、排版，輸出帶追蹤修訂的 Word 檔與檢查報告。check=True 只輸出檢查報告。
    有 LibreOffice 和 pypdf 時實際轉檔算頁數並附 PDF 預覽，estimate=True 則一律用估算。"""
    source, folder = Path(source), Path(folder)
    if source.stat().st_size > 48*1024*1024:
        raise ValueError("檔案超過 48 MiB，請分卷處理。")
    ex, tags, data = read_source(source, source.read_bytes())
    lb, rows = plan(ex, fixes or {})
    if fmt.Document is None and lb["attachments"] and not check:
        raise ValueError("此文件含附件，獨立頁碼需要已有 python-docx 的環境。可以只檢查，或換到支援的平台。")
    count_pages = bool(fmt.Document) and not estimate and not check and fmt.can_count_pages()
    doubts = [r for r in rows if needs_confirm(r)]
    info = dict(version=version(), engine="python-docx" if fmt.Document else "標準庫＋Word 範本",
                doc_type=lb["doc_type"], paragraphs=len(lb["paragraphs"]), tables=len(lb["tables"]),
                need_confirm=len(doubts), rows=[[r[0], r[2], r[3]] for r in doubts[:LIMIT]],
                notes=[] if check else notes_for(ex, lb, tags, count_pages))
    folder.mkdir(exist_ok=True, parents=True)
    target = folder / (source.stem + "_排版.docx")
    report = folder / (target.stem + "_檢查報告.md")
    preview = folder / (target.stem + "_預覽.pdf")
    if any(p.is_symlink() or p.exists() for p in (target, report, preview)):
        raise ValueError("排版文件或報告已存在，請另選輸出資料夾。")
    if check:
        write_new(report, (check_only(ex, lb) + judgement(rows)).encode("utf-8"))
        return dict(info, docx=None, report=str(report), issues=len(fmt.report))
    with tempfile.TemporaryDirectory(dir=folder) as tmp:
        dest = str(Path(tmp)/target.name)
        system_tmp, tempfile.tempdir = tempfile.tempdir, tmp   # 轉檔的暫存 PDF 也放這裡，結束時一起刪除
        try:
            result = (fmt.generate(ex, lb, dest, estimate_only=not count_pages) if fmt.Document
                      else basic.generate(ex, lb, dest))
        finally:
            tempfile.tempdir = system_tmp
        clean = Path(dest).read_bytes()
        pdf = Path(result["pdf_preview"]).read_bytes() if result["pdf_preview"] else None
        verify(clean, ex, lb)
        output = track.track(data, clean, result.pop("kept"), fmt.comments + doubt_comments(ex["blocks"], rows))
        summary = Path(result["report"]).read_bytes() + judgement(rows).encode("utf-8")
        write_new(target, output)
        write_new(report, summary)
        if pdf:
            write_new(preview, pdf)
    return dict(info, **{k: result.get(k) for k in ("pages", "main_pages", "degraded", "issues")},
                docx=str(target), report=str(report), pdf_preview=str(preview) if pdf else None, verified=True)


def cli():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--version", action="version", version=version())
    p.add_argument("source")
    p.add_argument("folder")
    p.add_argument("--fix", action="append", default=[], metavar="P4=h2", help="指定段落或表格的判定")
    p.add_argument("--check", action="store_true", help="只檢查，不排版")
    p.add_argument("--estimate", action="store_true", help="不啟動 LibreOffice，頁數一律用估算")
    args = p.parse_args()
    fixes = {}
    for v in args.fix:
        k, sep, r = v.partition("=")
        if not sep or k in fixes:
            p.error("修正格式有誤或重複。")
        fixes[k] = r
    try:
        print(json.dumps(run(args.source, args.folder, fixes, args.check, args.estimate), ensure_ascii=False))
    except (OSError, ValueError, BadZipFile, ET.ParseError, KeyError) as e:
        sys.exit(f"未完成，請核對文件與執行環境。{e}")


if __name__ == "__main__":
    cli()
