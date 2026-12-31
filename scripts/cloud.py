"""排版入口。可從終端執行，或由 Python 工作階段直接呼叫 run()。輸出帶追蹤修訂的 Word 檔與檢查報告。"""
import argparse
import hashlib
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZipInfo, BadZipFile, ZIP_DEFLATED, ZIP_STORED

if __package__:
    from . import basic, build as fmt, extract, track
else:
    import basic
    import build as fmt
    import extract
    import track

VERSION = "2026-12-31f"
HOME = Path(__file__).resolve().parent.parent
# 技能的全部檔案，各平台都用同一份；company.json 是公司自己的設定，不在內
FILES = ("SKILL.md", "spec-summary.md", "sample.txt", "scripts/cloud.py", "scripts/basic.py",
         "scripts/build.py", "scripts/extract.py", "scripts/track.py", "assets/style-template-v2.docx")
ROLES = {"group": "集團或單位", "title": "文件名稱", "date": "制定／修訂日期", "body": "內文",
         "unit": "單元", "chapter": "章", "section": "節", "flag": "待判斷", "att_title": "附件標題",
         **{f"h{i}": f"{i} 級標題" for i in range(1, 6)}, **{f"l{i}": f"{i} 級清單" for i in range(1, 6)}}
NUM = "[一二三四五六七八九十百零\\d]+"
ATT = re.compile(rf"^附件\s*({NUM})(?:[\s、.．：:]|$)")
# 「附件一、二為…」「附件一 所列…」是內文提到附件，不是附件標題
ATT_MENTION = re.compile(rf"^((附件\s*)?{NUM}\s*([、及與和至到～~]|為|$)|為|係|所列|所示|所附|之)")
ATT_TITLE_CHARS = 40       # 附件標題（不含編號）超過這個字數就當內文
# 整段去掉日期和下列字詞後沒有剩下文字，才當成制定／修訂日期
DATE_WORDS = re.compile(r"制定|訂定|修訂|修正|發布|公布|更新|核定|施行|實施|生效|日期|最新|中華民國|民國|西元|"
                        rf"第\s*{NUM}\s*[次版]|[日版\s、，,；;：:／/|｜()（）.．]")
DATE_START = re.compile(r"^(中華民國|民國|西元)?\s*\d{2,4}\s*[/年.\-]")
CAPTION = re.compile(r"^(附?圖|附?表|照片|相片)\s*[\d一二三四五六七八九十]")
HEADING_CHARS = 20         # 沒有編號、不超過這個字數的短句，才檢查是否像標題
CONFIRM = "需確認，"
LIMIT = 24
MAX_FILE_MB = 1024         # 來源檔上限
MAX_PICTURES_MB = 48       # 圖片總量超過時，排版期間先用小圖代替，最後再放回原圖
PIXEL = bytes.fromhex("89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
                      "0000000d49444154789c6360000002000001e221bc330000000049454e44ae426082")


def version():
    """版本日期加內容核對碼。兩份技能的這一行相同，就代表檔案內容相同（不計換行格式與 company.json）。"""
    total = hashlib.sha256()
    for name in FILES:
        data = (HOME/name).read_bytes()
        if not name.endswith(".docx"):
            data = data.replace(b"\r\n", b"\n")
        if name == "SKILL.md":           # 有的平台儲存時會改動名稱與說明的引號
            data = re.sub(rb'(?m)^(name|description): "(.*)"$', rb"\1: \2", data)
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


def shrink(source):
    """讀取 .docx。圖片總量太大時先換成小圖，省記憶體和時間。回傳 (內容, 被換掉的圖片檔名)。"""
    with ZipFile(source) as z:
        pictures = {i.filename: i.file_size for i in z.infolist() if i.filename.startswith("word/media/")}
        if sum(pictures.values()) <= MAX_PICTURES_MB*1024*1024:
            return (source.read_bytes() if isinstance(source, Path) else source.getvalue()), ()
        out = io.BytesIO()
        with ZipFile(out, "w", ZIP_DEFLATED) as small:
            for i in z.infolist():
                if not i.is_dir():
                    small.writestr(i.filename, PIXEL if i.filename in pictures else z.read(i))
    return out.getvalue(), tuple(pictures)


def write_docx(target, data, source, pictures):
    """寫出成品。圖片換過時，從原檔逐一放回並核對。"""
    if not pictures:
        return write_new(target, data)
    if target.is_symlink() or target.exists():
        raise ValueError("同名檔案已存在，請另選輸出資料夾。")
    names = set(pictures)
    with ZipFile(source) as old, ZipFile(io.BytesIO(data)) as new, ZipFile(target, "x", ZIP_DEFLATED) as out:
        for i in new.infolist():
            if i.filename not in names:
                out.writestr(i.filename, new.read(i))
                continue
            info = ZipInfo(i.filename)
            info.compress_type = ZIP_STORED if re.search(r"\.(png|jpe?g|gif)$", i.filename, re.I) else ZIP_DEFLATED
            info.file_size = old.getinfo(i.filename).file_size
            with old.open(i.filename) as a, out.open(info, "w") as b:
                shutil.copyfileobj(a, b, 1024*1024)
    with ZipFile(source) as old, ZipFile(target) as out:
        same = all(old.getinfo(n).CRC == out.getinfo(n).CRC for n in names)
    if not same:
        target.unlink()
        raise ValueError("圖片放回後和原檔不同，未交付排版檔。")


def read_source(path):
    """回傳 (段落清單, 用到的 Word 標記, .docx 內容, 原 .docx, 被換掉的圖片)。.doc 和純文字先轉成 .docx。"""
    ext, original = path.suffix.lower(), path
    if ext == ".doc":
        original = io.BytesIO(from_doc(path.read_bytes()))
    elif ext in (".txt", ".md"):
        text = path.read_bytes().decode("utf-8-sig")
        if re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", text):
            raise ValueError("輸入文字含 Word 不支援的控制字元。")
        original = io.BytesIO(basic.text_docx(text))
    elif ext != ".docx":
        raise ValueError("只接受 .docx、.doc 及 UTF-8 的 .txt、.md。")
    data, pictures = shrink(original)
    body, tags = basic.read_xml(data)
    if fmt.Document is None:
        ex = basic.inspect(body, tags)
    else:
        doc = fmt.Document(io.BytesIO(data))
        ex = extract.inspect_docx(doc, io.BytesIO(data), fmt.source_numbers(doc))
        ex["original_images"] = sum(1 for _ in body.iter(basic.W+"drawing"))
    with ZipFile(io.BytesIO(data)) as z:
        styles = ET.fromstring(z.read("word/styles.xml")) if "word/styles.xml" in z.namelist() else ET.Element("none")
    paragraphs = {id(p): i for i, p in enumerate(body.findall(basic.W+"p"))}
    fixed = basic.fixed_paragraphs(body, styles)
    ex.update(basic.structure(data))
    front = [e for e in body if e.tag in (basic.W+"p", basic.W+"tbl")][:ex["cover"]]      # 封面保留原樣
    ex["cover_tables"] = sum(e.tag == basic.W+"tbl" for e in front)
    fixed = fixed + [e for e in front if e.tag == basic.W+"p" and all(e is not p for p in fixed)]
    ex["fixed"] = sorted(paragraphs[id(p)] for p in fixed)
    ex["original_images"] = ex.get("original_images", 0) - sum(
        1 for e in [*fixed, *(e for e in front if e.tag == basic.W+"tbl")] for _ in e.iter(basic.W+"drawing"))
    ex["original_tables"] = table_text(body)[ex["cover_tables"]:]
    return ex, tags, data, original, pictures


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
    # 前後都沒有緊鄰其他附件的才算有內容。連著好幾行附件是清單，除非最後一行的編號在前面出現過
    order = [b["i"] if b["kind"] == "p" and b["i"] in found else None for b in content]
    filled, numbers = set(), []
    for before, i, after in zip([None] + order, order, order[1:] + [None]):
        if i is not None:
            if after is None and i != order[-1] and (before is None or found[i][0] in numbers):
                filled.add(i)
            numbers.append(found[i][0])
    starts, rejected = {}, {}
    fixed = {no for no, by_user in found.values() if by_user and no}
    for i, (no, by_user) in found.items():
        same = [j for j, (k, user) in found.items() if k == no and not user]
        best = max([j for j in same if j in filled] or same, default=None)
        if by_user:
            starts[i] = no
        elif no in fixed or i != best:
            rejected[i] = "附件編號重複，可能是附件清單，暫作內文"
        elif i not in filled:
            rejected[i] = "後面沒有附件內容，可能是附件清單，暫作內文"
        else:
            starts[i] = no
    return starts, rejected


def heading_like(text, after):
    """沒有編號的短句，後面接著內文、編號或表格時，可能是標題。"""
    if (after is None or CAPTION.match(text) or not 2 <= len(text) <= HEADING_CHARS or not re.search("[\u4e00-\u9fff]", text)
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
        return g, "依原樣式或自動編號" if b.get("auto_num") else "依編號，請核對層級"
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


def by_source(b, role, reason, level, depth):
    """原稿有自己的階層時，標題和層級照原稿。回傳 (判定, 說明, 是不是沒有編號的標題)。
    level 是這一段在原稿的大綱階層，不是標題時為 None；depth 是單元、章、節佔用的層數。"""
    numbered = role in fmt.STRUCT or role in {"h1", "h2", "h3", "h4", "h5"}
    if role == "att_title":
        return role, reason, False
    if level is not None:
        if numbered and not b.get("unnumbered"):
            return role, "原稿的標題", False
        return f"h{min(max(level + 1 - depth, 1), 5)}", "原稿的標題，沒有規範的編號，照原稿不加", True
    if role in fmt.STRUCT:
        return "body", "原稿不是標題，當內文", False
    if numbered:
        known = b.get("style") in extract.STYLE_ROLES or fmt.Document is None and b.get("auto_num")
        if b.get("unnumbered"):
            return "body", "", False
        return (role, "照原設定不列入目錄", False) if known else ("l" + role[1], "原稿不是標題，當內文清單", False)
    return role, "" if role == "body" and CONFIRM in reason else reason, False


def plan(ex, changes):
    labels = dict(paragraphs=[], tables=[], attachments=[], doc_type=None)
    rows, used = [], set()
    levels = ex.get("levels")
    n, numbering = 3 if ex.get("cover") else 0, fmt.Numbering()      # 有封面時，內文第一行不是文件名稱
    by_user = {}
    labels.update(numbers={}, unnumbered=[])
    fixed = set(ex.get("fixed", ()))
    labels["paragraphs"].extend(dict(i=i, role="keep") for i in sorted(fixed))
    blocks = [b for b in ex["blocks"] if (b["t"] >= ex.get("cover_tables", 0) if b["kind"] == "table" else b["i"] not in fixed)]
    starts, rejected = attachment_starts(blocks, changes)
    depth = len({b["guess"] for b in blocks if b["kind"] == "p" and b["guess"] in fmt.STRUCT and b["i"] in (levels or ())})
    for at, b in enumerate(blocks):
        if b["kind"] == "table":
            key = f'T{b["t"]+1}'
            given = ex.get("heads", {}).get(b["t"])
            heads = int(changes.get(key, 1 if given is None else given))
            if not 0 <= heads <= b["rows"]:
                raise ValueError(key + " 標題列數超出範圍。")
            labels["tables"].append(dict(t=b["t"], header_rows=heads))
            rows.append([key, " / ".join(b["preview"][:2])[:40], f"標題 {heads} 列", "已修正" if key in changes else "請確認標題列數" if given is None
                         else "照原稿的標題列" if given else "第一列是圖片，不設標題列"])
            used.add(key)
            continue
        i, text = b["i"], b["text"].strip()
        key = f"P{i+1}"
        if text:
            n += 1
        after = next((x for x in blocks[at+1:] if x["kind"] == "table" or x["text"].strip()), None)
        role, reason = guess(b, n, after)
        if i in starts and levels is not None and ex["contents"] and i not in levels and i not in ex["tops"] and key not in changes:
            role, reason = "body", CONFIRM + "目錄沒有這個附件，也不是從新的一頁開始，暫作內文"
        elif i in starts:
            role = "att_title"
        elif i in rejected:
            role, reason = "body", CONFIRM + rejected[i]
        bare = bool(b.get("unnumbered"))
        if levels is not None and text and key not in changes:
            role, reason, bare = by_source(b, role, reason, levels.get(i), depth)
        if key in changes:
            role, reason, bare = changes[key], "已修正", False
            if role not in ROLES or not text:
                raise ValueError(key + " 角色無效或該段空白。")
            by_user[i] = role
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
            numbering.reset()
        if role.startswith("h") and bare:
            labels["unnumbered"].append(i)
            reason = reason if levels is not None else "原稿沒有編號，照原稿不加"
            if b.get("auto_num") and b.get("auto_ref"):
                labels["numbers"][i] = b["auto_ref"]
        elif role.startswith("h"):
            level = int(role[1])
            m = fmt.PREFIX[level].match(text)
            original = fmt.cn2int(m[1]) if m else b.get("auto_no")
            number, broken = numbering.next(level, original)
            expected = fmt.int2label(level, number)
            known = b.get("style") in extract.STYLE_ROLES        # 已經套過規範樣式
            if b.get("auto_num") and not m:
                changed = not known if original is None else original != number or not known and b["auto_level"] != role
            else:
                changed = not known and (m is None or original != number)
            if changed:
                reason = "需確認，編號改變，預計為 " + expected
            elif broken:
                reason = "需確認，編號不連續，照原稿保留"
        if b.get("auto_num") and role not in fmt.STRUCT and not role.startswith("h") and role not in fmt.ITEMS:
            if key not in changes and b.get("auto_ref") and role in ("flag", "body"):
                labels["numbers"][i] = b["auto_ref"]
                reason = "需確認，對不上規範的五級，原編號或項目符號保留"
            else:
                reason = "需確認，原自動編號會消失"
        if role in fmt.STRUCT and b.get("style") not in extract.STYLE_ROLES:
            reason = "依單元／章／節重新編號"
        if role != "body" or (reason and text):
            rows.append([key, text[:15], ROLES[role], reason])
        labels["paragraphs"].append(dict(i=i, role=role))
    if levels is not None:                    # 使用者指定的判定優先於原稿的階層
        base = fmt.outline_of(p["role"] for p in labels["paragraphs"])
        for i, role in by_user.items():
            levels.pop(i, None)
            if role in base:
                levels[i] = base[role]
    if not n and not labels["tables"]:
        raise ValueError("沒有可排版的文字或表格。")
    if not changes.keys() <= used:
        raise ValueError("有找不到的段號或表號。")
    rows.sort(key=lambda r: not needs_confirm(r))
    return labels, rows


def needs_confirm(row):
    return "需確認" in row[3] or row[2] == "待判斷"


def notes_for(ex, lb, tags, count_pages=False, pictures=()):
    result = []
    if fmt.Document is None:
        result.append("基本模式：表格改為等寬，編號依序遞增，不新增分章換頁。")
    levels = ex.get("levels")
    if levels is not None:
        items = sum(p["role"] in fmt.ITEMS for p in lb["paragraphs"])
        result.append(("標題與層級照原稿的目錄" if ex["contents"] else "標題與層級照原稿的大綱階層") + f"，共 {len(levels)} 個標題。"
                      + (f"另有 {items} 段有編號但不是標題，當內文清單，不列入目錄。" if items else ""))
    if ex.get("stale"):
        result.append(f'原稿的目錄還沒更新，少了 {len(ex["stale"])} 個標題（{"、".join(f"P{i+1}" for i in ex["stale"][:12])}），更新目錄後會補上。')
    if ex.get("renamed"):
        result.append(f'原稿的目錄還是舊的標題文字：{"、".join(f"P{i+1}" for i in ex["renamed"][:12])}，更新目錄後會改正。')
    if ex.get("missing"):
        result.append(f'原稿的目錄有 {ex["missing"]} 條在內文找不到對應的標題。')
    if ex.get("cover"):
        result.append("封面保留原樣。")
    if "keptBlock" in tags or ex["contents"] or set(ex.get("fixed", ())) - set(range(ex.get("cover", 0))):
        result.append("目錄的文字和頁碼保留原樣，只對齊編號。接受所有修訂後，請在 Word 的目錄上按右鍵，選「更新功能變數」→「更新整個目錄」。")
    if "tocWithoutOutline" in tags:
        result.append("這份目錄沒有設定讀取大綱階層，更新後可能抓不到標題，請刪除後重新插入「自動目錄」。")
    if "headerText" in tags:
        result.append("原頁首保留，沒有排版。")
    if "footerText" in tags:
        result.append("原頁尾有頁碼以外的文字，已用修訂換成公司頁碼。")
    if "evenAndOdd" in tags:
        result.append("奇偶頁不同的頁尾已改成相同，這項設定不能用修訂還原。")
    if ex.get("has_landscape_section"):
        result.append("橫向頁面已用修訂改成直向。")
    if lb["unnumbered"]:
        result.append(f'{len(lb["unnumbered"])} 個標題在原稿沒有編號，照原稿不加。')
    guessed = [f'T{t["t"]+1}' for t in lb["tables"] if t["t"] not in ex.get("heads", {})]
    if guessed:
        result.append(f'{len(guessed)} 個表格的標題列數由程式假設為 1 列，請核對。')
    if not lb["doc_type"]:
        result.append("文件類型未判定，略過類別用語檢查。")
    if pictures:
        result.append("圖片很多，頁數以外框大小計算，不附 PDF 預覽。成品裡的圖片和原檔相同。")
    result.append(("頁數由 LibreOffice 轉檔計算" + ("。" if pictures else "，並附 PDF 預覽。") + "Word 可能差 1 頁，請核對頁碼與換頁。") if count_pages
                  else "頁數粗估，請用 Word 核對頁碼與換頁。")
    return result


def reasons(rows):
    """各種待確認原因的段落數，由多到少。文件很長時不用逐筆看。"""
    count = {}
    for r in rows:
        name = re.sub(r"，預計為.*|附件 \d+ ", "", r[3].replace(CONFIRM, "")) or r[2]
        count[name] = count.get(name, 0) + 1
    return dict(sorted(count.items(), key=lambda x: -x[1]))


def doubt_comments(blocks, rows):
    """拿不準的判定標成 Word 註解。標題編號的問題已由檢查規則另外標示，不重複。"""
    kinds = {ROLES[r] for r in ("body", "date", "group", "title", "att_title")}
    if fmt.Document is None:
        kinds |= {ROLES[f"h{n}"] for n in fmt.LEVELS}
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
                                    if b["kind"] == "p" and b["text"].strip() and role_map[b["i"]] != "keep"], {}, ex)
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
        if body is None or len(body.findall(basic.W+"tbl")) != sum(b["kind"]=="table" for b in ex["blocks"]) - ex.get("cover_tables", 0):
            raise ValueError("Word 主體或表格數量異常。")
        if table_text(body) != ex.get("original_tables", []):
            raise ValueError("表格內文改變，未交付排版檔。")
        if sum(1 for _ in body.iter(basic.W+"drawing")) != ex.get("original_images", 0):
            raise ValueError("圖片數量不符，未交付排版檔。")
        roles = {p["i"]: p["role"] for p in lb["paragraphs"]}
        expected = []
        for b in ex["blocks"]:
            if b["kind"] != "p" or roles[b["i"]] == "keep":
                continue
            text = b["text"]
            role = roles[b["i"]]
            if role in fmt.STRUCT:
                text = fmt.STRUCT_RE[role].sub("", text, count=1)
            elif (role.startswith("h") or role in fmt.ITEMS and fmt.Document) and b["i"] not in lb["unnumbered"]:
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
    if source.stat().st_size > MAX_FILE_MB*1024*1024:
        raise ValueError(f"檔案超過 {MAX_FILE_MB} MB，請分卷處理。")
    ex, tags, data, original, pictures = read_source(source)
    lb, rows = plan(ex, fixes or {})
    if fmt.Document is None and lb["attachments"] and not check:
        raise ValueError("此文件含附件，獨立頁碼需要已有 python-docx 的環境。可以只檢查，或換到支援的平台。")
    count_pages = bool(fmt.Document) and not estimate and not check and fmt.can_count_pages()
    doubts = [r for r in rows if needs_confirm(r)]
    info = dict(version=version(), engine="python-docx" if fmt.Document else "標準庫＋Word 範本",
                doc_type=lb["doc_type"], paragraphs=len(lb["paragraphs"]), tables=len(lb["tables"]),
                need_confirm=len(doubts), reasons=reasons(doubts), rows=[[r[0], r[2], r[3]] for r in doubts[:LIMIT]],
                notes=[] if check else notes_for(ex, lb, tags, count_pages, pictures))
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
        pdf = Path(result["pdf_preview"]).read_bytes() if result["pdf_preview"] and not pictures else None
        verify(clean, ex, lb)
        output = track.track(data, clean, result.pop("kept"), fmt.comments + doubt_comments(ex["blocks"], rows), ex["fixed"], lb["numbers"], ex["cover"])
        summary = Path(result["report"]).read_bytes() + judgement(rows).encode("utf-8")
        write_docx(target, output, original, pictures)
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
