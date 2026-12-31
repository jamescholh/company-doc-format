"""核對試排結果，只輸出統計和段號，不含原文。
用法：python -B tools/trial_check.py "來源.docx" "成品_排版.docx"　需要 python-docx。"""
import collections, io, re, sys, zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from scripts import basic, build as fmt, cloud, track  # noqa: E402
from docx import Document  # noqa: E402

W = track.W


def load(path, settle=None):
    """圖片先換成小圖再讀。settle=True 模擬接受所有修訂，False 模擬全部拒絕。"""
    files = track.unpack(cloud.shrink(Path(path))[0])
    if settle is not None:
        for name in ("word/document.xml", "word/styles.xml"):
            root, ns = track.parse(files[name])
            files[name] = track.dump(track.settle(root, settle), ns)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, blob in files.items():
            z.writestr(name, blob)
    return files, Document(io.BytesIO(out.getvalue()))


def paragraphs(doc):
    """[(段號, 編號號碼, 文字, 樣式名稱)]，只取有文字的段落。"""
    numbers, names = fmt.source_numbers(doc), {s.style_id: s.name for s in doc.styles}
    result = []
    for i, p in enumerate(doc.element.body.iterchildren(fmt.qn("w:p"))):
        text = fmt.para_text(p).strip()
        if not text:
            continue
        style = p.find(fmt.qn("w:pPr") + "/" + fmt.qn("w:pStyle"))
        m = next((x for x in (q.match(text) for q in [*fmt.ANY_PREFIX, *fmt.STRUCT_RE.values()]) if x), None)
        number = numbers.get(p) or (fmt.cn2int(m[1]) if m else None)
        result.append((i + 1, number, text[m.end():].strip() if m and not numbers.get(p) else text,
                       names.get(style.get(fmt.qn("w:val"))) if style is not None else "內文"))
    return result


def layout(doc):
    """(標題 [(段號, 大綱階層, 文字)], 分頁 [(段號, 方式, 後面的文字)], 封面段落與表格數)。"""
    data = io.BytesIO()
    doc.save(data)
    found = basic.structure(data.getvalue())
    texts = [basic.plain(fmt.para_text(p)) for p in doc.element.body.iterchildren(fmt.qn("w:p"))]
    return ([(i + 1, level, texts[i]) for i, level in sorted((found["levels"] or {}).items())],
            [(i + 1, kind, next((t for t in texts[i:] if t), "")) for i, kind in sorted(found["breaks"].items())], found["cover"])


def compare(name, old, new):
    """依序比對，只列出原稿的段號。"""
    differ = [x[0] for x, y in zip(old, new) if x[1:] != y[1:]]
    print(f"{name}：原稿 {len(old)}，成品 {len(new)}，不同 {len(differ) + abs(len(old) - len(new))}", differ[:20] or "")


def main(src, out):
    files, after = load(out, True)
    before = load(src)[1]
    (levels, breaks, cover), (new_levels, new_breaks, new_cover) = layout(before), layout(after)
    compare("標題與層級", levels, new_levels)
    compare("分頁", breaks, new_breaks)
    print(f"封面的段落與表格：原稿 {cover}，成品 {new_cover}")
    a, b = paragraphs(before), paragraphs(after)
    print(f"有文字的段落：原稿 {len(a)}，成品 {len(b)}")
    print("文字不同的段落：", sum(x[2] != y[2] for x, y in zip(a, b)))
    number = [(x[0], x[1], y[1], y[3]) for x, y in zip(a, b) if x[1] != y[1]]
    print("編號不同的段落：", len(number))
    for kind, n in collections.Counter((("有" if x[1] else "無") + "→" + ("有" if x[2] else "無"), x[3]) for x in number).most_common(12):
        print(f"  {n:5}  編號{kind[0]}　{kind[1]}")
    print("  前 30 筆（段號, 原號碼, 新號碼, 樣式）：", number[:30])
    print("成品樣式的段落數：", dict(collections.Counter(x[3] for x in b).most_common()))
    kinds = collections.Counter()
    if "word/comments.xml" in files:
        for c in track.parse(files["word/comments.xml"])[0]:
            if c.get(W + "author") == fmt.COMMENT_AUTHOR:
                text = "".join(t.text or "" for t in c.iter(W + "t"))
                kinds[re.sub(r"「[^」]*」|\d+", "…", text)] += 1
    print("註解種類與數量：")
    for text, n in kinds.most_common():
        print(f"  {n:5}  {text}")
    with zipfile.ZipFile(src) as x, zipfile.ZipFile(out) as y:
        pictures = [i for i in x.infolist() if i.filename.startswith("word/media/")]
        same = sum(i.filename in y.NameToInfo and y.getinfo(i.filename).CRC == i.CRC for i in pictures)
    print(f"圖片：{len(pictures)} 個，和原檔相同 {same} 個")
    tables = [len(d.element.body.findall(fmt.qn("w:tbl"))) for d in (before, after)]
    print(f"表格：原稿 {tables[0]}，成品 {tables[1]}")


if __name__ == "__main__":
    main(*sys.argv[1:3])
