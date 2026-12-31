"""由同一份原始檔產生各平台的安裝包，也可直接更新本機的技能資料夾。

python3 -B tools/package.py                     產生 dist/ 的兩個公開下載包
python3 -B tools/package.py --install 資料夾     只把技能檔案複製到指定資料夾並核對版本，不動 dist/

專案根目錄有 company.json 時，打包會另外產生含公司設定的 company-doc-format.skill，安裝則一併複製。
company.json 和 .skill 已列入 .gitignore，不會提交，也不會放進公開下載包。
"""
from pathlib import Path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
import argparse
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from scripts.cloud import FILES, version  # noqa: E402

COMPANY = "company.json"
# Claude 要求 ZIP 裡先有一層技能資料夾，Gemini 要求 SKILL.md 直接在最外層，內容相同
BUNDLES = {"company-doc-format.zip": "company-doc-format/",
           "company-doc-format-gemini.zip": ""}
PRIVATE = "company-doc-format.skill"


def write_zip(target, prefix, files):
    with ZipFile(target, "w") as z:
        for entry in files:
            info = ZipInfo(prefix + entry)
            info.external_attr = 0o100644 << 16
            z.writestr(info, (ROOT/entry).read_bytes(), compress_type=ZIP_DEFLATED)
    with ZipFile(target) as z:
        assert z.testzip() is None
        assert set(z.namelist()) == {prefix+k for k in files}
    print(f"{target.name}　{target.stat().st_size} bytes")


def package(directory):
    directory.mkdir(exist_ok=True, parents=True)
    for name, prefix in BUNDLES.items():
        write_zip(directory/name, prefix, FILES)
    if (ROOT/COMPANY).is_file():
        write_zip(directory/PRIVATE, "company-doc-format/", FILES + (COMPANY,))


def install(folder):
    """只新增或覆寫技能檔案。資料夾裡多出來的舊檔只列出，不刪除。"""
    files = FILES + ((COMPANY,) if (ROOT/COMPANY).is_file() else ())
    for name in files:
        target = folder/name
        target.parent.mkdir(exist_ok=True, parents=True)
        target.write_bytes((ROOT/name).read_bytes())
    got = subprocess.run([sys.executable, "-B", str(folder/"scripts"/"cloud.py"), "--version"],
                         check=True, capture_output=True, text=True).stdout.strip()
    if got != version():
        sys.exit(f"版本不一致：{got}")
    print(f"已更新 {folder}　{got}")
    known = set(FILES) | {COMPANY}
    extra = sorted(p.relative_to(folder).as_posix() for p in folder.rglob("*")
                   if p.is_file() and "__pycache__" not in p.parts and p.relative_to(folder).as_posix() not in known)
    if extra:
        print("不屬於這一版的檔案，請確認後自行刪除：\n" + "\n".join("  " + e for e in extra))


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("directory", type=Path, nargs="?", default=ROOT/"dist")
    p.add_argument("--install", type=Path, metavar="資料夾")
    args = p.parse_args()
    print("版本", version())
    install(args.install) if args.install else package(args.directory)
