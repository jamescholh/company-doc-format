"""建立只含排版所需資源的上傳包，隔離文件、測試、快取及 Git 資訊。"""
from pathlib import Path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
import argparse

ROOT = Path(__file__).resolve().parents[1]
FILES = ("SKILL.md", "規範摘要.md", "sample.txt", "scripts/cloud.py",
         "scripts/basic.py", "scripts/build.py", "scripts/extract.py",
         "範本/公司文件樣式範本-第二版.docx")
BUNDLES = {"company-doc-format-gemini.zip": "",
           "company-doc-format.zip": "company-doc-format/"}


def package(directory):
    directory.mkdir(exist_ok=True, parents=True)
    assert len(FILES) <= 100 and sum((ROOT / name).stat().st_size for name in FILES) < 2*1024**2
    for name, root in BUNDLES.items():
        target = directory/name
        with ZipFile(target, "w") as z:
            for entry in FILES:
                info = ZipInfo(root + entry)
                info.external_attr = 0o100644 << 16
                z.writestr(info, (ROOT/entry).read_bytes(), compress_type=ZIP_DEFLATED)
        with ZipFile(target) as z:
            assert z.testzip() is None
            assert set(z.namelist()) == {root+k for k in FILES}
            assert z.read(root+"SKILL.md").startswith(b"---\nname: company-doc-format\n")
        print(f"{target} ({target.stat().st_size} bytes)")


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("directory", type=Path, nargs="?", default=ROOT/"dist")
    package(p.parse_args().directory)
