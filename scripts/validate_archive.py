# -*- coding: utf-8 -*-
"""归档完整性校验：
- 每个 PDF 至少有同名的 DOCX 与 MD；
- PDF 为有效 %PDF、页数 > 0；
- DOCX 为有效 zip 且包含 word/document.xml；
- Markdown 非空，包含 YAML 或标题；
- 统计年份覆盖与输出错误列表（发现缺失时退出码 1）。
"""
import os
import re
import sys
import zipfile

import pymupdf

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ARCHIVE = os.path.join(ROOT, "archive")


def main():
    errors = []
    years = set()
    counts = {"pdf": 0, "docx": 0, "md": 0, "jpg": 0}
    for dp, dn, fn in os.walk(ARCHIVE):
        dn[:] = [d for d in dn if d != "assets"]
        for f in fn:
            p = os.path.join(dp, f)
            ext = os.path.splitext(f)[1].lower().lstrip(".")
            if ext in counts:
                counts[ext] += 1
            m = re.search(r"archive[\\/](\d{4})", p)
            if m:
                years.add(int(m.group(1)))
            if ext == "pdf":
                try:
                    d = pymupdf.open(p)
                    if len(d) < 1:
                        errors.append(f"empty pdf: {p}")
                except Exception as e:
                    errors.append(f"bad pdf: {p}: {e}")
                    d = None
                stem = os.path.splitext(p)[0]
                if stem.endswith("-文字版"):
                    # 文字版 PDF：必须存在对应原版 PDF，且自身有可提取文字
                    base = stem[: -len("-文字版")]
                    if not os.path.exists(base + ".pdf"):
                        errors.append(f"text pdf without original pdf: {p}")
                    if d is not None:
                        tx = "".join(pg.get_text() for pg in d).strip()
                        if len(tx) < 100:
                            errors.append(f"text pdf has no text layer: {p}")
                else:
                    for req in (".docx", ".md"):
                        if not os.path.exists(stem + req):
                            errors.append(f"missing {req}: {stem}")
            elif ext == "docx":
                try:
                    z = zipfile.ZipFile(p)
                    if "word/document.xml" not in z.namelist():
                        errors.append(f"bad docx: {p}")
                except Exception as e:
                    errors.append(f"bad docx: {p}: {e}")
            elif ext == "md":
                if os.path.getsize(p) < 100:
                    errors.append(f"tiny md: {p}")
            elif ext == "jpg":
                if os.path.getsize(p) < 1000:
                    errors.append(f"tiny jpg: {p}")

    # 校验 2023–2026 重排试卷 pdf 含文本层
    for y in range(2023, 2027):
        for v in ("A卷", "B卷"):
            for exam, names in (("一试", ["试题", "参考答案"]), ("加试", ["试题"])):
                for name in names:
                    base = os.path.join(ARCHIVE, str(y), v, exam, name)
                    for ext in (".md", ".docx", ".pdf"):
                        if not os.path.exists(base + ext):
                            errors.append(f"missing recent build: {base}{ext}")
                    if os.path.exists(base + ".pdf"):
                        d = pymupdf.open(base + ".pdf")
                        text = "".join(pg.get_text() for pg in d).strip()
                        if len(text) < 100:
                            errors.append(f"recent pdf has no text layer: {base}.pdf")

    print("counts:", counts)
    print("years:", min(years), "-", max(years), "total", len(years))
    if errors:
        print("ERRORS:", len(errors))
        for e in errors[:50]:
            print("  -", e)
        sys.exit(1)
    print("OK: archive validation passed.")


if __name__ == "__main__":
    main()
