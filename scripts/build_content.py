# -*- coding: utf-8 -*-
"""把 content/ 下的 Markdown 内容编译为 md + docx + pdf，并归档到 archive/。

目录约定：
  content/<年份>/<卷别>/<场次>/<试题|参考答案>.md
  content/<年份>/<卷别>/<场次>/assets/*

输出：
  archive/<年份>/<卷别>/<场次>/<试题|参考答案>.md / .docx / .pdf
  archive/<年份>/<卷别>/<场次>/assets/*

依赖：pandoc（可用环境变量 PANDOC 指定）、Microsoft Word（COM）、templates/reference.docx
"""
import os
import re
import shutil
import subprocess
import sys
import zipfile

import pythoncom
import win32com.client

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONTENT = os.path.join(ROOT, "content")
ARCHIVE = os.path.join(ROOT, "archive")
REF_DOCX = os.path.join(ROOT, "templates", "reference.docx")
PANDOC = os.environ.get("PANDOC", "pandoc")

WD_FORMAT_DOCX = 16
WD_EXPORT_PDF = 17


def patch_math_font(src_docx, dst_docx):
    """让 Word 公式使用 Times New Roman（贴近中文试卷排版习惯）。"""
    zin = zipfile.ZipFile(src_docx)
    zout = zipfile.ZipFile(dst_docx, "w", zipfile.ZIP_DEFLATED)
    rpr = ('<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
           'w:cs="Times New Roman"/></w:rPr>')
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "word/document.xml":
            s = data.decode("utf-8")
            s = re.sub(r"<m:r>(?!<w:rPr>)", "<m:r>" + rpr, s)
            data = s.encode("utf-8")
        zout.writestr(item, data)
    zout.close()
    zin.close()


def docx_to_pdf(docx_path, pdf_path, word_app):
    doc = word_app.Documents.Open(docx_path, False, True, False)
    try:
        doc.ExportAsFixedFormat(pdf_path, WD_EXPORT_PDF)
    finally:
        doc.Close(False)


def split_front_matter(text):
    if text.startswith("---"):
        m = re.match(r"^---\s*\n(.*?)\n---\s*\n?", text, flags=re.S)
        if m:
            return m.group(1), text[m.end():]
    return "", text


def copy_assets(src_dir, dst_dir):
    src_assets = os.path.join(src_dir, "assets")
    if os.path.isdir(src_assets):
        dst_assets = os.path.join(dst_dir, "assets")
        os.makedirs(dst_assets, exist_ok=True)
        for name in os.listdir(src_assets):
            s = os.path.join(src_assets, name)
            if os.path.isfile(s):
                shutil.copyfile(s, os.path.join(dst_assets, name))


def build_one(year, variant, exam, name, tmp_docx, word_app):
    src_dir = os.path.join(CONTENT, str(year), variant, exam)
    src_md = os.path.join(src_dir, name + ".md")
    if not os.path.exists(src_md):
        return False
    dst_dir = os.path.join(ARCHIVE, str(year), variant, exam)
    os.makedirs(dst_dir, exist_ok=True)
    text = open(src_md, encoding="utf-8").read()
    fm, body = split_front_matter(text)

    # Pandoc 需要正确的图片相对路径：在 src_dir 中运行
    raw_docx = os.path.join(dst_dir, "_raw.docx")
    subprocess.run(
        [PANDOC, src_md, "-o", raw_docx, "--reference-doc=" + REF_DOCX,
         "--resource-path=" + src_dir, "--from=markdown+tex_math_dollars+pipe_tables"],
        check=True,
    )
    final_docx = os.path.join(dst_dir, name + ".docx")
    patch_math_font(raw_docx, final_docx)
    try:
        os.remove(raw_docx)
    except OSError:
        pass

    pdf_path = os.path.join(dst_dir, name + ".pdf")
    docx_to_pdf(final_docx, pdf_path, word_app)

    copy_assets(src_dir, dst_dir)
    # 去掉旧的内容型 assets 中不再引用的文件（如旧图片）——保守起见不删除
    dst_md = os.path.join(dst_dir, name + ".md")
    if fm:
        out_text = "---\n" + fm.strip() + "\n---\n\n" + body.lstrip("\n")
    else:
        out_text = body
    with open(dst_md, "w", encoding="utf-8") as f:
        f.write(out_text)
    return True


def main():
    # 可选参数：年份 卷别 场次 名称，用于只编译一部分
    only = sys.argv[1:] if len(sys.argv) > 1 else None
    os.makedirs(os.path.join(ROOT, "templates"), exist_ok=True)
    if not os.path.exists(REF_DOCX):
        subprocess.run([sys.executable, os.path.join(ROOT, "scripts", "make_reference_docx.py")], check=True)
    pythoncom.CoInitialize()
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    tmp_docx = os.path.join(ROOT, "templates", "_tmp_pandoc.docx")
    count = 0
    try:
        for year in sorted(os.listdir(CONTENT)):
            ydir = os.path.join(CONTENT, year)
            if not os.path.isdir(ydir):
                continue
            for variant in sorted(os.listdir(ydir)):
                vdir = os.path.join(ydir, variant)
                if not os.path.isdir(vdir):
                    continue
                for exam in sorted(os.listdir(vdir)):
                    edir = os.path.join(vdir, exam)
                    if not os.path.isdir(edir):
                        continue
                    for name in ("试题", "参考答案"):
                        if only and len(only) >= 4 and [year, variant, exam, name] != only:
                            continue
                        if only and len(only) == 1 and only[0] != year:
                            continue
                        if build_one(year, variant, exam, name, tmp_docx, word):
                            print("BUILT", year, variant, exam, name)
                            count += 1
    finally:
        word.Quit()
        pythoncom.CoUninitialize()
    print("done", count)


if __name__ == "__main__":
    main()
