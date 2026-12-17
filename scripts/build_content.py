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
    """让 Word 公式使用 Times New Roman，并避免题目/短解答块被跨页拆开。"""
    from lxml import etree

    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    NS = {"w": W}
    qn = lambda tag: "{%s}%s" % (W, tag)

    def para_text(p):
        text = "".join(t.text or "" for t in p.iter(qn("t")))
        text += "".join(t.text or "" for t in p.iter(
            "{http://schemas.openxmlformats.org/officeDocument/2006/math}t"))
        return text.strip()

    def first_bold_text(p):
        for r in p.findall("./w:r", NS):
            rpr = r.find("./w:rPr", NS)
            b = rpr.find("./w:b", NS) if rpr is not None else None
            is_bold = b is not None and b.get(qn("val")) not in ("0", "false", "off")
            txt = "".join(t.text or "" for t in r.findall("./w:t", NS)).strip()
            if is_bold:
                if txt:
                    return txt
            elif txt:
                return None
        return None

    def add_flag(p, tag):
        ppr = p.find("./w:pPr", NS)
        if ppr is None:
            ppr = etree.Element(qn("pPr"))
            p.insert(0, ppr)
        if ppr.find("./w:" + tag, NS) is not None:
            return
        preceding = {"keepNext": {"pStyle"}, "keepLines": {"pStyle", "keepNext"}}[tag]
        pos = 0
        for child in list(ppr):
            local = etree.QName(child).localname
            if local in preceding:
                pos += 1
            else:
                break
        ppr.insert(pos, etree.Element(qn(tag)))

    def apply_layout(root):
        body = root.find(qn("body"))
        if body is None:
            return
        paras = [el for el in body if el.tag == qn("p")]
        blocks = []          # [start_idx, end_idx] of question blocks
        current = None
        question_re = re.compile(r"^(\d{1,3}\s*[.．、]|[一二三四五六七八九十]+\s*、)")
        for i, p in enumerate(paras):
            style = p.find("./w:pPr/w:pStyle", NS)
            sid = (style.get(qn("val")) if style is not None else "") or ""
            if sid.lower().startswith("heading"):
                if current is not None:
                    blocks.append(current)
                    current = None
                continue
            bold = first_bold_text(p)
            if bold and question_re.match(bold):
                if current is not None:
                    blocks.append(current)
                current = [i, i]
            elif current is not None:
                current[1] = i
        if current is not None:
            blocks.append(current)

        for start, end in blocks:
            seg = paras[start:end + 1]
            chars = sum(len(para_text(p)) for p in seg)
            images = sum(1 for p in seg for _ in p.iter(qn("drawing")))
            # 短块整体保持在同一页；长解答块只让题头与下一段同页，避免产生大段空白
            if len(seg) <= 12 and chars <= 950 and images <= 2:
                for j, p in enumerate(seg):
                    add_flag(p, "keepLines")
                    if j < len(seg) - 1:
                        add_flag(p, "keepNext")
            else:
                add_flag(seg[0], "keepLines")
                if len(seg) > 1:
                    add_flag(seg[0], "keepNext")

    zin = zipfile.ZipFile(src_docx)
    zout = zipfile.ZipFile(dst_docx, "w", zipfile.ZIP_DEFLATED)
    rpr = ('<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
           'w:cs="Times New Roman"/></w:rPr>')
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "word/document.xml":
            s = data.decode("utf-8")
            s = re.sub(r"<m:r>(?!<w:rPr>)", "<m:r>" + rpr, s)
            root = etree.fromstring(s.encode("utf-8"))
            apply_layout(root)
            data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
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
    PAGEBREAK_OPENXML = ('```{=openxml}\n'
                         '<w:p><w:r><w:br w:type="page"/></w:r></w:p>\n'
                         '```')
    pandoc_md = src_md
    tmp_md = None
    if "<!-- pagebreak -->" in text:
        tmp_md = os.path.join(dst_dir, "_src_build.md")
        with open(tmp_md, "w", encoding="utf-8") as f:
            f.write(text.replace("<!-- pagebreak -->", PAGEBREAK_OPENXML))
        pandoc_md = tmp_md
    try:
        subprocess.run(
            [PANDOC, pandoc_md, "-o", raw_docx, "--reference-doc=" + REF_DOCX,
             "--resource-path=" + src_dir, "--from=markdown+tex_math_dollars+pipe_tables"],
            check=True,
        )
    finally:
        if tmp_md and os.path.exists(tmp_md):
            os.remove(tmp_md)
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
