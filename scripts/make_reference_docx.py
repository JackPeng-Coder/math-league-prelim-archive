# -*- coding: utf-8 -*-
"""生成 Pandoc 使用的 reference.docx（标准试卷版式）。

版式要点：
- A4 纸，上下 1.9 cm，左右 2.0 cm
- 正文：宋体 / Times New Roman，五号（10.5 pt），1.25 倍行距
- 标题：黑体，居中；一级标题（一、填空题等）：黑体小四，左对齐
- 页脚：居中页码
"""
import os
import subprocess
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "templates", "reference.docx")
PANDOC = os.environ.get("PANDOC", "pandoc")


def set_run_fonts(rpr, ascii_font, eastasia_font):
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), ascii_font)
    rfonts.set(qn("w:hAnsi"), ascii_font)
    rfonts.set(qn("w:eastAsia"), eastasia_font)
    rfonts.set(qn("w:cs"), ascii_font)


def style_font(style, ascii_font, eastasia_font, size, bold=False, color=RGBColor(0, 0, 0)):
    style.font.name = ascii_font
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = color
    rpr = style.element.get_or_add_rPr()
    set_run_fonts(rpr, ascii_font, eastasia_font)


def set_spacing(style, before=0, after=2, line=1.25, align=None, keep_next=False):
    pf = style.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    pf.first_line_indent = None
    if align is not None:
        pf.alignment = align
    if keep_next:
        pf.keep_with_next = True


def add_page_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    for node in (fld_begin, instr, fld_sep, txt, fld_end):
        run._r.append(node)
    run.font.size = Pt(9)
    run.font.name = "Times New Roman"
    run._element.get_or_add_rPr()
    set_run_fonts(run._element.rPr, "Times New Roman", "宋体")


def main():
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    tmp = os.path.join(os.path.dirname(OUT), "_reference_default.docx")
    with open(tmp, "wb") as f:
        subprocess.run([PANDOC, "--print-default-data-file", "reference.docx"], stdout=f, check=True)

    doc = Document(tmp)
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.9)
    sec.bottom_margin = Cm(1.8)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)
    sec.header_distance = Cm(0.9)
    sec.footer_distance = Cm(0.9)
    add_page_footer(sec)

    styles = doc.styles
    # 正文
    st = styles["Normal"]
    style_font(st, "Times New Roman", "宋体", 11.5)
    set_spacing(st, 0, 3, 1.35, WD_ALIGN_PARAGRAPH.JUSTIFY)

    for name in ("Body Text", "First Paragraph"):
        st = styles[name]
        style_font(st, "Times New Roman", "宋体", 11.5)
        set_spacing(st, 0, 2.5, 1.27, WD_ALIGN_PARAGRAPH.LEFT)
    for name in ("Compact", "Block Text"):
        st = styles[name]
        style_font(st, "Times New Roman", "宋体", 11.5)
        set_spacing(st, 0, 2, 1.3, WD_ALIGN_PARAGRAPH.LEFT)

    # 标题
    st = styles["Title"]
    style_font(st, "Times New Roman", "黑体", 17.5, bold=True)
    set_spacing(st, 0, 3, 1.15, WD_ALIGN_PARAGRAPH.CENTER, keep_next=True)
    # 去掉 Pandoc 默认标题下边框
    ppr = st.element.find(qn("w:pPr"))
    if ppr is not None:
        for b in ppr.findall(qn("w:pBdr")):
            ppr.remove(b)
    st = styles["Subtitle"]
    style_font(st, "Times New Roman", "宋体", 13.5, bold=True)
    set_spacing(st, 0, 4, 1.15, WD_ALIGN_PARAGRAPH.CENTER, keep_next=True)
    for name in ("Author", "Date"):
        st = styles[name]
        style_font(st, "Times New Roman", "宋体", 10.5, bold=False)
        set_spacing(st, 0, 4, 1.15, WD_ALIGN_PARAGRAPH.CENTER, keep_next=True)

    for i, size in ((1, 12.5), (2, 12), (3, 11.5)):
        st = styles[f"Heading {i}"]
        style_font(st, "Times New Roman", "黑体", size, bold=True)
        set_spacing(st, 10 if i == 1 else 7, 5, 1.2, WD_ALIGN_PARAGRAPH.LEFT, keep_next=True)
        # 去掉主题色边框/斜体
        st.font.italic = False

    for name in ("Caption", "Image Caption", "Table Caption"):
        st = styles[name]
        style_font(st, "Times New Roman", "宋体", 9.5)
        st.font.italic = False
        set_spacing(st, 1, 4, 1.1, WD_ALIGN_PARAGRAPH.CENTER)
    for name in ("Figure", "Captioned Figure"):
        st = styles[name]
        set_spacing(st, 2, 2, 1.0, WD_ALIGN_PARAGRAPH.CENTER)

    # 表格字体
    st = styles["Table"]
    style_font(st, "Times New Roman", "宋体", 10)

    doc.save(OUT)
    try:
        os.remove(tmp)
    except OSError:
        pass
    print("written", OUT)


if __name__ == "__main__":
    main()
