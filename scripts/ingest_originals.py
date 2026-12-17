# -*- coding: utf-8 -*-
"""将 1981–2022 年原始 PDF 归档到 archive/，并生成：

- PDF 原件（按年份/卷别分类）
- assets/pages/page-XX.jpg（逐页灰度图，供版式保真 DOCX 与 MD 使用）
- 同名 .docx（逐页版式保真，适合直接打印/阅读）
- 同名 .md（逐页图 + 自动提取的文字，便于检索）

运行：python scripts/ingest_originals.py
"""
import io
import json
import os
import re
import shutil
import sys

import pymupdf
from PIL import Image
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC_DIR = os.path.join(ROOT, "sources", "original-pdfs")
ARCHIVE = os.path.join(ROOT, "archive")

# 原文件名 -> (相对目录, 规范文件名(不含扩展名), 类型)
# 类型：combined=试题+详解合订；questions=仅试题；answers=仅答案/评分标准
MAPPING = {}


def add(year, variant, fname, stem, kind):
    MAPPING[fname] = (os.path.join(str(year), variant) if variant else str(year), stem, kind)


for y in range(1981, 2009):
    add(y, "", f"{y}年全国高中数学联赛试题及答案详解.pdf" if y >= 1983 else
        (f"{y}年二十五省、市、自治区中学生联合数学竞赛.pdf" if y in (1981, 1982) else ""),
        "真题与详解", "combined")

# 1981/1982 的正式名与 1983 起不同，单独覆盖
MAPPING.pop("1981年全国高中数学联赛试题及答案详解.pdf", None)
MAPPING.pop("1982年全国高中数学联赛试题及答案详解.pdf", None)
add(1981, "", "1981年二十五省、市、自治区中学生联合数学竞赛.pdf", "真题与详解", "combined")
add(1982, "", "1982年二十五省、市、自治区中学生联合数学竞赛.pdf", "真题与详解", "combined")

# 2009 起分 A/B 卷
for y in range(2009, 2017):
    for v in ("A", "B"):
        add(y, f"{v}卷", f"{y}年全国高中数学联赛试题及答案详解（{v}卷）.pdf", "真题与详解", "combined")
for v in ("A", "B"):
    add(2017, f"{v}卷", f"2017年全国高中数学联合竞赛试题与解答（{v}卷）.pdf", "真题与详解", "combined")

# 2018：A 卷拆分，B 卷合订
add(2018, "A卷", "2018年全国高中数学联赛一试A卷试题.pdf", "一试试题", "questions")
add(2018, "A卷", "2018年全国高中数学联赛一试A卷答案详解.pdf", "一试答案详解", "answers")
add(2018, "A卷", "2018年全国高中数学联赛加试A卷试题.pdf", "加试试题", "questions")
add(2018, "A卷", "2018年全国高中数学联赛加试A卷答案详解.pdf", "加试答案详解", "answers")
add(2018, "B卷", "2018年全国高中数学联赛一试B卷试题及答案详解.pdf", "一试试题及答案详解", "combined")

# 2019：仅答案 PDF（题目在下文重建）
for v in ("A", "B"):
    add(2019, f"{v}卷", f"2019年全国高中数学联赛{v}卷一试解答.pdf", "一试参考答案", "answers")
    add(2019, f"{v}卷", f"2019年全国高中数学联赛{v}卷加试解答.pdf", "加试参考答案", "answers")

# 2020
add(2020, "A卷", "2020年高联A卷试题及答案.pdf", "真题与详解", "combined")
add(2020, "B卷", "2020年全国高中数学联赛B卷答案及评分标准.pdf", "参考答案及评分标准", "answers")

# 2021
add(2021, "A卷", "2021年全国高中数学联赛A卷试题及解析.pdf", "真题与评分标准", "combined")
add(2021, "B卷", "2021年全国高中数学联赛B卷试题及评分标准.pdf", "真题与评分标准", "combined")
add(2021, "A1卷", "2021年全国高中数学联赛A1卷试题及评分标准.pdf", "真题与评分标准", "combined")
add(2021, "A2卷", "2021年全国高中数学联赛A2卷试题及评分标准.pdf", "真题与评分标准", "combined")
add(2021, "B1卷", "2021年全国高中数学联赛B1卷试题.pdf", "试题", "questions")

# 2022
for v in ("A", "B"):
    add(2022, f"{v}卷", f"2022年全国高中数学联赛一试{v}卷试题（含加试）.pdf", "试题", "questions")
    add(2022, f"{v}卷", f"2022年全国高中数学联赛一试{v}卷参考答案.pdf", "一试参考答案", "answers")
    add(2022, f"{v}卷", f"2022年全国高中数学联赛加试{v}卷参考答案.pdf", "加试参考答案", "answers")


def extract_text(pdf_path):
    doc = pymupdf.open(pdf_path)
    return "\n\n".join(pg.get_text().strip() for pg in doc)


def render_pages(pdf_path, assets_dir, dpi=100, quality=70):
    """输出 page-01.jpg ...，返回页数。"""
    os.makedirs(assets_dir, exist_ok=True)
    doc = pymupdf.open(pdf_path)
    n = len(doc)
    for i, pg in enumerate(doc):
        pix = pg.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
        im = Image.frombytes("L", (pix.width, pix.height), pix.samples)
        out = os.path.join(assets_dir, f"page-{i + 1:02d}.jpg")
        im.save(out, "JPEG", quality=quality, optimize=True)
    return n


def make_facsimile_docx(dest_docx, title, pages_dir, n_pages, font_cn="宋体"):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.5)
    sec.bottom_margin = Cm(0.4)
    sec.left_margin = Cm(0.5)
    sec.right_margin = Cm(0.5)
    # 默认字体
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), font_cn)
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.space_before = Pt(0)
    st.paragraph_format.line_spacing = 1.0
    for i in range(1, n_pages + 1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run()
        run.add_picture(os.path.join(pages_dir, f"page-{i:02d}.jpg"), width=Cm(19.8))
        if i < n_pages:
            run.add_break(WD_BREAK.PAGE)
    doc.core_properties.title = title
    doc.core_properties.author = "math-league-prelim-archive"
    doc.save(dest_docx)


def write_facsimile_md(dest_md, meta, pages_dir_rel, n_pages, text):
    lines = [
        "---",
        f'title: "{meta["title"]}"',
        f'year: {meta["year"]}',
        f'variant: "{meta["variant"]}"',
        f'kind: "{meta["kind"]}"',
        f'pages: {n_pages}',
        "layout: facsimile",
        "---",
        "",
        f"# {meta['title']}",
        "",
        "> 本文件为版式保真版：逐页原图与 PDF 原件一致；文末附自动提取的文字层，便于全文检索。",
        "> 公式、插图、字体与分值标注请以页面图 / PDF 原件为准。",
        "",
    ]
    for i in range(1, n_pages + 1):
        lines.append(f"![{meta['title']} 第 {i} 页]({pages_dir_rel}/page-{i:02d}.jpg)")
        lines.append("")
    if text.strip():
        lines += [
            "---",
            "",
            "## 附：PDF 文字层（自动提取，仅供检索）",
            "",
            "```text",
            text.strip(),
            "```",
            "",
        ]
    with open(dest_md, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    with open(os.path.join(SRC_DIR, "manifest.json"), encoding="utf-8") as f:
        manifest = json.load(f)
    by_name = {x["name"]: x for x in manifest}
    catalog = []
    missing = []
    for fname, (rel_dir, stem, kind) in MAPPING.items():
        if fname not in by_name:
            missing.append(fname)
            continue
        rec = by_name[fname]
        parts = rel_dir.replace(os.sep, "/").split("/")
        year = int(parts[0])
        variant = parts[1] if len(parts) > 1 else ""
        title = f"{year} 年" + (f"（{variant}）" if variant else "") + f" · {stem}"
        dest_dir = os.path.join(ARCHIVE, rel_dir)
        os.makedirs(dest_dir, exist_ok=True)
        dest_pdf = os.path.join(dest_dir, stem + ".pdf")
        src_pdf = os.path.join(SRC_DIR, fname)
        if not os.path.exists(dest_pdf):
            shutil.copyfile(src_pdf, dest_pdf)
        assets_dir = os.path.join(dest_dir, "assets", "pages-" + re.sub(r"[^\w\u4e00-\u9fff]+", "-", stem).strip("-"))
        # 重新渲染页面图（覆盖）
        n_pages = render_pages(dest_pdf, assets_dir)
        rel_assets = os.path.relpath(assets_dir, dest_dir).replace(os.sep, "/")
        meta = {"title": title, "year": year, "variant": variant, "kind": kind, "stem": stem}
        text = extract_text(dest_pdf)
        write_facsimile_md(os.path.join(dest_dir, stem + ".md"), meta, rel_assets, n_pages, text)
        make_facsimile_docx(os.path.join(dest_dir, stem + ".docx"), title, assets_dir, n_pages)
        catalog.append({
            "year": year, "variant": variant, "stem": stem, "kind": kind,
            "dir": rel_dir.replace(os.sep, "/"), "pdf": stem + ".pdf",
            "pages": n_pages, "source_file": fname,
        })
        print(f"OK {dest_dir} :: {stem} ({n_pages}p)")
    if missing:
        print("MISSING:", missing)
    with open(os.path.join(ROOT, "catalog-originals.json"), "w", encoding="utf-8") as f:
        json.dump(sorted(catalog, key=lambda x: (x["year"], x["variant"], x["stem"])), f, ensure_ascii=False, indent=1)
    print("total", len(catalog))


if __name__ == "__main__":
    main()
