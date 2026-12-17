# -*- coding: utf-8 -*-
"""把归档中的原版 PDF 转换为“文字版” Markdown / DOCX。

- 对 1981–2022 年原版 PDF（含合订本、答案册）逐页读取 PDF 文字层；
- 对没有可用文字层的页面（扫描页）调用 RapidOCR（中文印刷体 OCR）；
- 生成纯文字 Markdown 与可编辑 DOCX（不再使用整页图片）；
- 保留原版 PDF 作为高清原卷对照；2023–2026 年由 content/ 编译的清晰文字版不在此覆盖。

运行：python scripts/build_text_archive.py [--limit N] [--only 关键字]
"""
import argparse
import io
import os
import re
import subprocess
import sys
import time

import pymupdf

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ARCHIVE = os.path.join(ROOT, "archive")
CONTENT = os.path.join(ROOT, "content")
PANDOC = os.environ.get("PANDOC", "pandoc")
REF_DOCX = os.path.join(ROOT, "templates", "reference.docx")

# 这些文件文字层缺失或严重损坏，整份使用 OCR
FORCE_OCR_PATTERNS = [
    r"2010[/\\]A卷",
]
CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def is_ocr_forced(name):
    return any(re.search(p, name) for p in FORCE_OCR_PATTERNS)


def has_content_build(rel_pdf):
    """2023–2026 由 content/ 构建的清晰文字版（加试参考答案除外）。"""
    parts = rel_pdf.replace("\\", "/").split("/")
    if len(parts) < 4:
        return False
    year, variant, exam = parts[0], parts[1], parts[2]
    stem = os.path.splitext(parts[3])[0]
    if stem == "参考答案" and exam == "加试":
        return False
    return os.path.exists(os.path.join(CONTENT, year, variant, exam, stem + ".md"))


_ocr_engine = None


def get_ocr():
    global _ocr_engine
    if _ocr_engine is None:
        from rapidocr_onnxruntime import RapidOCR
        _ocr_engine = RapidOCR()
    return _ocr_engine


def ocr_page(page):
    import numpy as np
    pix = page.get_pixmap(dpi=90, colorspace=pymupdf.csRGB)
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
    res, _ = get_ocr()(arr)
    if not res:
        return ""
    # RapidOCR 按阅读顺序返回整行；使用其行框中心做稳定排序（同一行不再拆散）
    items = []
    for box, text, score in res:
        ys = [float(pt[1]) for pt in box]
        xs = [float(pt[0]) for pt in box]
        items.append(((min(ys) + max(ys)) / 2, (min(xs) + max(xs)) / 2, max(ys) - min(ys), text))
    # 先按 y 粗分行，再在行内按 x 排序
    items.sort(key=lambda t: t[0])
    rows = []
    for yc, xc, h, text in items:
        if rows and abs(yc - rows[-1][0]) <= max(18.0, 0.55 * max(h, rows[-1][1])):
            rows[-1][2].append((xc, text))
        else:
            rows.append([yc, h, [(xc, text)]])
    return "\n".join(" ".join(t for _, t in sorted(row[2], key=lambda z: z[0])) for row in rows)


def clean_lines(text):
    out = []
    for raw in text.splitlines():
        line = raw.replace("\u3000", " ").replace("\xa0", " ")
        # 去掉控制字符、私用区字符、替换符
        line = "".join(ch for ch in line if ch == "\t" or ord(ch) >= 32)
        line = re.sub(r"[\ue000-\uf8ff\ufffd]", "", line)
        line = re.sub(r"[ \t]{2,}", " ", line).strip(" \t")
        if not line:
            continue
        # 网站、水印广告等噪声行（保留题号与页码）
        if re.fullmatch(r"[-—–\s]*第\s*\d{1,3}\s*页(?:\s*/\s*共\s*\d+\s*页)?[-—–\s]*", line):
            continue
        if re.search(r"(学科网|zxxk|zixue|zizzs|自主选拔|质心教育|微信公众号|微信客服|客服热线|咨询热线|专注.*人才培养|官方网站[:：]|http[s]?://|www\.)", line, re.I):
            continue
        if re.fullmatch(r"[\[【]?来源[:：].*", line):
            continue
        line = re.sub(r"\s+", " ", line)
        out.append(line)
    return out


def md_escape_line(line):
    """避免正文被 Markdown 误解析，同时保留原文字符。"""
    s = line
    s = s.replace("\\", "\\\\") if "\\" in s and False else s  # 保留原始反斜杠
    s = s.replace("`", "\\`")
    s = re.sub(r"([*_])", r"\\\1", s)
    s = s.replace("<", "&lt;").replace(">", "&gt;")
    s = re.sub(r"^(\s*)([#+\-])", r"\1\\\2", s)
    s = re.sub(r"^(\s*)(\d+)\.(\s)", r"\1\2\\.\3", s)
    return s


def extract_pdf_text(pdf_path, force_ocr=False, log=None):
    """返回 [(page_no, [lines...], source)]。"""
    doc = pymupdf.open(pdf_path)
    force = force_ocr or is_ocr_forced(pdf_path)
    pages = []
    for i, page in enumerate(doc, 1):
        tx = page.get_text("text")
        cjk = len(CJK_RE.findall(tx))
        txt_lines = clean_lines(tx)
        use_text = (not force) and (cjk >= 8 or (len(tx.strip()) >= 140 and cjk >= 3))
        if use_text:
            lines = txt_lines
            src = "text"
        else:
            try:
                lines = clean_lines(ocr_page(page))
                src = "ocr"
            except Exception as e:
                lines = clean_lines(tx)
                src = f"text-fallback({e.__class__.__name__})"
        if not lines:
            lines = ["（本页无可识别文字）"]
        pages.append((i, lines, src))
        if log:
            log(f"    p{i}/{len(doc)} {src} lines={len(lines)}")
    return pages


def build_md(title, meta_lines, pages):
    out = ["---", f'title: "{title}"']
    out += meta_lines
    out += ["text_source: \"PDF 文字层 + RapidOCR（扫描页）\"", "---", "", f"# {title}", "",
            "> 本文件为**文字版**：正文由原版 PDF 逐页提取（无文字层的扫描页用 OCR 识别）。",
            "> 公式、上下标与插图在自动转换中可能失真，精确版式请对照同目录 PDF 原件；欢迎 PR 逐题校对为 LaTeX。", ""]
    for no, lines, src in pages:
        out += [f"## 第 {no} 页" + ("（OCR）" if src == "ocr" else ""), ""]
        out += [md_escape_line(l) + "  " for l in lines]
        out.append("")
    return "\n".join(out)


def build_docx(md_path, docx_path, tmp_path):
    subprocess.run([PANDOC, md_path, "-o", tmp_path, "--reference-doc=" + REF_DOCX,
                    "--from=markdown+hard_line_breaks"], check=True)
    os.replace(tmp_path, docx_path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--limit", type=int, default=0)
    ap.add_argument("--only", default="")
    ap.add_argument("--no-build-docx", action="store_true")
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args()

    items = []
    for dp, dn, fn in os.walk(ARCHIVE):
        dn[:] = [d for d in dn if not d.startswith("assets")]
        rel_dir = os.path.relpath(dp, ARCHIVE).replace(os.sep, "/")
        if not rel_dir or rel_dir.startswith("."):
            continue
        for f in sorted(fn):
            if not f.lower().endswith(".pdf"):
                continue
            rel = (rel_dir + "/" + f).lstrip("./")
            if has_content_build(rel):
                continue
            if re.fullmatch(r"202[3-6]/[AB]卷/(?:一试|加试)/.*", rel) and not rel.endswith("加试/参考答案.pdf"):
                continue
            items.append(rel)
    items.sort()
    if args.only:
        items = [x for x in items if args.only in x]
    if args.limit:
        items = items[:args.limit]

    os.makedirs(os.path.join(ROOT, "templates"), exist_ok=True)
    tmp_docx = os.path.join(ROOT, "templates", "_tmp_text.docx")
    t0 = time.time()
    for idx, rel in enumerate(items, 1):
        rel = rel.replace("\\", "/")
        pdf = os.path.join(ARCHIVE, rel)
        d = os.path.dirname(pdf)
        base = os.path.splitext(os.path.basename(pdf))[0]
        md_path = os.path.join(d, base + ".md")
        if (not args.force) and os.path.exists(md_path):
            old = open(md_path, encoding="utf-8").read()
            if "text_source:" in old and os.path.exists(os.path.join(d, base + ".docx")):
                print(f"[skip] {rel} (text version exists)", flush=True)
                continue
        parts = rel.split("/")
        year = int(parts[0])
        variant = parts[1] if len(parts) > 2 else ""
        label = variant or "单卷"
        title = f"{year} 年（{label}） · {base}"
        if len(parts) >= 4:
            title = f"{year} 年（{variant}） · {parts[2]} · {base}"
        print(f"[{idx}/{len(items)}] {rel}", flush=True)
        pages = extract_pdf_text(pdf, force_ocr=is_ocr_forced(rel), log=None)
        meta = [f"year: {year}", f'variant: "{variant}"', f'stem: "{base}"']
        md = build_md(title, meta, pages)
        md_path = os.path.join(d, base + ".md")
        with open(md_path, "w", encoding="utf-8") as f:
            f.write(md)
        if not args.no_build_docx:
            build_docx(md_path, os.path.join(d, base + ".docx"), tmp_docx)
        # 删除旧的整页图片目录
        assets = os.path.join(d, "assets")
        if os.path.isdir(assets):
            for sub in os.listdir(assets):
                if sub.startswith("pages"):
                    import shutil
                    shutil.rmtree(os.path.join(assets, sub), ignore_errors=True)
            if not os.listdir(assets):
                os.rmdir(assets)
        src_counts = {s: sum(1 for _, _, ss in pages if ss == s) for s in set(ss for _, _, ss in pages)}
        print(f"    done pages={len(pages)} {src_counts} elapsed={time.time()-t0:.0f}s", flush=True)
    print("ALL DONE", len(items), "files,", round((time.time() - t0) / 60, 1), "min")


if __name__ == "__main__":
    main()
