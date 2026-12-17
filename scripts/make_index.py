# -*- coding: utf-8 -*-
"""扫描 archive/，生成根目录 CATALOG.md 与各年份 README.md。"""
import os
import re
from collections import defaultdict

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ARCHIVE = os.path.join(ROOT, "archive")


def rel_link(target, from_dir):
    return os.path.relpath(target, from_dir).replace(os.sep, "/")


def human_name(stem):
    return stem


def collect():
    years = defaultdict(list)
    for dp, dn, fn in os.walk(ARCHIVE):
        # 不进入 assets
        dn[:] = [d for d in dn if d != "assets"]
        rel = os.path.relpath(dp, ARCHIVE).replace(os.sep, "/")
        if rel == ".":
            continue
        parts = rel.split("/")
        if not re.fullmatch(r"\d{4}", parts[0]):
            continue
        for f in sorted(fn):
            if f == "README.md":
                continue
            if f.lower().endswith((".pdf", ".docx", ".md")):
                years[int(parts[0])].append((rel, f))
    return years


def group_items(items):
    """按 场次/文件 分组。"""
    groups = defaultdict(dict)
    for rel, f in items:
        stem, ext = os.path.splitext(f)
        ext = ext.lower().lstrip(".")
        groups[rel].setdefault(stem, {})[ext] = rel + "/" + f
    for rel in groups:
        stems = groups[rel]
        for stem in list(stems):
            if stem.endswith("-文字版") and stem[: -len("-文字版")] in stems:
                stems[stem[: -len("-文字版")]]["textpdf"] = stems[stem]["pdf"]
                del stems[stem]
    return groups


def badge(formats):
    names = {"pdf": "PDF", "textpdf": "文字版PDF", "docx": "DOCX", "md": "MD"}
    return " · ".join(names[x] for x in ("pdf", "textpdf", "docx", "md") if x in formats)


def make_year_readme(year, items):
    ydir = os.path.join(ARCHIVE, str(year))
    groups = group_items(items)
    lines = [f"# {year} 年", "", "返回：[总目录](../../CATALOG.md) · [项目首页](../../README.md)", ""]
    lines += ["| 分类 | 文件 | 格式 | 页数/说明 |", "| --- | --- | --- | --- |"]
    for rel in sorted(groups):
        label = rel.split("/", 1)[1] if "/" in rel else "（单卷）"
        for stem in sorted(groups[rel]):
            fm = groups[rel][stem]
            pdf = fm.get("pdf")
            note = ""
            if pdf:
                # 读取 PDF 页数（避免依赖，仅用文件名链接）
                note = "原卷 / 排版稿"
            links = []
            for ext, disp in (("pdf", "PDF"), ("textpdf", "文字版PDF"), ("docx", "DOCX"), ("md", "MD")):
                if ext in fm:
                    links.append(f"[{disp}]({rel_link(os.path.join(ARCHIVE, fm[ext]), ydir)})")
            lines.append(f"| {label} | {stem} | {' · '.join(links)} | {note} |")
    lines += ["", "---", "", "说明：PDF 为可直接打印的试卷/答案（1981–2022 为原版 PDF，2023–2026 为重排 PDF）；DOCX 与 MD 均为**文字版**——2023–2026 年一试/加试为逐题 LaTeX 重排，早期试卷为 PDF 文字层 + OCR 提取的可编辑文字（公式可能失真，精确版式以 PDF 为准）。", ""]
    with open(os.path.join(ydir, "README.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    years = collect()
    for y, items in years.items():
        make_year_readme(y, items)

    lines = [
        "# 全国中学生数学奥林匹克竞赛（预赛）历年真题总目录",
        "",
        "返回：[项目首页](README.md)",
        "",
        "> 正赛年份：1981–2026（1980 年停办）；其中 1981、1982 年为“二十五省 / 二十八省、市、自治区中学生联合数学竞赛”，1983 年起定名“全国高中数学联赛”，2021 年起同时使用“全国中学生数学奥林匹克竞赛（初赛/预赛）”名称。",
        "",
        "| 年份 | 卷别 | 内容 | 格式 |",
        "| --- | --- | --- | --- |",
    ]
    for y in sorted(years):
        items = years[y]
        groups = group_items(items)
        byvar = defaultdict(list)
        for rel in sorted(groups):
            parts = rel.split("/")
            var = parts[1] if len(parts) > 1 else "单卷"
            for stem, fm in groups[rel].items():
                byvar[var].append(f"{stem}（{badge(fm)}）")
        for var in sorted(byvar):
            link = f"[{y}](archive/{y}/README.md)" if var == sorted(byvar)[0] else ""
            lines.append(f"| {link} | {var} | {'；'.join(byvar[var])} | MD / DOCX / PDF |")
    lines += ["", "各年份详细文件见 `archive/<年份>/README.md`。", ""]
    with open(os.path.join(ROOT, "CATALOG.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print("years", len(years), "entries", sum(len(v) for v in years.values()))


if __name__ == "__main__":
    main()
