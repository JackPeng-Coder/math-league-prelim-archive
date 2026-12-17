# -*- coding: utf-8 -*-
"""为 1981–2022 年文字版 DOCX 导出“文字版 PDF”（可选择/检索文字的排版稿），
与同目录原版 PDF（原卷对照）并存，命名为 <stem>-文字版.pdf。
"""
import os
import sys

import pythoncom
import win32com.client

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ARCHIVE = os.path.join(ROOT, "archive")
WD_EXPORT_PDF = 17


def main():
    only = sys.argv[1] if len(sys.argv) > 1 else ""
    jobs = []
    for dp, dn, fn in os.walk(ARCHIVE):
        dn[:] = [d for d in dn if d != "assets"]
        for f in fn:
            if not f.endswith(".docx"):
                continue
            md = os.path.join(dp, f[:-5] + ".md")
            if not os.path.exists(md):
                continue
            if "text_source:" not in open(md, encoding="utf-8").read():
                continue
            out = os.path.join(dp, f[:-5] + "-文字版.pdf")
            if only and only not in out:
                continue
            if os.path.exists(out):
                continue
            jobs.append((os.path.join(dp, f), out))
    print("jobs", len(jobs), flush=True)
    pythoncom.CoInitialize()
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        for i, (src, dst) in enumerate(jobs, 1):
            doc = word.Documents.Open(src, False, True, False)
            try:
                doc.ExportAsFixedFormat(dst, WD_EXPORT_PDF)
            finally:
                doc.Close(False)
            print(f"[{i}/{len(jobs)}] {os.path.relpath(dst, ROOT)}", flush=True)
    finally:
        word.Quit()
        pythoncom.CoUninitialize()
    print("done", len(jobs))


if __name__ == "__main__":
    main()
