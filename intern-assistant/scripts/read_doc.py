#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Extract plain text from .docx / .pdf / .txt / .md / .csv files for the intern-assistant skill."""

import argparse
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


def read_docx(path: Path) -> str:
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(path) as z:
        xml_bytes = z.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    lines = []
    for p in root.findall(".//w:p", ns):
        texts = [t.text or "" for t in p.findall(".//w:t", ns)]
        line = "".join(texts).strip()
        if line:
            lines.append(line)
    return "\n".join(lines)


def read_pdf(path: Path, max_pages: int = 50) -> str:
    from pypdf import PdfReader

    reader = PdfReader(str(path))
    out = []
    for i, page in enumerate(reader.pages[:max_pages], 1):
        txt = (page.extract_text() or "").strip()
        if txt:
            out.append(f"--- Page {i} ---\n{txt}")
    if len(reader.pages) > max_pages:
        out.append(f"\n[已截断，仅读取前 {max_pages}/{len(reader.pages)} 页]")
    return "\n\n".join(out)


def main():
    ap = argparse.ArgumentParser(description="提取文档文本（docx/pdf/txt/md/csv）")
    ap.add_argument("file", help="要读取的文件路径")
    ap.add_argument("--max-pages", type=int, default=50, help="PDF 最大读取页数")
    args = ap.parse_args()

    p = Path(args.file)
    if not p.exists():
        raise SystemExit(f"文件不存在：{p}")

    ext = p.suffix.lower()
    if ext == ".docx":
        print(read_docx(p))
    elif ext == ".pdf":
        print(read_pdf(p, max_pages=args.max_pages))
    else:
        print(p.read_text(encoding="utf-8", errors="replace"))


if __name__ == "__main__":
    main()
