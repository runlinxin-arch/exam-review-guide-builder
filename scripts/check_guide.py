#!/usr/bin/env python3
"""Machine checks for an exam-review DOCX and/or PDF.

Examples:
    python check_guide.py --docx guide.docx --pdf guide.pdf --require "核心概念,关键特征,示例术语"
    python check_guide.py --pdf guide.pdf --min-pages 20 --max-pages 60

Checks:
  docx: zip integrity, readable by python-docx, Heading1 list, paragraph/table counts
  pdf : page count, text chars per page, blank/near-blank pages, required terms
Exit code is 1 if any check fails.
"""
from __future__ import annotations

import argparse
import re
import sys
import zipfile
from pathlib import Path


def norm(s: str) -> str:
    return re.sub(r"\s+", "", s)


def check_docx(path: Path) -> tuple[list[str], list[str], str]:
    problems: list[str] = []
    info: list[str] = []
    text_parts: list[str] = []
    try:
        with zipfile.ZipFile(path) as z:
            bad = z.testzip()
            if bad:
                problems.append(f"docx zip 损坏: {bad}")
        from docx import Document

        doc = Document(str(path))
        paras = doc.paragraphs
        h1 = [p.text.strip() for p in paras if p.style.name == "Heading 1" and p.text.strip()]
        h2 = [p.text.strip() for p in paras if p.style.name == "Heading 2" and p.text.strip()]
        text_parts = [p.text for p in paras]
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    text_parts.append(cell.text)
        info.append(f"docx: paragraphs={len(paras)} tables={len(doc.tables)} H1={len(h1)} H2={len(h2)}")
        info.append("H1: " + " | ".join(h1))
        if not h1:
            problems.append("docx 没有 Heading 1 标题（目录/章节结构可能有问题）")
        if len(doc.tables) == 0:
            info.append("提示：docx 没有表格（按内容取舍，不强制）")
    except Exception as exc:  # noqa: BLE001
        problems.append(f"docx 读取失败: {exc!r}")
    return problems, info, "\n".join(text_parts)


def check_pdf(path: Path, required: list[str], min_pages: int | None, max_pages: int | None) -> tuple[list[str], list[str]]:
    problems: list[str] = []
    info: list[str] = []
    try:
        from pypdf import PdfReader

        reader = PdfReader(str(path))
        pages = list(reader.pages)
        texts = [p.extract_text() or "" for p in pages]
        n = len(pages)
        total_chars = sum(len(norm(t)) for t in texts)
        blanks = [i + 1 for i, t in enumerate(texts) if len(norm(t)) < 5]
        info.append(f"pdf: pages={n} total_chars={total_chars} near_blank_pages={blanks}")
        if blanks:
            problems.append(f"有近乎空白的页: {blanks}")
        if min_pages is not None and n < min_pages:
            problems.append(f"PDF 页数 {n} < 期望最少 {min_pages}")
        if max_pages is not None and n > max_pages:
            problems.append(f"PDF 页数 {n} > 期望最多 {max_pages}")
        flat = norm("\n".join(texts))
        missing = [term for term in required if norm(term) not in flat]
        if missing:
            problems.append("PDF 中找不到必含词: " + "、".join(missing))
        if "更新域" in flat or "Error! No table of contents" in flat:
            problems.append("目录域可能未刷新（PDF 里仍有占位文字）")
    except Exception as exc:  # noqa: BLE001
        problems.append(f"pdf 读取失败: {exc!r}")
    return problems, info


def main() -> int:
    ap = argparse.ArgumentParser(description="DOCX/PDF checks for an exam-review guide")
    ap.add_argument("--docx", default=None)
    ap.add_argument("--pdf", default=None)
    ap.add_argument("--require", default="", help="逗号分隔的必含关键词")
    ap.add_argument("--min-pages", type=int, default=None)
    ap.add_argument("--max-pages", type=int, default=None)
    args = ap.parse_args()
    if not args.docx and not args.pdf:
        ap.error("至少给 --docx 或 --pdf 之一")

    required = [x.strip() for x in args.require.replace("，", ",").split(",") if x.strip()]
    all_problems: list[str] = []
    all_info: list[str] = []

    if args.docx:
        p, i, _ = check_docx(Path(args.docx).expanduser().resolve())
        all_problems += p
        all_info += i
    if args.pdf:
        p, i = check_pdf(Path(args.pdf).expanduser().resolve(), required, args.min_pages, args.max_pages)
        all_problems += p
        all_info += i

    for line in all_info:
        print(line)
    if all_problems:
        print("\nPROBLEMS:")
        for p in all_problems:
            print(" - " + p)
        return 1
    print("\nOK: all checks passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
