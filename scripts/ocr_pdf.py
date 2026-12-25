#!/usr/bin/env python3
"""Extract text from a textbook PDF; OCR pages that have no usable text layer.

Usage:
    python ocr_pdf.py book.pdf --out _work/ocr --pages 1-40
    python ocr_pdf.py book.pdf --out _work/ocr --force-ocr --lang chi_sim+eng

Needs: pypdf, and Tesseract (with the requested language data) for scanned pages.
Tesseract is located via --tesseract, $TESSERACT_PATH, PATH, or the common
Windows install path. Outputs:
    <out>/pages/p001.txt ...   one text file per page
    <out>/ocr_full.md          all pages with "===== PDF p.N =====" markers
    <out>/page_map.csv         pdf_page,chars,source

Pages are read and OCR'd in batches (--batch-size, default 8), so a large scanned
book never keeps every page image in memory at once.
"""
from __future__ import annotations

import argparse
import concurrent.futures
import csv
import os
import shutil
import subprocess
import tempfile
import threading
from pathlib import Path

from pypdf import PdfReader

DEFAULT_WINDOWS_TESSERACT = os.path.join(
    os.environ.get("LOCALAPPDATA", ""), "Programs", "Tesseract-OCR", "tesseract.exe"
)


def find_tesseract(explicit: str | None) -> str:
    candidates = [explicit, os.environ.get("TESSERACT_PATH"), shutil.which("tesseract"), DEFAULT_WINDOWS_TESSERACT]
    for c in candidates:
        if c and Path(c).exists():
            return str(c)
    raise SystemExit("找不到 tesseract。请用 --tesseract 指定，或设置 TESSERACT_PATH。")


def parse_pages(spec: str | None, total: int) -> list[int]:
    """Return 1-based page numbers. '1-5,9,20-' supported."""
    if not spec:
        return list(range(1, total + 1))
    out: list[int] = []
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, _, b = part.partition("-")
            start = int(a) if a.strip() else 1
            end = int(b) if b.strip() else total
        else:
            start = end = int(part)
        for n in range(max(1, start), min(total, end) + 1):
            if n not in out:
                out.append(n)
    return sorted(out)


def ocr_image_bytes(data: bytes, filename: str, tesseract: str, lang: str, psm: str) -> str:
    suffix = Path(filename).suffix or ".png"
    tmpdir = Path(tempfile.mkdtemp(prefix="ocrp_"))
    try:
        img = tmpdir / ("page" + suffix)
        img.write_bytes(data)
        proc = subprocess.run(
            [tesseract, str(img), "stdout", "-l", lang, "--psm", psm],
            capture_output=True,
            timeout=240,
            check=False,
        )
        if proc.returncode != 0:
            raise RuntimeError(proc.stderr.decode("utf-8", errors="replace")[-400:])
        return proc.stdout.decode("utf-8", errors="replace")
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pdf", help="Path to the PDF")
    ap.add_argument("--out", required=True, help="Output directory")
    ap.add_argument("--pages", default=None, help="e.g. '1-40,55' (1-based, inclusive). Default: all")
    ap.add_argument("--lang", default="chi_sim+eng", help="Tesseract language(s)")
    ap.add_argument("--psm", default="3", help="Tesseract page segmentation mode")
    ap.add_argument("--workers", type=int, default=4)
    ap.add_argument("--force-ocr", action="store_true", help="OCR even if a text layer exists")
    ap.add_argument("--min-text-chars", type=int, default=30,
                    help="A page with fewer non-space chars than this is treated as scanned")
    ap.add_argument("--tesseract", default=None, help="Explicit tesseract executable path")
    ap.add_argument("--batch-size", type=int, default=8,
                    help="pages per batch: only this many pages' images are held in memory at once (default 8)")
    args = ap.parse_args()

    pdf_path = Path(args.pdf).expanduser().resolve()
    if not pdf_path.exists():
        raise SystemExit(f"PDF not found: {pdf_path}")
    out_dir = Path(args.out).expanduser().resolve()
    pages_dir = out_dir / "pages"
    pages_dir.mkdir(parents=True, exist_ok=True)

    reader = PdfReader(str(pdf_path))
    total = len(reader.pages)
    page_numbers = parse_pages(args.pages, total)

    lock = threading.Lock()
    tesseract: str | None = None
    rows: list[tuple[int, int, str]] = []
    full_parts: list[str] = []

    if args.batch_size < 1:
        ap.error("--batch-size must be >= 1")

    # Bound memory: read and OCR one small batch of pages at a time instead of
    # holding every selected page image in memory up front.
    for start in range(0, len(page_numbers), args.batch_size):
        chunk = page_numbers[start:start + args.batch_size]

        # pypdf Reader is not documented as thread-safe: extract page text/images in the
        # main thread, then OCR the selected images in a thread pool.
        jobs: list[tuple[int, str, str, bytes | None, str]] = []
        for n in chunk:
            page = reader.pages[n - 1]
            try:
                text = page.extract_text() or ""
            except Exception:
                text = ""
            chars = len("".join(text.split()))
            source = "text"
            image_data: bytes | None = None
            image_name = "page.png"
            if args.force_ocr or chars < args.min_text_chars:
                try:
                    images = list(page.images)
                except Exception:
                    images = []
                if images:
                    biggest = max(images, key=lambda im: len(im.data))
                    image_data = biggest.data
                    image_name = getattr(biggest, "name", "page.png") or "page.png"
                    source = "ocr"
                elif text.strip():
                    source = "text"
                else:
                    source = "empty"
            jobs.append((n, text, source, image_data, image_name))

        has_ocr = any(job[2] == "ocr" for job in jobs)
        # Only require Tesseract when a page actually needs OCR.
        if has_ocr and tesseract is None:
            tesseract = find_tesseract(args.tesseract)

        results: dict[int, tuple[str, str]] = {}

        def work(job):
            n, text, source, image_data, image_name = job
            if source == "ocr" and image_data:
                try:
                    assert tesseract is not None
                    text = ocr_image_bytes(image_data, image_name, tesseract, args.lang, args.psm)
                except Exception as exc:  # keep the rest of the book usable
                    text = f"[OCR FAILED p.{n}: {exc}]"
                    source = "ocr-failed"
            with lock:
                results[n] = (text, source)

        if args.workers > 1 and has_ocr:
            with concurrent.futures.ThreadPoolExecutor(max_workers=args.workers) as pool:
                list(pool.map(work, jobs))
        else:
            for job in jobs:
                work(job)

        for n in chunk:
            text, source = results.get(n, ("", "empty"))
            (pages_dir / f"p{n:03d}.txt").write_text(text, encoding="utf-8")
            chars = len("".join(text.split()))
            rows.append((n, chars, source))
            full_parts.append(f"===== PDF p.{n} =====\n{text}\n")
        del jobs

    (out_dir / "ocr_full.md").write_text("\n".join(full_parts), encoding="utf-8")
    with (out_dir / "page_map.csv").open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["pdf_page", "chars", "source"])
        writer.writerows(rows)

    from collections import Counter
    counts = Counter(s for _, _, s in rows)
    print(f"pages processed: {len(rows)} / {total}  |  " + ", ".join(f"{k}={v}" for k, v in counts.items()))
    print(f"output: {out_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
