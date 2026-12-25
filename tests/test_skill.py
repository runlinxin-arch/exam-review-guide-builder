"""Automated regression tests for the exam-review-guide-builder scripts.

Run with the DSH bundled Python (needs python-docx / pypdf):
    python -m unittest discover -s tests -v
"""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

SKILL_DIR = Path(__file__).resolve().parents[1]
SCRIPTS = SKILL_DIR / "scripts"
sys.path.insert(0, str(SCRIPTS))

import build_docx  # noqa: E402
import check_guide  # noqa: E402
import ocr_pdf  # noqa: E402
from docx import Document  # noqa: E402


def build(md: str) -> Document:
    """Build a Document from Markdown entirely in memory (via a temp file)."""
    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "test.docx"
        build_docx.build(md, out)
        return Document(str(out))


def all_text(doc: Document) -> str:
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


class TestParagraphJoin(unittest.TestCase):
    def test_english_wrapped_lines_get_a_space(self):
        md = (
            "# Chapter 1\n\n"
            "This is the first line of a normal\n"
            "English paragraph that wraps across two lines.\n"
        )
        doc = build(md)
        para = [p for p in doc.paragraphs if "first line" in p.text][0]
        self.assertIn("normal English paragraph", para.text)
        self.assertNotIn("normalEnglish", para.text)

    def test_chinese_wrapped_lines_stay_tight(self):
        md = "# 第1章\n\n这是第一行中文\n后面接着写的内容。\n"
        doc = build(md)
        self.assertIn("这是第一行中文后面接着写的内容。", all_text(doc))

    def test_mixed_boundaries_do_not_add_spaces_before_chinese(self):
        md = "# 第1章\n\n使用 Python\n写复习资料。\n"
        doc = build(md)
        self.assertIn("使用 Python写复习资料。", all_text(doc))


class TestCodeFence(unittest.TestCase):
    MD = (
        "# 第1章 程序设计\n\n## 示例\n\n"
        "```python\n"
        "# 读取文件\n"
        'with open("a.txt") as f:\n'
        "    data = f.read()\n"
        "print(data)\n"
        "```\n\n"
        "后面的正文。\n"
    )

    def test_code_inside_fence_is_not_parsed_as_markdown(self):
        doc = build(self.MD)
        h1 = [p.text for p in doc.paragraphs if p.style.name == "Heading 1"]
        self.assertEqual(h1, ["第1章 程序设计"])
        text = all_text(doc)
        self.assertIn("# 读取文件", text)
        self.assertIn('with open("a.txt") as f:', text)
        self.assertIn("    data = f.read()", text)
        self.assertNotIn("```", text)
        self.assertEqual(len(doc.tables), 1)

    def test_code_is_monospaced(self):
        doc = build(self.MD)
        code_paras = [
            p
            for table in doc.tables
            for row in table.rows
            for cell in row.cells
            for p in cell.paragraphs
            if p.text.strip()
        ]
        self.assertTrue(code_paras)
        self.assertEqual(code_paras[0].runs[0].font.name, "Consolas")

    def test_markdown_after_fence_still_renders(self):
        doc = build(self.MD)
        self.assertIn("后面的正文。", [p.text for p in doc.paragraphs])


class TestCheckGuideNoTables(unittest.TestCase):
    def test_a_tableless_docx_is_not_a_problem(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "no_table.docx"
            d = Document()
            d.add_heading("Chapter 1", level=1)
            d.add_paragraph("A valid guide with no tables.")
            d.save(p)
            problems, info, _ = check_guide.check_docx(p)
            self.assertFalse(any("没有表格" in x for x in problems))
            self.assertTrue(any("没有表格" in x for x in info))

    def test_a_headless_docx_still_fails(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "no_heading.docx"
            d = Document()
            d.add_paragraph("Only a paragraph.")
            d.save(p)
            problems, _, _ = check_guide.check_docx(p)
            self.assertTrue(any("Heading 1" in x for x in problems))


class _FakePage:
    def __init__(self, text="", images=None):
        self._text = text
        self.images = images or []

    def extract_text(self):
        return self._text


class _FakeReader:
    def __init__(self, pages):
        self.pages = pages


class _FakeImage:
    name = "page.png"
    data = b"fake-image-bytes"


class TestOcrLazyTesseract(unittest.TestCase):
    def test_text_layer_pdf_does_not_require_tesseract(self):
        with tempfile.TemporaryDirectory() as td:
            pdf = Path(td) / "fake.pdf"
            pdf.write_bytes(b"%PDF fake")
            out = Path(td) / "out"
            reader = _FakeReader([_FakePage("text " * 30)])
            argv = ["ocr_pdf.py", str(pdf), "--out", str(out)]
            with patch.object(ocr_pdf, "PdfReader", return_value=reader), \
                    patch.object(ocr_pdf, "find_tesseract", side_effect=AssertionError("must not be called")), \
                    patch.object(sys, "argv", argv):
                rc = ocr_pdf.main()
            self.assertEqual(rc, 0)
            self.assertIn("text", (out / "page_map.csv").read_text(encoding="utf-8-sig"))

    def test_scanned_page_still_uses_tesseract(self):
        with tempfile.TemporaryDirectory() as td:
            pdf = Path(td) / "fake.pdf"
            pdf.write_bytes(b"%PDF fake")
            out = Path(td) / "out"
            reader = _FakeReader([_FakePage("", images=[_FakeImage()])])
            argv = ["ocr_pdf.py", str(pdf), "--out", str(out), "--workers", "1"]
            with patch.object(ocr_pdf, "PdfReader", return_value=reader), \
                    patch.object(ocr_pdf, "find_tesseract", return_value="tesseract") as ft, \
                    patch.object(ocr_pdf, "ocr_image_bytes", return_value="OCR RESULT") as ocr, \
                    patch.object(sys, "argv", argv):
                rc = ocr_pdf.main()
            self.assertEqual(rc, 0)
            ft.assert_called_once()
            ocr.assert_called_once()
            self.assertIn("OCR RESULT", (out / "ocr_full.md").read_text(encoding="utf-8"))


class _RecordingImage:
    def __init__(self, n: int):
        self.name = f"p{n}.png"
        self.data = f"<{n}>".encode()


class _RecordingPage:
    """Logs when its text is extracted and when its images are read."""

    def __init__(self, n: int, events: list):
        self.n = n
        self.events = events

    def extract_text(self):
        self.events.append(("extract", self.n))
        return ""

    @property
    def images(self):
        self.events.append(("image", self.n))
        return [_RecordingImage(self.n)]


class TestOcrChunking(unittest.TestCase):
    def test_images_are_loaded_and_ocrd_in_batches(self):
        with tempfile.TemporaryDirectory() as td:
            pdf = Path(td) / "fake.pdf"
            pdf.write_bytes(b"%PDF fake")
            out = Path(td) / "out"
            events: list[tuple[str, int]] = []
            reader = _FakeReader([_RecordingPage(i, events) for i in range(1, 6)])

            def fake_ocr(data, filename, tess, lang, psm):
                n = int(data.decode().strip("<>"))
                events.append(("ocr", n))
                return f"OCR {n}"

            argv = ["ocr_pdf.py", str(pdf), "--out", str(out),
                    "--workers", "1", "--batch-size", "2"]
            with patch.object(ocr_pdf, "PdfReader", return_value=reader), \
                    patch.object(ocr_pdf, "find_tesseract", return_value="tesseract"), \
                    patch.object(ocr_pdf, "ocr_image_bytes", side_effect=fake_ocr), \
                    patch.object(sys, "argv", argv):
                rc = ocr_pdf.main()

            self.assertEqual(rc, 0)
            expected = [
                ("extract", 1), ("image", 1), ("extract", 2), ("image", 2),
                ("ocr", 1), ("ocr", 2),
                ("extract", 3), ("image", 3), ("extract", 4), ("image", 4),
                ("ocr", 3), ("ocr", 4),
                ("extract", 5), ("image", 5), ("ocr", 5),
            ]
            self.assertEqual(events, expected, "only one batch of images should be live at a time")
            self.assertTrue((out / "pages" / "p005.txt").exists())
            self.assertIn("OCR 5", (out / "ocr_full.md").read_text(encoding="utf-8"))


class TestDocsConsistency(unittest.TestCase):
    def test_templates_do_not_teach_a_wrong_heading_level(self):
        text = (SKILL_DIR / "references" / "templates.md").read_text(encoding="utf-8")
        self.assertNotIn("### 口径提醒", text)
        self.assertIn("`## 口径提醒`", text)

    def test_formatting_docs_cover_new_syntax_and_optional_appendix(self):
        text = (SKILL_DIR / "references" / "formatting.md").read_text(encoding="utf-8")
        self.assertIn("### 代码块", text)
        self.assertIn("可选附录", text)
        self.assertNotIn("附录 A 速查", text)
        ps1 = (SKILL_DIR / "scripts" / "export_pdf.ps1").read_text(encoding="utf-8")
        self.assertNotIn("pwsh -NoProfile", ps1)
        self.assertIn("powershell -NoProfile", ps1)


if __name__ == "__main__":
    unittest.main(verbosity=2)
