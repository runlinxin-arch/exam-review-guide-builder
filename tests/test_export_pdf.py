"""Windows/Word integration test for export_pdf.ps1 overwrite protection."""
from __future__ import annotations

import hashlib
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parents[1]
SCRIPTS = SKILL_DIR / "scripts"
sys.path.insert(0, str(SCRIPTS))

import build_docx  # noqa: E402


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


@unittest.skipUnless(sys.platform == "win32", "Word COM export only runs on Windows")
class TestExportPdfOverwrite(unittest.TestCase):
    def run_export(self, docx: Path, pdf: Path, force: bool = False):
        cmd = [
            "powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
            "-File", str(SCRIPTS / "export_pdf.ps1"),
            "-Docx", str(docx), "-Pdf", str(pdf),
        ]
        if force:
            cmd.append("-Force")
        return subprocess.run(cmd, capture_output=True, timeout=180, check=False)

    def test_refuses_overwrite_until_force(self):
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            docx = td / "mini.docx"
            pdf = td / "mini.pdf"
            build_docx.build("# Chapter 1\n\nA test paragraph.\n", docx)

            r1 = self.run_export(docx, pdf)
            self.assertEqual(r1.returncode, 0, r1.stderr[-600:])
            self.assertTrue(pdf.read_bytes().startswith(b"%PDF"))
            first_hash = sha256(pdf)

            r2 = self.run_export(docx, pdf)
            self.assertNotEqual(r2.returncode, 0)
            self.assertIn(b"already exists", r2.stdout + r2.stderr)
            self.assertEqual(sha256(pdf), first_hash, "blocked export must not touch the old PDF")

            r3 = self.run_export(docx, pdf, force=True)
            self.assertEqual(r3.returncode, 0, r3.stderr[-600:])
            self.assertTrue(pdf.read_bytes().startswith(b"%PDF"))
            self.assertNotEqual(sha256(pdf), first_hash, "-Force should replace the PDF")

            leftovers = [p.name for p in td.iterdir() if p.name.startswith("~$") or p.name.endswith(".tmp.pdf")]
            self.assertEqual(leftovers, [])


if __name__ == "__main__":
    unittest.main(verbosity=2)
