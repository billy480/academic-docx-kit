"""Unit tests for adk.fast_exec (stdlib unittest, no pytest or GUI required)."""
import json
import os
import sys
import tempfile
import time
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from adk.fast_exec import (
    StateGuard, PdfRenderCache, atomic_write_bytes, office_lock_present,
    replace_text_in_docx, est_tokens, sha256_file,
)


class TestFastExec(unittest.TestCase):
    def setUp(self):
        self.td = tempfile.TemporaryDirectory()
        self.d = Path(self.td.name)

    def tearDown(self):
        self.td.cleanup()

    def _mini_docx(self, text="Alpha Melbourne Beta"):
        p = self.d / "mini.docx"
        import lxml.etree as ET
        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        doc = ET.Element(W + "document", nsmap={"w": W[1:-1]})
        body = ET.SubElement(doc, W + "body")
        para = ET.SubElement(body, W + "p")
        r = ET.SubElement(para, W + "r")
        t = ET.SubElement(r, W + "t")
        t.text = text
        xml = ET.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("word/document.xml", xml)
        return p

    def test_atomic_and_lock(self):
        p = self.d / "a.txt"
        atomic_write_bytes(p, b"hello")
        self.assertEqual(p.read_bytes(), b"hello")
        docx = self.d / "test.docx"
        atomic_write_bytes(docx, b"PK")
        lock = self.d / f"~${docx.name}"
        lock.write_text("lock")
        self.assertTrue(office_lock_present(docx))
        lock.unlink()
        self.assertEqual(office_lock_present(docx), [])

    def test_state_guard_external_mod_and_dedup_backup(self):
        p = self._mini_docx()
        g = StateGuard(self.d / "state.json", self.d / "backups")
        g.commit(p)
        s1 = g.status(p)
        self.assertTrue(s1["state_match"] and not s1["external_modified"])
        b1 = g.backup_once(p)
        b2 = g.backup_once(p)
        self.assertEqual(b1, b2, "identical content backups must be deduplicated")
        self._mini_docx("Alpha changed externally")
        s2 = g.status(p)
        self.assertTrue(s2["external_modified"] and s2["lock_present"] is False)

    def test_replace_text_guard_and_equivalence(self):
        p = self._mini_docx()
        out1 = self.d / "out1.docx"
        st = replace_text_in_docx(p, out1, "Melbourne", "Sydney", expect_count=1)
        self.assertEqual(st["count"], 1)
        # Cross-run span must be refused rather than merged
        import lxml.etree as ET
        with zipfile.ZipFile(p) as z:
            root = ET.fromstring(z.read("word/document.xml"))
        W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        t = root.find(".//" + W + "t")
        t.text = "Alpha Mel"
        r2 = ET.SubElement(t.getparent().getparent(), W + "r")
        t2 = ET.SubElement(r2, W + "t")
        t2.text = "bourne Beta"
        split_docx = self.d / "split.docx"
        with zipfile.ZipFile(split_docx, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("word/document.xml", ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True))
        with self.assertRaises(ValueError):
            replace_text_in_docx(split_docx, self.d / "never.docx", "Melbourne", "Sydney", expect_count=1)

    def test_pdf_render_cache_hits_without_second_soffice_call(self):
        # Point soffice to a tiny fake script that increments a counter and writes a PDF file
        counter = self.d / "count.txt"
        counter.write_text("0")
        fake_soffice = self.d / "fake_soffice.py"
        fake_soffice.write_text(
            "#!/usr/bin/env python3\n"
            "import sys, pathlib\n"
            f"cf = pathlib.Path({str(counter)!r})\n"
            "cf.write_text(str(int(cf.read_text())+1))\n"
            "args = sys.argv\n"
            "outdir = pathlib.Path(args[args.index('--outdir')+1])\n"
            "docx = pathlib.Path(args[-1])\n"
            "(outdir / (docx.stem + '.pdf')).write_bytes(b'%PDF-fake-1.4\\n')\n"
        )
        fake_soffice.chmod(0o755)
        docx = self._mini_docx()
        cache = PdfRenderCache(self.d / "cache", soffice=str(fake_soffice), profile="/tmp/fake_lo_prof")
        # soffice executable called directly -> use python3 wrapper via small shell script
        sh = self.d / "fake_soffice.sh"
        sh.write_text(f"#!/bin/sh\npython3 '{fake_soffice}' \"$@\"\n")
        sh.chmod(0o755)
        cache.soffice = str(sh)
        out_a = self.d / "a.pdf"
        out_b = self.d / "b.pdf"
        _, hit1 = cache.convert(docx, out_a)
        _, hit2 = cache.convert(docx, out_b)
        self.assertFalse(hit1)
        self.assertTrue(hit2)
        self.assertEqual(counter.read_text(), "1", "soffice must be invoked only once for identical docx bytes")
        self.assertEqual(out_a.read_bytes(), out_b.read_bytes())

    def test_est_tokens_formula(self):
        self.assertEqual(est_tokens("中文ab"), 3)

    def test_pdf_model_single_parse_lines_and_images(self):
        from reportlab.pdfgen import canvas
        from reportlab.lib.utils import ImageReader
        from PIL import Image
        import adk.fast_exec as fe

        img_p = self.d / "im.png"
        Image.new("RGB", (40, 20), (20, 20, 20)).save(img_p)
        pdf_p = self.d / "tiny.pdf"
        c = canvas.Canvas(str(pdf_p), pagesize=(300, 400))
        c.drawString(40, 350, "Sino-French Engineer School")
        c.drawString(40, 330, "Beihang University, Beijing, China")
        c.drawImage(ImageReader(str(img_p)), 40, 200, width=80, height=40)
        c.drawString(130, 25, "1")
        c.save()

        fe._PDF_MODEL_MEM.clear()
        m1 = fe.get_pdf_model(pdf_p, self.d / "pm_cache")
        self.assertFalse(m1["from_cache"])
        self.assertEqual(len(m1["pages"]), 1)
        texts = [l[4] for l in m1["line_pages"][0]]
        self.assertTrue(any("Sino-FrenchEngineerSchool" in t for t in texts), texts)
        self.assertTrue(any("BeihangUniversity" in t for t in texts), texts)
        self.assertGreaterEqual(len(m1["img_pages"][0]), 1)
        # Second call must hit memory/disk cache (from_cache=True) with identical payload
        m2 = fe.get_pdf_model(pdf_p, self.d / "pm_cache")
        self.assertTrue(m2["from_cache"])
        self.assertEqual(m1["line_pages"], m2["line_pages"])


if __name__ == "__main__":
    unittest.main()
