#!/usr/bin/env python3
"""Tests for ppt_render using fake soffice/pdftoppm executables (no system tools)."""

from __future__ import annotations

import hashlib
import json
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image
from pypdf import PdfReader  # noqa: F401  (ensure dependency present alongside module)

ROOT = Path(__file__).resolve().parents[3]
TOOL = ROOT / "tools/thesis_fast"
sys.path.insert(0, str(TOOL))

import ppt_render  # noqa: E402

FAKE_SOFFICE_PY = r"""
import json
import sys
from pathlib import Path

LOG_PATH = Path(__LOG_PATH__)
TOTAL_PAGES = 6


def build_pdf(n, label):
    objs = []
    font_id = 3 + 2 * n
    kids = " ".join(f"{3 + 2 * i} 0 R" for i in range(n))
    objs.append(b"<< /Type /Catalog /Pages 2 0 R >>")
    objs.append(f"<< /Type /Pages /Kids [{kids}] /Count {n} >>".encode())
    for i in range(n):
        pid = 3 + 2 * i
        cid = pid + 1
        objs.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 960 540] "
            f"/Resources << /Font << /F1 {font_id} 0 R >> >> /Contents {cid} 0 R >>".encode()
        )
        stream = f"BT /F1 24 Tf 40 270 Td ({label} page {i + 1}) Tj ET".encode()
        objs.append(
            f"<< /Length {len(stream)} >>\nstream\n".encode() + stream + b"\nendstream"
        )
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for idx, body in enumerate(objs, start=1):
        offsets.append(len(out))
        out += f"{idx} 0 obj\n".encode() + body + b"\nendobj\n"
    xref_pos = len(out)
    out += f"xref\n0 {len(objs) + 1}\n".encode()
    out += b"0000000000 65535 f \n"
    for off in offsets[1:]:
        out += f"{off:010d} 00000 n \n".encode()
    out += f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode()
    return bytes(out)


def main():
    args = sys.argv[1:]
    outdir = Path(args[args.index("--outdir") + 1])
    inputs = [a for a in args if a.endswith(".pptx")]
    with LOG_PATH.open("a", encoding="utf-8") as fh:
        fh.write(json.dumps({"args": args, "inputs": inputs, "count": len(inputs)}) + "\n")
    outdir.mkdir(parents=True, exist_ok=True)
    for item in inputs:
        src = Path(item)
        data = src.read_bytes()
        tag = str(len(data)) + "_" + src.stem
        (outdir / (src.stem + ".pdf")).write_bytes(build_pdf(TOTAL_PAGES, tag))


if __name__ == "__main__":
    main()
"""

FAKE_PDFTOPPM_PY = r"""
import json
import sys
from pathlib import Path
from PIL import Image

LOG_PATH = Path(__LOG_PATH__)


def main():
    args = sys.argv[1:]
    start = int(args[args.index("-f") + 1])
    end = int(args[args.index("-l") + 1])
    pdf = Path(args[-2])
    prefix = args[-1]
    with LOG_PATH.open("a", encoding="utf-8") as fh:
        fh.write(json.dumps({"f": start, "l": end, "pdf": str(pdf)}) + "\n")
    for page in range(start, end + 1):
        seed = sum(pdf.name.encode()) + page * 37
        color = ((seed * 13) % 200 + 20, (seed * 29) % 200 + 20, (seed * 53) % 200 + 20)
        img = Image.new("RGB", (320, 180), color)
        # Use 2-digit zero padding (not 4) to exercise trailing-number parsing.
        Path(f"{prefix}-{page:02d}.png").parent.mkdir(parents=True, exist_ok=True)
        img.save(f"{prefix}-{page:02d}.png", format="PNG")


if __name__ == "__main__":
    main()
"""


class PptRenderTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.work = Path(self.temporary.name).resolve()
        self.cache = self.work / "cache"
        self.out = self.work / "out"
        self.soffice_log = self.work / "soffice_calls.jsonl"
        self.pdftoppm_log = self.work / "pdftoppm_calls.jsonl"

        fake_dir = self.work / "fake_bin"
        fake_dir.mkdir()

        soffice_impl = fake_dir / "fake_soffice.py"
        soffice_impl.write_text(
            FAKE_SOFFICE_PY.replace("__LOG_PATH__", repr(str(self.soffice_log))),
            encoding="utf-8",
        )
        pdftoppm_impl = fake_dir / "fake_pdftoppm.py"
        pdftoppm_impl.write_text(
            FAKE_PDFTOPPM_PY.replace("__LOG_PATH__", repr(str(self.pdftoppm_log))),
            encoding="utf-8",
        )

        self.soffice = fake_dir / "soffice_wrapper.sh"
        self.soffice.write_text(
            f'#!/bin/sh\nexec "{sys.executable}" "{soffice_impl}" "$@"\n', encoding="utf-8"
        )
        self.pdftoppm = fake_dir / "pdftoppm_wrapper.sh"
        self.pdftoppm.write_text(
            f'#!/bin/sh\nexec "{sys.executable}" "{pdftoppm_impl}" "$@"\n', encoding="utf-8"
        )
        self.soffice.chmod(0o755)
        self.pdftoppm.chmod(0o755)

    def _ppt(self, name: str, content: bytes, subdir: str = "") -> Path:
        folder = self.work / subdir if subdir else self.work
        folder.mkdir(parents=True, exist_ok=True)
        path = folder / name
        path.write_bytes(content)
        return path

    def _read_log(self, path: Path) -> list[dict]:
        if not path.exists():
            return []
        return [json.loads(line) for line in path.read_text(encoding="utf-8").splitlines() if line]

    def _run(self, inputs, pages=None, contact_sheet=None, **kwargs):
        return ppt_render.render_presentations(
            inputs=inputs,
            output_dir=self.out,
            cache_dir=self.cache,
            pages=pages,
            soffice=str(self.soffice),
            pdftoppm=str(self.pdftoppm),
            contact_sheet=contact_sheet,
            **kwargs,
        )

    def test_first_batch_single_soffice_and_only_requested_pages(self) -> None:
        a = self._ppt("a.pptx", b"content-a")
        b = self._ppt("b.pptx", b"content-b")
        c = self._ppt("c.pptx", b"content-c")
        skip = self._ppt("skip.pptx", b"content-skip")

        result = self._run(
            [a, b, c, skip],
            pages={str(a): [1, 3], str(b): [2, 4], str(c): [5], str(skip): []},
            dpi=120,
        )

        self.assertEqual(result["status"], "PASS")
        self.assertEqual(result["documents"], 4)
        self.assertEqual(result["soffice_runs"], 1)
        self.assertEqual(result["requested_pages"], 5)
        self.assertEqual(result["pages_rendered"], 5)
        self.assertEqual(result["pages_cached"], 0)
        self.assertEqual(len(result["output_files"]), 5)
        for path_str in result["output_files"]:
            self.assertTrue(Path(path_str).is_absolute())
            self.assertTrue(Path(path_str).is_file())

        soffice_calls = self._read_log(self.soffice_log)
        self.assertEqual(len(soffice_calls), 1)
        self.assertEqual(soffice_calls[0]["count"], 3)
        self.assertTrue(all(Path(p).parent.name == "incoming" for p in soffice_calls[0]["inputs"]))

        # Only requested page PNGs exist in each document's page cache.
        state = json.loads((self.cache / "state.json").read_text(encoding="utf-8"))
        sha_a = hashlib.sha256(a.read_bytes()).hexdigest()
        sha_b = hashlib.sha256(b.read_bytes()).hexdigest()
        sha_c = hashlib.sha256(c.read_bytes()).hexdigest()
        sha_skip = hashlib.sha256(skip.read_bytes()).hexdigest()
        for sha, expected in ((sha_a, {1, 3}), (sha_b, {2, 4}), (sha_c, {5}), (sha_skip, set())):
            folder = self.cache / "pages" / sha / "dpi-120"
            found = {int(p.stem.split("-")[1]) for p in folder.glob("page-*.png")} if folder.exists() else set()
            self.assertEqual(found, expected)
        self.assertIn(sha_a, state["pdfs"])
        self.assertEqual(state["pdfs"][sha_a]["page_count"], 6)
        self.assertTrue(Path(state["pdfs"][sha_a]["pdf_path"]).is_file())
        # Explicitly skipped document must not be converted to PDF.
        self.assertNotIn(sha_skip, state["pdfs"])

    def test_second_identical_run_hits_all_caches_and_sheet(self) -> None:
        a = self._ppt("a.pptx", b"content-a")
        b = self._ppt("b.pptx", b"content-b")
        sheet = self.work / "preview_sheet.jpg"
        pages = {str(a): [1, 3], str(b): [2, 4]}

        first = self._run([a, b], pages=pages, contact_sheet=sheet)
        self.assertEqual(first["soffice_runs"], 1)
        self.assertEqual(first["pages_rendered"], 4)
        self.assertTrue(sheet.is_file())
        sheet_stat = sheet.stat()
        sidecar = sheet.with_name(sheet.name + ".cache.json")
        self.assertTrue(sidecar.is_file())

        second = self._run([a, b], pages=pages, contact_sheet=sheet)
        self.assertEqual(second["status"], "PASS")
        self.assertEqual(second["soffice_runs"], 0)
        self.assertEqual(second["pages_rendered"], 0)
        self.assertEqual(second["pages_cached"], 4)
        self.assertEqual(second["output_files"], first["output_files"])
        for path_str in second["output_files"]:
            self.assertTrue(Path(path_str).is_file())
        self.assertEqual(second["contact_sheet"], str(sheet.resolve()))
        self.assertEqual(sheet.stat().st_mtime_ns, sheet_stat.st_mtime_ns)
        self.assertEqual(len(self._read_log(self.soffice_log)), 1)

    def test_request_only_one_new_page_renders_only_its_interval(self) -> None:
        a = self._ppt("a.pptx", b"content-a")
        first = self._run([a], pages={str(a): [1, 3]})
        self.assertEqual(first["pages_rendered"], 2)
        pdftoppm_calls_before = len(self._read_log(self.pdftoppm_log))

        sha_a = hashlib.sha256(a.read_bytes()).hexdigest()
        cached_dir = self.cache / "pages" / sha_a / "dpi-150"
        page1_png = cached_dir / "page-0001.png"
        page3_png = cached_dir / "page-0003.png"
        mtime_before = (page1_png.stat().st_mtime_ns, page3_png.stat().st_mtime_ns)

        second = self._run([a], pages={str(a): [1, 3, 6]})
        self.assertEqual(second["soffice_runs"], 0)
        self.assertEqual(second["pages_rendered"], 1)
        self.assertEqual(second["pages_cached"], 2)
        self.assertEqual(second["requested_pages"], 3)
        self.assertEqual(len(second["output_files"]), 3)

        calls_after = self._read_log(self.pdftoppm_log)
        new_calls = calls_after[pdftoppm_calls_before:]
        self.assertEqual(len(new_calls), 1)
        self.assertEqual((new_calls[0]["f"], new_calls[0]["l"]), (6, 6))
        # Previously cached PNGs were not rewritten.
        self.assertEqual(
            (page1_png.stat().st_mtime_ns, page3_png.stat().st_mtime_ns), mtime_before
        )

    def test_same_basename_different_content_do_not_collide(self) -> None:
        p1 = self._ppt("slides.pptx", b"version-one", subdir="dir1")
        p2 = self._ppt("slides.pptx", b"version-two-longer", subdir="dir2")

        result = self._run([p1, p2], pages={str(p1): [1], str(p2): [1]})
        self.assertEqual(result["status"], "PASS")
        self.assertEqual(result["soffice_runs"], 1)
        self.assertEqual(len(result["output_files"]), 2)
        out1, out2 = (Path(p) for p in result["output_files"])
        self.assertNotEqual(out1, out2)
        self.assertTrue(out1.name.startswith("slides__"))
        self.assertTrue(out1.name.endswith("__p0001.png"))
        self.assertNotEqual(out1.read_bytes(), out2.read_bytes())

        soffice_calls = self._read_log(self.soffice_log)
        self.assertEqual(len(soffice_calls), 1)
        self.assertEqual(soffice_calls[0]["count"], 2)

    def test_contact_sheet_is_valid_jpeg_and_width_bounded(self) -> None:
        paths = [self._ppt(f"p{i}.pptx", f"doc-{i}".encode()) for i in range(4)]
        pages = {str(p): [1] for p in paths}
        sheet = self.work / "nested" / "sheet.jpg"

        result = self._run(paths, pages=pages, contact_sheet=sheet)
        self.assertTrue(Path(result["contact_sheet"]).is_file())
        with Image.open(sheet) as img:
            self.assertEqual(img.format, "JPEG")
            self.assertLessEqual(img.width, 2100)
            self.assertGreater(img.width, 0)
            self.assertGreater(img.height, 0)
            img.verify()

        # Changing requested pages changes image content hash list -> rebuilds sheet.
        old_mtime = sheet.stat().st_mtime_ns
        sidecar_path = sheet.with_name(sheet.name + ".cache.json")
        old_key = json.loads(sidecar_path.read_text(encoding="utf-8"))["key"]
        pages[str(paths[0])] = [2]
        second = self._run(paths, pages=pages, contact_sheet=sheet)
        self.assertEqual(second["soffice_runs"], 0)
        with Image.open(sheet) as img:
            self.assertEqual(img.format, "JPEG")
        new_key = json.loads(sidecar_path.read_text(encoding="utf-8"))["key"]
        self.assertNotEqual(new_key, old_key)
        self.assertNotEqual(sheet.stat().st_mtime_ns, old_mtime)

    def test_out_of_range_page_raises_value_error(self) -> None:
        a = self._ppt("a.pptx", b"content-a")
        with self.assertRaises(ValueError):
            self._run([a], pages={str(a): [99]})


if __name__ == "__main__":
    unittest.main()
