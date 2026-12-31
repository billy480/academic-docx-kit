#!/usr/bin/env python3
from __future__ import annotations

import contextlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from PIL import Image

TOOL = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(TOOL))
import cli  # noqa: E402


class NewCliTests(unittest.TestCase):
    def test_media_ingest_review_query_and_pending_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            work = Path(temporary)
            images = []
            for index, color in enumerate(((255, 255, 255), (230, 240, 255))):
                path = work / f"image_{index}.png"
                Image.new("RGB", (120, 80), color).save(path)
                images.append(path)
            cache = work / "cache"
            for index, (path, entry_id) in enumerate(zip(images, ("fig_a", "fig_b"))):
                completed = subprocess.run([
                    sys.executable, str(TOOL / "cli.py"), "media", "ingest", str(path),
                    "--no-ocr", "--id", entry_id, "--cache-dir", str(cache),
                ], capture_output=True, text=True, check=True)
                self.assertIn(f"pending={index + 1}", completed.stdout)
                self.assertLess(len(completed.stdout), 200)

            reviewed = subprocess.run([
                sys.executable, str(TOOL / "cli.py"), "media", "review", str(images[0]),
                "--note", "已确认中文替换坐标", "--cache-dir", str(cache), "--debug",
            ], capture_output=True, text=True, check=True)
            self.assertIn("reviewed=True", reviewed.stdout)

            queried = subprocess.run([
                sys.executable, str(TOOL / "cli.py"), "media", "query", "--contains", "替换坐标",
                "--cache-dir", str(cache),
            ], capture_output=True, text=True, check=True)
            payload = json.loads(queried.stdout)
            self.assertEqual(payload["matched"], 1)
            self.assertEqual(payload["items"][0]["entry_id"], "fig_a")

            sheet_path = work / "pending.jpg"
            sheet = subprocess.run([
                sys.executable, str(TOOL / "cli.py"), "media", "sheet", "--pending",
                "--output", str(sheet_path), "--cache-dir", str(cache),
            ], capture_output=True, text=True, check=True)
            self.assertIn("images=1", sheet.stdout)
            self.assertTrue(sheet_path.is_file())
            with Image.open(sheet_path) as image:
                self.assertEqual(image.format, "JPEG")

    def test_render_ppt_cli_keeps_paths_out_of_default_stdout(self) -> None:
        fake = {
            "status": "PASS", "documents": 2, "requested_pages": 4, "pages_rendered": 1,
            "pages_cached": 3, "soffice_runs": 0, "elapsed_ms": 5,
            "output_files": [f"/tmp/very_long_path_{i}.png" for i in range(4)], "contact_sheet": "/tmp/sheet.jpg",
        }
        with mock.patch("ppt_render.render_presentations", return_value=fake):
            stdout, stderr = io.StringIO(), io.StringIO()
            with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
                code = cli.main(["render-ppt", "a.pptx", "--out-dir", "out", "--contact-sheet", "/tmp/sheet.jpg"])
        self.assertEqual(code, 0)
        self.assertNotIn("very_long_path", stdout.getvalue())
        self.assertIn("rendered=1 cached=3 soffice=0", stdout.getvalue())


if __name__ == "__main__":
    unittest.main(verbosity=1)
