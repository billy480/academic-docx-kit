#!/usr/bin/env python3
"""Safety tests preventing raster outputs from overwriting source images."""

from __future__ import annotations

import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from PIL import Image

ROOT = Path(__file__).resolve().parents[3]
TOOL = ROOT / "tools/thesis_fast"
sys.path.insert(0, str(TOOL))

import raster  # noqa: E402
from raster import process_item, run_manifest  # noqa: E402

FONT_PATH = "/System/Library/Fonts/Supplemental/Arial.ttf"


class RasterOverwriteSafetyTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.work = Path(self.temporary.name).resolve()
        self.source1 = self._make_source("source1.png", (255, 255, 255, 255))
        self.source2 = self._make_source("source2.png", (250, 252, 255, 255))

    def _make_source(self, name: str, color: tuple[int, int, int, int]) -> Path:
        path = self.work / name
        image = Image.new("RGBA", (160, 60), color)
        image.save(path, format="PNG", dpi=(144, 144))
        return path

    def _item(self, item_id: str, source: Path, output: Path) -> dict:
        return {
            "id": item_id,
            "source": str(source),
            "output": str(output),
            "size": [160, 60],
            "erase": [[0, 30, 160, 60]],
            "erase_fills": [[255, 255, 255, 255]],
            "labels": [
                {
                    "text": "Alpha", "at": [80, 45], "bounds": [0, 30, 160, 60],
                    "font": FONT_PATH, "size": 18, "anchor": "mm",
                }
            ],
        }

    def _manifest(self, items: list[dict]) -> Path:
        path = self.work / "manifest.json"
        path.write_text(json.dumps({"version": 1, "items": items}, ensure_ascii=False), encoding="utf-8")
        return path

    @staticmethod
    def _cache_path(output: Path) -> Path:
        return output.with_name(f".{output.name}.thesis-fast-cache.json")

    def test_process_item_rejects_output_equal_to_source(self) -> None:
        before = self.source1.read_bytes()
        item = self._item("self_overwrite", self.source1, self.source1)
        with self.assertRaises(ValueError):
            process_item(item, self._manifest([item]), use_cache=True)

        self.assertEqual(self.source1.read_bytes(), before)
        self.assertFalse(self._cache_path(self.source1).exists())
        self.assertEqual(
            {path.name for path in self.work.iterdir()},
            {"manifest.json", "source1.png", "source2.png"},
        )

    def test_process_item_rejects_equivalent_resolved_output(self) -> None:
        before = self.source1.read_bytes()
        alias = self.work / "sub" / ".." / "source1.png"
        item = self._item("alias_overwrite", self.source1, alias)
        with self.assertRaises(ValueError):
            process_item(item, self._manifest([item]), use_cache=False)

        self.assertEqual(self.source1.read_bytes(), before)
        self.assertFalse(self._cache_path(self.source1).exists())

    def test_run_manifest_preflight_rejects_cross_overwrite_jobs_zero(self) -> None:
        source2_copy = self.work / "source2_copy.png"
        shutil.copyfile(self.source2, source2_copy)

        source1_before = self.source1.read_bytes()
        source2_copy_before = source2_copy.read_bytes()

        item1_output = source2_copy
        item2_output = self.work / "out2.png"
        items = [
            self._item("cross_1", self.source1, item1_output),
            self._item("cross_2", source2_copy, item2_output),
        ]
        manifest = self._manifest(items)

        with mock.patch.object(
            raster, "ThreadPoolExecutor",
            side_effect=AssertionError("thread pool must not be created on preflight failure"),
        ):
            with self.assertRaises(ValueError):
                run_manifest(manifest, jobs=0, use_cache=True)

        self.assertEqual(self.source1.read_bytes(), source1_before)
        self.assertEqual(source2_copy.read_bytes(), source2_copy_before)
        self.assertFalse(item2_output.exists())
        self.assertFalse(self._cache_path(item1_output).exists())
        self.assertFalse(self._cache_path(item2_output).exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
