#!/usr/bin/env python3
"""Fast unit tests for stamp-based cache fast paths and thread-local raster execution."""

from __future__ import annotations

import copy
import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parents[3]
TOOL = ROOT / "tools/thesis_fast"
sys.path.insert(0, str(TOOL))

import raster  # noqa: E402
from common import file_stamp, sha256_file  # noqa: E402
from raster import process_item, run_manifest  # noqa: E402

FONT_PATH = "/System/Library/Fonts/Supplemental/Arial.ttf"


class RasterOptimizedTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.work = Path(self.temporary.name).resolve()
        self.source = self.work / "source.png"
        Image.new("RGBA", (160, 60), (255, 255, 255, 255)).save(self.source, format="PNG")

    def _cache_path(self, output: Path) -> Path:
        return output.with_name(f".{output.name}.thesis-fast-cache.json")

    def _item(self, name: str = "item", text: str = "Alpha", out_dir: str = "") -> dict:
        output_dir = self.work / out_dir if out_dir else self.work
        return {
            "id": name,
            "source": str(self.source),
            "source_sha256": sha256_file(self.source),
            "output": str(output_dir / f"{name}.png"),
            "size": [160, 60],
            "background_guards": [{"rect": [0, 0, 160, 30], "color": [255, 255, 255, 255], "tolerance": 0}],
            "erase": [[0, 30, 160, 60]],
            "erase_fills": [[255, 255, 255, 255]],
            "protect": [[0, 0, 160, 30]],
            "labels": [
                {
                    "text": text, "at": [80, 45], "bounds": [0, 30, 160, 60],
                    "font": FONT_PATH, "size": 18, "anchor": "mm",
                }
            ],
        }

    def _manifest(self, items: list[dict], name: str = "manifest.json") -> Path:
        path = self.work / name
        path.write_text(json.dumps({"version": 1, "items": items}, ensure_ascii=False), encoding="utf-8")
        return path

    @staticmethod
    def _pixels(path: str | Path) -> bytes:
        with Image.open(path) as image:
            return image.convert("RGBA").tobytes()

    def _assert_same_pixels(self, left: str | Path, right: str | Path) -> None:
        with Image.open(left) as a, Image.open(right) as b:
            self.assertEqual(a.size, b.size)
            self.assertIsNone(ImageChops.difference(a.convert("RGBA"), b.convert("RGBA")).getbbox())

    def test_stamp_fast_path_skips_source_and_output_hashing(self) -> None:
        item = self._item()
        first = process_item(item, self._manifest([item]))
        self.assertEqual(first["status"], "rendered")
        cache = json.loads(self._cache_path(Path(item["output"])).read_text(encoding="utf-8"))
        self.assertEqual(cache["source_stamp"], file_stamp(self.source))
        self.assertEqual(cache["output_stamp"], file_stamp(item["output"]))

        with mock.patch.object(raster, "sha256_file", side_effect=AssertionError("unexpected file hashing")) as mocked:
            second = process_item(item, self._manifest([item]))
        self.assertEqual(second["status"], "cached")
        self.assertEqual(second["output_sha256"], first["output_sha256"])
        self.assertEqual(mocked.call_count, 0)

    def test_touch_output_still_hits_and_refreshes_stamp(self) -> None:
        item = self._item()
        output = Path(item["output"])
        process_item(item, self._manifest([item]))
        stat = output.stat()
        os.utime(output, ns=(stat.st_atime_ns, stat.st_mtime_ns + 5_000_000_000))

        with mock.patch.object(raster, "sha256_file", wraps=raster.sha256_file) as wrapped:
            result = process_item(item, self._manifest([item]))
        self.assertEqual(result["status"], "cached")
        # Output bytes were re-hashed once because stamp changed, but source hash was reused.
        called_paths = [Path(call.args[0]) for call in wrapped.call_args_list]
        self.assertEqual(called_paths, [output])

        refreshed = json.loads(self._cache_path(output).read_text(encoding="utf-8"))
        self.assertEqual(refreshed["output_stamp"], file_stamp(output))
        with mock.patch.object(raster, "sha256_file", side_effect=AssertionError("unexpected file hashing")):
            again = process_item(item, self._manifest([item]))
        self.assertEqual(again["status"], "cached")

    def test_touch_source_still_hits(self) -> None:
        item = self._item()
        process_item(item, self._manifest([item]))
        stat = self.source.stat()
        os.utime(self.source, ns=(stat.st_atime_ns, stat.st_mtime_ns + 3_000_000_000))
        result = process_item(item, self._manifest([item]))
        self.assertEqual(result["status"], "cached")

    def test_tampered_output_with_restored_size_and_mtime_rerenders_identically(self) -> None:
        item = self._item()
        output = Path(item["output"])
        golden_result = process_item(item, self._manifest([item]))
        golden_bytes = output.read_bytes()
        golden_pixels = self._pixels(output)
        original_stat = output.stat()

        with Image.open(output) as image:
            tampered = image.convert("RGBA")
        tampered.paste((0, 0, 0, 255), (5, 35, 40, 55))
        candidates = []
        for level in range(10):
            candidate_path = self.work / f"tmp_level_{level}.png"
            tampered.save(candidate_path, format="PNG", compress_level=level)
            candidates.append(candidate_path.read_bytes())
        raw = min(candidates, key=len)
        self.assertLessEqual(len(raw), len(golden_bytes))
        forged = (raw + b"\x00" * (len(golden_bytes) - len(raw)))[: len(golden_bytes)]
        output.write_bytes(forged)
        os.utime(output, ns=(original_stat.st_atime_ns, original_stat.st_mtime_ns))
        self.assertEqual(output.stat().st_size, len(golden_bytes))
        self.assertEqual(output.stat().st_mtime_ns, original_stat.st_mtime_ns)

        rerendered = process_item(item, self._manifest([item]))
        self.assertEqual(rerendered["status"], "rendered")
        self.assertEqual(rerendered["output_sha256"], golden_result["output_sha256"])
        self.assertEqual(output.read_bytes(), golden_bytes)
        self.assertEqual(self._pixels(output), golden_pixels)

    def test_old_format_cache_without_stamps_falls_back_safely(self) -> None:
        item = self._item()
        output = Path(item["output"])
        first = process_item(item, self._manifest([item]))
        cache_path = self._cache_path(output)
        cache = json.loads(cache_path.read_text(encoding="utf-8"))
        legacy = {k: cache[k] for k in ("key", "output_sha256", "fonts")}
        cache_path.write_text(json.dumps(legacy), encoding="utf-8")

        result = process_item(item, self._manifest([item]))
        self.assertEqual(result["status"], "cached")
        upgraded = json.loads(cache_path.read_text(encoding="utf-8"))
        self.assertIn("source_stamp", upgraded)
        self.assertIn("output_stamp", upgraded)
        self.assertIn("source_sha256", upgraded)
        self.assertEqual(upgraded["key"], first["cache_key"])

    def test_guard_error_not_swallowed_on_cache_miss(self) -> None:
        item = self._item()
        output = Path(item["output"])
        process_item(item, self._manifest([item]))
        # Force output stamp mismatch so cache lookup misses.
        output.write_bytes(output.read_bytes() + b"tamper")
        broken = copy.deepcopy(item)
        broken["background_guards"][0]["color"] = [255, 0, 0, 255]
        with self.assertRaisesRegex(AssertionError, "background guard"):
            process_item(broken, self._manifest([broken]))

    def test_input_item_and_labels_are_not_mutated(self) -> None:
        font_link = self.work / "font.ttf"
        font_link.symlink_to(FONT_PATH)
        item = self._item()
        item["source"] = "source.png"
        item["output"] = "sub/out.png"
        item["labels"][0]["font"] = "font.ttf"
        spec = self._manifest([item])
        snapshot = copy.deepcopy(item)
        labels_snapshot = item["labels"]
        label_snapshot = item["labels"][0]

        result = process_item(item, spec, use_cache=False)
        self.assertEqual(result["status"], "rendered")
        self.assertEqual(item, snapshot)
        self.assertIs(item["labels"], labels_snapshot)
        self.assertIs(item["labels"][0], label_snapshot)
        self.assertEqual(item["labels"][0]["font"], "font.ttf")
        self.assertNotIn("test_output", str(item["output"]))

        run_manifest(spec, jobs=1, use_cache=False)
        self.assertEqual(item, snapshot)

    def test_jobs_zero_auto_parallel_matches_jobs_one_pixels_and_order(self) -> None:
        items = [
            self._item(name=f"task_{index}", text=text, out_dir="auto")
            for index, text in enumerate(["Alpha", "Beta", "Gamma", "Delta", "Epsilon", "Zeta"])
        ]
        serial_items = [dict(item, output=str(Path(item["output"]).with_name(f"serial_{item['id']}.png"))) for item in items]
        serial = run_manifest(self._manifest(serial_items, "serial.json"), jobs=1, use_cache=False)
        auto = run_manifest(self._manifest(items, "auto.json"), jobs=0, use_cache=False)
        negative = run_manifest(self._manifest(items, "auto_neg.json"), jobs=-3, use_cache=False)

        expected_workers = min(max(1, os.cpu_count() or 1), 32, len(items))
        self.assertEqual(auto["jobs"], expected_workers)
        self.assertEqual(negative["jobs"], expected_workers)
        self.assertEqual(auto["rendered"], len(items))
        self.assertEqual([r["id"] for r in auto["results"]], [item["id"] for item in items])
        self.assertEqual([r["id"] for r in serial["results"]], [item["id"] for item in serial_items])
        for auto_item, serial_item in zip(items, serial_items):
            self._assert_same_pixels(auto_item["output"], serial_item["output"])

        # Default argument is also jobs=0 (auto).
        default_report = run_manifest(self._manifest(items, "default.json"), use_cache=False)
        self.assertEqual(default_report["jobs"], expected_workers)

    def test_font_cache_is_per_thread_and_reused(self) -> None:
        import threading

        main_first = raster._font(FONT_PATH, 16, 0)
        main_second = raster._font(FONT_PATH, 16, 0)
        self.assertIs(main_first, main_second)

        barrier = threading.Barrier(2)
        results: list[tuple[object, object]] = []
        lock = threading.Lock()

        def worker() -> None:
            barrier.wait(timeout=5)
            pair = (raster._font(FONT_PATH, 16, 0), raster._font(FONT_PATH, 16, 0))
            with lock:
                results.append(pair)

        threads = [threading.Thread(target=worker) for _ in range(2)]
        for thread in threads:
            thread.start()
        for thread in threads:
            thread.join(timeout=5)

        self.assertEqual(len(results), 2)
        (a1, a2), (b1, b2) = results
        self.assertIs(a1, a2)
        self.assertIs(b1, b2)
        self.assertIsNot(a1, b1)
        self.assertIsNot(a1, main_first)


if __name__ == "__main__":
    unittest.main(verbosity=2)
