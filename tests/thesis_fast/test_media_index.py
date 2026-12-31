#!/usr/bin/env python3
"""Unit tests for MediaIndex using an injected fake OCR runner."""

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

from common import sha256_file  # noqa: E402
from media_index import MediaIndex  # noqa: E402


class FakeOCR:
    def __init__(self, mapping: dict[str, list[dict]] | None = None) -> None:
        self.mapping = mapping or {}
        self.calls: list[list[Path]] = []

    def __call__(self, paths: list[Path]) -> dict[str, list[dict]]:
        self.calls.append(list(paths))
        result: dict[str, list[dict]] = {}
        for path in paths:
            sha = sha256_file(path)
            boxes = self.mapping.get(sha)
            if boxes is None:
                boxes = [
                    {
                        "text": f"token-{sha[:6]} Alpha",
                        "confidence": 0.98,
                        "bbox": [1, 2, 30, 14],
                    }
                ]
            result[sha] = boxes
        return result


class MediaIndexTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.work = Path(self.temporary.name).resolve()
        self.cache = self.work / "cache"
        self.image_a = self._make_image("a.png", (255, 255, 255))
        self.image_b = self._make_image("b.png", (200, 100, 50))

    def _make_image(self, name: str, color: tuple[int, int, int]) -> Path:
        path = self.work / name
        Image.new("RGB", (120, 40), color).save(path, format="PNG")
        return path

    def test_same_hash_reuses_ocr_and_inherits_review(self) -> None:
        index = MediaIndex(self.cache)
        fake = FakeOCR()
        first = index.ingest([self.image_a], ocr_runner=fake)
        self.assertEqual(first["status"], "PASS")
        self.assertEqual(first["ocr_new"], 1)
        self.assertEqual(first["ocr_cached"], 0)
        self.assertEqual(first["pending_review"], 1)
        self.assertEqual(len(fake.calls), 1)

        reviewed = index.review(self.image_a, note="人工确认无误", tags=["ok"])
        self.assertEqual(reviewed["status"], "PASS")
        self.assertEqual(reviewed["note_chars"], len("人工确认无误"))
        self.assertNotIn("note", reviewed)

        renamed = self.work / "renamed_copy.png"
        shutil.copyfile(self.image_a, renamed)
        second = index.ingest([self.image_a, renamed], ocr_runner=fake)
        self.assertEqual(second["ocr_new"], 0)
        self.assertEqual(second["ocr_cached"], 2)
        self.assertEqual(second["pending_review"], 0)
        self.assertEqual(second["pending"], [])
        self.assertEqual(len(fake.calls), 1)

        entry_id = str(renamed.resolve())
        detail = index.get(entry_id)
        self.assertTrue(detail["reviewed"])
        self.assertEqual(detail["note"], "人工确认无误")
        self.assertEqual(detail["tags"], ["ok"])
        self.assertEqual(detail["ocr"][0]["bbox"], [1, 2, 30, 14])

    def test_repeat_ingest_keeps_note_and_review_removes_pending(self) -> None:
        index = MediaIndex(self.cache)
        fake = FakeOCR()
        index.ingest([self.image_a], ocr_runner=fake)
        index.review(self.image_a, note="keep me", tags=["signed"])
        index.ingest([self.image_a], ocr_runner=fake)
        detail = index.get(str(self.image_a.resolve()))
        self.assertEqual(detail["note"], "keep me")
        self.assertTrue(detail["reviewed"])
        self.assertEqual(index.query(pending_only=True)["matched"], 0)
        index.review(self.image_a, note="keep me", reviewed=False)
        self.assertEqual(index.query(pending_only=True)["matched"], 1)

    def test_review_auto_ingests_without_ocr(self) -> None:
        index = MediaIndex(self.cache)
        result = index.review(self.image_b, note="auto", tags=["t1"])
        self.assertEqual(result["status"], "PASS")
        detail = index.get(str(self.image_b.resolve()))
        self.assertTrue(detail["reviewed"])
        self.assertEqual(detail["note"], "auto")
        self.assertEqual(detail["ocr_status"], "skipped")
        # A later OCR-enabled ingest upgrades a skipped entry.
        fake = FakeOCR()
        upgraded = index.ingest([self.image_b], ocr_runner=fake)
        self.assertEqual(upgraded["ocr_new"], 1)
        self.assertEqual(index.get(str(self.image_b.resolve()))["ocr_status"], "ok")

    def test_contains_matches_ocr_note_and_tags_case_insensitively(self) -> None:
        index = MediaIndex(self.cache)
        fake = FakeOCR(
            {
                sha256_file(self.image_a): [
                    {"text": "独特条款XYZ", "confidence": 0.9, "bbox": [0, 0, 5, 5]}
                ],
                sha256_file(self.image_b): [
                    {"text": "other text", "confidence": 0.9, "bbox": [1, 1, 2, 2]}
                ],
            }
        )
        index.ingest([self.image_a, self.image_b], ocr_runner=fake)
        index.review(self.image_a, note="已核对 Liability 条款", tags=["甲方确认"])
        index.review(self.image_b, note="普通备注", tags=["SpecialTag"])

        by_ocr = index.query(contains="条款xyz")
        self.assertEqual(by_ocr["matched"], 1)
        self.assertEqual(by_ocr["items"][0]["entry_id"], str(self.image_a.resolve()))

        by_note = index.query(contains="liability")
        self.assertEqual(by_note["matched"], 1)
        by_tag = index.query(contains="specialtag")
        self.assertEqual(by_tag["matched"], 1)
        self.assertEqual(by_tag["items"][0]["entry_id"], str(self.image_b.resolve()))
        self.assertEqual(by_tag["items"][0]["sha256"], sha256_file(self.image_b)[:12])
        self.assertNotIn("ocr", by_tag["items"][0])

    def test_include_ocr_returns_boxes(self) -> None:
        index = MediaIndex(self.cache)
        fake = FakeOCR(
            {
                sha256_file(self.image_a): [
                    {"text": "Hello", "confidence": 0.77, "bbox": [10, 5, 50, 20]}
                ]
            }
        )
        index.ingest([self.image_a], ocr_runner=fake)
        result = index.query(contains="hello", include_ocr=True)
        self.assertEqual(result["returned"], 1)
        self.assertEqual(result["items"][0]["ocr"], [{"text": "Hello", "bbox": [10, 5, 50, 20]}])

    def test_tiny_max_chars_truncates_with_valid_json(self) -> None:
        index = MediaIndex(self.cache)
        paths = [self._make_image(f"item_{i}.png", (i * 10, 20, 30)) for i in range(6)]
        index.ingest(paths, ocr_runner=FakeOCR())
        for path in paths:
            index.review(path, note="很长的审核备注" * 30)
        result = index.query(max_chars=300)
        encoded = json.dumps(result, ensure_ascii=False)
        self.assertTrue(result["truncated"])
        self.assertLess(result["returned"], result["matched"])
        self.assertLessEqual(len(encoded), 300 + 200)

        tiny = index.query(max_chars=1, include_ocr=True)
        self.assertTrue(tiny["truncated"])
        self.assertLessEqual(len(json.dumps(tiny, ensure_ascii=False)), 201)

    def test_content_change_reingests_as_new_pending(self) -> None:
        index = MediaIndex(self.cache)
        fake = FakeOCR()
        index.ingest([self.image_a], ocr_runner=fake)
        index.review(self.image_a, note="old version ok")
        self.assertEqual(index.query(pending_only=True)["matched"], 0)

        Image.new("RGB", (120, 40), (1, 2, 3)).save(self.image_a, format="PNG")
        report = index.ingest([self.image_a], ocr_runner=fake)
        self.assertEqual(report["ocr_new"], 1)
        self.assertEqual(report["pending_review"], 1)
        detail = index.get(str(self.image_a.resolve()))
        self.assertFalse(detail["reviewed"])
        self.assertEqual(detail["note"], "")
        self.assertEqual(detail["sha256"], sha256_file(self.image_a))

    def test_ocr_failure_is_per_image_and_unavailable_does_not_raise(self) -> None:
        index = MediaIndex(self.cache)

        def flaky(paths: list[Path]) -> dict[str, list[dict]]:
            good = {}
            for path in paths:
                if path.name == self.image_b.name:
                    raise RuntimeError("boom on b")
                good[sha256_file(path)] = [{"text": "ok", "confidence": 1.0, "bbox": [0, 0, 1, 1]}]
            return good

        report = index.ingest([self.image_a, self.image_b], ocr_runner=flaky)
        self.assertEqual(report["status"], "PASS")
        self.assertEqual(report["ocr_errors"], 1)
        a_detail = index.get(str(self.image_a.resolve()))
        b_detail = index.get(str(self.image_b.resolve()))
        self.assertEqual(a_detail["ocr_status"], "ok")
        self.assertEqual(a_detail["ocr"][0]["text"], "ok")
        self.assertTrue(b_detail["ocr_status"].startswith("error:"))
        self.assertEqual(b_detail["ocr"], [])

        with mock.patch.object(sys, "platform", "linux"):
            unavailable = index.ingest([self._make_image("c.png", (9, 9, 9))])
        self.assertEqual(unavailable["status"], "PASS")
        c_sha = sha256_file(self.work / "c.png")
        self.assertEqual(index.get(str((self.work / "c.png").resolve()))["ocr_status"], "unavailable")
        self.assertTrue(c_sha)

    def test_failed_ocr_is_retried_on_next_ingest(self) -> None:
        index = MediaIndex(self.cache)
        image = self.image_b

        def fail_once(paths: list[Path]) -> dict[str, list[dict]]:
            raise RuntimeError("temporary OCR failure")

        first = index.ingest([image], ocr_runner=fail_once)
        self.assertEqual(first["ocr_errors"], 1)
        second = index.ingest(
            [image],
            ocr_runner=lambda paths: {sha256_file(paths[0]): [{"text": "Recovered", "confidence": 0.99, "bbox": [1, 2, 10, 12]}]},
        )
        self.assertEqual(second["ocr_new"], 1)
        detail = index.get(str(image.resolve()))
        self.assertEqual(detail["ocr_status"], "ok")
        self.assertEqual(detail["ocr"][0]["text"], "Recovered")


if __name__ == "__main__":
    unittest.main()
