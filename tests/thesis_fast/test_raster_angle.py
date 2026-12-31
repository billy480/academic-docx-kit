#!/usr/bin/env python3
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image

TOOL = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(TOOL))
from raster import process_item  # noqa: E402


class RotatedRasterTests(unittest.TestCase):
    def test_rotated_label_respects_erase_and_bounds(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            work = Path(temporary)
            source = work / "source.png"
            Image.new("RGBA", (240, 160), "white").save(source)
            font = "/System/Library/Fonts/Supplemental/Songti.ttc"
            item = {
                "id": "rot", "source": str(source), "output": str(work / "out.png"),
                "erase": [[10, 10, 50, 150]],
                "labels": [{"text": "成本率", "at": [30, 80], "size": 18, "font": font, "angle": 90, "bounds": [10, 10, 50, 150]}],
            }
            result = process_item(item, work / "manifest.json", use_cache=False)
            self.assertEqual(result["status"], "rendered")
            box = result["text_boxes"][0]["bbox"]
            self.assertLess(box[2] - box[0], box[3] - box[1], "90-degree label should be taller than wide")

            item["erase"] = [[10, 70, 50, 90]]
            item["output"] = str(work / "blocked.png")
            with self.assertRaisesRegex(AssertionError, "outside authorized"):
                process_item(item, work / "manifest2.json", use_cache=False)
            self.assertFalse((work / "blocked.png").exists())


if __name__ == "__main__":
    unittest.main()
