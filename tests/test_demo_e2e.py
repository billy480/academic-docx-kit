"""End-to-end integration test running examples/demo_all.py on synthetic data."""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "examples"))

from demo_all import run_demo  # noqa: E402


class DemoE2ETest(unittest.TestCase):
    def test_full_demo_pipeline(self):
        tmp = Path(tempfile.mkdtemp(prefix="adk_e2e_"))
        self.addCleanup(lambda: __import__("shutil").rmtree(tmp, ignore_errors=True))
        s = run_demo(tmp / "demo")
        self.assertTrue(s["ok"])
        self.assertTrue(s["raster_ok"])
        self.assertEqual(s["formula"]["formulas"], 6)
        self.assertEqual(s["formula"]["iterations"] >= 1, True)
        self.assertEqual(s["tables_overflow_risk"], 0)
        self.assertEqual(s["split_created_tables"], 3)
        self.assertTrue(s["text_cached_second_run"])
        self.assertGreaterEqual(s["style_before_hard"], 1)
        self.assertEqual(s["style_after_hard"], 0)
        self.assertTrue(s["math_equal_after_all_edits"])


if __name__ == "__main__":
    unittest.main()
