"""Self-contained synthetic test for ported thesis_fast docx_batch & pipeline on unpacked directories."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "examples"))

from adk.opc import unpack_docx  # noqa: E402
from adk.verify_ooxml import verify_docx  # noqa: E402
from demo_all import make_demo_docx, make_english_figure  # noqa: E402


class ThesisFastBatchCleanTests(unittest.TestCase):
    def test_docx_batch_transaction_and_audit_on_synthetic_dir(self):
        tmp = Path(tempfile.mkdtemp(prefix="adk_tf_batch_"))
        self.addCleanup(lambda: __import__("shutil").rmtree(tmp, ignore_errors=True))
        fig = tmp / "fig.png"
        make_english_figure(fig)
        src_docx = tmp / "src.docx"
        make_demo_docx(src_docx, fig)
        input_dir = tmp / "input_unpacked"
        unpack_docx(src_docx, input_dir)

        manifest = {
            "version": 1,
            "input_unpacked": str(input_dir),
            "output_unpacked": str(tmp / "out_unpacked"),
            "operations": [
                {"id": "p1", "type": "replace_paragraph", "para_id": "01000030",
                 "original": "表 1.1  不同策略的维护结果", "revised": "表 1.1  替换后的题注文本"},
            ],
        }
        mpath = tmp / "manifest.json"
        mpath.write_text(json.dumps(manifest, ensure_ascii=False), encoding="utf-8")
        env = {"PYTHONPATH": str(ROOT / "src" / "thesis_fast"), "PATH": "/usr/bin:/bin:/usr/local/bin"}
        import os
        env["PATH"] = os.environ.get("PATH", env["PATH"])
        proc = subprocess.run([sys.executable, str(ROOT / "src" / "thesis_fast" / "cli.py"), "docx", str(mpath), "--report", str(tmp / "tx.json")],
                              env=env, capture_output=True, text=True)
        self.assertEqual(proc.returncode, 0, f"{proc.stdout} {proc.stderr}")

        audit = subprocess.run([sys.executable, str(ROOT / "src" / "thesis_fast" / "cli.py"), "audit", str(tmp / "tx.json")],
                               env=env, capture_output=True, text=True)
        self.assertEqual(audit.returncode, 0, f"{audit.stdout} {audit.stderr}")

        # 打包后再过自包含 XSD 验证
        import zipfile
        out_zip = tmp / "out.docx"
        with zipfile.ZipFile(out_zip, "w", zipfile.ZIP_DEFLATED) as z:
            for f in sorted((tmp / "out_unpacked").rglob("*")):
                if f.is_file():
                    z.write(f, str(f.relative_to(tmp / "out_unpacked")))
        v = verify_docx(out_zip)
        self.assertTrue(v["ok"], v)


if __name__ == "__main__":
    unittest.main()
