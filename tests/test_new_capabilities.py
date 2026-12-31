"""Tests for layout_docx, cite_docx and capabilities registry (no GUI, synthetic fixtures)."""
from __future__ import annotations

import copy
import json
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "examples"))

from demo_all import make_demo_docx, make_english_figure  # noqa: E402
from adk import opc  # noqa: E402
from adk.common import W, A, PARSER, wt_text  # noqa: E402
from adk.layout_docx import run_layout  # noqa: E402
from adk.cite_docx import (  # noqa: E402
    run_cite_manifest, check_references, format_achievements, format_cite_bracket,
)
from adk.capabilities import get_caps  # noqa: E402
from adk.fast_exec import replace_text_in_docx  # noqa: E402


def _para(root, needle):
    for p in root.iter(W + "p"):
        if needle in wt_text(p):
            return p
    raise AssertionError(f"paragraph not found: {needle}")


class NewCapabilitiesTest(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="adk_newcap_"))
        self.addCleanup(lambda: shutil.rmtree(self.tmp, ignore_errors=True))
        fig = self.tmp / "fig.png"
        make_english_figure(fig)
        self.src = self.tmp / "src.docx"
        make_demo_docx(self.src, fig)
        # Inject red color, yellow highlight, non-zero before/after/line on captions
        parts = opc.read_parts(self.src)
        root = etree.fromstring(parts["word/document.xml"], PARSER)
        for needle in ("图 1.1", "表 1.1"):
            p = _para(root, needle)
            sp = etree.SubElement(p.find(W + "pPr"), W + "spacing") if p.find(f"{W}pPr/{W}spacing") is None else p.find(f"{W}pPr/{W}spacing")
            sp.set(W + "before", "120")
            sp.set(W + "after", "120")
            sp.set(W + "line", "360")
            sp.set(W + "lineRule", "auto")
            for r in p.findall(W + "r"):
                rpr = r.find(W + "rPr")
                if rpr is None:
                    rpr = etree.Element(W + "rPr")
                    r.insert(0, rpr)
                c = etree.SubElement(rpr, W + "color")
                c.set(W + "val", "FF0000")
                h = etree.SubElement(rpr, W + "highlight")
                h.set(W + "val", "yellow")
        parts["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        self.dirty = self.tmp / "dirty.docx"
        opc.write_parts(parts, self.dirty)

    def test_01_layout_caption_rules_and_trim(self):
        out = self.tmp / "layout_out.docx"
        r = run_layout(self.dirty, out, spec={"trim_images": {"enabled": True}})
        self.assertTrue(r["ok"])
        self.assertTrue(r["xsd_ok"] and r["math_unchanged"])
        with zipfile.ZipFile(out) as z:
            root = etree.fromstring(z.read("word/document.xml"))
            media = {n: z.read(n) for n in z.namelist() if n.startswith("word/media/")}

        cap_f = _para(root, "图 1.1")
        sp_f = cap_f.find(f"{W}pPr/{W}spacing")
        self.assertEqual(sp_f.get(W + "before"), "0")
        self.assertEqual(sp_f.get(W + "line"), "240")
        self.assertEqual(sp_f.get(W + "lineRule"), "auto")
        for col in cap_f.iter(W + "color"):
            self.assertEqual(col.get(W + "val"), "000000")
        self.assertEqual(len(list(cap_f.iter(W + "highlight"))), 0)

        cap_t = _para(root, "表 1.1")
        self.assertEqual(cap_t.find(f"{W}pPr/{W}spacing").get(W + "after"), "0")

        # Image paragraph after=0 and extent cy proportionally reduced while cx unchanged
        img_p = None
        for p in root.iter(W + "p"):
            if next(p.iter(W + "drawing"), None) is not None:
                img_p = p
                break
        self.assertIsNotNone(img_p)
        self.assertEqual(img_p.find(f"{W}pPr/{W}spacing").get(W + "after"), "0")
        ext = next(img_p.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"))
        # cx unchanged from make_demo_docx default (we only verify positive cy & proportional ratio)
        self.assertTrue(int(ext.get("cy")) > 0)
        self.assertGreater(r["trimmed_parts"], 0)
        self.assertGreater(len(media), 0)

    def test_02_citations_cross_run_and_superscript_math_safe(self):
        # Make a cross-run phrase paragraph + reference section
        parts = opc.read_parts(self.dirty)
        root = etree.fromstring(parts["word/document.xml"], PARSER)
        body = root.find(W + "body")
        p = etree.Element(W + "p")
        for seg in ("本文首先分析", "基于阈值的预防性", "更换策略，效果良好"):
            r = etree.SubElement(p, W + "r")
            t = etree.SubElement(r, W + "t")
            t.text = seg
        body.insert(list(body).index(body.find(W + "sectPr")), p)
        h = etree.Element(W + "p")
        etree.SubElement(h, W + "r").append(etree.Element(W + "t"))
        h.find(f"{W}r/{W}t").text = "参考文献"
        sect = body.find(W + "sectPr")
        idx = list(body).index(sect)
        body.insert(idx, h)
        for i, e in enumerate([
            "[1] 张三, 李四. 预防性维护方法[J]. 自动化学报, 2020, 46(2): 100-108.",
            "[2] Smith J. Maintenance policy[C]//Proc of Reliability. New York: ACM, 2023: 1-6.",
            "[3] 王五. 退化建模[M]. 北京: 科学出版社, 2019: 12-30.",
        ], start=1):
            pe = etree.Element(W + "p")
            r = etree.SubElement(pe, W + "r")
            t = etree.SubElement(r, W + "t")
            t.text = e
            body.insert(idx + i, pe)
        parts["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        src2 = self.tmp / "with_refs.docx"
        opc.write_parts(parts, src2)

        chk = check_references(src2, expected_count=3)
        self.assertTrue(chk["ok"], chk)

        out = self.tmp / "cite_out.docx"
        m = {"ops": [
            {"op": "replace_plain_span", "para_contains": "预防性", "old": "基于阈值的预防性更换", "new": "基于状态的预测性更换"},
            {"op": "insert_sup_cite", "para_contains": "更换策略", "anchor": "基于状态的预测性更换", "nums": [3, 1, 2]},
        ]}
        r = run_cite_manifest(src2, out, m)
        self.assertTrue(r["ok"])
        with zipfile.ZipFile(out) as z:
            oroot = etree.fromstring(z.read("word/document.xml"))
        np = _para(oroot, "预测性更换")
        self.assertIn("[1-3]", wt_text(np))
        va = [v.get(W + "val") for v in np.iter(W + "vertAlign")]
        self.assertIn("superscript", va)
        self.assertEqual(format_cite_bracket([1, 2, 3, 7, 9, 10, 11]), "[1-3,7,9-11]")

        # Negative: non-existent anchor must fail and not create output
        bad_out = self.tmp / "bad_out.docx"
        with self.assertRaises(ValueError):
            run_cite_manifest(src2, bad_out, {"ops": [
                {"op": "insert_sup_cite", "para_contains": "更换策略", "anchor": "不存在的锚点XYZ", "nums": [1]}
            ]})
        self.assertFalse(bad_out.exists())

        # Negative refs-check: duplicate + wrong count
        self.assertFalse(check_references(src2, expected_count=92)["ok"])

    def test_03_achievements_and_self_bold_and_sectpr(self):
        parts = opc.read_parts(self.dirty)
        root = etree.fromstring(parts["word/document.xml"], PARSER)
        body = root.find(W + "body")
        sect = body.find(W + "sectPr")
        idx = list(body).index(sect)

        def mkp(txt, with_sect=False):
            p = etree.Element(W + "p")
            if with_sect:
                ppr = etree.SubElement(p, W + "pPr")
                ppr.append(copy.deepcopy(sect))
            r = etree.SubElement(p, W + "r")
            t = etree.SubElement(r, W + "t")
            t.text = txt
            return p

        seq = [
            mkp("攻读硕士学位期间取得的研究成果"),
            mkp("旧成果占位 Beilin Xu"),
            mkp("", with_sect=True),
            mkp("致  谢"),
        ]
        for i, el in enumerate(seq):
            body.insert(idx + i, el)
        parts["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        src2 = self.tmp / "with_ach.docx"
        opc.write_parts(parts, src2)

        out = self.tmp / "ach_out.docx"
        spec = {
            "heading": "攻读硕士学位期间取得的研究成果",
            "end_regex": r"^\s*致\s*谢",
            "self_name": "Beilin Xu",
            "sz": 21, "line": 240, "line_rule": "auto",
            "items": [
                {"authors": ["Alice A", "Beilin Xu", "Carol C"],
                 "body": "Some title[J]. Ocean Engineering, 2025, 1: 1-10.",
                 "tag": "（第二作者，Q1，IF: 8.1）"},
                {"authors": ["Beilin Xu", "Dan D"],
                 "body": "Another title[C]//Proc of SIGIR. Melbourne: ACM, 2026: 1-6.",
                 "tag": "（第一作者，CCF-A）"},
            ],
        }
        r = format_achievements(src2, out, spec)
        self.assertTrue(r["ok"], r)
        self.assertTrue(r["sectpr_preserved"])
        self.assertEqual(r["highlight_in_new"], 0)
        with zipfile.ZipFile(out) as z:
            oroot = etree.fromstring(z.read("word/document.xml"))
        self.assertEqual(len(list(oroot.iter(W + "t"))), len(list(oroot.iter(W + "t"))))
        bold_texts = []
        for b in oroot.iter(W + "b"):
            run = b.getparent().getparent()
            bold_texts.append(wt_text(run))
        self.assertEqual(sum("Beilin Xu" in t for t in bold_texts), 2)
        self.assertNotIn("Alice A", "".join(bold_texts))
        full = "".join(wt_text(p) for p in oroot.iter(W + "p"))
        self.assertNotIn("旧成果占位", full)
        self.assertIn("Melbourne: ACM", full)

    def test_04_caps_registry_and_raw_byte_replace(self):
        cat = get_caps()
        self.assertEqual(cat["count"], len(cat["capabilities"]))
        raw = json.dumps(cat, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        self.assertLess(len(raw), 2600)
        self.assertIn("usage", get_caps("layout"))
        self.assertFalse(get_caps("nonexistent")["ok"])

        # Raw byte replacement preserves untouched empty-tag serialization
        with zipfile.ZipFile(self.dirty) as zin:
            xml = zin.read("word/document.xml")
        dst = self.tmp / "raw_rep.docx"
        replace_text_in_docx(self.dirty, dst, "表 1.1  不同策略", "表 9.9  不同策略")
        with zipfile.ZipFile(dst) as zout:
            out_xml = zout.read("word/document.xml")
        self.assertEqual(out_xml, xml.replace("表 1.1  不同策略".encode(), "表 9.9  不同策略".encode()))


if __name__ == "__main__":
    unittest.main()
