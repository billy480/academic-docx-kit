"""Unit tests for adk.tables_docx and adk.split_table_docx (pure lxml fixtures)."""
from __future__ import annotations

import copy
import hashlib
import sys
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = str(ROOT / "src")
if SRC not in sys.path:
    sys.path.insert(0, SRC)

from lxml import etree  # noqa: E402

from adk.common import M, PARSER, W, W14, ensure_child, wt_text  # noqa: E402
from adk.opc import read_parts  # noqa: E402
from adk.split_table_docx import split_tables  # noqa: E402
from adk.tables_docx import format_tables, text_width_tw  # noqa: E402
from adk.verify_ooxml import verify_docx  # noqa: E402

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def sha256(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def make_p(text: str = "", style: str | None = None, pid: str | None = None):
    p = etree.Element(W + "p")
    if pid:
        p.set(W14 + "paraId", pid)
    if style:
        ppr = ensure_child(p, "pPr")
        ps = ensure_child(ppr, "pStyle")
        ps.set(W + "val", style)
    if text:
        r = etree.SubElement(p, W + "r")
        t = etree.SubElement(r, W + "t")
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text
    return p


def make_math_p(mtext: str, prefix_text: str = "", pid: str | None = None):
    p = make_p(prefix_text, pid=pid)
    om = etree.SubElement(p, M + "oMath")
    mr = etree.SubElement(om, M + "r")
    mt = etree.SubElement(mr, M + "t")
    mt.text = mtext
    return p


def make_cell(text: str, width: int = 1000, fit_text: bool = False, first_line: int = 0, math: bool = False):
    tc = etree.Element(W + "tc")
    tcpr = etree.SubElement(tc, W + "tcPr")
    tcw = etree.SubElement(tcpr, W + "tcW")
    tcw.set(W + "w", str(width))
    tcw.set(W + "type", "dxa")
    if fit_text:
        ft = etree.SubElement(tcpr, W + "tcFitText")
        ft.set(W + "val", "1")
    p = etree.SubElement(tc, W + "p")
    if first_line:
        ppr = etree.SubElement(p, W + "pPr")
        ind = etree.SubElement(ppr, W + "ind")
        ind.set(W + "firstLine", str(first_line))
    if math:
        om = etree.SubElement(p, M + "oMath")
        mr = etree.SubElement(om, M + "r")
        mt = etree.SubElement(mr, M + "t")
        mt.text = text
    elif text:
        r = etree.SubElement(p, W + "r")
        t = etree.SubElement(r, W + "t")
        t.text = text
    return tc


def make_tbl(grid: list[int], data: list[list[str]], messy: bool = False, math_first_row: bool = False):
    tbl = etree.Element(W + "tbl")
    tblpr = etree.SubElement(tbl, W + "tblPr")
    tblw = etree.SubElement(tblpr, W + "tblW")
    tblw.set(W + "w", str(sum(grid)))
    tblw.set(W + "type", "dxa")
    borders = etree.SubElement(tblpr, W + "tblBorders")
    for side, val in (("top", "single"), ("left", "single"), ("bottom", "single"),
                      ("right", "single"), ("insideH", "single"), ("insideV", "single")):
        b = etree.SubElement(borders, W + side)
        b.set(W + "val", val)
        b.set(W + "sz", "4")
    grid_el = etree.SubElement(tbl, W + "tblGrid")
    for w in grid:
        gc = etree.SubElement(grid_el, W + "gridCol")
        gc.set(W + "w", str(w))
    for r_idx, row_vals in enumerate(data):
        tr = etree.SubElement(tbl, W + "tr")
        for c_idx, val in enumerate(row_vals):
            tc = make_cell(
                val, width=grid[c_idx] if c_idx < len(grid) else 1000,
                fit_text=messy, first_line=240 if messy else 0,
                math=math_first_row and r_idx == 1,
            )
            tr.append(tc)
    return tbl


def build_docx(path: Path, body_children: list, styles_extra: bool = True) -> Path:
    nsmap = {
        "w": W[1:-1],
        "m": M[1:-1],
        "r": R_NS,
        "w14": W14[1:-1],
        "mc": MC_NS,
    }
    doc = etree.Element(W + "document", nsmap=nsmap)
    doc.set(f"{{{MC_NS}}}Ignorable", "w14")
    body = etree.SubElement(doc, W + "body")
    for ch in body_children:
        body.append(ch)
    sect = etree.SubElement(body, W + "sectPr")
    pgsz = etree.SubElement(sect, W + "pgSz")
    pgsz.set(W + "w", "11906")
    pgsz.set(W + "h", "16838")
    pgmar = etree.SubElement(sect, W + "pgMar")
    pgmar.set(W + "top", "1440")
    pgmar.set(W + "right", "1418")
    pgmar.set(W + "bottom", "1440")
    pgmar.set(W + "left", "1418")

    ct = etree.Element(f"{{{CT_NS}}}Types", nsmap={None: CT_NS})
    for ext, ctype in (
        ("rels", "application/vnd.openxmlformats-package.relationships+xml"),
        ("xml", "application/xml"),
    ):
        d = etree.SubElement(ct, f"{{{CT_NS}}}Default")
        d.set("Extension", ext)
        d.set("ContentType", ctype)
    for part, ctype in (
        ("/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
        ("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"),
    ):
        o = etree.SubElement(ct, f"{{{CT_NS}}}Override")
        o.set("PartName", part)
        o.set("ContentType", ctype)

    rels_root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})
    rel1 = etree.SubElement(rels_root, f"{{{REL_NS}}}Relationship")
    rel1.set("Id", "rId1")
    rel1.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument")
    rel1.set("Target", "word/document.xml")

    doc_rels = etree.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})
    srel = etree.SubElement(doc_rels, f"{{{REL_NS}}}Relationship")
    srel.set("Id", "rId1")
    srel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles")
    srel.set("Target", "styles.xml")

    styles = etree.Element(W + "styles", nsmap={"w": W[1:-1]})
    st1 = etree.SubElement(styles, W + "style")
    st1.set(W + "type", "paragraph")
    st1.set(W + "default", "1")
    st1.set(W + "styleId", "Normal")
    nm1 = etree.SubElement(st1, W + "name")
    nm1.set(W + "val", "Normal")
    if styles_extra:
        st2 = etree.SubElement(styles, W + "style")
        st2.set(W + "type", "paragraph")
        st2.set(W + "styleId", "Caption")
        nm2 = etree.SubElement(st2, W + "name")
        nm2.set(W + "val", "caption")

    parts = {
        "[Content_Types].xml": etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True),
        "_rels/.rels": etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True),
        "word/document.xml": etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True),
        "word/_rels/document.xml.rels": etree.tostring(doc_rels, xml_declaration=True, encoding="UTF-8", standalone=True),
        "word/styles.xml": etree.tostring(styles, xml_declaration=True, encoding="UTF-8", standalone=True),
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(path), "w", compression=zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def body_tbls(root):
    return root.find(W + "body").findall(W + "tbl")


def tbl_text_rows(tbl):
    return [
        ["".join(t.text or "" for t in tc.iter(W + "t")) for tc in tr.findall(W + "tc")]
        for tr in tbl.findall(W + "tr")
    ]


class TablesTestCase(unittest.TestCase):
    def setUp(self):
        import tempfile
        self._tmp = tempfile.TemporaryDirectory(prefix="adk_tables_test_")
        self.tmp = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def _read_root(self, docx: Path):
        return etree.fromstring(read_parts(docx)["word/document.xml"], parser=PARSER)


class FormatTablesTests(TablesTestCase):
    def _fixture(self) -> Path:
        t0 = make_tbl(
            [2200, 2200, 2200],
            [["指标", "数值", "备注"], ["压力", "3.5", "正常"], ["温度", "42", "稳定"]],
            messy=True,
        )
        long_hdr = "极端非平稳工况下考虑多源耦合不确定性的长期预测误差标准差指标"
        t1 = make_tbl(
            [2000, 2000, 2000],
            [["序号", long_hdr, "单位"], ["1", "0.018", "MPa"], ["2", "0.021", "MPa"], ["3", "0.019", "MPa"]],
        )
        t2 = make_tbl(
            [2200, 2200, 2200],
            [["公式", "符号", "编号"], ["x", "y", "(3-1)"], ["a", "b", "(3-2)"]],
            math_first_row=True,
        )
        children = [
            make_p("表 3.1  普通数据表", style="Caption", pid="00000011"),
            t0,
            make_p("表 3.2  超长表头数据表", style="Caption", pid="00000012"),
            t1,
            make_p("公式排版三栏表", pid="00000013"),
            t2,
        ]
        src = build_docx(self.tmp / "in.docx", children)
        self.assertTrue(verify_docx(src)["ok"], verify_docx(src))
        return src

    def test_select_normal_table_only(self):
        src = self._fixture()
        orig_root = self._read_root(src)
        orig_tables = body_tbls(orig_root)
        t1_before = etree.tostring(orig_tables[1])
        t2_before = etree.tostring(orig_tables[2])
        src_hash = sha256(src)

        out = self.tmp / "out.docx"
        res = format_tables(src, out, {"caption_regex": r"^表\s*3\.1"})
        self.assertTrue(res["ok"], res)
        self.assertEqual(res["tables"], 1)
        self.assertEqual(sha256(src), src_hash, "input must never be modified")

        root = self._read_root(out)
        tbls = body_tbls(root)
        self.assertEqual(len(tbls), 3)
        t0 = tbls[0]
        tblpr = t0.find(W + "tblPr")
        self.assertEqual(tblpr.find(W + "tblLayout").get(W + "type"), "fixed")
        tw = tblpr.find(W + "tblW")
        self.assertEqual(tw.get(W + "type"), "dxa")
        self.assertEqual(tw.get(W + "w"), "9070")
        self.assertEqual(tblpr.find(W + "jc").get(W + "val"), "center")

        borders = tblpr.find(W + "tblBorders")
        self.assertEqual(borders.find(W + "top").get(W + "val"), "single")
        self.assertEqual(borders.find(W + "top").get(W + "sz"), "12")
        self.assertEqual(borders.find(W + "bottom").get(W + "val"), "single")
        self.assertEqual(borders.find(W + "insideV").get(W + "val"), "nil")
        self.assertEqual(borders.find(W + "insideH").get(W + "val"), "nil")
        self.assertEqual(borders.find(W + "left").get(W + "val"), "nil")
        self.assertEqual(borders.find(W + "right").get(W + "val"), "nil")

        rows = t0.findall(W + "tr")
        for r_i, tr in enumerate(rows):
            trpr = tr.find(W + "trPr")
            self.assertIsNotNone(trpr.find(W + "cantSplit"))
            if r_i == 0:
                self.assertIsNotNone(trpr.find(W + "tblHeader"))
            for tc in tr.findall(W + "tc"):
                tcpr = tc.find(W + "tcPr")
                self.assertEqual(tcpr.find(W + "noWrap").get(W + "val"), "1")
                self.assertIsNone(tcpr.find(W + "tcFitText"))
                if r_i == 0:
                    self.assertEqual(tcpr.find(W + "tcBorders").find(W + "bottom").get(W + "val"), "single")
                for p in tc.findall(W + "p"):
                    ind = p.find(W + "pPr/" + W + "ind")
                    self.assertEqual(ind.get(W + "firstLine"), "0")
                    self.assertEqual(ind.get(W + "firstLineChars"), "0")

        grid_w = [int(gc.get(W + "w")) for gc in t0.findall(W + "tblGrid/" + W + "gridCol")]
        self.assertEqual(sum(grid_w), 9070)
        for tr in rows:
            row_sum = sum(int(tc.find(W + "tcPr/" + W + "tcW").get(W + "w")) for tc in tr.findall(W + "tc"))
            self.assertEqual(row_sum, 9070)

        # Unselected tables byte-identical in serialized XML.
        self.assertEqual(etree.tostring(tbls[1]), t1_before)
        self.assertEqual(etree.tostring(tbls[2]), t2_before)

        v = verify_docx(out, baseline=src, expect_math_unchanged=True)
        self.assertTrue(v["ok"], v)
        self.assertTrue(v["math_equal"])
        self.assertIsInstance(res["overflow_risk_count"], int)
        self.assertLessEqual(len(res["overflow_risk"]), 5)

    def test_chapter_selection_skips_math_and_font_size(self):
        src = self._fixture()
        orig_t2 = etree.tostring(body_tbls(self._read_root(src))[2])
        out = self.tmp / "out_ch.docx"
        res = format_tables(src, out, {
            "chapter": 3,
            "font_size_pt": 10.5,
            "border_header_sz": 6,
            "width_mode": "pct",
        })
        self.assertTrue(res["ok"], res)
        self.assertEqual(res["tables"], 2)
        root = self._read_root(out)
        tbls = body_tbls(root)
        self.assertEqual(etree.tostring(tbls[2]), orig_t2)
        self.assertEqual(tbls[0].find(W + "tblPr/" + W + "tblW").get(W + "type"), "pct")
        self.assertEqual(tbls[0].find(W + "tblPr/" + W + "tblW").get(W + "w"), "5000")
        for tc in tbls[0].findall(W + "tr")[0].findall(W + "tc"):
            tcb = tc.find(W + "tcPr").find(W + "tcBorders")
            self.assertEqual(tcb.find(W + "bottom").get(W + "sz"), "6")
        r = tbls[1].find(".//" + W + "r")
        self.assertEqual(r.find(W + "rPr/" + W + "sz").get(W + "val"), "21")
        self.assertEqual(r.find(W + "rPr/" + W + "szCs").get(W + "val"), "21")
        self.assertTrue(verify_docx(out, baseline=src, expect_math_unchanged=True)["ok"])

        # Selecting only the math table yields empty selection -> ValueError, no output.
        out2 = self.tmp / "out_math_only.docx"
        with self.assertRaises(ValueError):
            format_tables(src, out2, {"table_indices": [2]})
        self.assertFalse(out2.exists())

        # input == output refused
        with self.assertRaises(ValueError):
            format_tables(src, src, {})

    def test_text_width_from_custom_sectpr(self):
        t = make_tbl([1500, 1500], [["A", "B"], ["1", "2"]])
        sect = etree.Element(W + "sectPr")
        pgsz = etree.SubElement(sect, W + "pgSz")
        pgsz.set(W + "w", "10000")
        pgmar = etree.SubElement(sect, W + "pgMar")
        pgmar.set(W + "left", "1000")
        pgmar.set(W + "right", "1200")
        src = build_docx(self.tmp / "s.docx", [t])
        root_in = self._read_root(src)
        body = root_in.find(W + "body")
        for s in body.findall(W + "sectPr"):
            body.remove(s)
        body.append(sect)
        from adk.opc import patch_docx
        patch_docx(src, src, {"word/document.xml": etree.tostring(root_in, xml_declaration=True, encoding="UTF-8", standalone=True)})
        self.assertEqual(text_width_tw(self._read_root(src)), 7800)
        out = self.tmp / "s_out.docx"
        res = format_tables(src, out, {})
        self.assertTrue(res["ok"], res)
        grid_w = [int(gc.get(W + "w")) for gc in body_tbls(self._read_root(out))[0].findall(W + "tblGrid/" + W + "gridCol")]
        self.assertEqual(sum(grid_w), 7800)


class SplitTablesTests(TablesTestCase):
    def _fixture(self, ref_text="如表 4.7 和表 4.8 所示，另见表 4.9。", extra_math_p=True) -> Path:
        t_src = make_tbl(
            [1500, 1800, 1800, 1800],
            [
                ["工况", "策略", "成本率", "耗时"],
                ["工况 1", "A1", "0.12", "10"],
                ["工况 2", "B2", "0.23", "20"],
                ["工况 3", "C3", "0.34", "30"],
            ],
        )
        small = lambda hdr: make_tbl([2500, 2500], [[hdr, "值"], ["a", "1"]])
        children = [
            make_p("表 4.6  前序表", style="Caption", pid="00000021"),
            small("前"),
            make_p("表 4.7  测试成本率表", style="Caption", pid="00000022"),
            t_src,
            make_p(ref_text, pid="00000023"),
            make_p("表 4.8  后续表", style="Caption", pid="00000024"),
            small("后"),
            make_p("表 4.9  再后表", style="Caption", pid="00000025"),
            small("再"),
            make_p("跨章引用见表 5.1，且表 4.6 不变。", pid="00000026"),
            make_p("表 5.1  跨章表", style="Caption", pid="00000027"),
            small("跨"),
        ]
        if extra_math_p:
            mp = make_math_p("alpha+beta", prefix_text="公式变量与表 4.8 对应：", pid="00000028")
            children.append(mp)
        src = build_docx(self.tmp / "in.docx", children)
        v = verify_docx(src)
        self.assertTrue(v["ok"], v)
        return src

    def test_split_by_column_and_renumber(self):
        src = self._fixture()
        src_hash = sha256(src)
        orig_root = self._read_root(src)
        orig_mt = [t.text or "" for t in orig_root.iter(M + "t")]

        out = self.tmp / "out.docx"
        # Pre-existing output should be backed up before replacement.
        out.write_bytes(b"pre-existing")
        res = split_tables(src, out, {
            "caption_match": "表 4.7  测试成本率表",
            "group_by_col": 0,
            "groups": "auto",
            "drop_group_col": True,
        })
        self.assertTrue(res["ok"], res)
        self.assertEqual(res["splits_done"], 1)
        self.assertEqual(res["created_tables"], 3)
        self.assertEqual(res["renumbered_captions"], 2)
        self.assertTrue((out.parent / "backups").exists() and list((out.parent / "backups").glob("*.docx")))
        self.assertEqual(sha256(src), src_hash, "input file must be byte-identical")

        root = self._read_root(out)
        body = root.find(W + "body")
        children = list(body)
        tbls = body_tbls(root)
        # Original 5 body tables; 4.7 replaced by 3 -> 7 body tables.
        self.assertEqual(len(tbls), 7)

        # Locate the three new captions and their tables.
        new_caps = []
        new_tbls = []
        for ch in children:
            if ch.tag == W + "p":
                txt = wt_text(ch)
                for num in ("4.7", "4.8", "4.9"):
                    if txt.startswith(f"表 {num}  ") and "工况" in txt:
                        new_caps.append(txt)
                        nxt = ch.getnext()
                        self.assertEqual(nxt.tag, W + "tbl")
                        new_tbls.append(nxt)
        self.assertEqual(len(new_tbls), 3, new_caps)
        self.assertTrue(new_caps[0].startswith("表 4.7"), new_caps)
        self.assertTrue(new_caps[1].startswith("表 4.8"), new_caps)
        self.assertTrue(new_caps[2].startswith("表 4.9"), new_caps)

        # Style pStyle preserved on cloned captions.
        for cap_el in children:
            if cap_el.tag == W + "p" and wt_text(cap_el) in new_caps:
                self.assertEqual(cap_el.find(W + "pPr/" + W + "pStyle").get(W + "val"), "Caption")
                self.assertIsNone(cap_el.find(".//" + W + "fldChar"))

        expected_data = [
            [["策略", "成本率", "耗时"], ["A1", "0.12", "10"]],
            [["策略", "成本率", "耗时"], ["B2", "0.23", "20"]],
            [["策略", "成本率", "耗时"], ["C3", "0.34", "30"]],
        ]
        for idx, sub in enumerate(new_tbls):
            self.assertEqual(tbl_text_rows(sub), expected_data[idx])
            self.assertEqual(len(sub.findall(W + "tblGrid/" + W + "gridCol")), 3)
            for tr in sub.findall(W + "tr"):
                self.assertEqual(len(tr.findall(W + "tc")), 3)
            # Total grid width preserved (sum of original 4 cols = 6900).
            gw = [int(gc.get(W + "w")) for gc in sub.findall(W + "tblGrid/" + W + "gridCol")]
            self.assertEqual(sum(gw), 6900)

        # All captions immediately followed by a w:tbl in body.
        caption_texts = [
            wt_text(ch) for ch in children
            if ch.tag == W + "p" and ch.getnext() is not None and ch.getnext().tag == W + "tbl"
        ]
        self.assertEqual(
            caption_texts,
            [
                "表 4.6  前序表",
                new_caps[0],
                new_caps[1],
                new_caps[2],
                "表 4.10  后续表",
                "表 4.11  再后表",
                "表 5.1  跨章表",
            ],
        )

        # Body references single-pass updated, no cascading.
        texts = [wt_text(p) for p in body.findall(W + "p")]
        self.assertIn("如表 4.7 和表 4.10 所示，另见表 4.11。", texts)
        self.assertIn("跨章引用见表 5.1，且表 4.6 不变。", texts)
        math_ps = [p for p in body.findall(W + "p") if p.find(".//" + M + "oMath") is not None]
        self.assertEqual(len(math_ps), 1)
        self.assertIn("表 4.10", wt_text(math_ps[0]))
        self.assertEqual([t.text or "" for t in root.iter(M + "t")], orig_mt)

        v = verify_docx(out, baseline=src, expect_math_unchanged=True)
        self.assertTrue(v["ok"], v)
        self.assertTrue(v["math_equal"])

    def test_range_policy_overrides_row_ranges_and_template(self):
        # 1) range self_ref_policy + ref_overrides
        src = self._fixture()
        out1 = self.tmp / "out_range.docx"
        r1 = split_tables(src, out1, {
            "caption_match": r"表\s*4\.7",
            "match_type": "regex",
            "group_by_col": 0,
            "self_ref_policy": "range",
        })
        self.assertTrue(r1["ok"], r1)
        texts1 = [wt_text(p) for p in self._read_root(out1).find(W + "body").findall(W + "p")]
        self.assertIn("如表 4.7–4.9 和表 4.10 所示，另见表 4.11。", texts1)

        out2 = self.tmp / "out_override.docx"
        r2 = split_tables(src, out2, {
            "caption_match": "表 4.7  测试成本率表",
            "group_by_col": 0,
            "self_ref_policy": "range",
            "ref_overrides": {"如表 4.7 和表 4.8 所示": "分别见表 4.7—表 4.9"},
        })
        self.assertTrue(r2["ok"], r2)
        texts2 = [wt_text(p) for p in self._read_root(out2).find(W + "body").findall(W + "p")]
        self.assertIn("分别见表 4.7—表 4.9，另见表 4.11。", texts2)

    def test_row_ranges_and_multi_split_and_single_level(self):
        # row_ranges split + style_template_caption + two simultaneous splits
        t = make_tbl(
            [1200, 1200, 1200],
            [["方法", "精度", "速度"], ["M1", "90", "10"], ["M2", "91", "11"], ["M3", "92", "12"], ["M4", "93", "13"]],
        )
        t_tpl = make_tbl([3000, 1000, 1000], [["模板", "B", "C"], ["x", "y", "z"]])
        t2 = make_tbl(
            [1500, 2000],
            [["工况", "值"], ["甲", "1"], ["乙", "2"]],
        )
        children = [
            make_p("表 2.2  检测方法对比", style="Caption", pid="00000031"),
            t,
            make_p("表 2.9  模板表", style="Caption", pid="00000032"),
            t_tpl,
            make_p("表 2.10  工况表", style="Caption", pid="00000033"),
            t2,
            make_p("见表 2.2、表 2.10 与表 2.11 之外的表 2.99。", pid="00000034"),
        ]
        src = build_docx(self.tmp / "multi_in.docx", children)
        self.assertTrue(verify_docx(src)["ok"])
        out = self.tmp / "multi_out.docx"
        res = split_tables(src, out, {
            "splits": [
                {
                    "caption_match": "表 2.2  检测方法对比",
                    "row_ranges": [[0, 2], [2, 4]],
                    "captions": ["表 2.2  前半方法", "表 2.3  后半方法"],
                    "style_template_caption": "表 2.9  模板表",
                },
                {
                    "caption_match": "表 2.10  工况表",
                    "group_by_col": 0,
                    "groups": [{"label": "甲类", "value": "甲"}, {"label": "乙类", "value": "乙"}],
                    "self_ref_policy": "first",
                },
            ]
        })
        self.assertTrue(res["ok"], res)
        self.assertEqual(res["splits_done"], 2)
        self.assertEqual(res["created_tables"], 4)

        root = self._read_root(out)
        body = root.find(W + "body")
        tbls = body_tbls(root)
        # Original 3 tables: t (5 rows, 3 cols) -> 2 tables of (3 rows, 3 cols); t2 -> 2 tables of (2 rows, 1 col)
        # plus template table unchanged => total 5 body tables.
        self.assertEqual(len(tbls), 5)
        # Subtables of t copied template tblPr/grid ratios scaled to original total width (3600):
        # template widths [3000,1000,1000] ratios -> [2160,720,720].
        sub_a, sub_b = tbls[0], tbls[1]
        gw_a = [int(gc.get(W + "w")) for gc in sub_a.findall(W + "tblGrid/" + W + "gridCol")]
        self.assertEqual(gw_a, [2160, 720, 720])
        self.assertEqual(tbl_text_rows(sub_a), [["方法", "精度", "速度"], ["M1", "90", "10"], ["M2", "91", "11"]])
        self.assertEqual(tbl_text_rows(sub_b), [["方法", "精度", "速度"], ["M3", "92", "12"], ["M4", "93", "13"]])

        # Number sequence: 2.2, 2.3 (sub of 2.2), 2.4 (old 2.9 shifted by +2 from split1? check math!)
        # Split 1: original 2.2 K=2 delta=+1 -> old 2.9 -> 2.10, old 2.10 (split 2 source):
        #   split 2 orig seq 10: base_seq = 10 + 1 (from split 2.2 delta 1) = 11 -> new subtables 2.11, 2.12.
        #   Original non-split 2.9: new_s = 9 + 1 = 10 -> 表 2.10 (template caption becomes 表 2.10  模板表).
        cap_texts = [
            wt_text(ch) for ch in body
            if ch.tag == W + "p" and ch.getnext() is not None and ch.getnext().tag == W + "tbl"
        ]
        self.assertEqual(
            cap_texts,
            ["表 2.2  前半方法", "表 2.3  后半方法", "表 2.10  模板表", "表 2.11  甲类 工况表", "表 2.12  乙类 工况表"],
            cap_texts,
        )
        texts = [wt_text(p) for p in body.findall(W + "p")]
        # self_ref_policy="first" maps 表 2.10 (original split source) -> first subtable 2.11.
        self.assertIn("见表 2.2、表 2.11 与表 2.11 之外的表 2.99。", texts)
        self.assertTrue(verify_docx(out, baseline=src, expect_math_unchanged=True)["ok"])

    def test_single_level_numbering(self):
        t = make_tbl([1500, 1500], [["条件", "值"], ["1", "10"], ["2", "20"]])
        small = make_tbl([1500, 1500], [["k", "v"], ["a", "1"]])
        children = [
            make_p("表 7  单层编号表", style="Caption", pid="00000041"),
            t,
            make_p("如表 7 和表 8 所示。", pid="00000042"),
            make_p("表 8  下一表", style="Caption", pid="00000043"),
            small,
        ]
        src = build_docx(self.tmp / "sl_in.docx", children)
        out = self.tmp / "sl_out.docx"
        res = split_tables(src, out, {"caption_match": "表 7  单层编号表", "group_by_col": 0})
        self.assertTrue(res["ok"], res)
        root = self._read_root(out)
        body = root.find(W + "body")
        cap_texts = [
            wt_text(ch) for ch in body
            if ch.tag == W + "p" and ch.getnext() is not None and ch.getnext().tag == W + "tbl"
        ]
        self.assertTrue(cap_texts[0].startswith("表 7"), cap_texts)
        self.assertTrue(cap_texts[1].startswith("表 8"), cap_texts)
        self.assertEqual(cap_texts[2], "表 9  下一表")
        texts = [wt_text(p) for p in body.findall(W + "p")]
        self.assertIn("如表 7 和表 9 所示。", texts)
        self.assertTrue(verify_docx(out)["ok"])

    def test_seq_field_notice_and_input_protection(self):
        # Caption with SEQ complex field + table_index locating.
        src = self._fixture()
        root_in = self._read_root(src)
        cap_p = None
        for p in root_in.find(W + "body").findall(W + "p"):
            if wt_text(p).startswith("表 4.7"):
                cap_p = p
                break
        for ch in list(cap_p):
            if ch.tag != W + "pPr":
                cap_p.remove(ch)
        r1 = etree.SubElement(cap_p, W + "r")
        f1 = etree.SubElement(r1, W + "fldChar")
        f1.set(W + "fldCharType", "begin")
        r2 = etree.SubElement(cap_p, W + "r")
        ins = etree.SubElement(r2, W + "instrText")
        ins.text = " SEQ 表 \\* ARABIC "
        r3 = etree.SubElement(cap_p, W + "r")
        f2 = etree.SubElement(r3, W + "fldChar")
        f2.set(W + "fldCharType", "separate")
        r4 = etree.SubElement(cap_p, W + "r")
        t4 = etree.SubElement(r4, W + "t")
        t4.text = "表 4.7  测试成本率表"
        r5 = etree.SubElement(cap_p, W + "r")
        f3 = etree.SubElement(r5, W + "fldChar")
        f3.set(W + "fldCharType", "end")
        from adk.opc import patch_docx
        patch_docx(src, src, {"word/document.xml": etree.tostring(root_in, xml_declaration=True, encoding="UTF-8", standalone=True)})

        out = self.tmp / "seq_out.docx"
        # table_index: tables in body are [4.6 tbl (0), 4.7 tbl (1), ...] -> index 1
        res = split_tables(src, out, {"table_index": 1, "group_by_col": 0})
        self.assertTrue(res["ok"], res)
        self.assertTrue(res["ref_fields_notice"])
        self.assertIn("warnings", res)
        v = verify_docx(out, baseline=src, expect_math_unchanged=True)
        self.assertTrue(v["ok"], v)


if __name__ == "__main__":
    unittest.main()
