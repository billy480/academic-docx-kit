"""academic-docx-kit 公式排版与严格准出闭环单元测试（unittest 风格，兼容 pytest）。"""
from __future__ import annotations

import hashlib
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from xml.sax.saxutils import escape

# 兼容无 pytest 环境下直接运行 python3 -m unittest tests.test_formula
_SRC = str(Path(__file__).resolve().parents[1] / "src")
if _SRC not in sys.path:
    sys.path.insert(0, _SRC)

from lxml import etree

from adk.common import W, M, A, R, W14
from adk.opc import read_parts, write_parts
from adk.verify_ooxml import verify_docx
from adk.formula_docx import build_formula_docx
from adk.formula_measure import measure_pdf
from adk.formula_pipeline import run_formula_pipeline, _find_soffice

NS_DECL = (
    f'xmlns:w="{W[1:-1]}" xmlns:m="{M[1:-1]}" xmlns:r="{R[1:-1]}" '
    f'xmlns:a="{A[1:-1]}" xmlns:w14="{W14[1:-1]}" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"'
)


def _mr(txt: str) -> str:
    return (
        f'<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Cambria Math"/>'
        f'<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><m:t xml:space="preserve">{escape(txt)}</m:t></m:r>'
    )


def _f(num: str, den: str) -> str:
    return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


def _ssub(e: str, sub: str) -> str:
    return f"<m:sSub><m:e>{e}</m:e><m:sub>{sub}</m:sub></m:sSub>"


def _ssup(e: str, sup: str) -> str:
    return f"<m:sSup><m:e>{e}</m:e><m:sup>{sup}</m:sup></m:sSup>"


def _d(inner: str, beg: str = "(", end: str = ")") -> str:
    return (
        f'<m:d><m:dPr><m:begChr m:val="{escape(beg)}"/><m:endChr m:val="{escape(end)}"/></m:dPr>'
        f"<m:e>{inner}</m:e></m:d>"
    )


def _nary(ch: str, sub: str, sup: str, e: str) -> str:
    return (
        f'<m:nary><m:naryPr><m:chr m:val="{escape(ch)}"/><m:limLoc m:val="subSup"/></m:naryPr>'
        f"<m:sub>{sub}</m:sub><m:sup>{sup}</m:sup><m:e>{e}</m:e></m:nary>"
    )


def _mm(rows_xml: list[str]) -> str:
    mrs = "".join(f"<m:mr><m:e>{r}</m:e></m:mr>" for r in rows_xml)
    return f"<m:m>{mrs}</m:m>"


def _om(inner: str) -> etree._Element:
    return etree.fromstring(f"<m:oMath {NS_DECL}>{inner}</m:oMath>")


def _minimal_png_bytes() -> bytes:
    import base64
    # 1x1 透明 PNG（有效 blip 目标即可）
    return base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
    )


def _drawing_run(rid: str, docpr_id: int) -> etree._Element:
    xml = f"""
    <w:r {NS_DECL}>
      <w:drawing>
        <wp:inline distT="0" distB="0" distL="0" distR="0">
          <wp:extent cx="914400" cy="914400"/>
          <wp:effectExtent l="0" t="0" r="0" b="0"/>
          <wp:docPr id="{docpr_id}" name="fig{docpr_id}"/>
          <wp:cNvGraphicFramePr/>
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic>
                <pic:nvPicPr><pic:cNvPr id="0" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr>
                <pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
              </pic:pic>
            </a:graphicData>
          </a:graphic>
        </wp:inline>
      </w:drawing>
    </w:r>"""
    return etree.fromstring(xml)


def _text_run(txt: str, tab: bool = False) -> etree._Element:
    r = etree.Element(W + "r")
    if tab:
        etree.SubElement(r, W + "tab")
    if txt:
        t = etree.SubElement(r, W + "t")
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = txt
    return r


def _make_p(inner_om: etree._Element | None, num_txt: str | None, extra_children=(), pid="10000001"):
    p = etree.Element(W + "p")
    p.set(W14 + "paraId", pid)
    ppr = etree.SubElement(p, W + "pPr")
    jc = etree.SubElement(ppr, W + "jc"); jc.set(W + "val", "center")
    if inner_om is not None:
        p.append(inner_om)
    for ch in extra_children:
        p.append(ch)
    if num_txt is not None:
        p.append(_text_run("\t\t"))
        p.append(_text_run(num_txt))
    return p


def build_synthetic_docx(path: Path) -> list[str]:
    """构造 6 个带编号公式的最小合法 docx；返回 6 个预期编号。"""
    body_children = []

    # 普通中文段落 + 混有正文的行内数学段（应跳过并计入 skipped_paragraphs）
    p_intro = etree.Element(W + "p"); p_intro.set(W14 + "paraId", "00000001")
    p_intro.append(_text_run("第一章 绪论。本文研究退化系统的可靠性建模与维护优化问题。"))
    body_children.append(p_intro)

    p_inline = etree.Element(W + "p"); p_inline.set(W14 + "paraId", "00000002")
    p_inline.append(_text_run("其中退化量 "))
    inline_math = _om(_ssub(_mr("X"), _mr("t")) + _mr("(t)=") + _mr("μt+σB(t)") + _mr("∫") + _mr("dx"))
    p_inline.append(inline_math)
    p_inline.append(_text_run(" 表示累积退化量，服从维纳过程假设。"))
    body_children.append(p_inline)

    # 1) (2.1) 单行普通公式
    om1 = _om(
        _mr("E") + _d(_ssub(_mr("X"), _mr("t"))) + _mr("=")
        + _ssub(_mr("μ"), _mr("1")) + _mr("t+") + _ssub(_mr("σ"), _mr("2")) + _mr("B(t)")
    )
    body_children.append(_make_p(om1, "(2.1)", pid="00010001"))

    # 2) (2.2) 超宽概率链公式（含求和、积分与分数）
    terms2 = []
    for i in range(1, 7):
        terms2.append(
            _f(_mr(f"P(τ{i}>t|X0=x0)"), _mr("1+α" + str(i)))
            + _mr("+") + _nary("∫", _mr("0"), _mr("t"), _mr(f"f{i}(x)") + _mr("R") + _mr(f"(t-y)dy"))
        )
    om2 = _om(_mr("F(t)=") + _mr("").join(terms2))
    body_children.append(_make_p(om2, "(2.2)", extra_children=[], pid="00010002"))

    # 3) (2.3) 超宽二重积分公式（宽求和/被积体）
    integ_body = (
        _mr("exp(−αx²−βy²+γxy)") + _mr("·")
        + _ssup(_mr("x"), _mr("2k")) + _mr("+") + _ssup(_mr("y"), _mr("2m"))
        + _mr("+λ") + _d(_mr("x²+y²+δxy+ηt²"), "[", "]")
        + _f(_mr("1+sin(ωx)+cos(ωy)"), _mr("1+μx²+νy²"))
    )
    om3 = _om(
        _mr("I(α,β,γ)=")
        + _nary("∫", _mr("−∞"), _mr("+∞"), _mr(""))
        + _nary("∫", _mr("0"), _mr("T"), integ_body)
        + _mr("dxdy+")
        + _nary("∑", _mr("k=1"), _mr("N"), _mr("ck") + _mr("+") + _mr("dk") + _mr("·ηk"))
    )
    body_children.append(_make_p(om3, "(2.3)", pid="00010003"))

    # 4) (2.4) X(t)= 后接 { 矩阵分段条件公式
    r1 = _mr("x(t)∈Ω₁, ") + _mr("μ₁>0, σ₁>0") + _mr(",") + _mr(" τ<τ₁, Lₚ≤x<Lf, y≥0")
    r2 = _mr("x(t)∈Ω₂, ") + _mr("μ₂>0, σ₂>0") + _mr(",") + _mr(" τ≥τ₁, Lf≤x≤u, z∈ℝ")
    r3 = _mr("x(t)∈Ω₃, ") + _mr("其他区间条件, ") + _mr("0≤s≤t≤T, d≥0") + _mr(", p≥0")
    om4 = _om(_mr("X(t)=") + _d(_mm([r1, r2, r3]), "{", ""))
    body_children.append(_make_p(om4, "(2.4)", pid="00010004"))

    # 5) (2.5) 宽分式链：Y(t)= 后接宽分式（单分式宽度 < mlw_max，配合 overrides limit 触发“符号=”左对齐）
    num_a = _mr("+".join(f"α{i}x{i}(t)" for i in range(1, 6)))
    den_a = _mr("+".join(f"σ{i}²" for i in range(1, 6)))
    num_b = _mr("+".join(f"β{i}u{i}(t)" for i in range(1, 6)))
    den_b = _mr("+".join(f"τ{i}(t)" for i in range(1, 6)))
    om5 = _om(_mr("Y(t)=") + _f(num_a, den_a) + _mr("+") + _f(num_b, den_b))
    body_children.append(_make_p(om5, "(2.5)", pid="00010005"))

    # 6) (2.6) 中等公式 + 同段图片（测试 drawing 拆分为独立段）
    om6 = _om(_mr("R(t|L)=") + _ssub(_mr("Φ"), _mr("1")) + _d(_mr("L−μt")) + _mr("−") + _ssub(_mr("Φ"), _mr("2")) + _d(_mr("t−η")))
    draw_r = _drawing_run("rIdImg1", 101)
    p6 = _make_p(om6, "(2.6)", extra_children=[draw_r], pid="00010006")
    body_children.append(p6)

    # 相邻公式（再加一段普通文字 + 一个末尾编号公式? 不需要；让 (2.3) 与 (2.4) 之间无正文以测相邻表 spacer）
    # 这里将 p_intro2 插在部分公式之间，同时保留 (2.3)/(2.4) 相邻以验证 spacer 插入
    # 为保持 6 个目标顺序，当前 6 个依次相邻 -> 会插入 spacer 段。
    body = etree.Element(W + "body")
    for el in body_children:
        body.append(el)
    sect = etree.SubElement(body, W + "sectPr")
    pgsz = etree.SubElement(sect, W + "pgSz"); pgsz.set(W + "w", "11906"); pgsz.set(W + "h", "16838")
    pgmar = etree.SubElement(sect, W + "pgMar")
    for k, v in (("top", "1440"), ("right", "1418"), ("bottom", "1440"), ("left", "1418"), ("header", "720"), ("footer", "720"), ("gutter", "0")):
        pgmar.set(W + k, v)

    doc = etree.Element(W + "document", nsmap={
        "w": W[1:-1], "m": M[1:-1], "r": R[1:-1], "a": A[1:-1], "w14": W14[1:-1],
        "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
        "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    })
    doc.set("{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable", "w14")
    doc.append(body)

    styles_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W[1:-1]}">
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
</w:styles>""".encode("utf-8")

    ct_xml = b"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>"""
    root_rels = b"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
    doc_rels = b"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>"""

    parts = {
        "[Content_Types].xml": ct_xml,
        "_rels/.rels": root_rels,
        "word/document.xml": etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True),
        "word/styles.xml": styles_xml,
        "word/_rels/document.xml.rels": doc_rels,
        "word/media/image1.png": _minimal_png_bytes(),
    }
    write_parts(parts, path)
    return ["(2.1)", "(2.2)", "(2.3)", "(2.4)", "(2.5)", "(2.6)"]


class FormulaModuleTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="adk_formula_test_"))
        self.input_docx = self.tmp / "synthetic_in.docx"
        self.expected_nums = build_synthetic_docx(self.input_docx)
        self.in_sha = hashlib.sha256(self.input_docx.read_bytes()).hexdigest()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_01_build_direct_and_self_audit(self):
        out = self.tmp / "built.docx"
        wd = self.tmp / "work_build"
        bres = build_formula_docx(self.input_docx, out, {}, work_dir=wd)
        self.assertTrue(bres["ok"])
        self.assertEqual(bres["formula_count"], 6)
        self.assertEqual(bres["text_width_tw"], 9070)
        self.assertEqual(bres["cols"], [500, 7470, 1100])
        self.assertEqual(hashlib.sha256(self.input_docx.read_bytes()).hexdigest(), self.in_sha, "input modified!")

        # 除 word/document.xml 外其他 zip 部件字节完全一致
        p_in, p_out = read_parts(self.input_docx), read_parts(out)
        self.assertEqual(set(p_in), set(p_out))
        changed = [k for k in p_in if p_in[k] != p_out[k]]
        self.assertEqual(changed, ["word/document.xml"])

        # XSD + 语义 + m:t 守恒（无 baseline 独立校验也必须通过）
        v = verify_docx(out, expect_math_unchanged=False)
        self.assertTrue(v["ok"], v)
        self.assertEqual(v["xsd_new"], 0)
        self.assertEqual(v["sem_new"], 0)
        vb = verify_docx(out, baseline=self.input_docx, expect_math_unchanged=True)
        self.assertTrue(vb["ok"] and vb["math_equal"], vb)

        # 全局 m:t 逐字一致
        r_in = etree.fromstring(p_in["word/document.xml"])
        r_out = etree.fromstring(p_out["word/document.xml"])
        self.assertEqual([t.text for t in r_in.iter(M + "t")], [t.text for t in r_out.iter(M + "t")])
        self.assertEqual(
            [b.get(R + "embed") for b in r_in.iter(A + "blip")],
            [b.get(R + "embed") for b in r_out.iter(A + "blip")],
        )
        pids = [e.get(W14 + "paraId") for e in r_out.iter() if e.get(W14 + "paraId")]
        self.assertEqual(len(pids), len(set(pids)))

        # 审计文件与编号顺序
        aud = json.loads(Path(bres["audit_path"]).read_text(encoding="utf-8"))
        self.assertEqual(aud["formula_numbers"], self.expected_nums)
        self.assertEqual(aud["formula_count"], 6)
        self.assertEqual(set(aud["wrap_info"]), set(self.expected_nums))
        self.assertGreaterEqual(len(aud["skipped_paragraphs"]), 1)  # 混正文行内数学段被跳过

        # 原 6 个公式段 paraId 全部保留在中栏
        body_out = r_out.find(W + "body")
        f_tbls = [t for t in body_out.findall(W + "tbl") if len(t.findall(W + "tblGrid/" + W + "gridCol")) == 3]
        self.assertEqual(len(f_tbls), 6)
        self.assertEqual(bres["left_align_count"], sum(1 for n in self.expected_nums if aud["wrap_info"][n]["left_align"]))
        self.assertGreaterEqual(bres["left_align_count"], 1)
        for i, tbl in enumerate(f_tbls):
            tcs = tbl.findall(W + "tr/" + W + "tc")
            self.assertEqual(len(tcs), 3)
            p3 = tcs[2].find(W + "p")
            self.assertEqual(p3.find(W + "pPr/" + W + "jc").get(W + "val"), "right")
            self.assertEqual("".join(t.text or "" for t in p3.iter(W + "t")), self.expected_nums[i])
            self.assertFalse(list(p3.iter(W + "fldChar")))
            ps_mid = tcs[1].findall(W + "p")
            for pm in ps_mid:
                omp = pm.find(M + "oMathPara")
                self.assertIsNotNone(omp)
                self.assertIsNotNone(omp.find(M + "oMathParaPr/" + M + "jc"))
            wi = aud["wrap_info"][self.expected_nums[i]]
            if wi["left_align"]:
                self.assertGreaterEqual(len(ps_mid), 2)
                inds = {pm.find(W + "pPr/" + W + "ind").get(W + "left") for pm in ps_mid}
                self.assertEqual(len(inds), 1)
                for pm in ps_mid:
                    self.assertEqual(pm.find(M + "oMathPara/" + M + "oMathParaPr/" + M + "jc").get(M + "val"), "left")
                for pm in ps_mid[:-1]:
                    self.assertIsNotNone(pm.find(W + "pPr/" + W + "keepNext"))
            else:
                self.assertEqual(len(ps_mid), 1)

        # 图片被拆到公式表之后的独立 w:p，不在表格内
        self.assertEqual(sum(len(t.findall(".//" + W + "drawing")) for t in body_out.findall(W + "tbl")), 0)
        body_draw_ps = [p for p in body_out.findall(W + "p") if p.findall(".//" + W + "drawing")]
        self.assertEqual(len(body_draw_ps), 1)
        self.assertIs(body_draw_ps[0].getparent(), body_out)

        # 拒绝输入输出同路径
        with self.assertRaises(ValueError):
            build_formula_docx(self.input_docx, self.input_docx, {}, work_dir=wd)

    def test_02_path_guard_and_failed_pipeline_preserves_output(self):
        out = self.tmp / "existing_out.docx"
        out.write_bytes(b"SENTINEL-KEEP-ME")
        with self.assertRaises(ValueError):
            run_formula_pipeline(self.input_docx, self.input_docx, {})
        res = run_formula_pipeline(
            self.input_docx, out,
            spec={"nx1_tol_tw": -1, "render_qa": False, "backup": False},
            work_dir=self.tmp / "work_fail", max_iter=2,
        )
        self.assertFalse(res["ok"])
        self.assertIn("last_fails", res)
        self.assertEqual(out.read_bytes(), b"SENTINEL-KEEP-ME")
        self.assertEqual(hashlib.sha256(self.input_docx.read_bytes()).hexdigest(), self.in_sha)

    @unittest.skipUnless(_find_soffice(), "LibreOffice soffice not available")
    def test_03_pipeline_end_to_end(self):
        out = self.tmp / "accepted.docx"
        wd = self.tmp / "work_e2e"
        res = run_formula_pipeline(
            self.input_docx, out,
            spec={"render_qa": True, "overrides": {"(2.5)": {"limit": 4500}}},
            work_dir=wd, max_iter=6,
        )
        self.assertTrue(res["ok"], res)
        self.assertEqual(res["formulas"], 6)
        self.assertLessEqual(res["max_nx1_err_tw"], 10)
        self.assertGreaterEqual(res["min_fx0"], 540)
        self.assertLessEqual(res["max_fx1"], 7790)
        self.assertLessEqual(res["max_mlw"], 5900)
        self.assertGreaterEqual(res["min_gap"], 400)
        self.assertTrue(Path(res["output"]).exists())
        self.assertTrue(Path(res["report"]).exists())
        self.assertTrue((wd / "formula_tune_last.json").exists())
        self.assertTrue(isinstance(res["qa_pages"], list))
        for p in res["qa_pages"]:
            self.assertTrue(Path(p).exists())

        vf = verify_docx(out, baseline=self.input_docx, expect_math_unchanged=True)
        self.assertTrue(vf["ok"] and vf["math_equal"], vf)

        # 直接调用 measure_pdf 也能完整识别 6 个编号
        pdf_files = list((wd / f"pdf_iter{res['iterations']}").glob("*.pdf"))
        self.assertTrue(pdf_files)
        m = measure_pdf(pdf_files[0], text_width_tw=9070, mid_right_tw=7970, expected_numbers=self.expected_nums)
        self.assertEqual(len(m["formulas"]), 6)
        self.assertTrue(all(v.get("checks", {}).get("num_vert_ok") for v in m["formulas"].values()))

        # 幂等性：在已排版文档上重跑 build 默认不嵌套表（发现 0 个 body 直接公式段）
        out2 = self.tmp / "rebuilt.docx"
        b2 = build_formula_docx(out, out2, {}, work_dir=self.tmp / "work_idem")
        self.assertEqual(b2["formula_count"], 0)
        v2 = verify_docx(out2, baseline=out, expect_math_unchanged=True)
        self.assertTrue(v2["ok"] and v2["math_equal"], v2)


if __name__ == "__main__":
    unittest.main()
