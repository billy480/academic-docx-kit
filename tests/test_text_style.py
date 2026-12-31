"""Tests for adk.text_docx and adk.style_gate with synthetic minimal DOCX fixtures."""
from __future__ import annotations

import io
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree
from PIL import Image

from adk import opc as adk_opc
from adk import verify_ooxml as adk_verify
from adk.common import A, M, R, W, W14
from adk.style_gate import check_style, distill_style
from adk.text_docx import run_text_manifest

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
W_NS = W[1:-1]
M_NS = M[1:-1]
W14_NS = W14[1:-1]
A_NS = A[1:-1]
R_NS = R[1:-1]
WP_NS = WP[1:-1]
PIC_NS = PIC[1:-1]
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _png_bytes(size=(240, 120), color=(220, 30, 30), dpi=(200, 200)) -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, format="PNG", dpi=dpi)
    return buf.getvalue()


def _drawing_xml(rid: str) -> str:
    return f"""
    <w:drawing xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:pic="{PIC_NS}">
      <wp:inline distT="0" distB="0" distL="0" distR="0">
        <wp:extent cx="3600000" cy="1800000"/>
        <wp:docPr id="1" name="Picture 1"/>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic>
              <pic:nvPicPr>
                <pic:cNvPr id="0" name="image1.png"/>
                <pic:cNvPicPr/>
              </pic:nvPicPr>
              <pic:blipFill>
                <a:blip r:embed="{rid}"/>
                <a:stretch><a:fillRect/></a:stretch>
              </pic:blipFill>
              <pic:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="3600000" cy="1800000"/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </wp:inline>
    </w:drawing>
    """


def _make_min_docx(path: Path) -> None:
    ns_decl = (
        f'xmlns:w="{W_NS}" xmlns:m="{M_NS}" xmlns:r="{R_NS}" '
        f'xmlns:w14="{W14_NS}" xmlns:mc="{MC_NS}" '
        f'xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:pic="{PIC_NS}"'
    )
    doc_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document {ns_decl} mc:Ignorable="w14">
  <w:body>
    <w:p w14:paraId="11111111">
      <w:pPr><w:jc w:val="both"/></w:pPr>
      <w:r><w:rPr><w:b/></w:rPr><w:t>本章提出改进的</w:t></w:r>
      <w:r><w:rPr><w:i/></w:rPr><w:t>可靠性评估方法，精度较高。</w:t></w:r>
    </w:p>
    <w:p w14:paraId="22222222">
      <w:r><w:t>在旧模型基础上，令</w:t></w:r>
      <m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>
      <w:r><w:t>与旧系数相乘后得到结果。</w:t></w:r>
    </w:p>
    <w:p w14:paraId="66666666">
      <w:r><w:drawing/></w:r>
    </w:p>
    <w:p w14:paraId="77777777">
      <w:r>{_drawing_xml("rIdEmf1")}</w:r>
    </w:p>
    <w:p w14:paraId="44444444">
      <w:r>{_drawing_xml("rIdImg1")}</w:r>
    </w:p>
    <w:p w14:paraId="33333333">
      <w:r><w:t>图 4.1 原始算法流程示意图</w:t></w:r>
    </w:p>
    <w:p w14:paraId="55555555">
      <w:r><w:t>表 3.1 实验结果对比</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
      <w:tr>
        <w:tc>
          <w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>
          <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Method</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>
          <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Acc</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>
          <w:p><w:pPr><w:rPr><w:b/></w:rPr><w:jc w:val="center"/></w:pPr></w:p>
        </w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Proposed</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>0.95</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>1.2</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>
""".encode("utf-8")

    # Remove the placeholder empty w:drawing (keep only real ones for clean semantic state).
    root = etree.fromstring(doc_xml)
    for p in list(root.iter(W + "p")):
        if p.get(W14 + "paraId") == "66666666":
            p.getparent().remove(p)
    doc_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    ct_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="{CT_NS}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="emf" ContentType="image/x-emf"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
""".encode("utf-8")
    root_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
""".encode("utf-8")
    doc_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{REL_NS}">
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rIdEmf1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image13.emf"/>
</Relationships>
""".encode("utf-8")

    parts = {
        "[Content_Types].xml": ct_xml,
        "_rels/.rels": root_rels,
        "word/_rels/document.xml.rels": doc_rels,
        "word/document.xml": doc_xml,
        "word/media/image1.png": _png_bytes((200, 100), (200, 20, 20), (200, 200)),
        "word/media/image13.emf": b"\x01\x00\x00\x00fake-emf-header",
    }
    adk_opc.write_parts(parts, path)


def _read_doc_part(docx_path: Path, name: str) -> etree._Element:
    parts = adk_opc.read_parts(docx_path)
    return etree.fromstring(parts[name])


def _para_by_id(docx_path: Path, pid: str):
    root = _read_doc_part(docx_path, "word/document.xml")
    for p in root.iter(W + "p"):
        if p.get(W14 + "paraId") == pid:
            return p
    raise AssertionError(f"paraId {pid} not found")


class TextDocxTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.work = Path(self._tmp.name)
        self.src = self.work / "in.docx"
        self.out = self.work / "out.docx"
        _make_min_docx(self.src)
        base_v = adk_verify.verify_docx(self.src)
        self.assertTrue(base_v["ok"], f"baseline fixture failed verify: {base_v}")
        self.report = self.work / "report.json"
        self.work_dir = self.work / "cache"

    def tearDown(self):
        self._tmp.cleanup()

    def test_input_output_collision_rejected(self):
        with self.assertRaises(ValueError):
            run_text_manifest(self.src, self.src, {"version": 1, "ops": []})

    def test_replace_span_preserves_run_format_and_runs(self):
        ops = [{"op": "replace_span", "para_id": "11111111", "old": "可靠性评估方法", "new": "健康状态预测模型"}]
        res = run_text_manifest(self.src, self.out, {"version": 1, "ops": ops}, report_path=self.report, work_dir=self.work_dir)
        self.assertTrue(res["ok"])
        self.assertFalse(res["cached"])
        p = _para_by_id(self.out, "11111111")
        self.assertEqual("".join(t.text or "" for t in p.iter(W + "t")), "本章提出改进的健康状态预测模型，精度较高。")
        runs = list(p.findall(W + "r"))
        self.assertEqual(len(runs), 2)
        self.assertIsNotNone(runs[0].find(W + "rPr/" + W + "b"))
        self.assertIsNotNone(runs[1].find(W + "rPr/" + W + "i"))
        self.assertEqual(runs[0].find(W + "t").text, "本章提出改进的")
        self.assertEqual(runs[1].find(W + "t").text, "健康状态预测模型，精度较高。")
        self.assertTrue(json.loads(self.report.read_text(encoding="utf-8"))["ok"])

    def test_replace_paragraph_refuses_math_and_span_keeps_m_t(self):
        # Whole-paragraph replace on math paragraph must fail and leave output absent.
        with self.assertRaises(ValueError):
            run_text_manifest(self.src, self.out, {
                "version": 1,
                "ops": [{"op": "replace_paragraph", "para_id": "22222222", "new_text": "全新段落"}],
            })
        self.assertFalse(self.out.exists())

        # replace_paragraph by unique text on plain paragraph works and keeps caption/drawing.
        ops = [
            {"op": "replace_paragraph", "contains": "原始算法流程示意图", "new_text": "图 4.1 改进后算法流程示意图"},
            {"op": "replace_caption", "caption_contains": "表 3.1", "new": "表 3.1 改进后的实验结果对比"},
        ]
        run_text_manifest(self.src, self.out, {"version": 1, "ops": ops})
        self.assertEqual("".join(t.text or "" for t in _para_by_id(self.out, "33333333").iter(W + "t")), "图 4.1 改进后算法流程示意图")

        # span on math paragraph: m:t and math XML structure 100% untouched.
        m_before = [t.text or "" for t in _para_by_id(self.src, "22222222").iter(M + "t")]
        run_text_manifest(self.src, self.out, {
            "version": 1,
            "ops": [{"op": "replace_span", "para_id": "22222222", "old": "旧系数", "new": "新权重系数"}],
        })
        p_math = _para_by_id(self.out, "22222222")
        m_after = [t.text or "" for t in p_math.iter(M + "t")]
        self.assertEqual(m_before, m_after)
        self.assertEqual(m_after, ["x"])
        self.assertEqual(len(list(p_math.findall(".//" + M + "oMath"))), 1)
        v = adk_verify.verify_docx(self.out, baseline=self.src, expect_math_unchanged=True)
        self.assertTrue(v["ok"] and v["math_equal"])

    def test_ambiguous_or_count_mismatch_does_not_half_commit(self):
        # Duplicate text paragraph makes text locator ambiguous.
        parts = adk_opc.read_parts(self.src)
        root = etree.fromstring(parts["word/document.xml"])
        body = root.find(W + "body")
        clone = etree.fromstring(etree.tostring(next(p for p in body.findall(W + "p") if p.get(W14 + "paraId") == "11111111")))
        clone.set(W14 + "paraId", "99999999")
        body.insert(1, clone)
        parts["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        dup_src = self.work / "dup.docx"
        adk_opc.write_parts(parts, dup_src)

        # First produce a known output.
        run_text_manifest(self.src, self.out, {"version": 1, "ops": []})
        before = self.out.read_bytes()
        with self.assertRaises(ValueError):
            run_text_manifest(dup_src, self.out, {
                "version": 1, "ops": [{"op": "replace_span", "text": "本章提出改进的可靠性评估方法，精度较高。", "old": "本章", "new": "我们"}]
            })
        self.assertEqual(before, self.out.read_bytes(), "failed manifest must not modify existing output")
        # count mismatch also refuses
        with self.assertRaises(ValueError):
            run_text_manifest(self.src, self.out, {
                "version": 1, "ops": [{"op": "replace_span", "para_id": "11111111", "old": "的", "new": "之", "count": 2}]
            })
        self.assertEqual(before, self.out.read_bytes())

    def test_replace_table_headers_by_index_and_caption(self):
        run_text_manifest(self.src, self.out, {
            "version": 1,
            "ops": [{"op": "replace_table_headers", "caption_match": "实验结果对比", "headers": ["方法", "准确率", "耗时"]}],
        })
        root = _read_doc_part(self.out, "word/document.xml")
        tbls = list(root.find(W + "body").findall(W + "tbl"))
        rows = tbls[0].findall(W + "tr")
        hdr_tcs = rows[0].findall(W + "tc")
        hdr_texts = ["".join(t.text or "" for t in tc.iter(W + "t")) for tc in hdr_tcs]
        self.assertEqual(hdr_texts, ["方法", "准确率", "耗时"])
        data_texts = ["".join(t.text or "" for t in tc.iter(W + "t")) for tc in rows[1].findall(W + "tc")]
        self.assertEqual(data_texts, ["Proposed", "0.95", "1.2"])
        # First header cell keeps run bold and pPr center; third cell created a run with inherited b.
        self.assertIsNotNone(hdr_tcs[0].find(W + "p/" + W + "r/" + W + "rPr/" + W + "b"))
        self.assertIsNotNone(hdr_tcs[0].find(W + "p/" + W + "pPr/" + W + "jc"))
        self.assertIsNotNone(hdr_tcs[2].find(W + "p/" + W + "r/" + W + "t"))

        run_text_manifest(self.src, self.out, {
            "version": 1,
            "ops": [{"op": "replace_table_headers", "table_index": 0, "headers": ["指标 A", "指标 B", "指标 C"]}],
            "backup": False,
        }, work_dir=self.work / "cache2")
        root2 = _read_doc_part(self.out, "word/document.xml")
        hdr2 = ["".join(t.text or "" for t in tc.iter(W + "t")) for tc in root2.find(W + "body").find(W + "tbl").findall(W + "tr")[0].findall(W + "tc")]
        self.assertEqual(hdr2, ["指标 A", "指标 B", "指标 C"])

    def test_replace_media_png_and_emf_rename_and_guards(self):
        new_png = self.work / "new.png"
        new_png.write_bytes(_png_bytes((300, 150), (20, 200, 30), (220, 220)))
        res = run_text_manifest(self.src, self.out, {
            "version": 1,
            "ops": [{"op": "replace_media", "target_part": "word/media/image1.png", "source": str(new_png)}],
        })
        self.assertTrue(res["ok"])
        self.assertEqual(adk_opc.read_parts(self.out)["word/media/image1.png"], new_png.read_bytes())
        # Default update_extent=False -> extent unchanged.
        ext = _para_by_id(self.out, "44444444").find(".//" + WP + "extent")
        self.assertEqual(ext.get("cx"), "3600000")

        # Smaller pixel dimensions rejected unless allow_downscale.
        small_png = self.work / "small.png"
        small_png.write_bytes(_png_bytes((100, 50), (10, 10, 10), (220, 220)))
        with self.assertRaises(ValueError):
            run_text_manifest(self.src, self.out, {
                "version": 1,
                "ops": [{"op": "replace_media", "target_part": "word/media/image1.png", "source": str(small_png)}],
            })

        # PNG onto EMF part refused by default, succeeds with allow_part_rename=True.
        emf_op = {"op": "replace_media", "target_part": "word/media/image13.emf", "source": str(new_png)}
        with self.assertRaises(ValueError):
            run_text_manifest(self.src, self.out, {"version": 1, "ops": [emf_op]})
        emf_op2 = dict(emf_op, allow_part_rename=True, update_extent=True, width_cm=5.0)
        run_text_manifest(self.src, self.out, {"version": 1, "ops": [emf_op2]})
        parts = adk_opc.read_parts(self.out)
        self.assertIn("word/media/image_new_1.png", parts)
        self.assertEqual(parts["word/media/image_new_1.png"], new_png.read_bytes())
        self.assertEqual(parts["word/media/image13.emf"], b"\x01\x00\x00\x00fake-emf-header")
        rels_root = etree.fromstring(parts["word/_rels/document.xml.rels"])
        targets = [r.get("Target") for r in rels_root]
        self.assertIn("media/image_new_1.png", targets)
        ct_root = etree.fromstring(parts["[Content_Types].xml"])
        exts = {d.get("Extension") for d in ct_root.iter(f"{{{CT_NS}}}Default")}
        self.assertIn("png", exts)
        v = adk_verify.verify_docx(self.out, baseline=self.src)
        self.assertTrue(v["ok"], f"emf rename verify failed: {v}")
        ext2 = _para_by_id(self.out, "77777777").find(".//" + WP + "extent")
        self.assertEqual(ext2.get("cx"), str(int(5.0 * 360000)))

    def test_cache_hit_tamper_invalidation_and_source_change(self):
        ops = [{"op": "replace_span", "para_id": "11111111", "old": "本章", "new": "本节"}]
        m = {"version": 1, "ops": ops}
        r1 = run_text_manifest(self.src, self.out, m, work_dir=self.work_dir)
        self.assertFalse(r1["cached"])
        st1 = self.out.stat().st_mtime_ns
        r2 = run_text_manifest(self.src, self.out, m, work_dir=self.work_dir)
        self.assertTrue(r2["cached"])
        self.assertEqual(self.out.stat().st_mtime_ns, st1, "cached run must not rewrite output")

        # Tamper output bytes -> cache invalidated and rebuilt from clean input.
        self.out.write_bytes(self.out.read_bytes() + b"TAMPER")
        r3 = run_text_manifest(self.src, self.out, m, work_dir=self.work_dir)
        self.assertFalse(r3["cached"])
        self.assertTrue(adk_verify.verify_docx(self.out)["ok"])
        self.assertTrue((self.out.parent / "backups").is_dir(), "tampered pre-existing output backed up")

        # External media source content change invalidates media manifest cache.
        new_png = self.work / "src_media.png"
        new_png.write_bytes(_png_bytes((260, 130), (0, 0, 255), (200, 200)))
        mm = {"version": 1, "ops": [{"op": "replace_media", "target_part": "word/media/image1.png", "source": str(new_png)}]}
        self.assertFalse(run_text_manifest(self.src, self.out, mm, work_dir=self.work_dir)["cached"])
        self.assertTrue(run_text_manifest(self.src, self.out, mm, work_dir=self.work_dir)["cached"])
        new_png.write_bytes(_png_bytes((280, 140), (0, 128, 255), (200, 200)))
        self.assertFalse(run_text_manifest(self.src, self.out, mm, work_dir=self.work_dir)["cached"])

    def test_replace_media_located_by_caption_and_para_id(self):
        new_png = self.work / "new_by_loc.png"
        new_png.write_bytes(_png_bytes((240, 120), (1, 2, 3), (200, 200)))
        # para_id of drawing paragraph + neighbor search from caption paragraph.
        run_text_manifest(self.src, self.out, {
            "version": 1,
            "ops": [{"op": "replace_media", "caption_match": "图 4.1", "source": str(new_png), "occurrence": 1}],
        })
        self.assertEqual(adk_opc.read_parts(self.out)["word/media/image1.png"], new_png.read_bytes())


class StyleGateTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.work = Path(self._tmp.name)
        self.profile = self.work / "profile.json"
        self.ref_txt = self.work / "ref.txt"
        self.ref_sentences = [
            "本文基于 Hankel 矩阵分解与 PCA 降维方法构建旋转机械退化特征提取模型，有效抑制了噪声干扰。",
            "针对传统方法在非平稳工况下精度不足的问题，通过引入自适应权重系数改善了预测稳定性。",
            "考虑到轴承退化过程的阶段性特征，其中早期微弱故障信号的提取尤为关键，因此采用分层策略。",
            "实验结果表明，所提方法在 MATLAB 仿真平台下较对比方法具有更低的均方根误差，验证了有效性。",
            "具体而言，首先对原始振动信号进行预处理，进而利用滑窗策略生成训练样本并更新网络参数。",
            "不同于单一尺度的特征提取方式，与之相比多尺度融合策略能够保留更丰富的局部冲击信息。",
            "此外，我们还讨论了不同采样频率对模型收敛速度的影响，需要指出参数选择对泛化能力的作用。",
            "如图与如表所示的对比数据进一步说明，基于物理先验的约束项能够显著提升模型的外推性能。",
        ]
        self.ref_txt.write_text("\n".join(self.ref_sentences), encoding="utf-8")

    def tearDown(self):
        self._tmp.cleanup()

    def _make_target_docx(self, path: Path, texts: list[str]) -> list[str]:
        ns_decl = f'xmlns:w="{W_NS}" xmlns:m="{M_NS}" xmlns:w14="{W14_NS}" xmlns:mc="{MC_NS}"'
        body_ps = []
        pids = []
        for i, t in enumerate(texts):
            pid = f"A000{i:04X}"[-8:]
            pids.append(pid)
            body_ps.append(f'<w:p w14:paraId="{pid}"><w:r><w:t>{t}</w:t></w:r></w:p>')
        xml = f'<w:document {ns_decl} mc:Ignorable="w14"><w:body>{"".join(body_ps)}</w:body></w:document>'.encode("utf-8")
        ct = f'<Types xmlns="{CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'.encode("utf-8")
        rrels = f'<Relationships xmlns="{REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'.encode("utf-8")
        adk_opc.write_parts({"[Content_Types].xml": ct, "_rels/.rels": rrels, "word/document.xml": xml}, path)
        return pids

    def test_distill_profile_privacy_and_whitelist(self):
        # Also test docx reference extraction alongside txt.
        ref_docx = self.work / "ref.docx"
        self._make_target_docx(ref_docx, self.ref_sentences + ["图 1 短题注", "短标题", "[1] 参考文献条目示例"])
        summary = distill_style([self.ref_txt, ref_docx], self.profile, {"min_token_freq": 1})
        self.assertTrue(summary["ok"])
        self.assertGreater(summary["paras"], 10)
        self.assertGreater(summary["mean_sent_len"], 20)
        self.assertGreater(summary["allowed_tokens"], 0)

        raw_profile = self.profile.read_text(encoding="utf-8")
        prof = json.loads(raw_profile)
        for tok in ("PCA", "Hankel", "MATLAB"):
            self.assertIn(tok, prof["allowed_tokens"])
        self.assertIn("本文", prof["top_connectors"])
        # Privacy: no full reference sentence is stored in profile.
        for s in self.ref_sentences:
            self.assertNotIn(s, raw_profile)

    def test_check_style_hard_violations_then_clean_pass(self):
        distill_style(self.ref_txt, self.profile)
        dirty_texts = [
            "本文使用 paraId 与 eqArr 以及 limit_tw 来配置段落格式，这属于代码词混入中文正文。",
            "通过 PCA 与 Hankel 矩阵提取特征后，结果表明该模型在样本集上的预测精度显著提升。",
        ]
        t_path = self.work / "dirty.docx"
        self._make_target_docx(t_path, dirty_texts)
        rep = self.work / "style_report.json"
        r1 = check_style(t_path, self.profile, report_path=rep)
        self.assertFalse(r1["pass"])
        self.assertGreater(r1["hard_violations"], 0)
        self.assertEqual(sum(r1["hard_types"].values()), r1["hard_violations"])
        self.assertGreaterEqual(r1["hard_types"].get("code_terms", 0), 1)
        self.assertGreaterEqual(r1["hard_types"].get("camelCase", 0), 1)
        self.assertGreaterEqual(r1["hard_types"].get("snake_case", 0), 1)
        # Whitelist acronyms PCA / Hankel must NOT be flagged as english_word_in_cn.
        full_issues = json.loads(rep.read_text(encoding="utf-8"))["issues"]
        eng_tokens = [it["message"] for it in full_issues if it["type"] == "english_word_in_cn"]
        self.assertFalse(any("PCA" in m or "Hankel" in m for m in eng_tokens), eng_tokens)
        self.assertLessEqual(len(r1["top_issues"]), 8)
        for s in r1["top_issues"]:
            self.assertIsInstance(s, str)
            self.assertLessEqual(len(s), 80)
        # Report snippets from target never exceed 80 chars.
        for it in full_issues:
            self.assertLessEqual(len(it["snippet"]), 80)

        clean_texts = [
            "本文通过合理的段落宽度上限与方程组排列参数配置文档格式，避免了代码符号直接混入正文。",
            dirty_texts[1],
        ]
        c_path = self.work / "clean.docx"
        self._make_target_docx(c_path, clean_texts)
        r2 = check_style(c_path, self.profile)
        self.assertEqual(r2["hard_violations"], 0)
        self.assertEqual(r2["hard_types"], {})
        self.assertTrue(r2["pass"])
        self.assertAlmostEqual(r2["ref_mean_sent_len"], round(float(json.loads(self.profile.read_text())["mean_sent_len"]), 2), places=1)

    def test_long_sentence_and_filters_and_extra_whitelist(self):
        distill_style(self.ref_txt, self.profile)
        long_t = "本文通过大量实验数据与理论推导相结合的方式来验证所提方法在复杂非平稳工况下的适应性与鲁棒性表现" * 4 + "。"
        clean_t = "本文基于 PCA 方法分析轴承退化信号，结果表明所提模型具有良好的泛化能力。"
        p1 = self.work / "filter.docx"
        pids = self._make_target_docx(p1, [clean_t, long_t, "启用 CLI 参数说明配置行为。"])

        # Restrict to clean paragraph via para_ids.
        r_clean = check_style(p1, self.profile, {"para_ids": [pids[0]]})
        self.assertTrue(r_clean["pass"])
        self.assertEqual(r_clean["paras"], 1)

        # Full check fails due to long_sentence hard gate (default max_long_sentences=0).
        r_full = check_style(p1, self.profile)
        self.assertFalse(r_full["pass"])
        self.assertIn("long_sentence", r_full["hard_types"])

        # Tolerate 1 long sentence and whitelist CLI -> passes (warnings non-blocking by default).
        r_tol = check_style(p1, self.profile, {"max_long_sentences": 1, "extra_whitelist": ["CLI"]})
        self.assertTrue(r_tol["pass"], r_tol)

        # max_warnings threshold can make warnings blocking.
        r_strict = check_style(p1, self.profile, {"max_long_sentences": 1, "extra_whitelist": ["CLI"], "max_warnings": 0})
        self.assertFalse(r_strict["pass"])


if __name__ == "__main__":
    unittest.main()
