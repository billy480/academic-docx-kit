#!/usr/bin/env python3
"""一键全链路演示（自包含合成数据，不依赖任何私人文件或外部图片）。

运行：
    python3 examples/demo_all.py                 # 输出到临时目录
    python3 examples/demo_all.py --work-dir out  # 指定演示产物目录

覆盖能力：
1) 公式三栏无边框排版 + 编号严格右对齐 + 智能断行 + 首行“符号=”左对齐 + 命令行 PDF 闭环准出
2) 三线表规范化、表宽自适应、单元格单行 noWrap（自动跳过公式表）
3) 多工况表按列拆成独立编号子表，同步后续表号与正文引用（单遍替换防级联）
4) 位图英文标签中文化（像素护栏）+ 写回 DOCX 对应图片部件
5) 文本/表头/媒体批量事务（数学文本零改动、缓存命中、防篡改校验）
6) 参考写作风格 DNA 蒸馏与去代码化准出门控（先检出 paraId/limit_tw 硬违规，修正后通过）
7) 自包含 ISO XSD + 语义守恒校验（端到端对比最终稿与公式后稿的 m:t 序列完全一致）
"""
from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from adk.opc import write_parts, read_parts  # noqa: E402
from adk.common import wt_text  # noqa: E402
from adk.verify_ooxml import verify_docx  # noqa: E402
from adk.formula_pipeline import run_formula_pipeline  # noqa: E402
from adk.tables_docx import format_tables  # noqa: E402
from adk.split_table_docx import split_tables  # noqa: E402
from adk.text_docx import run_text_manifest  # noqa: E402
from adk.style_gate import distill_style, check_style  # noqa: E402

WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
A_NS_STR = "http://schemas.openxmlformats.org/drawingml/2006/main"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _tr(txt: str):
    mr = etree.Element(M + "r")
    mt = etree.SubElement(mr, M + "t")
    mt.text = txt
    return mr


def _ssub(e, sub):
    el = etree.Element(M + "sSub")
    for tag, ch in (("e", e), ("sub", sub)):
        c = etree.SubElement(el, M + tag)
        c.append(ch)
    return el


def _f(num, den):
    el = etree.Element(M + "f")
    for tag, ch in (("num", num), ("den", den)):
        c = etree.SubElement(el, M + tag)
        c.append(ch)
    return el


def _d(inner, beg="(", end=")"):
    el = etree.Element(M + "d")
    pr = etree.SubElement(el, M + "dPr")
    for name, val in (("begChr", beg), ("endChr", end)):
        if val is not None:
            e = etree.SubElement(pr, M + name)
            e.set(M + "val", val)
    e = etree.SubElement(el, M + "e")
    for node in inner if isinstance(inner, list) else [inner]:
        e.append(node)
    return el


def _seq(*nodes):
    out = []
    for n in nodes:
        out.extend(n if isinstance(n, list) else [n])
    return out


def _nary(ch, sub, sup, e_nodes):
    el = etree.Element(M + "nary")
    pr = etree.SubElement(el, M + "naryPr")
    bc = etree.SubElement(pr, M + "chr"); bc.set(M + "val", ch)
    for tag, node in (("sub", sub), ("sup", sup)):
        c = etree.SubElement(el, M + tag)
        c.append(node)
    e = etree.SubElement(el, M + "e")
    for x in e_nodes:
        e.append(x)
    return el


def _mm(rows_list):
    mm = etree.Element(M + "m")
    for r in rows_list:
        mr = etree.SubElement(mm, M + "mr")
        e = etree.SubElement(mr, M + "e")
        for x in r:
            e.append(x)
    return mm


def _wrun(txt: str, bold: bool = False):
    r = etree.Element(W + "r")
    if bold:
        rpr = etree.SubElement(r, W + "rPr")
        etree.SubElement(rpr, W + "b")
    t = etree.SubElement(r, W + "t")
    t.set(XML_SPACE, "preserve")
    t.text = txt
    return r


def _p(children, pid: str, align: str | None = None, style: str | None = None):
    p = etree.Element(W + "p")
    p.set(W14 + "paraId", pid)
    ppr = etree.SubElement(p, W + "pPr")
    if style:
        ps = etree.SubElement(ppr, W + "pStyle"); ps.set(W + "val", style)
    if align:
        jc = etree.SubElement(ppr, W + "jc"); jc.set(W + "val", align)
    for c in children if isinstance(children, list) else [children]:
        p.append(c)
    return p


def _tbl(headers: list[str], rows: list[list[str]], col_w: int = 1400):
    tbl = etree.Element(W + "tbl")
    tblPr = etree.SubElement(tbl, W + "tblPr")
    tblW = etree.SubElement(tblPr, W + "tblW"); tblW.set(W + "w", str(col_w * len(headers))); tblW.set(W + "type", "dxa")
    grid = etree.SubElement(tbl, W + "tblGrid")
    for _ in headers:
        gc = etree.SubElement(grid, W + "gridCol"); gc.set(W + "w", str(col_w))
    for ri, vals in enumerate([headers] + rows):
        tr = etree.SubElement(tbl, W + "tr")
        for v in vals:
            tc = etree.SubElement(tr, W + "tc")
            tcPr = etree.SubElement(tc, W + "tcPr")
            tcW = etree.SubElement(tcPr, W + "tcW"); tcW.set(W + "w", str(col_w)); tcW.set(W + "type", "dxa")
            p = etree.SubElement(tc, W + "p")
            p.append(_wrun(v, bold=(ri == 0)))
    return tbl


def _drawing_run(rid: str, docpr_id: int):
    r = etree.Element(W + "r")
    dr = etree.SubElement(r, W + "drawing")
    inl = etree.SubElement(dr, "{%s}inline" % WP_NS)
    ext = etree.SubElement(inl, "{%s}extent" % WP_NS); ext.set("cx", "2438400"); ext.set("cy", "762000")
    dp = etree.SubElement(inl, "{%s}docPr" % WP_NS); dp.set("id", str(docpr_id)); dp.set("name", f"Picture {docpr_id}")
    g = etree.SubElement(inl, "{%s}graphic" % WP_NS)
    gd = etree.SubElement(g, "{%s}graphicData" % WP_NS); gd.set("uri", PIC_NS)
    pic = etree.SubElement(gd, "{%s}pic" % PIC_NS)
    nv = etree.SubElement(pic, "{%s}nvPicPr" % PIC_NS)
    cnv = etree.SubElement(nv, "{%s}cNvPr" % PIC_NS); cnv.set("id", str(docpr_id)); cnv.set("name", "figure.png")
    etree.SubElement(nv, "{%s}cNvPicPr" % PIC_NS)
    bf = etree.SubElement(pic, "{%s}blipFill" % PIC_NS)
    b = etree.SubElement(bf, "{%s}blip" % A_NS_STR); b.set(R + "embed", rid)
    st = etree.SubElement(bf, "{%s}stretch" % PIC_NS)
    etree.SubElement(st, "{%s}fillRect" % PIC_NS)
    sp = etree.SubElement(pic, "{%s}spPr" % PIC_NS)
    xf = etree.SubElement(sp, "{%s}xfrm" % A_NS_STR)
    off = etree.SubElement(xf, "{%s}off" % A_NS_STR); off.set("x", "0"); off.set("y", "0")
    ext_el = etree.SubElement(xf, "{%s}ext" % A_NS_STR)
    ext_el.set("cx", "2438400"); ext_el.set("cy", "762000")
    prst = etree.SubElement(sp, "{%s}prstGeom" % A_NS_STR); prst.set("prst", "rect")
    etree.SubElement(prst, "{%s}avLst" % A_NS_STR)
    return r


def make_demo_docx(path: Path, fig_png: Path) -> None:
    # 图片段（独立展示一张英文标签图）
    fig_p = _p([_drawing_run("rIdImg1", 201)], "01000010", align="center")
    cap_fig = _p(_wrun("图 1.1  退化阶段示意图"), "01000011", align="center")

    # 公式（6 个：普通、超宽概率链、超宽二重积分、X(t)=分段矩阵、宽分式链、普通+行尾图测试）
    om1 = _omwrap(_seq(_tr("E"), _d(_ssub(_tr("X"), _tr("t"))), _tr("="), _tr("μt+σB(t)")))
    t2 = []
    for i in range(1, 6):
        t2 += [_f(_tr(f"P(τ{i}>t|X=x{i})"), _tr("1+α")), _tr("+"), _nary("∫", _tr("0"), _tr("t"), [_tr(f"f{i}(x)R(t-y)dy")])]
    om2 = _omwrap([_tr("F(t)=")] + t2)
    integ_body = [_tr("exp(−αx²−βy²+γxy)·"), _tr("x²+y²+λ(x²+δxy+ηt²)+")] + [_f(_tr("1+sin(ωx)+cos(ωy)"), _tr("1+μx²+νy²"))]
    om3 = _omwrap([_tr("I(α,β,γ)="), _nary("∫", _tr("−∞"), _tr("+∞"), []), _nary("∫", _tr("0"), _tr("T"), integ_body), _tr("dxdy")])
    r1 = [_tr("x(t)∈Ω₁, μ₁>0, σ₁>0, τ<τ₁, Lp≤x<Lf")]
    r2 = [_tr("x(t)∈Ω₂, μ₂>0, σ₂>0, τ≥τ₁, Lf≤x≤u")]
    om4 = _omwrap([_tr("X(t)="), _d(_mm([r1, r2]), "{", "")])
    om5 = _omwrap([_tr("Y(t)="), _f(_tr("α₁x₁+α₂x₂+α₃x₃+α₄x₄"), _tr("σ₁²+σ₂²+σ₃²")), _tr("+"), _f(_tr("β₁u₁+β₂u₂+β₃u₃"), _tr("τ₁+τ₂+τ₃"))])
    om6 = _omwrap([_tr("R(t)="), _f(_tr("L−μt"), _tr("σ²t")), _tr("dy")])

    def eq_p(om, num, pid):
        return _p([om, _wrun("\t\t"), _wrun(num)], pid, align="center")

    # 表 1.1 普通英文表头数据表
    cap_t1 = _p(_wrun("表 1.1  不同策略的维护结果"), "01000030", align="center")
    tbl1 = _tbl(["Strategy", "Cost rate", "Downtime"], [
        ["Proposed policy", "1.25", "0.86"], ["Model A", "1.40", "0.91"], ["Model B", "1.58", "1.05"],
    ])
    # 表 1.2 多工况表（稍后拆分为 3 个独立编号子表）
    cap_t2 = _p(_wrun("表 1.2  各工况离线最优参数"), "01000040", align="center")
    tbl2 = _tbl(["工况", "阈值", "间隔", "成本"], [
        ["工况 1", "0.32", "0.8", "12.4"], ["工况 1", "0.35", "0.9", "12.9"],
        ["工况 2", "0.41", "0.7", "14.1"], ["工况 2", "0.44", "0.6", "14.6"],
        ["工况 3", "0.50", "0.5", "15.8"], ["工况 3", "0.52", "0.5", "16.0"],
    ])
    # 后续表 1.3 与正文引用（检验拆表后的编号与引用同步）
    cap_t3 = _p(_wrun("表 1.3  敏感性汇总"), "01000050", align="center")
    tbl3 = _tbl(["参数", "取值"], [["α", "0.10"], ["β", "0.05"]], col_w=2200)
    ref_p = _p(_wrun("对比结果见表 1.1 与表 1.3 所示；基础数据见表 1.2。"), "01000051")
    # 含代码化词汇的段落（用于演示 style-check 先拦截后通过）
    bad_style_p = _p(_wrun("本文在计算段落 paraId 编号时同时调整 limit_tw 参数，并参考 PCA 与 Hankel 方法分析退化特征。"), "01000060")

    body = etree.Element(W + "body")
    items = [
        _p(_wrun("第二章 退化建模与维护优化"), "01000001"),
        _p(_wrun("本文基于两阶段维纳过程建立退化模型，通过式(2.1)与式(2.2)刻画可靠性演化规律。"), "01000002"),
        eq_p(om1, "(2.1)", "01010001"), eq_p(om2, "(2.2)", "01010002"), eq_p(om3, "(2.3)", "01010003"),
        eq_p(om4, "(2.4)", "01010004"), eq_p(om5, "(2.5)", "01010005"), eq_p(om6, "(2.6)", "01010006"),
        fig_p, cap_fig,
        cap_t1, tbl1, cap_t2, tbl2, cap_t3, tbl3, ref_p, bad_style_p,
    ]
    for el in items:
        body.append(el)
    sect = etree.SubElement(body, W + "sectPr")
    pgsz = etree.SubElement(sect, W + "pgSz"); pgsz.set(W + "w", "11906"); pgsz.set(W + "h", "16838")
    pgmar = etree.SubElement(sect, W + "pgMar")
    for k, v in (("top", "1440"), ("right", "1418"), ("bottom", "1440"), ("left", "1418"), ("header", "720"), ("footer", "720"), ("gutter", "0")):
        pgmar.set(W + k, v)

    doc = etree.Element(W + "document", nsmap={
        "w": W[1:-1], "m": M[1:-1], "r": R[1:-1], "a": A_NS_STR, "w14": W14[1:-1],
        "wp": WP_NS, "pic": PIC_NS, "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    })
    doc.set("{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable", "w14")
    doc.append(body)

    styles_xml = (
        f'<w:styles xmlns:w="{W[1:-1]}">'
        '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
        '</w:styles>'
    ).encode("utf-8")
    ct_xml = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>'''
    root_rels = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''
    doc_rels = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>'''
    write_parts({
        "[Content_Types].xml": ct_xml, "_rels/.rels": root_rels,
        "word/document.xml": etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True),
        "word/styles.xml": styles_xml, "word/_rels/document.xml.rels": doc_rels,
        "word/media/image1.png": fig_png.read_bytes(),
    }, path)


def _omwrap(nodes):
    om = etree.Element(M + "oMath")
    for n in nodes:
        om.append(n)
    return om


def make_english_figure(path: Path) -> None:
    im = Image.new("RGB", (640, 200), (255, 255, 255))
    d = ImageDraw.Draw(im)
    # 顶部曲线区（保护区）：坐标轴与上升折线
    d.line([(40, 115), (600, 115)], fill=(0, 0, 0), width=2)
    d.line([(40, 20), (40, 115)], fill=(0, 0, 0), width=2)
    pts = [(40 + i * 5, 110 - int(i * 0.6) - (8 if i % 7 == 0 else 0)) for i in range(105)]
    d.line(pts, fill=(30, 90, 200), width=2)
    # 底部英文标签（位于 y=148..182 纯白背景区）
    d.text((75, 152), "Normal", fill=(0, 0, 0))
    d.text((300, 152), "Defect", fill=(0, 0, 0))
    d.text((520, 152), "Failure", fill=(0, 0, 0))
    im.save(path, dpi=(300, 300))


def run_demo(work_dir: Path) -> dict:
    work_dir = Path(work_dir)
    if work_dir.exists():
        shutil.rmtree(work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    timings = {}

    def timed(name, fn):
        t0 = time.perf_counter()
        out = fn()
        timings[name] = round(time.perf_counter() - t0, 2)
        return out

    fig_en = work_dir / "figure_en.png"
    make_english_figure(fig_en)
    src = work_dir / "input.docx"
    make_demo_docx(src, fig_en)
    v0 = verify_docx(src)
    assert v0["ok"], f"demo input XSD failed: {v0}"

    # 0) 位图英文标签中文化（经统一 CLI 直通 thesis_fast raster）
    font_candidates = [
        "/System/Library/Fonts/Supplemental/Songti.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
    ]
    font_path = next((f for f in font_candidates if Path(f).exists()), None)
    fig_cn = work_dir / "figure_cn.png"
    raster_report_path = work_dir / "raster_report.json"
    if font_path:
        raster_spec = {
            "version": 1,
            "items": [{
                "id": "demo_cn", "source": str(fig_en), "output": str(fig_cn),
                "background_guards": [{"rect": [0, 128, 640, 140], "color": [255, 255, 255, 255], "tolerance": 0}],
                "erase": [[0, 140, 640, 200]], "erase_fills": [[255, 255, 255, 255]],
                "protect": [[0, 0, 640, 140]],
                "labels": [
                    {"text": "正常状态", "at": [105, 170], "bounds": [0, 140, 213, 200], "font": font_path, "size": 22, "anchor": "mm"},
                    {"text": "缺陷状态", "at": [320, 170], "bounds": [213, 140, 426, 200], "font": font_path, "size": 22, "anchor": "mm"},
                    {"text": "失效状态", "at": [535, 170], "bounds": [426, 140, 640, 200], "font": font_path, "size": 22, "anchor": "mm"},
                ],
            }],
        }
        rs_path = work_dir / "raster_manifest.json"
        rs_path.write_text(json.dumps(raster_spec, ensure_ascii=False, indent=1), encoding="utf-8")
        proc = subprocess.run([sys.executable, str(ROOT / "adk"), "raster", str(rs_path), "--report", str(raster_report_path)],
                              capture_output=True, text=True)
        assert proc.returncode == 0 and fig_cn.exists(), f"raster failed: {proc.stdout} {proc.stderr}"
        raster_ok = True
    else:
        shutil.copy2(fig_en, fig_cn)
        raster_ok = "skipped_no_cjk_font"

    # 1) 公式排版 + 严格 PDF 准出闭环
    f_out = work_dir / "step1_formula.docx"
    r_formula = timed("formula_pipeline", lambda: run_formula_pipeline(src, f_out, spec={}, work_dir=work_dir / "wf"))
    assert r_formula["ok"], f"formula pipeline failed: {r_formula}"

    # 2) 三线表规范化（自动跳过公式布局表）
    t_out = work_dir / "step2_tables.docx"
    r_tables = timed("format_tables", lambda: format_tables(f_out, t_out, spec={"caption_regex": r"^表\s*1\."}))
    assert r_tables["ok"], f"format_tables failed: {r_tables}"

    # 3) 拆表：表 1.2 按“工况”列拆成 3 个独立编号子表并同步后续编号与引用
    s_out = work_dir / "step3_split.docx"
    r_split = timed("split_tables", lambda: split_tables(t_out, s_out, spec={
        "caption_match": "表 1.2  各工况离线最优参数", "group_by_col": 0, "groups": "auto", "drop_group_col": True,
        "self_ref_policy": "keep",
    }))
    assert r_split["ok"], f"split_tables failed: {r_split}"

    # 风格门控：修正前先跑一次（应拦截 paraId / limit_tw）
    ref_txt = work_dir / "style_reference.txt"
    ref_txt.write_text(
        "本文基于退化过程建立状态模型，并通过实测数据验证方法的有效性。其中参数由历史阶段数据离线估计得到。"
        "针对复杂工况下的不确定性，提出一种自适应阈值调整机制。实验结果表明该方法能够降低维护成本。"
        "如式(2.1)所示，可靠性函数随时间单调递减。同时考虑检测误差对决策结果的影响，保证策略的鲁棒性。"
        "与传统周期策略相比，所提方法在非平稳退化场景下具有更好的适应性。进一步分析可知阈值对成本率影响显著。"
        "采用 PCA 与 Hankel 矩阵提取退化信号的主要特征，从而提高识别精度。\n",
        encoding="utf-8",
    )
    prof_path = work_dir / "style_profile.json"
    r_distill = timed("distill_style", lambda: distill_style(str(ref_txt), str(prof_path)))
    assert r_distill["ok"]
    style_before = timed("style_before", lambda: check_style(s_out, profile_path=str(prof_path), spec={"include_regex": r"paraId|limit_tw"}))
    assert style_before["pass"] is False and style_before["hard_violations"] >= 1, f"expected hard violations before fix, got {style_before}"

    # 4) 文本/表头/图片批量事务（中文化表头、清除代码词、写回中文位图）
    text_out = work_dir / "final.docx"
    manifest = {
        "version": 1,
        "ops": [
            {"op": "replace_table_headers", "caption_match": "表 1.1", "headers": ["策略", "成本率", "停机时间"]},
            {"op": "replace_span", "contains": "paraId", "old": "paraId", "new": "段落", "count": 1},
            {"op": "replace_span", "contains": "limit_tw", "old": "limit_tw", "new": "宽度阈值", "count": 1},
            {"op": "replace_media", "target_part": "word/media/image1.png", "source": str(fig_cn)},
        ],
    }
    mpath = work_dir / "text_manifest.json"
    mpath.write_text(json.dumps(manifest, ensure_ascii=False, indent=1), encoding="utf-8")
    r_text1 = timed("text_manifest_build", lambda: run_text_manifest(s_out, text_out, manifest=manifest, work_dir=work_dir / "text_cache"))
    assert r_text1["ok"], f"text manifest failed: {r_text1}"
    r_text2 = timed("text_manifest_cached", lambda: run_text_manifest(s_out, text_out, manifest=manifest, work_dir=work_dir / "text_cache"))
    assert r_text2.get("cached") is True, f"expected cache hit on repeat run, got {r_text2}"

    style_after = timed("style_after", lambda: check_style(text_out, profile_path=str(prof_path)))
    assert style_after["hard_violations"] == 0, f"hard violations remain after fix: {style_after}"

    # 5) 拆表编号与引用同步验证
    doc_xml = etree.fromstring(read_parts(text_out)["word/document.xml"])
    all_w_text = [wt_text(p) for p in doc_xml.iter(W + "p")]
    cap_texts = [t for t in all_w_text if t.startswith("表 1.")]
    assert "表 1.1  不同策略的维护结果" in cap_texts, cap_texts
    assert any(t.startswith("表 1.5") for t in cap_texts), f"expected 表 1.3 -> 表 1.5 renumbered, got {cap_texts}"
    assert any("表 1.5 所示" in t for t in all_w_text), f"expected inline reference 表 1.3->表 1.5 updated, got {all_w_text}"

    # 最终守恒与 XSD 验证：自公式稿之后的所有文本/表格/媒体操作都未改动任何数学 m:t
    v_final = verify_docx(text_out, baseline=f_out, expect_math_unchanged=True)
    assert v_final["ok"] and v_final.get("math_equal") is True, v_final

    return {
        "ok": True,
        "work_dir": str(work_dir),
        "final_docx": str(text_out),
        "raster_ok": raster_ok,
        "formula": {k: r_formula[k] for k in ("formulas", "left_align", "iterations", "max_nx1_err_tw", "max_mlw", "min_gap")},
        "tables_overflow_risk": r_tables.get("overflow_risk_count", 0),
        "split_created_tables": r_split.get("created_tables"),
        "text_cached_second_run": r_text2.get("cached"),
        "style_before_hard": style_before["hard_violations"],
        "style_after_hard": style_after["hard_violations"],
        "math_equal_after_all_edits": v_final.get("math_equal"),
        "timings_s": timings,
    }


def main():
    ap = argparse.ArgumentParser(description="academic-docx-kit 全链路一键演示")
    ap.add_argument("--work-dir", default=None, help="产物输出目录（默认自动创建临时目录）")
    args = ap.parse_args()
    wd = Path(args.work_dir) if args.work_dir else Path(tempfile.mkdtemp(prefix="adk_demo_"))
    summary = run_demo(wd)
    out_summary = wd / "demo_summary.json"
    out_summary.write_text(json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps({"ok": True, "summary_file": str(out_summary), **{k: v for k, v in summary.items() if k not in ("work_dir", "timings_s")}}, ensure_ascii=False, separators=(",", ":")))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
