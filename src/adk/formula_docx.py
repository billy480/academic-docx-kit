"""通用三栏无边框公式编号表 + OMML 安全断行/左对齐排版构建器。

只修改 word/document.xml，其余 zip 部件字节不变；不改动正文交叉引用，不全局清理域代码。
"""
from __future__ import annotations

import copy
import json
import random
import re
from collections import Counter
from pathlib import Path

from lxml import etree

from .common import (
    W, M, A, R, W14, PARSER, insert_ord, mt_text, atomic_write_json,
)
from .opc import read_parts, patch_docx
from .math_wrap import (
    build_rows_for_om, make_eqarr, logical_rows_of, math_width,
    narrow_inner_matrices, narrow_inner_conditions, narrow_wide_nary_e,
)

DEFAULT_NUM_PATTERN = r"^[（(]\s*\d+(?:\s*[.．]\s*\d+)?\s*[）)]$"
_CORE_NUM_RE = re.compile(r"[（(]\s*\d+(?:\s*[.．]\s*\d+)?\s*[）)]")
_CHAP_NUM_RE = re.compile(r"^[（(]\s*(\d+)\s*[.．]\s*(\d+)\s*[）)]$")
_ISOLATED_ROWS = ("", "P", "E", "+", "-", "−", "=", ",", "，")


class FormulaBuildError(ValueError):
    """公式布局硬约束失败（携带公式编号供闭环定位调参）。"""

    def __init__(self, message: str, num: str | None = None):
        super().__init__(message)
        self.num = num


def _is_in_math(el, stop):
    anc = el.getparent()
    while anc is not None and anc is not stop:
        if anc.tag in (M + "oMath", M + "oMathPara"):
            return True
        anc = anc.getparent()
    return False


def _nonmath_text(p: etree._Element) -> str:
    return "".join(t.text or "" for t in p.iter(W + "t") if not _is_in_math(t, p))


def _strip_ws(s: str) -> str:
    return re.sub(r"[\s\xa0　]+", "", s or "")


def _extract_num(nonmath: str, pat_str: str) -> str | None:
    s = (nonmath or "").strip(" \t\r\n\xa0　")
    if not s:
        return None
    try:
        if re.fullmatch(pat_str, s):
            return s
    except re.error as e:
        raise ValueError(f"invalid num_pattern {pat_str!r}: {e}")
    core = pat_str
    if core.startswith("^"):
        core = core[1:]
    if core.endswith("$"):
        core = core[:-1]
    ms = list(re.finditer(core, s))
    if len(ms) == 1:
        m = ms[0]
        if not s[:m.start()].strip() and not s[m.end():].strip():
            return m.group(0).strip()
    if len(ms) == 1 and _strip_ws(s[:ms[0].start()]) == "" and _strip_ws(s[ms[0].end():]) == "":
        return ms[0].group(0)
    # 兼容用户传入不带完整锚点的通用编号正则时的空白前后缀
    m2 = _CORE_NUM_RE.fullmatch(s)
    return m2.group(0) if m2 else None


def _norm_num(s: str, normalize_parens: bool) -> str:
    s = (s or "").strip()
    if not normalize_parens:
        return s
    s = s.replace("（", "(").replace("）", ")").replace("．", ".")
    return re.sub(r"\s+", "", s)


def _chapter_of(num: str | None) -> int | None:
    if not num:
        return None
    m = _CHAP_NUM_RE.match(num.strip())
    return int(m.group(1)) if m else None


def _text_width_of(root: etree._Element, body: etree._Element) -> int:
    sects = root.findall(".//" + W + "sectPr")
    sect = body.find(W + "sectPr")
    if sect is None and sects:
        sect = sects[-1]
    if sect is not None:
        pg_sz = sect.find(W + "pgSz")
        pg_mar = sect.find(W + "pgMar")
        if pg_sz is not None and pg_mar is not None:
            try:
                w = int(pg_sz.get(W + "w"))
                ml = int(pg_mar.get(W + "left", "0"))
                mr = int(pg_mar.get(W + "right", "0"))
                if w - ml - mr > 1000:
                    return w - ml - mr
            except (TypeError, ValueError):
                pass
    return 9070


def _new_pid(used_pids: set[str], rng: random.Random) -> str:
    while True:
        pid = f"{rng.getrandbits(31) or 1:08X}"
        if pid not in used_pids:
            used_pids.add(pid)
            return pid


def _set_rpr_fonts_sz(rpr: etree._Element, sz_val: str, with_fonts: bool = True):
    if with_fonts:
        for tag in ("rFonts", "sz", "szCs"):
            old = rpr.find(W + tag)
            if old is not None:
                rpr.remove(old)
        rf = etree.Element(W + "rFonts")
        rf.set(W + "ascii", "Times New Roman")
        rf.set(W + "hAnsi", "Times New Roman")
        rf.set(W + "eastAsia", "宋体")
        rf.set(W + "cs", "Times New Roman")
        insert_ord(rpr, rf)
        sz = etree.Element(W + "sz"); sz.set(W + "val", sz_val)
        szcs = etree.Element(W + "szCs"); szcs.set(W + "val", sz_val)
        insert_ord(rpr, sz)
        insert_ord(rpr, szcs)
    else:
        for tag in ("sz", "szCs"):
            sz = rpr.find(W + tag)
            if sz is None:
                sz = etree.Element(W + tag)
                insert_ord(rpr, sz)
            sz.set(W + "val", sz_val)


def cell_ppr(jc_val: str, mark_sz: str = "24", before: str = "0", after: str = "0") -> etree._Element:
    ppr = etree.Element(W + "pPr")
    kl = etree.Element(W + "keepLines"); insert_ord(ppr, kl)
    sg = etree.Element(W + "snapToGrid"); sg.set(W + "val", "0"); insert_ord(ppr, sg)
    sp = etree.Element(W + "spacing")
    sp.set(W + "before", before); sp.set(W + "after", after)
    sp.set(W + "line", "240"); sp.set(W + "lineRule", "auto")
    insert_ord(ppr, sp)
    ind = etree.Element(W + "ind")
    ind.set(W + "left", "0"); ind.set(W + "right", "0")
    ind.set(W + "firstLine", "0"); ind.set(W + "firstLineChars", "0")
    insert_ord(ppr, ind)
    jc = etree.Element(W + "jc"); jc.set(W + "val", jc_val); insert_ord(ppr, jc)
    rpr = etree.Element(W + "rPr"); _set_rpr_fonts_sz(rpr, mark_sz, with_fonts=True); insert_ord(ppr, rpr)
    return ppr


def _new_para(jc_val: str, used_pids: set[str], rng: random.Random, mark_sz: str = "24") -> etree._Element:
    p = etree.Element(W + "p")
    p.set(W14 + "paraId", _new_pid(used_pids, rng))
    p.append(cell_ppr(jc_val, mark_sz))
    return p


def _make_omath_para(om_el: etree._Element, jc_val: str) -> etree._Element:
    omp = etree.Element(M + "oMathPara")
    op = etree.SubElement(omp, M + "oMathParaPr")
    jc = etree.SubElement(op, M + "jc"); jc.set(M + "val", jc_val)
    omp.append(om_el)
    return omp


def _apply_math_sz(container: etree._Element, sz_str: str):
    for mr in container.iter(M + "r"):
        rpr = mr.find(W + "rPr")
        if rpr is None:
            rpr = etree.Element(W + "rPr")
            mrpr = mr.find(M + "rPr")
            if mrpr is not None:
                mrpr.addnext(rpr)
            else:
                mr.insert(0, rpr)
        _set_rpr_fonts_sz(rpr, sz_str, with_fonts=False)
    for cpr in container.iter(M + "ctrlPr"):
        rpr = cpr.find(W + "rPr")
        if rpr is None:
            rpr = etree.Element(W + "rPr")
            cpr.insert(0, rpr)
        _set_rpr_fonts_sz(rpr, sz_str, with_fonts=False)


def _row_w_est(row_nodes, em_pt: float) -> float:
    """行墨迹宽度估计（twips）：含 m:m 大括号/矩阵时取最宽子行而非多行累加。"""
    mm_ws = []
    mms = [x for x in row_nodes if x.tag == M + "m"]
    for d in [x for x in row_nodes if x.tag == M + "d"]:
        mms.extend(list(d.iter(M + "m")))
    for mm in mms:
        mrs_w = []
        for mr in mm.findall(M + "mr"):
            me = mr.find(M + "e")
            if me is not None:
                mrs_w.append(sum(math_width(y, em_pt) for y in me) * 20.0 * 0.95)
        if mrs_w:
            mm_ws.append(max(mrs_w))
    base_w = sum(math_width(x, em_pt) for x in row_nodes if x.tag not in (M + "m", M + "d")) * 20.0 * 0.95
    d_extra = sum(math_width(x, em_pt) * 20.0 * 0.95 for x in row_nodes if x.tag == M + "d" and x.find(".//" + M + "m") is None)
    return base_w + d_extra + (max(mm_ws) if mm_ws else 0.0)


def _make_table(col_w, text_w: int, sz_str: str, num_sz_str: str, num_str: str):
    tbl = etree.Element(W + "tbl")
    tbl_pr = etree.SubElement(tbl, W + "tblPr")
    tw = etree.SubElement(tbl_pr, W + "tblW"); tw.set(W + "w", str(text_w)); tw.set(W + "type", "dxa")
    jc = etree.SubElement(tbl_pr, W + "jc"); jc.set(W + "val", "center")
    borders = etree.SubElement(tbl_pr, W + "tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = etree.SubElement(borders, W + side); b.set(W + "val", "nil")
    layout = etree.SubElement(tbl_pr, W + "tblLayout"); layout.set(W + "type", "fixed")
    mar = etree.SubElement(tbl_pr, W + "tblCellMar")
    for side, val in (("top", "100"), ("left", "0"), ("bottom", "100"), ("right", "0")):
        m = etree.SubElement(mar, W + side); m.set(W + "w", val); m.set(W + "type", "dxa")

    grid = etree.SubElement(tbl, W + "tblGrid")
    for wv in col_w:
        gc = etree.SubElement(grid, W + "gridCol"); gc.set(W + "w", str(wv))

    tr = etree.SubElement(tbl, W + "tr")
    tr_pr = etree.SubElement(tr, W + "trPr")
    etree.SubElement(tr_pr, W + "cantSplit")

    tcs = []
    for wv in col_w:
        tc = etree.SubElement(tr, W + "tc")
        tc_pr = etree.SubElement(tc, W + "tcPr")
        tcw = etree.SubElement(tc_pr, W + "tcW"); tcw.set(W + "w", str(wv)); tcw.set(W + "type", "dxa")
        va = etree.SubElement(tc_pr, W + "vAlign"); va.set(W + "val", "center")
        tcs.append(tc)
    return tbl, tcs


def _fill_number_cell(tc3, num_str: str, num_sz_str: str, used_pids, rng):
    p3 = _new_para("right", used_pids, rng, mark_sz=num_sz_str)
    r3 = etree.SubElement(p3, W + "r")
    rpr3 = etree.SubElement(r3, W + "rPr")
    _set_rpr_fonts_sz(rpr3, num_sz_str, with_fonts=True)
    t3 = etree.SubElement(r3, W + "t")
    t3.text = num_str
    tc3.append(p3)


def build_formula_docx(input_docx, output_docx, spec: dict, work_dir=None) -> dict:
    """构建三栏公式布局 docx。详见模块文档与 spec 约定。"""
    spec = dict(spec or {})
    in_path = Path(input_docx)
    out_path = Path(output_docx)
    if in_path.resolve() == out_path.resolve():
        raise ValueError(f"input_docx and output_docx must differ: {in_path}")
    if work_dir is None:
        wd = out_path.parent / ".adk_formula_work"
    else:
        wd = Path(work_dir)
    wd.mkdir(parents=True, exist_ok=True)

    parts = read_parts(in_path)
    orig_bytes = parts["word/document.xml"]
    root = etree.fromstring(orig_bytes, parser=PARSER)
    body = root.find(W + "body")
    if body is None:
        raise ValueError("word/document.xml has no w:body")

    text_w = int(spec.get("text_width_twips") or _text_width_of(root, body))
    scale = text_w / 9070.0
    if spec.get("col_widths") is not None:
        col_w = tuple(int(x) for x in spec["col_widths"])
        if len(col_w) != 3 or sum(col_w) != text_w:
            raise ValueError(f"col_widths must have 3 entries summing to {text_w}, got {col_w}")
    else:
        cw_l = int(round(500 * scale))
        cw_r = int(round(1100 * scale))
        col_w = (cw_l, text_w - cw_l - cw_r, cw_r)

    sz_pt = float(spec.get("sz_pt", 12.0))
    em_pt = sz_pt
    sz_str = str(int(round(sz_pt * 2)))
    num_sz_pt = float(spec.get("num_sz_pt", 12.0))
    num_sz_str = str(int(round(num_sz_pt * 2)))
    num_pattern = spec.get("num_pattern", DEFAULT_NUM_PATTERN)
    min_math_chars = int(spec.get("min_math_chars", 8))
    allow_unnumbered = bool(spec.get("allow_unnumbered", True))
    number_mode = spec.get("number_mode", "preserve")
    normalize_parens = bool(spec.get("normalize_parens", False))
    include_table_formulas = bool(spec.get("include_table_formulas", False))
    separate_drawings = bool(spec.get("separate_drawings", True))
    left_align_sym_eq = bool(spec.get("left_align_sym_eq", True))

    def_num_limits = (
        int(round(5800 * scale)),
        int(round(5600 * scale)),
        int(round(4400 * scale)),
    )
    tune = spec.get("tune") or {}
    overrides = spec.get("overrides") or {}

    # 自审基线数据
    m_t_before = [t.text or "" for t in root.iter(M + "t")]
    blip_ids_before = [b.get(R + "embed") for b in root.iter(A + "blip")]
    bm_s_before = Counter(b.get(W + "id") for b in root.iter(W + "bookmarkStart"))
    bm_e_before = Counter(b.get(W + "id") for b in root.iter(W + "bookmarkEnd"))
    orig_instr_list = [t.text or "" for t in root.iter(W + "instrText")]

    used_pids = {e.get(W14 + "paraId") for e in root.iter() if e.get(W14 + "paraId")}
    rng = random.Random(int(spec.get("seed", 777)))

    # 发现目标公式段（仅 body 直接子 w:p，默认跳过表格内段落保证幂等）
    targets = []
    skipped_paragraphs = []
    candidates = list(body) if not include_table_formulas else body.findall(".//" + W + "p")
    for p in candidates:
        if p.tag != W + "p":
            continue
        # 顶层数学对象：直接子 m:oMath 或 m:oMathPara 中的 m:oMath（排除嵌套在其他 oMath 内的）
        top_oms = []
        for ch in p:
            if ch.tag == M + "oMath":
                top_oms.append(ch)
            elif ch.tag == M + "oMathPara":
                top_oms.extend(ch.findall(M + "oMath"))
        oms_all = p.findall(".//" + M + "oMath")
        if not top_oms and oms_all:
            top_oms = [o for o in oms_all if not any(a.tag == M + "oMath" for a in o.iterancestors() if a is not p)]
        if not top_oms:
            continue
        # 统计全部非嵌套顶层 om 的 m:t 长度
        mt_len = sum(len(mt_text(o)) for o in top_oms)
        orig_para_id = p.get(W14 + "paraId")
        body_idx = list(body).index(p) if p.getparent() is body else -1
        if mt_len < min_math_chars:
            continue
        nonmath = _nonmath_text(p)
        num_orig = _extract_num(nonmath, num_pattern)
        nonmath_clean = _strip_ws(nonmath)
        if num_orig is None:
            if nonmath_clean:
                skipped_paragraphs.append({
                    "body_index": body_idx, "paraId": orig_para_id,
                    "reason": "non-number non-math text", "snippet": nonmath.strip()[:40],
                })
                continue
            if not allow_unnumbered:
                skipped_paragraphs.append({
                    "body_index": body_idx, "paraId": orig_para_id,
                    "reason": "unnumbered not allowed",
                })
                continue
        targets.append({
            "el": p, "top_oms": top_oms, "orig_num": num_orig,
            "body_index": body_idx, "seq": len(targets), "paraId": orig_para_id,
            "mt_len": mt_len,
        })

    # 章节提示：优先取该段及其之后最近一个显式 "(ch.i)" 编号的章号（无前导编号时继承前文最后章号）
    n_t = len(targets)
    chap_hints = [1] * n_t
    explicit_chs = [ch for ch in (_chapter_of(t["orig_num"]) for t in targets) if ch is not None]
    cur_ch = explicit_chs[-1] if explicit_chs else 1
    for i in range(n_t - 1, -1, -1):
        ch = _chapter_of(targets[i]["orig_num"])
        if ch is not None:
            cur_ch = ch
        chap_hints[i] = cur_ch

    reserved_nums = set()
    if number_mode == "preserve":
        for t in targets:
            if t["orig_num"]:
                reserved_nums.add(_norm_num(t["orig_num"], normalize_parens))

    used_nums = set()
    chap_counters: dict[int, int] = {}
    fallback_counters: dict[int, int] = {}
    for i, t in enumerate(targets):
        orig = t["orig_num"]
        if number_mode == "sequential" or (orig is None and number_mode != "preserve"):
            ch = chap_hints[i]
            k = chap_counters.get(ch, 0) + 1
            num = f"({ch}.{k})"
            while num in used_nums:
                k += 1
                num = f"({ch}.{k})"
            chap_counters[ch] = k
        elif number_mode == "preserve" and orig is not None:
            num = _norm_num(orig, normalize_parens)
        else:
            ch = chap_hints[i]
            k = fallback_counters.get(ch, 0) + 1
            while f"({ch}.{k})" in reserved_nums or f"({ch}.{k})" in used_nums:
                k += 1
            fallback_counters[ch] = k
            num = f"({ch}.{k})"
        t["num"] = num
        used_nums.add(num)

    # 断行/左对齐宽度校准缓存
    calib_path = wd / "left_align_calib.json"
    calib_data = {}
    if calib_path.exists():
        try:
            calib_data = json.loads(calib_path.read_text(encoding="utf-8")) or {}
        except Exception:
            calib_data = {}

    formula_numbers = []
    wrap_info = {}
    inserted_tbls = []
    left_align_count = 0

    for i, t in enumerate(targets):
        el = t["el"]
        num_str = t["num"]
        formula_numbers.append(num_str)

        # overrides / tune 支持按编号、原 body 下标或序号字符串
        keys = [str(t["body_index"]), str(t["seq"]), num_str]
        cfg = {"limit": def_num_limits[0], "inner_limit": def_num_limits[1], "nary_limit": def_num_limits[2]}
        for src in (tune, overrides):
            for k in keys:
                if k in src and isinstance(src[k], dict):
                    for kk in ("limit", "inner_limit", "nary_limit", "pad_left"):
                        if kk in src[k]:
                            cfg[kk] = src[k][kk]
        limit_tw = int(cfg["limit"])
        inner_limit = int(cfg["inner_limit"])
        nary_limit = int(cfg["nary_limit"])

        # 1) 提取 m:oMath（若原段用 m:oMathPara 包装则取出单个 oMath），多个顶层 oMath 顺序合并
        top_oms = t["top_oms"]
        om = top_oms[0]
        for extra in top_oms[1:]:
            for ch in list(extra):
                if ch.tag != M + "oMathPr":
                    om.append(ch)
        # 2) 图片拆分：drawing run 先移到独立新段稍后插入公式表之后
        draw_runs = []
        fig_p = None
        if separate_drawings:
            draw_runs = [r for r in el.findall(W + "r") if r.findall(".//" + W + "drawing")]
            if not draw_runs:
                draw_runs = [r for r in el.findall(".//" + W + "r") if r.findall(".//" + W + "drawing") and not _is_in_math(r, el)]
            if draw_runs:
                fig_p = etree.Element(W + "p")
                fig_p.set(W14 + "paraId", _new_pid(used_pids, rng))
                fig_p.append(cell_ppr("center", num_sz_str))
                for r in draw_runs:
                    r.getparent().remove(r)
                    fig_p.append(r)

        # 3) 收集非 om 的书签并从原段清空非数学内容（fldChar 成组移除，不遗留半对域代码）
        omp_orig = el.find(M + "oMathPara")
        if om.getparent() is not None:
            om.getparent().remove(om)
        bms_start = list(el.findall(".//" + W + "bookmarkStart"))
        bms_end = list(el.findall(".//" + W + "bookmarkEnd"))
        for b in bms_start + bms_end:
            if b.getparent() is not None:
                b.getparent().remove(b)
        for ch in list(el):
            el.remove(ch)
        # om 若因嵌套还在 extra 容器中无需保留（已合并子节点）
        if omp_orig is not None and len(omp_orig.findall(".//" + M + "t")):
            # 防御：若 oMathPara 内还有未提取的数学内容则报错而非静默丢失 m:t
            raise FormulaBuildError(f"unhandled math content inside oMathPara in {num_str}", num=num_str)

        # 4) 内层窄化（先内后外）
        narrow_wide_nary_e(om, nary_limit, em_pt=em_pt)
        narrow_inner_matrices(om, inner_limit, cal_scale=1.0, em_pt=em_pt)
        narrow_inner_conditions(om, inner_limit, cal_scale=1.0, em_pt=em_pt)

        rows_nodes, wrapped = build_rows_for_om(om, limit_tw, em_pt=em_pt, cal_scale=1.0)
        first_txt = _strip_ws("".join(mt_text(x) for x in rows_nodes[0])) if rows_nodes and rows_nodes[0] else ""
        is_sym_eq_first = (
            left_align_sym_eq and len(rows_nodes) >= 2
            and first_txt.endswith("=") and len(first_txt) > 1
            and bool(first_txt[:-1])
        )

        # 5) 构造三栏表（先记录原段在父节点中的位置，避免移入单元格后丢失原父引用）
        orig_parent = el.getparent()
        orig_pos = list(orig_parent).index(el)
        tbl, tcs = _make_table(col_w, text_w, sz_str, num_sz_str, num_str)
        tcs[0].append(_new_para("left", used_pids, rng, mark_sz=sz_str))

        pad_left_tw = 0
        if is_sym_eq_first:
            for r in rows_nodes:
                rt_clean = _strip_ws("".join(mt_text(x) for x in r))
                if rt_clean in _ISOLATED_ROWS:
                    raise FormulaBuildError(
                        f"isolated symbol row {rt_clean!r} in formula {num_str} (limit={limit_tw}, rows={len(rows_nodes)})",
                        num=num_str,
                    )
            if cfg.get("pad_left") is not None:
                pad_left_tw = int(cfg["pad_left"])
            else:
                calib_w = (calib_data.get(num_str) or {}).get("w")
                if calib_w and 1000 < float(calib_w) < col_w[1] * 1.2:
                    eff_w = float(calib_w)
                else:
                    eff_w = max((_row_w_est(r, em_pt) for r in rows_nodes), default=0.0)
                pad_left_tw = int(max(100.0, min(col_w[1] * 0.2, (col_w[1] - eff_w) * 0.45)))

            for ri, row_nodes in enumerate(rows_nodes):
                p_cur = el if ri == 0 else _new_para("left", used_pids, rng, mark_sz=sz_str)
                for old_ppr in p_cur.findall(W + "pPr"):
                    p_cur.remove(old_ppr)
                ppr = cell_ppr("left", sz_str, before="0", after="30")
                sp = ppr.find(W + "spacing")
                sp.set(W + "line", "250"); sp.set(W + "lineRule", "auto")
                ind = ppr.find(W + "ind")
                ind.set(W + "left", str(pad_left_tw))
                if ri < len(rows_nodes) - 1:
                    insert_ord(ppr, etree.Element(W + "keepNext"))
                p_cur.insert(0, ppr)
                om_cur = om if ri == 0 else etree.Element(M + "oMath")
                for c in list(om_cur):
                    om_cur.remove(c)
                for node in row_nodes:
                    om_cur.append(node)
                omp_wrap = _make_omath_para(om_cur, "left")
                p_cur.append(omp_wrap)
                if ri == 0:
                    for bm in bms_start:
                        omp_wrap.addprevious(bm)
                    for be in reversed(bms_end):
                        omp_wrap.addnext(be)
                _apply_math_sz(om_cur, sz_str)
                tcs[1].append(p_cur)
            n_rows = len(rows_nodes)
            wrapped_flag = True
            left_align = True
            left_align_count += 1
        else:
            ppr = cell_ppr("center", sz_str)
            el.append(ppr)
            if wrapped:
                for ch in list(om):
                    om.remove(ch)
                om.append(make_eqarr(rows_nodes))
            mjc = "centerGroup" if wrapped else "center"
            omp_wrap = _make_omath_para(om, mjc)
            el.append(omp_wrap)
            for bm in bms_start:
                omp_wrap.addprevious(bm)
            for be in reversed(bms_end):
                omp_wrap.addnext(be)
            _apply_math_sz(om, sz_str)
            tcs[1].append(el)
            n_rows = len(rows_nodes) if wrapped else max(1, len(logical_rows_of(om)))
            wrapped_flag = bool(wrapped)
            left_align = False

        _fill_number_cell(tcs[2], num_str, num_sz_str, used_pids, rng)

        # 替换原公式段位置为布局表；若有图片段则紧随表后插入
        if el.getparent() is orig_parent:
            orig_parent.remove(el)
        orig_parent.insert(orig_pos, tbl)
        if fig_p is not None:
            orig_parent.insert(orig_pos + 1, fig_p)
        inserted_tbls.append(tbl)

        wrap_info[num_str] = {
            "num": num_str, "wrapped": bool(wrapped_flag), "rows": int(n_rows),
            "limit": int(limit_tw), "inner_limit": int(inner_limit), "nary_limit": int(nary_limit),
            "left_align": bool(left_align), "pad_left": int(pad_left_tw),
            "body_index": t["body_index"], "seq": i, "orig_num": t["orig_num"],
            "paraId": t["paraId"],
        }

    # 相邻两张公式布局表之间插 2pt spacer 段防 Word 合并相邻表
    inserted_ids = {id(t) for t in inserted_tbls}
    spacer_count = 0
    prev = None
    for child in list(body):
        if child.tag == W + "tbl" and prev is not None and prev.tag == W + "tbl" and (id(child) in inserted_ids or id(prev) in inserted_ids):
            sp = _new_para("left", used_pids, rng, mark_sz="4")
            sp_el = sp.find(W + "pPr/" + W + "spacing")
            sp_el.set(W + "line", "40"); sp_el.set(W + "lineRule", "exact")
            child.addprevious(sp)
            spacer_count += 1
        prev = child

    # ---------------- 自审 ----------------
    new_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    new_root = etree.fromstring(new_xml)
    m_t_after = [t.text or "" for t in new_root.iter(M + "t")]
    if m_t_after != m_t_before:
        raise FormulaBuildError("m:t sequence changed during formula layout", num=None)
    if [b.get(R + "embed") for b in new_root.iter(A + "blip")] != blip_ids_before:
        raise FormulaBuildError("drawing blip embed id sequence changed")
    if Counter(b.get(W + "id") for b in new_root.iter(W + "bookmarkStart")) != bm_s_before:
        raise FormulaBuildError("bookmarkStart id multiset changed")
    if Counter(b.get(W + "id") for b in new_root.iter(W + "bookmarkEnd")) != bm_e_before:
        raise FormulaBuildError("bookmarkEnd id multiset changed")
    pos_map = {}
    for idx, e in enumerate(new_root.iter()):
        if e.tag == W + "bookmarkStart":
            pos_map.setdefault(("s", e.get(W + "id")), []).append(idx)
        elif e.tag == W + "bookmarkEnd":
            pos_map.setdefault(("e", e.get(W + "id")), []).append(idx)
    bm_ids = {b.get(W + "id") for b in new_root.iter(W + "bookmarkStart")}
    for bid in bm_ids:
        ss = sorted(pos_map.get(("s", bid), []))
        ee = sorted(pos_map.get(("e", bid), []))
        for s_i, e_i in zip(ss, ee):
            if s_i >= e_i:
                raise FormulaBuildError(f"bookmark {bid} start appears after end")

    pids = [e.get(W14 + "paraId") for e in new_root.iter() if e.get(W14 + "paraId")]
    if len(pids) != len(set(pids)):
        raise FormulaBuildError("duplicate w14:paraId after layout")

    fld_after = [f.get(W + "fldCharType") for f in new_root.iter(W + "fldChar")]
    depth = 0
    min_depth = 0
    for ft in fld_after:
        if ft == "begin":
            depth += 1
        elif ft == "end":
            depth -= 1
            min_depth = min(min_depth, depth)
    if depth != 0 or min_depth < 0:
        raise FormulaBuildError(f"fldChar imbalance after formula build: depth={depth} min={min_depth}")

    instr_after_list = [t.text or "" for t in new_root.iter(W + "instrText")]
    tmp_o = list(orig_instr_list)
    for s in instr_after_list:
        if s in tmp_o:
            tmp_o.remove(s)
        else:
            raise FormulaBuildError("unexpected new instrText introduced by formula builder")
    removed_instr = tmp_o

    # 编号文本无域代码自审：右栏编号段只含纯 w:t
    f_tbls = inserted_tbls
    if len(f_tbls) != len(formula_numbers):
        raise FormulaBuildError("formula table count mismatch")

    audit = {
        "status": "PASS",
        "formula_numbers": formula_numbers,
        "formula_count": len(formula_numbers),
        "left_align_count": left_align_count,
        "cols": list(col_w),
        "text_width_tw": text_w,
        "number_mode": number_mode,
        "spacers": spacer_count,
        "removed_instr_count": len(removed_instr),
        "skipped_paragraphs": skipped_paragraphs,
        "wrap_info": wrap_info,
    }
    audit_path = wd / "build_audit.json"
    atomic_write_json(audit_path, audit)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    patch_docx(in_path, out_path, {"word/document.xml": new_xml})
    return {
        "ok": True,
        "formula_count": len(formula_numbers),
        "left_align_count": left_align_count,
        "cols": list(col_w),
        "text_width_tw": text_w,
        "audit_path": str(audit_path),
    }
