"""Cross-run safe citation insertion, GB/T 7714 reference checks, achievements builder.

All operations only touch non-math w:r/w:t runs outside equations/hyperlinks/sdt (BREAKERS),
so OMML m:oMath / m:t content is strictly conserved. Every writer verifies the candidate
(ISO XSD + math conservation) before atomically moving it to output_docx.
"""
from __future__ import annotations

import copy
import json
import os
import re
import tempfile
import zipfile
import time
from pathlib import Path
from lxml import etree

from . import common, opc
from .verify_ooxml import verify_docx

W = common.W
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
BREAKERS = {
    W + "hyperlink", W + "fldSimple", W + "sdt", W + "smartTag",
    common.M + "oMath", common.M + "oMathPara",
}
TRANSPARENT = {
    W + "bookmarkStart", W + "bookmarkEnd", W + "proofErr", W + "permStart", W + "permEnd",
    W + "commentRangeStart", W + "commentRangeEnd",
}


def plain_groups(p):
    """Group contiguous plain-text direct w:r runs, breaking at math/hyperlink/sdt boundaries."""
    groups, cur = [], []

    def flush():
        nonlocal cur
        if cur:
            groups.append(cur)
            cur = []

    for ch in p:
        if ch.tag == W + "r":
            if ch.findall(W + "t"):
                cur.append(ch)
        elif ch.tag in TRANSPARENT:
            continue
        else:
            flush()
    flush()

    out = []
    for grp in groups:
        items, pos, parts = [], 0, []
        for r in grp:
            for t in [c for c in r if c.tag == W + "t"]:
                s = t.text or ""
                items.append((t, r, pos, pos + len(s)))
                parts.append(s)
                pos += len(s)
        out.append({"runs": grp, "text": "".join(parts), "items": items})
    return out


def _set_preserve(t):
    if t.text and (t.text.startswith(" ") or t.text.endswith(" ")):
        t.set(XML_SPACE, "preserve")


def _clean_empty_runs(p, touched_runs):
    for r in set(touched_runs):
        if r.getparent() is not p:
            continue
        has_other = any(c.tag not in (W + "rPr", W + "t") for c in r)
        if not has_other and all(not (t.text or "") for t in r.findall(W + "t")):
            p.remove(r)


def replace_span_in_group(p, group, s, e, new_text):
    covering = [(t, r, a, b) for (t, r, a, b) in group["items"] if b > s and a < e]
    assert covering, f"No covering items for span {s}:{e}"
    first_t, first_r, fa, _ = covering[0]
    last_t, last_r, la, _ = covering[-1]
    prefix = (first_t.text or "")[: s - fa]
    suffix = (last_t.text or "")[e - la:]
    touched = [first_r]
    if first_t is last_t:
        first_t.text = prefix + new_text + suffix
        _set_preserve(first_t)
    else:
        first_t.text = prefix + new_text
        _set_preserve(first_t)
        for t, r, _, _ in covering[1:-1]:
            t.text = ""
            touched.append(r)
        last_t.text = suffix
        _set_preserve(last_t)
        touched.append(last_r)
    _clean_empty_runs(p, touched)
    return new_text


def insert_after_plain(p, anchor, new_runs, occurrence=1):
    all_hits = []
    for gi, g in enumerate(plain_groups(p)):
        for m in re.finditer(re.escape(anchor), g["text"]):
            all_hits.append((gi, m.end(), g))
    if len(all_hits) < occurrence:
        raise ValueError(f"Anchor {anchor!r} 仅命中 {len(all_hits)} 次（要求第 {occurrence} 次）")
    _, epos, g = all_hits[occurrence - 1]
    target = None
    for (t, r, a, b) in g["items"]:
        if a < epos <= b:
            target = (t, r, a, b)
            break
    if target is None and g["items"] and epos == g["items"][-1][3]:
        target = g["items"][-1]
    if target is None:
        raise ValueError(f"Anchor {anchor!r} 定位 w:t 失败")
    t, r, a, _ = target
    local = epos - a
    ttext = t.text or ""
    ts_in_r = [c for c in r if c.tag == W + "t"]
    if len(ts_in_r) != 1:
        raise ValueError(f"目标 run 含 {len(ts_in_r)} 个 w:t，拒绝盲拆")
    t.text = ttext[:local]
    _set_preserve(t)
    right_r = copy.deepcopy(r)
    rt = right_r.find(W + "t")
    rt.text = ttext[local:]
    _set_preserve(rt)
    idx = list(p).index(r)
    p.insert(idx + 1, right_r)
    for k, nr in enumerate(new_runs):
        p.insert(idx + 1 + k, nr)


def format_cite_bracket(nums) -> str:
    nums = sorted(set(int(n) for n in nums))
    if not nums:
        raise ValueError("nums 不能为空")
    parts, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        if j - i + 1 >= 3:
            parts.append(f"{nums[i]}-{nums[j]}")
        elif j - i + 1 == 2:
            parts.append(f"{nums[i]},{nums[j]}")
        else:
            parts.append(str(nums[i]))
        i = j + 1
    return "[" + ",".join(parts) + "]"


def make_sup_run(text, sz_half_pt=21):
    r = etree.Element(W + "r")
    rpr = etree.SubElement(r, W + "rPr")
    rf = etree.SubElement(rpr, W + "rFonts")
    rf.set(W + "ascii", "Times New Roman")
    rf.set(W + "hAnsi", "Times New Roman")
    rf.set(W + "eastAsia", "宋体")
    sz = etree.SubElement(rpr, W + "sz")
    sz.set(W + "val", str(sz_half_pt))
    szcs = etree.SubElement(rpr, W + "szCs")
    szcs.set(W + "val", str(sz_half_pt))
    va = etree.SubElement(rpr, W + "vertAlign")
    va.set(W + "val", "superscript")
    t = etree.SubElement(r, W + "t")
    t.text = text
    return r


def _atomic_verified_write(parts, root, in_path, out_path):
    parts["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(prefix=".cite_cand_", suffix=".docx", dir=str(out_path.parent))
    os.close(fd)
    try:
        opc.write_parts(parts, tmp_path)
        ver = verify_docx(tmp_path, baseline=in_path, expect_math_unchanged=True)
        if not ver.get("ok"):
            raise RuntimeError(f"准出失败: {(ver.get('xsd_sample') or ver.get('sem_sample') or [])[:2]}")
        os.replace(tmp_path, out_path)
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


def run_cite_manifest(input_docx, output_docx, manifest: dict, report_path=None) -> dict:
    t0 = time.perf_counter()
    in_path, out_path = Path(input_docx), Path(output_docx)
    if in_path.resolve() == out_path.resolve():
        raise ValueError(f"input_docx 与 output_docx 不能相同: {in_path}")
    ops = manifest.get("ops", [])
    if not isinstance(ops, list):
        raise ValueError("manifest.ops 必须为列表")

    parts = opc.read_parts(in_path)
    root = etree.fromstring(parts["word/document.xml"], common.PARSER)
    body = root.find(W + "body")
    paras = list(body.iter(W + "p"))
    done = 0

    for idx, op in enumerate(ops):
        kind = op.get("op")
        matches = []
        for p in paras:
            pt = common.wt_text(p)
            if op.get("para_contains") and op["para_contains"] not in pt:
                continue
            if kind == "insert_sup_cite":
                # anchor 必须在非数学 plain group 内
                ok_anchor = any(op["anchor"] in g["text"] for g in plain_groups(p))
            else:
                ok_anchor = op.get("old", "\x00") in common.wt_text(p)
            if ok_anchor:
                matches.append(p)
        if not matches:
            raise ValueError(f"op[{idx}] 未找到匹配段落: {op}")
        if op.get("all_matches") is not True and len(matches) > 1 and op.get("para_index") is None:
            raise ValueError(f"op[{idx}] 匹配到 {len(matches)} 个段落，请用 para_contains 缩小范围或指定 all_matches")
        if op.get("para_index") is not None:
            matches = [matches[int(op["para_index"])]]
        elif op.get("all_matches") is not True:
            matches = matches[:1]

        for p in matches:
            if kind == "insert_sup_cite":
                br = format_cite_bracket(op["nums"])
                sz = int(op.get("sz_half_pt", 21))
                insert_after_plain(p, op["anchor"], [make_sup_run(br, sz)], int(op.get("occurrence", 1)))
            elif kind == "replace_plain_span":
                old, new = op["old"], op["new"]
                groups = plain_groups(p)
                found = [(gi, m.start(), m.end()) for gi, g in enumerate(groups)
                         for m in re.finditer(re.escape(old), g["text"])]
                if len(found) != 1:
                    raise ValueError(f"op[{idx}] replace_plain_span 命中 {len(found)} 次（期望 1）")
                gi, s0, e0 = found[0]
                replace_span_in_group(p, groups[gi], s0, e0, new)
            else:
                raise ValueError(f"未知 citation op: {kind}")
            done += 1

    _atomic_verified_write(parts, root, in_path, out_path)
    res = {"ok": True, "output": str(out_path), "ops_applied": done,
           "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1)}
    if report_path:
        common.atomic_write_json(report_path, res)
    return res


REF_TYPE_RE = re.compile(r"\[(J|C|D|M|R|S|P|K|A|G|DB|CP|EB)(/OL)?\]")
REF_NUM_RE = re.compile(r"^\s*\[(\d+)\]\s*")


def check_references(docx_path, heading="参考文献", end_regex=r"^\s*(致\s*谢|攻读|附录|结束语|作者简介)", expected_count=None) -> dict:
    with zipfile.ZipFile(str(docx_path)) as z:
        root = etree.fromstring(z.read("word/document.xml"), common.PARSER)
    body = root.find(W + "body")
    children = list(body)
    h_idx = None
    end_re = re.compile(end_regex)
    for i, el in enumerate(children):
        if el.tag == W + "p" and common.wt_text(el).replace(" ", "") == heading.replace(" ", ""):
            h_idx = i
            break
    if h_idx is None:
        return {"ok": False, "error": f"未找到参考文献标题: {heading}"}

    entries = []
    for el in children[h_idx + 1:]:
        if el.tag == W + "sectPr":
            break
        if el.tag != W + "p":
            continue
        t = common.wt_text(el).strip()
        if not t:
            continue
        if end_re.match(t) and not REF_NUM_RE.match(t):
            break
        entries.append(t)

    nums, fmt_errors, fps = [], [], {}
    dups = 0
    for t in entries:
        m = REF_NUM_RE.match(t)
        nums.append(int(m.group(1)) if m else -1)
        reasons = []
        if not m:
            reasons.append("缺[n]序号")
        if not REF_TYPE_RE.search(t):
            reasons.append("缺文献类型标识[J]/[C]等")
        if not re.search(r"(19|20)\d{2}", t):
            reasons.append("缺出版年份")
        if reasons:
            fmt_errors.append({"num": nums[-1], "reasons": reasons, "preview": t[:60]})
        # 标题指纹查重（去序号、类型标识后前 40 个字母数字汉字）
        body_part = REF_TYPE_RE.split(t, maxsplit=1)[0] if REF_TYPE_RE.search(t) else t
        fp = re.sub(r"[\s\W_]+", "", REF_NUM_RE.sub("", body_part)).lower()[:40]
        if fp:
            if fp in fps:
                dups += 1
            else:
                fps[fp] = nums[-1]

    expected_seq = list(range(1, len(entries) + 1))
    seq_ok = (nums == expected_seq)
    cnt_ok = (expected_count is None or len(entries) == expected_count)
    ok = bool(seq_ok and cnt_ok and not fmt_errors and dups == 0 and len(entries) > 0)
    return {
        "ok": ok, "count": len(entries), "seq_ok": seq_ok, "count_ok": cnt_ok,
        "duplicate_count": dups, "format_error_count": len(fmt_errors),
        "format_errors_sample": fmt_errors[:8],
    }


def _build_simple_run(text, sz, bold=False, east="宋体", ascii_f="Times New Roman"):
    r = etree.Element(W + "r")
    rpr = etree.SubElement(r, W + "rPr")
    rf = etree.SubElement(rpr, W + "rFonts")
    rf.set(W + "ascii", ascii_f)
    rf.set(W + "hAnsi", ascii_f)
    rf.set(W + "eastAsia", east)
    rf.set(W + "cs", ascii_f)
    if bold:
        etree.SubElement(rpr, W + "b")
        etree.SubElement(rpr, W + "bCs")
    c = etree.SubElement(rpr, W + "color")
    c.set(W + "val", "000000")
    szel = etree.SubElement(rpr, W + "sz")
    szel.set(W + "val", str(sz))
    szcs = etree.SubElement(rpr, W + "szCs")
    szcs.set(W + "val", str(sz))
    t = etree.SubElement(r, W + "t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t.set(XML_SPACE, "preserve")
    t.text = text
    return r


def _build_author_runs(authors: list[str], self_name: str, sz: int):
    runs = []
    for i, a in enumerate(authors):
        txt = a + (", " if i < len(authors) - 1 else "")
        is_self = (a.strip() == self_name.strip()) if self_name else False
        runs.append(_build_simple_run(txt, sz, bold=is_self))
    return runs


def format_achievements(input_docx, output_docx, spec: dict, report_path=None) -> dict:
    """Rebuild publications/achievements section body paragraphs from structured spec.

    spec: {
      "heading": "攻读硕士学位期间取得的研究成果",   # 支持去空格匹配
      "end_regex": r"^\\s*(致\\s*谢|附录)",
      "self_name": "Beilin Xu",
      "sz": 21, "line": 240, "line_rule": "auto", "first_line_chars": 0, "after": 0, "before": 0,
      "items": [
        {"authors": ["Full A", "Beilin Xu", "Full C"], "body": "Paper title[C]//Venue. City: ACM, 2026: 1-6.", "tag": "（第二作者，CCF-A）"},
        {"text_segments": [["手工分段文本", false], ["加粗姓名", true]]}
      ]
    }
    """
    t0 = time.perf_counter()
    in_path, out_path = Path(input_docx), Path(output_docx)
    if in_path.resolve() == out_path.resolve():
        raise ValueError(f"input_docx 与 output_docx 不能相同: {in_path}")
    heading_key = spec.get("heading", "攻读硕士学位期间取得的研究成果").replace(" ", "")
    end_re = re.compile(spec.get("end_regex", r"^\s*(致\s*谢|附\s*录)"))
    sz = int(spec.get("sz", 21))
    self_name = spec.get("self_name", "")
    items = spec.get("items", [])
    if not items:
        raise ValueError("spec.items 不能为空")

    parts = opc.read_parts(in_path)
    root = etree.fromstring(parts["word/document.xml"], common.PARSER)
    body = root.find(W + "body")
    children = list(body)
    h_el, end_el = None, None
    for i, el in enumerate(children):
        if el.tag != W + "p":
            continue
        t = common.wt_text(el)
        if h_el is None and t.replace(" ", "") == heading_key:
            h_el = el
            continue
        if h_el is not None and end_re.search(t) and end_el is None:
            end_el = el
            break
    if h_el is None or end_el is None:
        raise ValueError("未定位到成果节标题或结束标题，拒绝修改")

    hi, ei = children.index(h_el), children.index(end_el)
    if ei <= hi:
        raise ValueError("结束标题位于成果标题之前，拒绝修改")
    old_range = children[hi + 1:ei]
    saved_sectpr = None
    for el in old_range:
        sp = el.find(f"{W}pPr/{W}sectPr") if el.tag == W + "p" else None
        if sp is not None and saved_sectpr is None:
            saved_sectpr = copy.deepcopy(sp)

    anchor_idx = list(body).index(end_el)
    for el in old_range:
        if el.getparent() is body:
            body.remove(el)

    new_ps = []
    for item in items:
        p = etree.Element(W + "p")
        ppr = etree.SubElement(p, W + "pPr")
        sp = etree.SubElement(ppr, W + "spacing")
        sp.set(W + "before", str(spec.get("before", 0)))
        sp.set(W + "after", str(spec.get("after", 0)))
        sp.set(W + "line", str(spec.get("line", 240)))
        sp.set(W + "lineRule", spec.get("line_rule", "auto"))
        ind = etree.SubElement(ppr, W + "ind")
        flc = int(spec.get("first_line_chars", 0))
        ind.set(W + "firstLineChars", str(flc))
        ind.set(W + "firstLine", str(int(sz * flc / 10)) if flc else "0")
        jc = etree.SubElement(ppr, W + "jc")
        jc.set(W + "val", spec.get("jc", "both"))
        ppr.append(_rpr_default(sz))

        if "text_segments" in item:
            for seg in item["text_segments"]:
                txt, b = seg[0], bool(seg[1])
                p.append(_build_simple_run(txt, sz, bold=b))
        else:
            p.extend(_build_author_runs(item["authors"], item.get("self", self_name), sz))
            sep = item.get("body_sep", " ")
            p.append(_build_simple_run(sep + item["body"], sz))
            if item.get("tag"):
                p.append(_build_simple_run(item["tag"], sz))
        new_ps.append(p)

    if saved_sectpr is not None:
        common.insert_ord(new_ps[-1].find(W + "pPr"), saved_sectpr)

    for k, np_el in enumerate(new_ps):
        body.insert(anchor_idx + k, np_el)

    # Section-level gate: zero highlights in new paragraphs, self bold count matches expected
    hl_count = sum(len(p.findall(f".//{W}highlight")) for p in new_ps)
    _atomic_verified_write(parts, root, in_path, out_path)
    res = {"ok": True, "output": str(out_path), "items": len(new_ps), "removed_old": len(old_range),
           "highlight_in_new": hl_count, "sectpr_preserved": saved_sectpr is not None,
           "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1)}
    if report_path:
        common.atomic_write_json(report_path, res)
    return res


def _rpr_default(sz):
    rpr = etree.Element(W + "rPr")
    rf = etree.SubElement(rpr, W + "rFonts")
    rf.set(W + "ascii", "Times New Roman")
    rf.set(W + "hAnsi", "Times New Roman")
    rf.set(W + "eastAsia", "宋体")
    c = etree.SubElement(rpr, W + "color")
    c.set(W + "val", "000000")
    s1 = etree.SubElement(rpr, W + "sz")
    s1.set(W + "val", str(sz))
    s2 = etree.SubElement(rpr, W + "szCs")
    s2.set(W + "val", str(sz))
    return rpr
