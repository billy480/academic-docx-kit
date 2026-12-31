"""Configuration-driven table splitting with atomic caption renumbering and reference sync.

Public entry point (used by ``adk.cli``)::

    split_tables(input_docx, output_docx, spec: dict) -> dict

``spec`` is either ``{"splits": [ {...}, ... ]}`` or a single split dict. Each split:

- Locate: ``caption_match`` (+ ``match_type``: ``"auto"`` | ``"exact"`` | ``"regex"``)
  or ``table_index`` (0-based body-level ``w:tbl`` in the original document).
- Group: ``group_by_col`` (default 0) + ``groups`` (``"auto"`` or list of
  ``{"label": ..., "value": ...}`` / strings), OR ``row_ranges`` as half-open
  ``[start, end]`` intervals into the data rows ``rows[1:]`` (0-based, excluding
  the header row ``rows[0]``).
- ``drop_group_col`` (default True, only applied for ``group_by_col`` mode).
- ``captions``: explicit full caption strings (len == number of subtables), or
  omitted for automatic captions. Automatic rule: number is recomputed
  deterministically; title body is original caption text after the number prefix.
  Without ``caption_template``, body is ``"{label} {title_body}"`` (or just
  ``title_body`` when label is empty). ``caption_template`` placeholders:
  ``{num}`` (``"表 4.8"``), ``{num_only}`` (``"4.8"``), ``{label}``, ``{title}``.
- ``style_template_caption``: optional caption of another table whose ``tblPr``
  and ``grid`` ratios are applied to the subtables.
- ``self_ref_policy``: ``"keep"`` (default, original table's own number unchanged),
  ``"first"`` (maps to first subtable number), or ``"range"`` (maps body references
  to ``表 X.Y–X.Z`` range, separator configurable via ``range_separator``).
- ``ref_overrides``: exact phrase -> replacement string replacements in body prose.
- ``caption_pattern``: regex for caption numbers, default
  ``表\\s*(\\d+)(?:([.．-])(\\d+))?`` (custom pattern groups: 1=major, 2=sep, 3=minor,
  or named groups ``major``/``sep``/``minor``).

Numbering rules (all splits resolved BEFORE renumbering; single-pass mapping):
Original two-level ``X.Y`` split into K subtables starting at new base ``Y'`` gives
``X.Y' ... X.(Y'+K-1)``. Any non-split caption in the same chapter with original
sequence ``s`` receives ``s + sum(K_i - 1 for splits i with orig_seq_i < s)``.
Single-level ``表 7`` behaves analogously across all single-level tables.
Cross-chapter numbers are never shifted. Body references are replaced with ONE
``re.sub`` callback over the original paragraph text (never cascading).
"""
from __future__ import annotations

import copy
import re
from collections import Counter

from lxml import etree

from adk.common import M, W, W14, replace_preserving_runs, wt_text
from adk.opc import read_parts
from adk.tables_docx import (
    ParaIdAllocator,
    cell_span,
    cell_text,
    dedupe_para_ids,
    get_body,
    parse_document,
    same_path,
    save_verified,
    text_width_tw,
)

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

__all__ = ["split_tables"]


def _table_after_caption(p):
    """Return following w:tbl (skipping empty paragraphs), plus intermediate nodes."""
    mids = []
    nxt = p.getnext()
    while nxt is not None and nxt.tag == W + "p" and not wt_text(nxt).strip():
        mids.append(nxt)
        nxt = nxt.getnext()
    if nxt is not None and nxt.tag == W + "tbl":
        return nxt, mids
    return None, []


def _caption_before_table(tbl):
    mids = []
    prev = tbl.getprevious()
    while prev is not None and prev.tag == W + "p" and not wt_text(prev).strip():
        mids.append(prev)
        prev = prev.getprevious()
    if prev is not None and prev.tag == W + "p":
        return prev, mids
    return None, []


def parse_caption_num(text: str, num_re: re.Pattern):
    m = num_re.search(text)
    if not m:
        return None
    gd = m.groupdict()
    if "major" in gd and gd["major"] is not None:
        major = gd["major"]
        sep = gd.get("sep") or "."
        minor = gd.get("minor")
    else:
        groups = m.groups()
        major = groups[0]
        if len(groups) >= 3:
            sep = groups[1] or "."
            minor = groups[2]
        elif len(groups) == 2:
            # Two positional groups assumed (major, minor) with separator "."
            sep = "."
            minor = groups[1]
        else:
            sep = "."
            minor = None
    ns, ne = m.span(0)
    # Only replace the numeric portion span (not a leading label/whitespace inside group 0).
    num_str = f"{major}{sep}{minor}" if minor is not None else str(major)
    rel = text[ns:ne].find(num_str)
    if rel >= 0:
        num_s, num_e = ns + rel, ns + rel + len(num_str)
    else:
        # Locate digits span via last group span fallback
        num_s, num_e = ns, ne
    token = f"{major}{sep}{minor}" if minor is not None else str(major)
    key = (str(major), int(minor)) if minor is not None else (None, int(major))
    return {
        "major": str(major),
        "minor": int(minor) if minor is not None else None,
        "sep": sep if minor is not None else "",
        "token": token,
        "key": key,
        "num_s": num_s,
        "num_e": num_e,
        "span": (ns, ne),
    }


def clean_caption(src_cap, new_text: str, alloc: ParaIdAllocator):
    """Clone caption keeping pPr (pStyle etc.) and run rPr, with plain text runs only."""
    if src_cap is None:
        cap = etree.Element(W + "p")
    else:
        cap = copy.deepcopy(src_cap)
    rpr_tpl = None
    if src_cap is not None:
        for r in src_cap.iter(W + "r"):
            rpr = r.find(W + "rPr")
            if rpr is not None:
                rpr_tpl = copy.deepcopy(rpr)
                break
    for ch in list(cap):
        if ch.tag != W + "pPr":
            cap.remove(ch)
    # Drop paraId/textId then assign fresh ones.
    for attr in (W14 + "paraId", W14 + "textId"):
        if attr in cap.attrib:
            del cap.attrib[attr]
    r = etree.SubElement(cap, W + "r")
    if rpr_tpl is not None:
        r.append(rpr_tpl)
    t = etree.SubElement(r, W + "t")
    t.set(XML_SPACE, "preserve")
    t.text = new_text
    if alloc.has_w14:
        cap.set(W14 + "paraId", alloc.fresh())
    return cap


def _strip_bookmarks(el) -> None:
    for tag in (W + "bookmarkStart", W + "bookmarkEnd"):
        for node in list(el.iter(tag)):
            parent = node.getparent()
            if parent is not None:
                parent.remove(node)


def _remove_logical_col(tr, drop_col: int) -> None:
    logical = 0
    for tc in list(tr.findall(W + "tc")):
        span = cell_span(tc)
        if span == 1 and logical == drop_col:
            tr.remove(tc)
        elif span > 1 and logical <= drop_col < logical + span:
            tc_pr = tc.find(W + "tcPr")
            gs = tc_pr.find(W + "gridSpan") if tc_pr is not None else None
            if span - 1 <= 1:
                if gs is not None and tc_pr is not None:
                    tc_pr.remove(gs)
            elif gs is not None:
                gs.set(W + "val", str(span - 1))
        logical += span
    tr_pr = tr.find(W + "trPr")
    if tr_pr is not None:
        gb = tr_pr.find(W + "gridBefore")
        if gb is not None:
            try:
                bval = int(gb.get(W + "val", "0"))
                if drop_col < bval:
                    gb.set(W + "val", str(max(0, bval - 1)))
            except ValueError:
                pass


def _row_expected_texts(tr, drop_col: int | None) -> list[str]:
    out = []
    logical = 0
    for tc in tr.findall(W + "tc"):
        span = cell_span(tc)
        if drop_col is None or not (logical <= drop_col < logical + span):
            out.append(cell_text(tc))
        elif span > 1:
            # Spanned cell partially covering dropped column: text kept on remaining part.
            out.append(cell_text(tc))
        logical += span
    return out


def _scale_widths(widths: list[int], target_total: int) -> list[int]:
    if not widths:
        return []
    s = sum(widths)
    if s <= 0:
        base = [target_total // len(widths)] * len(widths)
    else:
        base = [int(round(w * target_total / s)) for w in widths]
    diff = target_total - sum(base)
    if diff:
        idx = max(range(len(base)), key=lambda i: base[i])
        base[idx] += diff
    return [max(1, w) for w in base]


def _apply_grid_widths(sub, col_widths: list[int]) -> None:
    grid = sub.find(W + "tblGrid")
    if grid is None:
        grid = etree.Element(W + "tblGrid")
        tbl_pr = sub.find(W + "tblPr")
        if tbl_pr is not None:
            tbl_pr.addnext(grid)
        else:
            sub.insert(0, grid)
    for gc in list(grid):
        grid.remove(gc)
    for w in col_widths:
        gc = etree.SubElement(grid, W + "gridCol")
        gc.set(W + "w", str(w))
    # Sync tcW per cell with its spanned grid columns.
    for tr in sub.findall(W + "tr"):
        logical = 0
        gb = tr.find(W + "trPr/" + W + "gridBefore")
        if gb is not None:
            try:
                logical = int(gb.get(W + "val", "0"))
            except ValueError:
                logical = 0
        for tc in tr.findall(W + "tc"):
            span = cell_span(tc)
            w_sum = sum(col_widths[logical:logical + span])
            if w_sum <= 0:
                w_sum = sum(col_widths) // max(1, len(col_widths))
            tc_pr = tc.find(W + "tcPr")
            if tc_pr is None:
                tc_pr = etree.Element(W + "tcPr")
                tc.insert(0, tc_pr)
            tc_w = tc_pr.find(W + "tcW")
            if tc_w is None:
                tc_w = etree.Element(W + "tcW")
                tc_pr.insert(0, tc_w)
            tc_w.set(W + "type", "dxa")
            tc_w.set(W + "w", str(w_sum))
            logical += span


def _build_subtable(src_tbl, src_row_indices: list[int], drop_col: int | None,
                    tpl_pr, tpl_widths: list[int] | None, target_total_w: int,
                    alloc: ParaIdAllocator):
    sub = copy.deepcopy(src_tbl)
    keep = {0, *src_row_indices}
    orig_rows = src_tbl.findall(W + "tr")
    for pos, tr in enumerate(list(sub.findall(W + "tr"))):
        if pos not in keep:
            sub.remove(tr)

    if drop_col is not None:
        for tr in sub.findall(W + "tr"):
            _remove_logical_col(tr, drop_col)

    if tpl_pr is not None:
        old_pr = sub.find(W + "tblPr")
        new_pr = copy.deepcopy(tpl_pr)
        if old_pr is not None:
            sub.replace(old_pr, new_pr)
        else:
            sub.insert(0, new_pr)

    orig_grid = src_tbl.find(W + "tblGrid")
    orig_widths = []
    if orig_grid is not None:
        for gc in orig_grid.findall(W + "gridCol"):
            try:
                orig_widths.append(int(gc.get(W + "w") or "0"))
            except ValueError:
                orig_widths.append(0)
    orig_total = sum(orig_widths) or target_total_w
    if orig_widths:
        if drop_col is not None and 0 <= drop_col < len(orig_widths):
            base_w = orig_widths[:drop_col] + orig_widths[drop_col + 1:]
        else:
            base_w = orig_widths
        sub_widths = _scale_widths(base_w, orig_total)
    else:
        n_new = len(orig_rows[0].findall(W + "tc")) - (1 if drop_col is not None else 0)
        sub_widths = _scale_widths([1] * max(1, n_new), orig_total)

    if tpl_widths and len(tpl_widths) == len(sub_widths):
        sub_widths = _scale_widths(tpl_widths, sum(sub_widths))

    _apply_grid_widths(sub, sub_widths)
    _strip_bookmarks(sub)
    alloc.refresh_tree(sub)

    # Data integrity audit against source rows.
    built_rows = sub.findall(W + "tr")
    assert len(built_rows) == 1 + len(src_row_indices), "subtable row count mismatch"
    for b_tr, s_idx in zip(built_rows[1:], src_row_indices):
        expected = _row_expected_texts(orig_rows[s_idx], drop_col)
        actual = [cell_text(tc) for tc in b_tr.findall(W + "tc")]
        assert actual == expected, f"subtable data row mismatch vs source row {s_idx}: {actual} != {expected}"
    header_expected = _row_expected_texts(orig_rows[0], drop_col)
    header_actual = [cell_text(tc) for tc in built_rows[0].findall(W + "tc")]
    assert header_actual == header_expected, f"header mismatch: {header_actual} != {header_expected}"
    return sub


def _is_in_table(p, body) -> bool:
    anc = p.getparent()
    while anc is not None and anc is not body:
        if anc.tag == W + "tbl":
            return True
        anc = anc.getparent()
    return False


def _has_instr(p, keywords: tuple[str, ...]) -> bool:
    instr = "".join(t.text or "" for t in p.iter(W + "instrText")).upper()
    return any(k in instr for k in keywords)


def split_tables(input_docx, output_docx, spec: dict) -> dict:
    if same_path(input_docx, output_docx):
        raise ValueError("input_docx and output_docx must differ")
    spec = dict(spec or {})
    shared_keys = {
        "caption_pattern", "table_label_char", "self_ref_policy", "backup",
        "range_separator", "ref_overrides",
    }
    shared = {k: v for k, v in spec.items() if k in shared_keys}
    if "splits" in spec and spec["splits"] is not None:
        raw_items = list(spec["splits"])
    else:
        raw_items = [{k: v for k, v in spec.items() if k != "splits"}]
    if not raw_items:
        raise ValueError("No split configurations provided")
    items = []
    for raw in raw_items:
        merged = dict(shared)
        merged.update(raw)
        items.append(merged)

    parts = read_parts(input_docx)
    root = parse_document(parts["word/document.xml"])
    body = get_body(root)
    orig_children = list(body)
    orig_pos = {id(el): i for i, el in enumerate(orig_children)}
    body_tbls = [ch for ch in orig_children if ch.tag == W + "tbl"]
    alloc = ParaIdAllocator(root)

    label_char = spec.get("table_label_char") or items[0].get("table_label_char") or "表"
    default_cap_pat = rf"{re.escape(label_char)}\s*(\d+)(?:([.．-])(\d+))?"
    cap_pat_str = spec.get("caption_pattern") or default_cap_pat
    cap_re = re.compile(cap_pat_str)

    orig_mt = [t.text or "" for t in root.iter(M + "t")]

    # ---- Phase 1: locate all source tables/captions on the untouched tree ----
    located = []
    seen_tbl_ids = set()
    for item in items:
        cap_el = None
        tbl_el = None
        extra_between = []
        caption_match = item.get("caption_match")
        table_index = item.get("table_index")
        if table_index is not None:
            ti = int(table_index)
            if ti < 0 or ti >= len(body_tbls):
                raise ValueError(f"table_index {ti} out of range (0..{len(body_tbls)-1})")
            tbl_el = body_tbls[ti]
            cap_el, extra_between = _caption_before_table(tbl_el)
        elif caption_match is not None:
            match_type = item.get("match_type", "auto")
            candidates = []
            if match_type in ("auto", "exact"):
                candidates = [
                    ch for ch in orig_children
                    if ch.tag == W + "p" and wt_text(ch) == caption_match and _table_after_caption(ch)[0] is not None
                ]
                if candidates and match_type == "auto" and len(candidates) == 1:
                    cap_el = candidates[0]
                elif match_type == "exact":
                    if len(candidates) != 1:
                        raise ValueError(f"Expected exactly 1 caption exact match for {caption_match!r}, found {len(candidates)}")
                    cap_el = candidates[0]
                elif len(candidates) > 1 and match_type == "auto":
                    cap_el = None
            if cap_el is None and match_type in ("auto", "regex"):
                try:
                    rx = re.compile(caption_match)
                except re.error as e:
                    raise ValueError(f"Invalid caption_match regex {caption_match!r}: {e}") from e
                candidates = []
                for ch in orig_children:
                    if ch.tag != W + "p":
                        continue
                    t = _table_after_caption(ch)
                    if t[0] is not None and rx.search(wt_text(ch)):
                        candidates.append(ch)
                if len(candidates) != 1:
                    raise ValueError(
                        f"caption_match {caption_match!r} matched {len(candidates)} caption+table blocks (expected 1)"
                    )
                cap_el = candidates[0]
            if cap_el is None:
                raise ValueError(f"Caption not found for caption_match={caption_match!r}")
            tbl_el, extra_between = _table_after_caption(cap_el)
            if tbl_el is None:
                raise ValueError(f"No w:tbl following caption {caption_match!r}")
        else:
            raise ValueError("Each split needs caption_match or table_index")

        if id(tbl_el) in seen_tbl_ids:
            raise ValueError("Two split configs target the same table")
        seen_tbl_ids.add(id(tbl_el))

        cap_text = wt_text(cap_el) if cap_el is not None else ""
        num_info = parse_caption_num(cap_text, cap_re) if cap_text else None
        if num_info is None:
            raise ValueError(f"Cannot parse table number from caption {cap_text!r}")

        # Resolve style template upfront.
        tpl_pr = None
        tpl_widths = None
        tpl_cap_text = item.get("style_template_caption")
        if tpl_cap_text:
            tpl_caps = [
                ch for ch in orig_children
                if ch.tag == W + "p" and wt_text(ch) == tpl_cap_text and _table_after_caption(ch)[0] is not None
            ]
            if not tpl_caps:
                rx_t = re.compile(tpl_cap_text)
                tpl_caps = [
                    ch for ch in orig_children
                    if ch.tag == W + "p" and _table_after_caption(ch)[0] is not None and rx_t.search(wt_text(ch))
                ]
            if len(tpl_caps) != 1:
                raise ValueError(f"style_template_caption {tpl_cap_text!r} matched {len(tpl_caps)} tables")
            tpl_tbl = _table_after_caption(tpl_caps[0])[0]
            tpr = tpl_tbl.find(W + "tblPr")
            if tpr is not None:
                tpl_pr = copy.deepcopy(tpr)
            tgrid = tpl_tbl.find(W + "tblGrid")
            if tgrid is not None:
                tpl_widths = []
                for gc in tgrid.findall(W + "gridCol"):
                    try:
                        tpl_widths.append(int(gc.get(W + "w") or "0"))
                    except ValueError:
                        tpl_widths.append(0)

        # Resolve groups -> selected source row indices (into rows[1:], source tr index = idx+1).
        rows = tbl_el.findall(W + "tr")
        n_data = len(rows) - 1
        drop_group_col = bool(item.get("drop_group_col", True))
        labels: list[str] = []
        group_indices: list[list[int]] = []
        if "row_ranges" in item and item["row_ranges"] is not None:
            mode = "ranges"
            drop_col = None  # drop_group_col only effective for group_by_col
            for rng in item["row_ranges"]:
                if len(rng) != 2:
                    raise ValueError(f"row_range must be [start, end], got {rng}")
                a, b = int(rng[0]), int(rng[1])
                if a < 0 or b <= a or b > n_data:
                    raise ValueError(f"row_range [{a}, {b}) out of bounds for {n_data} data rows")
                group_indices.append(list(range(a, b)))
            custom_labels = item.get("labels") or []
            labels = [str(custom_labels[i]) if i < len(custom_labels) else "" for i in range(len(group_indices))]
            group_indices = [[r + 1 for r in grp] for grp in group_indices]  # convert to w:tr indices
        else:
            mode = "col"
            gcol = int(item.get("group_by_col", 0))
            drop_col = gcol if drop_group_col else None

            def _row_col_val(tr) -> str | None:
                logical = 0
                for tc in tr.findall(W + "tc"):
                    span = cell_span(tc)
                    if logical <= gcol < logical + span:
                        return cell_text(tc).strip()
                    logical += span
                return None

            groups = item.get("groups", "auto")
            if groups is None or groups == "auto":
                seen_vals = []
                for tr in rows[1:]:
                    v = _row_col_val(tr)
                    if v is not None and v not in seen_vals:
                        seen_vals.append(v)
                groups_norm = [{"label": v, "value": v} for v in seen_vals]
            else:
                groups_norm = []
                for g in groups:
                    if isinstance(g, str):
                        groups_norm.append({"label": g, "value": g})
                    else:
                        groups_norm.append({"label": str(g.get("label", g.get("value"))), "value": g.get("value")})
            if not groups_norm:
                raise ValueError(f"No groups resolved for table {cap_text!r}")
            for g in groups_norm:
                val_str = str(g["value"]).strip()
                matched = [ri for ri, tr in enumerate(rows[1:], start=1) if (_row_col_val(tr) or "") == val_str]
                if not matched:
                    raise ValueError(f"Group {g!r} matched 0 data rows in {cap_text!r}")
                group_indices.append(matched)
                labels.append(str(g["label"]))

        # Global data conservation over union of selected source rows:
        all_sel = sorted(r for grp in group_indices for r in grp)
        located.append({
            "item": item,
            "cap_el": cap_el,
            "tbl_el": tbl_el,
            "cap_text": cap_text,
            "num_info": num_info,
            "extra_between": extra_between,
            "orig_idx": orig_pos[id(cap_el if cap_el is not None else tbl_el)],
            "groups_count": len(group_indices),
            "group_indices": group_indices,
            "labels": labels,
            "drop_col": drop_col,
            "src_tbl_snapshot": copy.deepcopy(tbl_el),
            "src_cap_snapshot": copy.deepcopy(cap_el) if cap_el is not None else None,
            "tpl_pr": tpl_pr,
            "tpl_widths": tpl_widths,
            "target_total_w": sum(
                int(gc.get(W + "w") or "0")
                for gc in (tbl_el.find(W + "tblGrid").findall(W + "gridCol") if tbl_el.find(W + "tblGrid") is not None else [])
            ) or text_width_tw(root),
            "expected_sel_counter": Counter(
                tuple(_row_expected_texts(rows[r], drop_col)) for r in all_sel
            ),
        })

    # ---- Compute global numbering shifts from original positions ----
    # Sort splits by original document order.
    order_sorted = sorted(located, key=lambda d: d["orig_idx"])
    # A split's own key and K determine its delta. For two-level numbers, only same major.
    # Each non-split caption number s maps to s + sum(K_i - 1 for splits i with orig_seq_i < s and same number space).
    def space_of(key):
        return key[0] if key[1] is not None else None

    # Note: two-level (major, seq) uses major string as space; single-level (None, seq) uses None.
    # Disambiguate single-level space with explicit tuple marker.
    def nspace_of(key):
        return ("two", key[0]) if key[1] is not None else ("one",)

    for loc in order_sorted:
        loc["nspace"] = nspace_of(loc["num_info"]["key"])
        loc["K"] = loc["groups_count"]

    def shifted_seq(nspace, s: int) -> int:
        return s + sum(loc["K"] - 1 for loc in order_sorted if loc["nspace"] == nspace and loc["num_info"]["key"][1] < s)

    # Base new sequence of a split's first subtable (strict < excludes itself).
    for loc in order_sorted:
        key = loc["num_info"]["key"]
        s0 = key[1]
        loc["base_seq"] = shifted_seq(loc["nspace"], s0)
        loc["sep"] = loc["num_info"]["sep"] or ("." if loc["num_info"]["minor"] is not None else "")

    # Collect original caption elements (body-level w:p preceding a w:tbl, with parseable number).
    num_ref_map: dict[tuple, str] = {}
    orig_caption_els = set()
    for ch in orig_children:
        if ch.tag != W + "p":
            continue
        tbl_next, _ = _table_after_caption(ch)
        if tbl_next is None:
            continue
        txt = wt_text(ch)
        if not re.match(rf"^\s*{re.escape(label_char)}\s*\d+", txt):
            continue
        pi = parse_caption_num(txt, cap_re)
        if pi is None:
            continue
        orig_caption_els.add(ch)
        new_s = shifted_seq(nspace_of(pi["key"]), pi["key"][1])
        new_token = f"{pi['major']}{pi['sep']}{new_s}" if pi["minor"] is not None else str(new_s)
        if new_token != pi["token"]:
            num_ref_map[pi["key"]] = new_token

    for loc in order_sorted:
        key = loc["num_info"]["key"]
        pol = loc["item"].get("self_ref_policy", "keep")
        num_sp = f"{loc['num_info']['major']}{loc['sep']}" if loc["num_info"]["minor"] is not None else ""
        first_token = f"{num_sp}{loc['base_seq']}"
        last_token = f"{num_sp}{loc['base_seq'] + loc['K'] - 1}"
        if pol == "keep":
            num_ref_map[key] = loc["num_info"]["token"]  # identity
        elif pol == "first":
            num_ref_map[key] = first_token
        elif pol == "range":
            sep_rng = loc["item"].get("range_separator") or spec.get("range_separator") or "–"
            num_ref_map[key] = f"{first_token}{sep_rng}{last_token}"
        else:
            raise ValueError(f"Unknown self_ref_policy {pol!r}")

    # ---- Phase 2: build new subtables and replace source blocks ----
    new_caption_els = set()
    created_tables_total = 0
    for loc in order_sorted:
        item = loc["item"]
        K = loc["K"]
        num_sp = f"{loc['num_info']['major']}{loc['sep']}" if loc["num_info"]["minor"] is not None else ""
        explicit_caps = item.get("captions")
        if explicit_caps is not None:
            if len(explicit_caps) != K:
                raise ValueError(f"captions length {len(explicit_caps)} != number of subtables {K}")
            new_cap_texts = [str(c) for c in explicit_caps]
        else:
            title_body = loc["cap_text"][loc["num_info"]["num_e"]:].strip()
            tpl = item.get("caption_template")
            new_cap_texts = []
            for j in range(K):
                num_token = f"{num_sp}{loc['base_seq'] + j}"
                lbl = loc["labels"][j]
                if tpl:
                    txt = tpl.format(
                        num=f"{item.get('table_label_char', label_char)} {num_token}",
                        num_only=num_token,
                        label=lbl,
                        title=title_body,
                    )
                else:
                    if lbl and title_body:
                        body_txt = f"{lbl} {title_body}"
                    else:
                        body_txt = lbl or title_body
                    txt = f"{item.get('table_label_char', label_char)} {num_token}  {body_txt}".rstrip()
                new_cap_texts.append(txt)

        new_caps = [clean_caption(loc["src_cap_snapshot"], txt, alloc) for txt in new_cap_texts]
        new_tbls = [
            _build_subtable(
                loc["src_tbl_snapshot"], loc["group_indices"][j], loc["drop_col"],
                loc["tpl_pr"], loc["tpl_widths"], loc["target_total_w"], alloc,
            )
            for j in range(K)
        ]

        # Whole-split conservation check: multiset of emitted non-group rows == expected source rows.
        emitted_counter = Counter()
        for sub_tbl in new_tbls:
            for tr in sub_tbl.findall(W + "tr")[1:]:
                emitted_counter[tuple(cell_text(tc) for tc in tr.findall(W + "tc"))] += 1
        assert emitted_counter == loc["expected_sel_counter"], "Split data rows not conserved 100%"
        # When grouping by column, union of groups must cover every original data row (no silent loss).
        if loc["item"].get("row_ranges") is None:
            orig_nongroup_counter = Counter()
            for s_tr in loc["src_tbl_snapshot"].findall(W + "tr")[1:]:
                orig_nongroup_counter[tuple(_row_expected_texts(s_tr, loc["drop_col"]))] += 1
            assert emitted_counter == orig_nongroup_counter, "Grouping lost or duplicated source data rows"

        if loc["cap_el"] is not None and loc["cap_el"].getparent() is not None:
            loc["cap_el"].getparent().remove(loc["cap_el"])
        for mid in loc["extra_between"]:
            mp = mid.getparent()
            if mp is not None:
                mp.remove(mid)
        if loc["tbl_el"].getparent() is not None:
            loc["tbl_el"].getparent().remove(loc["tbl_el"])

        # Insert block at original position (after nearest surviving original predecessor).
        insert_pos = 0
        for i in range(loc["orig_idx"] - 1, -1, -1):
            cand = orig_children[i]
            if cand in body:
                insert_pos = body.index(cand) + 1
                break
        for offset, el in enumerate([x for pair in zip(new_caps, new_tbls) for x in pair]):
            body.insert(insert_pos + offset, el)
        new_caption_els.update(new_caps)
        created_tables_total += K

    # ---- Phase 3: renumber existing non-split captions on original tree nodes ----
    renumbered_captions = 0
    original_source_cap_objs = {loc["cap_el"] for loc in order_sorted if loc["cap_el"] is not None}
    ref_fields_notice = False

    for cap_el in orig_caption_els:
        if cap_el in original_source_cap_objs:
            continue
        # Skip if detached
        if cap_el.getparent() is None:
            continue
        old_text = wt_text(cap_el)
        pi = parse_caption_num(old_text, cap_re)
        if pi is None:
            continue
        new_s = shifted_seq(nspace_of(pi["key"]), pi["key"][1])
        new_token = f"{pi['major']}{pi['sep']}{new_s}" if pi["minor"] is not None else str(new_s)
        if new_token != pi["token"]:
            new_text = old_text[:pi["num_s"]] + new_token + old_text[pi["num_e"]:]
            replace_preserving_runs(cap_el, new_text)
            renumbered_captions += 1
            if cap_el.find(".//" + W + "fldChar") is not None or cap_el.find(".//" + W + "instrText") is not None:
                ref_fields_notice = True

    # Detect SEQ or TOC \c fields anywhere in document for F9 notice.
    all_instr = "".join(t.text or "" for t in root.iter(W + "instrText"))
    if re.search(r"\bSEQ\b", all_instr, re.I) or re.search(r"\bTOC\b", all_instr, re.I):
        ref_fields_notice = True
    if any(
        loc["src_cap_snapshot"].find(".//" + W + "fldChar") is not None
        or loc["src_cap_snapshot"].find(".//" + W + "instrText") is not None
        for loc in order_sorted
    ):
        ref_fields_notice = True

    # ---- Phase 4: single-pass body reference replacement ----
    overrides = {}
    for loc in order_sorted:
        overrides.update(loc["item"].get("ref_overrides") or {})
    overrides.update(spec.get("ref_overrides") or {})

    alt_override = ""
    if overrides:
        keys_sorted = sorted(overrides.keys(), key=len, reverse=True)
        alt_override = "(?:" + "|".join(re.escape(k) for k in keys_sorted) + ")|"
    numeric_pat = (
        rf"(?P<lbl>{re.escape(label_char)}\s*)(?P<maj>\d+)(?:(?P<sep>[.．-])(?P<min>\d+))?(?!\d)"
    )
    combined_re = re.compile(alt_override + numeric_pat)

    renumbered_refs = 0

    for p in list(body.iter(W + "p")):
        if p in orig_caption_els or p in new_caption_els:
            continue
        if _is_in_table(p, body):
            continue
        if _has_instr(p, ("PAGEREF", "TOC ")):
            continue
        old_text = wt_text(p)
        if not old_text:
            continue
        hits = 0

        def _cb(m):
            nonlocal hits
            full = m.group(0)
            if overrides and full in overrides:
                rep = overrides[full]
                if rep != full:
                    hits += 1
                return rep
            maj = m.group("maj")
            sep = m.group("sep")
            mino = m.group("min")
            if maj is None:
                return full
            key = (maj, int(mino)) if mino is not None else (None, int(maj))
            new_tok = num_ref_map.get(key)
            if new_tok is None:
                return full
            rep = m.group("lbl") + new_tok
            if rep != full:
                hits += 1
            return rep

        new_text = combined_re.sub(_cb, old_text)
        if new_text != old_text and hits > 0:
            try:
                replace_preserving_runs(p, new_text)
                renumbered_refs += hits
            except ValueError:
                pass

    # Ensure uniqueness of w14:paraId across cloned and existing paragraphs.
    dedupe_para_ids(root)

    # Math m:t sequence must be 100% unchanged.
    now_mt = [t.text or "" for t in root.iter(M + "t")]
    assert now_mt == orig_mt, "m:t math text sequence changed during table splitting"

    ok, vres = save_verified(input_docx, output_docx, root, backup=bool(spec.get("backup", True)))
    out = {
        "ok": ok,
        "splits_done": len(located),
        "created_tables": created_tables_total,
        "renumbered_captions": renumbered_captions,
        "renumbered_refs": renumbered_refs,
        "ref_fields_notice": ref_fields_notice,
        "output": str(output_docx),
    }
    if ref_fields_notice:
        out["warnings"] = [
            "Document contains SEQ/TOC fields or complex caption fields; open in Word and press Ctrl+A then F9 to update fields and table of contents."
        ]
    if not ok:
        out["verify"] = vres
    return out
