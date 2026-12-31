"""Generic three-line table normalization and single-line column-width fitting.

Public entry point (used by ``adk.cli``)::

    format_tables(input_docx, output_docx, spec: dict | None = None) -> dict

Only ``word/document.xml`` is patched; the input file is never modified. Output is
written to a temporary file, verified with ISO XSD + semantic/math gates, and only
then atomically moved to ``output_docx`` (backing up any pre-existing output).
"""
from __future__ import annotations

import os
import re
import tempfile
import unicodedata
from pathlib import Path

from lxml import etree

from adk.common import (
    M,
    PARSER,
    W,
    W14,
    backup_file,
    ensure_child,
    insert_ord,
    wt_text,
)
from adk.opc import patch_docx, read_parts
from adk.verify_ooxml import verify_docx

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

DEFAULT_CELL_MARGINS = {"top": 40, "bottom": 40, "left": 70, "right": 70}


def same_path(a, b) -> bool:
    return Path(a).resolve() == Path(b).resolve()


def parse_document(data: bytes):
    return etree.fromstring(data, parser=PARSER)


def get_body(root):
    body = root.find(W + "body")
    if body is None:
        raise ValueError("document.xml has no w:body")
    return body


def body_tables(body) -> list:
    return [ch for ch in body if ch.tag == W + "tbl"]


def cell_span(tc) -> int:
    node = tc.find(W + "tcPr/" + W + "gridSpan")
    if node is None:
        return 1
    try:
        val = int(node.get(W + "val", "1"))
        return max(1, val)
    except ValueError:
        return 1


def text_width_tw(root) -> int:
    """Compute page text width (pgSz - left/right margins) from sectPr, fallback 9070."""
    body = root.find(W + "body")
    sects = list(body.iter(W + "sectPr")) if body is not None else []
    if not sects:
        sects = list(root.iter(W + "sectPr"))
    for sect in reversed(sects):
        pg_sz = sect.find(W + "pgSz")
        pg_mar = sect.find(W + "pgMar")
        if pg_sz is not None:
            try:
                w = int(pg_sz.get(W + "w", "11906"))
                left = int(pg_mar.get(W + "left", "1418")) if pg_mar is not None else 1418
                right = int(pg_mar.get(W + "right", "1418")) if pg_mar is not None else 1418
                tw = w - left - right
                if tw > 1000:
                    return tw
            except ValueError:
                pass
    return 9070


class ParaIdAllocator:
    """Allocate globally unique uppercase 8-hex w14:paraId values."""

    def __init__(self, root):
        self.used = set()
        self.has_w14 = "w14" in (root.nsmap or {})
        for el in root.iter():
            pid = el.get(W14 + "paraId")
            if pid:
                self.used.add(pid.upper())
        self.counter = 0x10000000

    def fresh(self) -> str:
        while True:
            cand = f"{self.counter:08X}"
            self.counter += 1
            if cand not in self.used:
                self.used.add(cand)
                return cand

    def refresh_tree(self, el) -> None:
        """Assign fresh paraId (and textId where present) to all descendants of el."""
        for node in el.iter():
            if node.get(W14 + "paraId") is not None:
                node.set(W14 + "paraId", self.fresh())
            if node.get(W14 + "textId") is not None:
                node.set(W14 + "textId", self.fresh())


def dedupe_para_ids(root) -> int:
    """Ensure no two elements (including w:tr) share a w14:paraId."""
    seen = set()
    for el in root.iter():
        pid = el.get(W14 + "paraId")
        if pid:
            seen.add(pid.upper())
    alloc = ParaIdAllocator(root)
    alloc.used = set(seen)
    changed = 0
    used_now = set()
    for el in root.iter():
        pid = el.get(W14 + "paraId")
        if pid is None:
            continue
        if pid.upper() not in used_now:
            used_now.add(pid.upper())
        else:
            fresh = alloc.fresh()
            el.set(W14 + "paraId", fresh)
            used_now.add(fresh.upper())
            changed += 1
    return changed


def serialize_xml(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def save_verified(input_docx, output_docx, root, backup: bool = True) -> tuple[bool, dict]:
    """Atomically write patched document.xml, verify, then replace output.

    Returns ``(ok, verify_result)``. Never touches ``output_docx`` when verification
    fails and never modifies ``input_docx``.
    """
    if same_path(input_docx, output_docx):
        raise ValueError("input_docx and output_docx must be different paths")
    out_path = Path(output_docx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    xml_bytes = serialize_xml(root)
    fd, tmp_name = tempfile.mkstemp(prefix=out_path.name + ".", suffix=".tmp.docx", dir=str(out_path.parent))
    os.close(fd)
    try:
        patch_docx(input_docx, tmp_name, {"word/document.xml": xml_bytes})
        vres = verify_docx(tmp_name, baseline=input_docx, expect_math_unchanged=True)
        if not vres.get("ok"):
            return False, vres
        if backup and out_path.exists():
            backup_file(out_path)
        os.replace(tmp_name, str(out_path))
        return True, vres
    finally:
        if os.path.exists(tmp_name):
            os.remove(tmp_name)


def cell_text(tc) -> str:
    return "".join(t.text or "" for t in tc.iter(W + "t"))


def char_weight(text: str) -> float:
    """Width weight of a text run in CJK em units (before font size scaling)."""
    total = 0.0
    for ch in text:
        if ch.isspace():
            total += 0.3
            continue
        code = ord(ch)
        if 0x4E00 <= code <= 0x9FFF or 0x3400 <= code <= 0x4DBF or 0x3000 <= code <= 0x303F or 0xFF00 <= code <= 0xFFEF:
            total += 1.0 if not unicodedata.category(ch).startswith("P") else 0.85
        elif ch.isascii() and ch.isalnum():
            total += 0.55
        elif ch in "+-=*/<>≤≥±×÷∑∫≈≠∞√":
            total += 0.6
        else:
            cat = unicodedata.category(ch)
            if cat.startswith("P") or cat.startswith("S"):
                total += 0.5 if cat.startswith("P") else 0.6
            elif cat.startswith("L"):
                total += 0.8 if code > 127 else 0.55
            else:
                total += 0.5
    return total


def cell_single_line_weight(tc) -> float:
    """Max single-paragraph character weight of a cell (each w:p is its own line)."""
    paras = tc.findall(".//" + W + "p")
    if not paras:
        return char_weight(cell_text(tc))
    return max((char_weight(wt_text(p)) for p in paras), default=0.0)


def cell_font_size_pt(tc, default_pt: float) -> float:
    vals = []
    for sz in tc.iter(W + "sz"):
        try:
            vals.append(int(sz.get(W + "val")) / 2.0)
        except (TypeError, ValueError):
            pass
    return max(vals) if vals else default_pt


def water_fill(weights: list[float], total: int, min_tw: int) -> list[int]:
    """Distribute total twips proportionally to weights, respecting min_tw floor."""
    n = len(weights)
    if n == 0:
        return []
    min_tw = max(1, min(int(min_tw), total // n if n else total))
    widths = [0] * n
    active = set(range(n))
    remaining = int(total)
    while active:
        wsum = sum(max(1e-6, weights[i]) for i in active)
        trial = {i: remaining * max(1e-6, weights[i]) / wsum for i in active}
        below = [i for i, val in trial.items() if val < min_tw - 1e-6]
        if not below:
            for i, val in trial.items():
                widths[i] = int(round(val))
            break
        for i in below:
            widths[i] = min_tw
            remaining -= min_tw
            active.discard(i)
        if remaining < 0:
            break
    diff = int(total) - sum(widths)
    if diff:
        idx = max(range(n), key=lambda i: widths[i])
        widths[idx] += diff
    return widths


def set_border_el(parent, side: str, val: str, sz: int | None = None) -> None:
    el = ensure_child(parent, side)
    el.attrib.clear()
    el.set(W + "val", val)
    if val == "single" and sz is not None:
        el.set(W + "sz", str(sz))
        el.set(W + "space", "0")
        el.set(W + "color", "000000")


def apply_three_line_borders(tbl, header_sz: int, top_sz: int, bottom_sz: int) -> None:
    tbl_pr = ensure_child(tbl, "tblPr")
    borders = ensure_child(tbl_pr, "tblBorders")
    for ch in list(borders):
        borders.remove(ch)
    # ORDERS["tblBorders"]: top, left, (start), bottom, right, (end), insideH, insideV
    set_border_el(borders, "top", "single", top_sz)
    set_border_el(borders, "left", "nil")
    set_border_el(borders, "bottom", "single", bottom_sz)
    set_border_el(borders, "right", "nil")
    set_border_el(borders, "insideH", "nil")
    set_border_el(borders, "insideV", "nil")

    rows = tbl.findall(W + "tr")
    for r_idx, tr in enumerate(rows):
        for tc in tr.findall(W + "tc"):
            tc_pr = ensure_child(tc, "tcPr")
            old_b = tc_pr.find(W + "tcBorders")
            if old_b is not None:
                tc_pr.remove(old_b)
            # Non-header cells inherit tblBorders (insideH nil, bottom single on last row).
            # Header cells carry only the header rule bottom border so table top is not overridden.
            if r_idx == 0 and header_sz and header_sz > 0:
                tcb = etree.Element(W + "tcBorders")
                set_border_el(tcb, "bottom", "single", header_sz)
                insert_ord(tc_pr, tcb)


def validate_grid(tbl) -> tuple[bool, int, str]:
    grid = tbl.find(W + "tblGrid")
    grid_cols = grid.findall(W + "gridCol") if grid is not None else []
    n_cols = len(grid_cols)
    rows = tbl.findall(W + "tr")
    if n_cols == 0:
        return False, n_cols, "empty tblGrid"
    for r_idx, tr in enumerate(rows):
        before = 0
        after = 0
        gb = tr.find(W + "trPr/" + W + "gridBefore")
        ga = tr.find(W + "trPr/" + W + "gridAfter")
        try:
            if gb is not None:
                before = int(gb.get(W + "val", "0"))
            if ga is not None:
                after = int(ga.get(W + "val", "0"))
        except ValueError:
            return False, n_cols, f"row {r_idx} invalid gridBefore/gridAfter"
        logical = before + sum(cell_span(tc) for tc in tr.findall(W + "tc")) + after
        if logical != n_cols:
            return False, n_cols, f"row {r_idx} logical columns {logical} != grid columns {n_cols}"
    return True, n_cols, ""


def set_run_font_size(r_pr, sz_half_points: int) -> None:
    for tag in ("sz", "szCs"):
        el = ensure_child(r_pr, tag)
        el.set(W + "val", str(sz_half_points))


def format_one_table(tbl, text_w: int, cfg: dict, tbl_label: str) -> tuple[dict, list[str]]:
    rows = tbl.findall(W + "tr")
    grid = tbl.find(W + "tblGrid")
    grid_cols = grid.findall(W + "gridCol")
    n_cols = len(grid_cols)

    width_mode = cfg["width_mode"]
    tbl_pr = ensure_child(tbl, "tblPr")
    tbl_w = ensure_child(tbl_pr, "tblW")
    if width_mode == "pct":
        tbl_w.set(W + "type", "pct")
        tbl_w.set(W + "w", "5000")
    else:
        tbl_w.set(W + "type", "dxa")
        tbl_w.set(W + "w", str(text_w))
    jc = ensure_child(tbl_pr, "jc")
    jc.set(W + "val", "center")
    layout = ensure_child(tbl_pr, "tblLayout")
    layout.set(W + "type", "fixed")

    margins = dict(DEFAULT_CELL_MARGINS)
    margins.update(cfg.get("cell_margins") or {})
    margins_node = ensure_child(tbl_pr, "tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        if side in margins and margins[side] is not None:
            m_el = ensure_child(margins_node, side)
            m_el.set(W + "w", str(int(margins[side])))
            m_el.set(W + "type", "dxa")

    apply_three_line_borders(tbl, cfg["border_header_sz"], cfg["border_top_sz"], cfg["border_bottom_sz"])

    margins_lr = int(margins.get("left", 70)) + int(margins.get("right", 70))
    default_font_pt = float(cfg.get("default_font_size_pt") or cfg.get("font_size_pt") or 10.5)
    min_col_tw = int(cfg["min_col_tw"])
    power = float(cfg.get("weight_power", 0.85))

    # Collect per-column max single-line weight and cell demands for overflow estimation.
    col_max_w = [1.0] * n_cols
    cell_records = []  # (r_idx, col_start, span, needed_tw, alloc_override)
    for r_idx, tr in enumerate(rows):
        logical = 0
        gb = tr.find(W + "trPr/" + W + "gridBefore")
        if gb is not None:
            logical = int(gb.get(W + "val", "0"))
        for tc in tr.findall(W + "tc"):
            span = cell_span(tc)
            w = cell_single_line_weight(tc)
            per_col = w / max(1, span)
            for j in range(logical, min(n_cols, logical + span)):
                col_max_w[j] = max(col_max_w[j], per_col)
            font_pt = cell_font_size_pt(tc, default_font_pt)
            est_tw = w * font_pt * 20.0 + margins_lr + 40.0
            cell_records.append((r_idx, logical, span, est_tw))
            logical += span

    weights = [max(1.0, w) ** power for w in col_max_w]
    col_widths = water_fill(weights, text_w, min_col_tw)
    overflow_entries: list[tuple[int, int, int, float]] = []

    def collect_overflow(widths: list[int]):
        out = []
        for r_idx, logical, span, est_tw in cell_records:
            alloc = sum(widths[logical:logical + span])
            if est_tw > alloc * 1.08:
                out.append((r_idx, logical, span, est_tw))
        return out

    overflow_entries = collect_overflow(col_widths)
    # Up to 5 local rebalancing passes shifting width from roomy columns to overflowing ones.
    for _ in range(5):
        if not overflow_entries:
            break
        col_ratio = [1.0] * n_cols
        for r_idx, logical, span, est_tw in overflow_entries:
            alloc = max(1, sum(col_widths[logical:logical + span]))
            ratio = (est_tw / alloc) ** (1.0 / max(1, span))
            for j in range(logical, min(n_cols, logical + span)):
                col_ratio[j] = max(col_ratio[j], ratio)
        new_weights = [
            weights[j] * min(2.2, max(1.0, col_ratio[j] ** 0.8))
            if col_ratio[j] > 1.0
            else weights[j] * 0.95
            for j in range(n_cols)
        ]
        new_widths = water_fill(new_weights, text_w, min_col_tw)
        new_over = collect_overflow(new_widths)
        weights = new_weights
        col_widths = new_widths
        overflow_entries = new_over

    for gc, w_val in zip(grid_cols, col_widths):
        gc.set(W + "w", str(w_val))

    no_wrap_stats = 0
    removed_fit = 0
    zero_ind = 0
    for tr in rows:
        tr_pr = ensure_child(tr, "trPr")
        ensure_child(tr_pr, "cantSplit")
        logical = 0
        gb = tr.find(W + "trPr/" + W + "gridBefore")
        if gb is not None:
            logical = int(gb.get(W + "val", "0"))
        for tc in tr.findall(W + "tc"):
            span = cell_span(tc)
            w_sum = sum(col_widths[logical:logical + span])
            tc_pr = ensure_child(tc, "tcPr")
            tc_w = ensure_child(tc_pr, "tcW")
            tc_w.set(W + "w", str(w_sum))
            tc_w.set(W + "type", "dxa")
            nw = ensure_child(tc_pr, "noWrap")
            nw.set(W + "val", "1")
            no_wrap_stats += 1
            for ft in list(tc_pr.findall(W + "tcFitText")):
                tc_pr.remove(ft)
                removed_fit += 1
            for p in tc.findall(".//" + W + "p"):
                p_pr = ensure_child(p, "pPr")
                ind = ensure_child(p_pr, "ind")
                ind.set(W + "firstLine", "0")
                ind.set(W + "firstLineChars", "0")
                for attr in ("hanging", "hangingChars"):
                    if W + attr in ind.attrib:
                        del ind.attrib[W + attr]
                zero_ind += 1
                if cfg.get("font_size_pt") is not None:
                    sz_hp = int(round(float(cfg["font_size_pt"]) * 2))
                    p_rpr = ensure_child(p_pr, "rPr")
                    set_run_font_size(p_rpr, sz_hp)
                if cfg.get("font_size_pt") is not None:
                    sz_hp = int(round(float(cfg["font_size_pt"]) * 2))
                    for r in p.iter(W + "r"):
                        # Skip math runs if any (math tables normally filtered out).
                        anc = r.getparent()
                        in_math = False
                        while anc is not None and anc is not p:
                            if anc.tag in (M + "oMath", M + "oMathPara"):
                                in_math = True
                                break
                            anc = anc.getparent()
                        if not in_math:
                            set_run_font_size(ensure_child(r, "rPr"), sz_hp)
            logical += span

    if cfg.get("repeat_header", True) and rows:
        tr_pr0 = ensure_child(rows[0], "trPr")
        ensure_child(tr_pr0, "tblHeader")

    risks = []
    for r_idx, logical, span, est_tw in overflow_entries[:20]:
        alloc = sum(col_widths[logical:logical + span])
        risks.append(f"{tbl_label} r{r_idx}c{logical} need~{int(est_tw)}tw alloc={alloc}tw")

    tstats = {
        "label": tbl_label,
        "grid_cols": n_cols,
        "grid_widths": col_widths,
        "no_wrap_cells": no_wrap_stats,
        "removed_tcFitText": removed_fit,
        "zero_indent_paragraphs": zero_ind,
        "overflow_cells": len(overflow_entries),
    }
    return tstats, risks


def _preceding_caption_text(tbl) -> str | None:
    prev = tbl.getprevious()
    while prev is not None and prev.tag == W + "p" and not wt_text(prev).strip():
        prev = prev.getprevious()
    if prev is not None and prev.tag == W + "p":
        return wt_text(prev)
    return None


def format_tables(input_docx, output_docx, spec: dict | None = None) -> dict:
    """Normalize selected data tables into fixed-layout three-line tables.

    spec keys (all optional):
      caption_regex, table_indices (0-based body-level w:tbl), chapter,
      text_width_tw, border_top_sz (12), border_bottom_sz (12), border_header_sz (4),
      width_mode ("dxa"|"pct"), cell_margins, font_size_pt (None keeps original),
      min_col_tw (500), weight_power (0.85), strict_no_overflow (False),
      include_math_tables (False), repeat_header (True), backup (True),
      table_label_char ("表").
    """
    spec = dict(spec or {})
    if same_path(input_docx, output_docx):
        raise ValueError("input_docx and output_docx must differ")

    parts = read_parts(input_docx)
    root = parse_document(parts["word/document.xml"])
    body = get_body(root)
    all_tables = body_tables(body)

    cap_re = re.compile(spec["caption_regex"]) if spec.get("caption_regex") else None
    idx_set = set(spec["table_indices"]) if spec.get("table_indices") is not None else None
    chapter = spec.get("chapter")
    chapter_re = (
        re.compile(rf"^\s*{re.escape(spec.get('table_label_char', '表'))}\s*{re.escape(str(chapter))}\s*[.．]")
        if chapter is not None
        else None
    )

    selected: list[tuple[int, object, str]] = []
    skipped_math = 0
    skipped_empty = 0
    skipped_grid = 0
    for idx, tbl in enumerate(all_tables):
        if idx_set is not None and idx not in idx_set:
            continue
        cap_text = _preceding_caption_text(tbl)
        if cap_re is not None and (cap_text is None or not cap_re.search(cap_text)):
            continue
        if chapter_re is not None and (cap_text is None or not chapter_re.search(cap_text)):
            continue
        has_math = tbl.find(".//" + M + "oMath") is not None or tbl.find(".//" + M + "oMathPara") is not None
        if has_math and not spec.get("include_math_tables", False):
            skipped_math += 1
            continue
        rows = tbl.findall(W + "tr")
        if len(rows) < 2:
            skipped_empty += 1
            continue
        ok_grid, _, _reason = validate_grid(tbl)
        if not ok_grid:
            skipped_grid += 1
            continue
        label = f"tbl#{idx}" + (f"({cap_text.strip()[:18]})" if cap_text else "")
        selected.append((idx, tbl, label))

    if not selected:
        raise ValueError(
            f"No tables matched selection (total body tables={len(all_tables)}, "
            f"skipped_math={skipped_math}, skipped_no_data_rows={skipped_empty}, skipped_grid_mismatch={skipped_grid})"
        )

    cfg = {
        "border_top_sz": int(spec.get("border_top_sz", 12)),
        "border_bottom_sz": int(spec.get("border_bottom_sz", 12)),
        "border_header_sz": int(spec.get("border_header_sz", 4)),
        "width_mode": spec.get("width_mode", "dxa"),
        "cell_margins": spec.get("cell_margins") or dict(DEFAULT_CELL_MARGINS),
        "font_size_pt": spec.get("font_size_pt"),
        "min_col_tw": int(spec.get("min_col_tw", 500)),
        "weight_power": float(spec.get("weight_power", 0.85)),
        "strict_no_overflow": bool(spec.get("strict_no_overflow", False)),
        "repeat_header": bool(spec.get("repeat_header", True)),
        "default_font_size_pt": spec.get("default_font_size_pt", 10.5),
    }

    text_w = int(spec["text_width_tw"]) if spec.get("text_width_tw") else text_width_tw(root)
    tstats_all = []
    risks_all = []
    for idx, tbl, label in selected:
        ts, rk = format_one_table(tbl, text_w, cfg, label)
        tstats_all.append(ts)
        risks_all.extend(rk)

    overflow_count = len(risks_all)
    stats = {
        "text_width_tw": text_w,
        "selected_indices": [i for i, _, _ in selected],
        "skipped_math_tables": skipped_math,
        "skipped_no_data_rows": skipped_empty,
        "skipped_grid_mismatch": skipped_grid,
        "table_details": tstats_all[:10],
    }

    if cfg["strict_no_overflow"] and overflow_count:
        return {
            "ok": False,
            "tables": len(selected),
            "stats": stats,
            "overflow_risk_count": overflow_count,
            "overflow_risk": [s[:120] for s in risks_all[:5]],
            "error": "strict_no_overflow=True but overflow risk remains; output not written",
            "output": str(output_docx),
        }

    ok, vres = save_verified(input_docx, output_docx, root, backup=bool(spec.get("backup", True)))
    if not ok:
        return {
            "ok": False,
            "tables": len(selected),
            "stats": stats,
            "overflow_risk_count": overflow_count,
            "overflow_risk": [s[:120] for s in risks_all[:5]],
            "verify": vres,
            "output": str(output_docx),
        }

    return {
        "ok": True,
        "tables": len(selected),
        "stats": stats,
        "overflow_risk_count": overflow_count,
        "overflow_risk": [s[:120] for s in risks_all[:5]],
        "output": str(output_docx),
    }
