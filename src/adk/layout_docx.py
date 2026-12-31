"""Caption typography, figure-paragraph spacing and safe raster white-margin trimming.

Generic reusable rules distilled from thesis layout work:
- Caption font color pure black (default 000000), highlight removed.
- Caption single line spacing (line=240, lineRule=auto) by default.
- Zero spacing on the side facing the figure/table body (caption-to-subject 0 pt),
  and figure/image paragraphs space_after=0.
- Optional white-margin auto-trim for inline PNG/JPEG images (never touches EMF/WMF/SVG
  or images that already carry a:srcRect; physical display width preserved, height scaled
  proportionally so aspect ratio never distorts).
All candidate outputs are written to a temp file and must pass ISO XSD + math-conservation
verify before atomic move to output_docx. Never overwrites input_docx.
"""
from __future__ import annotations

import io
import json
import os
import re
import tempfile
import time
from pathlib import Path
from lxml import etree

from . import common, opc
from .verify_ooxml import verify_docx

W = common.W
A = common.A
R = common.R
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
REL_NS = common.REL_NS

FIG_CAP_RE = re.compile(r"^\s*图\s*\d+")
TAB_CAP_RE = re.compile(r"^\s*表\s*\d+")


def _caption_style_ids(parts: dict[str, bytes], extra_names: list[str]) -> set[str]:
    names = {"图题注", "表题注", "题注", "caption"} | {n.lower() for n in extra_names}
    ids = set()
    if "word/styles.xml" in parts:
        sroot = etree.fromstring(parts["word/styles.xml"], common.PARSER)
        for st in sroot.iter(W + "style"):
            nm = st.find(W + "name")
            val = (nm.get(W + "val") or "").lower() if nm is not None else ""
            if val in names or val in {n.lower() for n in extra_names}:
                sid = st.get(W + "styleId")
                if sid:
                    ids.add(sid)
    return ids


def _get_ppr(p):
    return common.ensure_child(p, "pPr")


def _set_spacing(p, before=None, after=None, line=None, line_rule=None):
    ppr = _get_ppr(p)
    sp = common.ensure_child(ppr, "spacing")
    if before is not None:
        sp.set(W + "before", str(before))
        sp.attrib.pop(W + "beforeAutospacing", None)
    if after is not None:
        sp.set(W + "after", str(after))
        sp.attrib.pop(W + "afterAutospacing", None)
    if line is not None:
        sp.set(W + "line", str(line))
    if line_rule is not None:
        sp.set(W + "lineRule", line_rule)


def _set_run_color_clean(rpr, color: str, remove_highlight: bool):
    if color:
        c = common.ensure_child(rpr, "color")
        c.set(W + "val", color)
        c.attrib.pop(W + "themeColor", None)
    if remove_highlight:
        for tag in ("highlight",):
            for el in rpr.findall(W + tag):
                rpr.remove(el)


def _is_image_para(p) -> bool:
    return (next(p.iter(W + "drawing"), None) is not None or
            next(p.iter(W + "pict"), None) is not None)


def _is_empty_para(el) -> bool:
    if el.tag != W + "p":
        return False
    if _is_image_para(el) or next(el.iter(W + "br"), None) is not None:
        return False
    return common.wt_text(el).strip() == ""


def _prev_nonempty_block(children, idx):
    for j in range(idx - 1, -1, -1):
        ch = children[j]
        if ch.tag in (W + "tbl", W + "sectPr"):
            return ch
        if ch.tag == W + "p" and not _is_empty_para(ch):
            return ch
    return None


def _next_nonempty_block(children, idx):
    for j in range(idx + 1, len(children)):
        ch = children[j]
        if ch.tag in (W + "tbl", W + "sectPr"):
            return ch
        if ch.tag == W + "p" and not _is_empty_para(ch):
            return ch
    return None


def _trim_white_margin_png(data: bytes, ext: str, threshold=245, pad_px=6, min_margin_px=12):
    """Return (new_bytes, (w0,h0), (w1,h1)) or None if not trimmed / unsupported."""
    if ext.lstrip(".").lower() not in ("png", "jpg", "jpeg"):
        return None
    from PIL import Image, ImageChops
    with Image.open(io.BytesIO(data)) as im0:
        has_alpha = im0.mode in ("RGBA", "LA") or (im0.mode == "P" and "transparency" in im0.info)
        if has_alpha:
            rgba = im0.convert("RGBA")
            bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
            im = Image.alpha_composite(bg, rgba).convert("RGB")
        else:
            im = im0.convert("RGB")
        w0, h0 = im.size
        r, g, b = im.split()
        minrgb = ImageChops.darker(r, ImageChops.darker(g, b))
        mask = minrgb.point(lambda v: 255 if v < threshold else 0)
        bbox = mask.getbbox()
        if bbox is None:
            return None
        x0, y0, x1, y1 = bbox
        left, top, right, bottom = x0, y0, w0 - x1, h0 - y1
        # Only crop if at least one side has excess margin beyond min_margin_px
        if max(left, top, right, bottom) <= min_margin_px:
            return None
        cx0 = max(0, x0 - pad_px) if left > min_margin_px else 0
        cy0 = max(0, y0 - pad_px) if top > min_margin_px else 0
        cx1 = min(w0, x1 + pad_px) if right > min_margin_px else w0
        cy1 = min(h0, y1 + pad_px) if bottom > min_margin_px else h0
        if (cx1 - cx0) < 8 or (cy1 - cy0) < 8:
            return None
        cropped = im.crop((cx0, cy0, cx1, cy1))
        buf = io.BytesIO()
        dpi = im0.info.get("dpi", (300, 300))
        if ext.lower() == "png":
            cropped.save(buf, format="PNG", dpi=dpi, optimize=True)
        else:
            cropped.save(buf, format="JPEG", quality=95, dpi=dpi)
        return buf.getvalue(), (w0, h0), (cx1 - cx0, cy1 - cy0)


def run_layout(input_docx, output_docx, spec: dict | None = None, report_path=None) -> dict:
    t0 = time.perf_counter()
    in_path, out_path = Path(input_docx), Path(output_docx)
    if in_path.resolve() == out_path.resolve():
        raise ValueError(f"input_docx 与 output_docx 不能相同: {in_path}")
    spec = spec or {}

    color = spec.get("color", "000000")
    line = spec.get("line", 240)
    line_rule = spec.get("line_rule", "auto")
    remove_highlight = spec.get("remove_highlight", True)
    adjacent_zero = spec.get("adjacent_zero", True)
    image_para_after_zero = spec.get("image_para_after_zero", True)
    caption_regex = spec.get("caption_regex")
    cap_re = re.compile(caption_regex) if caption_regex else None
    trim_cfg = spec.get("trim_images") or {}
    do_trim = bool(trim_cfg.get("enabled", False))

    parts = opc.read_parts(in_path)
    root = etree.fromstring(parts["word/document.xml"], common.PARSER)
    body = root.find(W + "body")
    cap_sids = _caption_style_ids(parts, spec.get("caption_style_names", []))

    caps_touched = 0
    img_paras_touched = 0
    children = list(body)
    for i, p in enumerate(children):
        if p.tag != W + "p":
            continue
        txt = common.wt_text(p).strip()
        pstyle = p.find(f"{W}pPr/{W}pStyle")
        sid = pstyle.get(W + "val") if pstyle is not None else None
        is_fig = bool(FIG_CAP_RE.match(txt))
        is_tab = bool(TAB_CAP_RE.match(txt))
        if sid in cap_sids:
            if txt.startswith("图"):
                is_fig = True
            elif txt.startswith("表"):
                is_tab = True
        if cap_re:
            is_cap = bool(cap_re.search(txt))
            if is_cap and not (is_fig or is_tab):
                is_fig = True
        else:
            is_cap = is_fig or is_tab or (sid in cap_sids)
        if not is_cap:
            continue

        ppr = _get_ppr(p)
        rpr_p = common.ensure_child(ppr, "rPr")
        _set_run_color_clean(rpr_p, color, remove_highlight)
        for r in p.iter(W + "r"):
            rpr = common.ensure_child(r, "rPr")
            _set_run_color_clean(rpr, color, remove_highlight)
        _set_spacing(p, line=line, line_rule=line_rule)

        if adjacent_zero:
            prev_b = _prev_nonempty_block(children, i)
            next_b = _next_nonempty_block(children, i)
            if is_tab and next_b is not None and next_b.tag == W + "tbl":
                _set_spacing(p, after=0)
            elif is_fig and prev_b is not None and prev_b.tag == W + "p" and _is_image_para(prev_b):
                _set_spacing(p, before=0)
            elif is_fig and prev_b is not None and prev_b.tag == W + "p" and prev_b.find(W + "pStyle") is not None:
                # 也可能是子图题注紧跟主图段落（含嵌套绘图的表格）等情况，若紧邻图片段则 before=0
                if _is_image_para(prev_b):
                    _set_spacing(p, before=0)
        caps_touched += 1

    if image_para_after_zero:
        for p in body.iter(W + "p"):
            if _is_image_para(p):
                _set_spacing(p, after=0)
                img_paras_touched += 1

    # Raster white-margin trimming
    trimmed_parts = 0
    trimmed_images = 0
    if do_trim:
        threshold = int(trim_cfg.get("threshold", 245))
        pad_px = int(trim_cfg.get("pad_px", 6))
        min_margin_px = int(trim_cfg.get("min_margin_px", 12))
        rels_path = "word/_rels/document.xml.rels"
        rmap = {}
        if rels_path in parts:
            rr = etree.fromstring(parts[rels_path])
            for rel in rr:
                t = rel.get("Target") or ""
                if rel.get("Type", "").endswith("/image"):
                    norm = t.lstrip("/")
                    if not norm.startswith("word/"):
                        norm = "word/" + norm
                    rmap[rel.get("Id")] = norm

        cache_trim = {}
        ext_map = {}  # old part -> (orig_w, orig_h, new_w, new_h)
        for rid_part in set(rmap.values()):
            part_name = rid_part
            if part_name not in parts:
                continue
            ext = os.path.splitext(part_name)[1]
            res = _trim_white_margin_png(parts[part_name], ext, threshold, pad_px, min_margin_px)
            if res:
                new_bytes, wh0, wh1 = res
                parts[part_name] = new_bytes
                ext_map[part_name] = (wh0, wh1)
                trimmed_parts += 1

        if ext_map:
            # Update extent cy proportionally for drawings that reference trimmed parts and have no srcRect
            A_BLIP = A + "blip"
            for drawing in root.iter(W + "drawing"):
                blip = next(drawing.iter(A_BLIP), None)
                if blip is None:
                    continue
                rid = blip.get(R + "embed")
                target = rmap.get(rid)
                if not target or target not in ext_map:
                    continue
                blip_fill = blip.getparent()
                if blip_fill is not None and blip_fill.find(A + "srcRect") is not None:
                    continue
                (w0, h0), (w1, h1) = ext_map[target]
                for ext_el in list(drawing.iter(WP + "extent")) + list(drawing.iter(A + "ext")):
                    cx_s, cy_s = ext_el.get("cx"), ext_el.get("cy")
                    if cx_s and cy_s and int(cy_s) > 0:
                        cy_new = int(round(int(cy_s) * h1 / h0))
                        ext_el.set("cy", str(max(1, cy_new)))
            trimmed_images = len(ext_map)

    new_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts["word/document.xml"] = new_xml

    # Atomic candidate -> full verify -> move into place
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(prefix=".layout_cand_", suffix=".docx", dir=str(out_path.parent))
    os.close(fd)
    try:
        opc.write_parts(parts, tmp_path)
        ver = verify_docx(tmp_path, baseline=in_path, expect_math_unchanged=True)
        if not ver.get("ok"):
            raise RuntimeError(f"layout 准出失败（XSD/数学守恒未过）: {(ver.get('xsd_sample') or ver.get('sem_sample') or [])[:2]}")
        os.replace(tmp_path, out_path)
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    res = {
        "ok": True, "output": str(out_path), "captions": caps_touched,
        "image_paras": img_paras_touched, "trimmed_parts": trimmed_parts,
        "xsd_ok": True, "math_unchanged": True,
        "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1),
    }
    if report_path:
        common.atomic_write_json(report_path, res)
    return res
