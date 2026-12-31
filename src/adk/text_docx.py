"""Idempotent, tamper-guarded, cache-accelerated DOCX batch text/media transactions.

Only non-math ``w:t`` nodes are ever rewritten. OMML ``m:*`` nodes and ``w:drawing``
nodes are never removed or edited in their math text. Every real build is verified
with :func:`adk.verify_ooxml.verify_docx` (ISO XSD + semantic + math equality)
before atomic replacement of the destination file.
"""
from __future__ import annotations

import copy
import io
import json
import os
import posixpath
import re
import tempfile
import time
from pathlib import Path

from lxml import etree
from PIL import Image

from . import common as adk_common
from . import opc as adk_opc
from . import verify_ooxml as adk_verify

W = adk_common.W
M = adk_common.M
A = adk_common.A
R = adk_common.R
W14 = adk_common.W14
NSMAP = adk_common.NSMAP
PARSER = adk_common.PARSER

WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
CT = "{%s}" % CT_NS

_DOC_PART = "word/document.xml"
_RELS_PART = "word/_rels/document.xml.rels"
_CT_PART = "[Content_Types].xml"

_FMT_BY_EXT = {
    ".png": "PNG",
    ".jpg": "JPEG",
    ".jpeg": "JPEG",
    ".gif": "GIF",
}
_EXT_BY_FMT = {"PNG": ".png", "JPEG": ".jpg", "GIF": ".gif"}
_MIME_BY_EXT = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
}


def _in_math(el: etree._Element, stop: etree._Element | None = None) -> bool:
    anc = el.getparent()
    while anc is not None and anc is not stop:
        if anc.tag in (M + "oMath", M + "oMathPara"):
            return True
        anc = anc.getparent()
    return False


def _nonmath_wt_nodes(el: etree._Element) -> list[etree._Element]:
    return [t for t in el.iter(W + "t") if not _in_math(t, el)]


def _nonmath_text(el: etree._Element) -> str:
    return "".join(t.text or "" for t in _nonmath_wt_nodes(el))


def _has_math(p: etree._Element) -> bool:
    for tag in (M + "oMath", M + "oMathPara"):
        if p.find(".//" + tag) is not None:
            return True
    return False


def _set_t_text(t: etree._Element, value: str) -> None:
    t.text = value
    if value != value.strip() or "  " in value or not value:
        t.set(XML_SPACE, "preserve")


def replace_w_text_only(p: etree._Element, new_full_nonmath_text: str) -> None:
    """Replace non-math ``w:t`` text only, preserving runs, ``m:*`` and ``w:drawing``."""
    nodes = _nonmath_wt_nodes(p)
    if not nodes:
        raise ValueError("段落没有可写入的非数学 w:t 节点（可能是纯图片或纯公式段落）")
    _set_t_text(nodes[0], new_full_nonmath_text)
    for t in nodes[1:]:
        _set_t_text(t, "")


def _para_id_of(p: etree._Element) -> str | None:
    return p.get(W14 + "paraId") or p.get(W + "paraId")


def _find_para(root: etree._Element, op: dict, idx: int) -> etree._Element:
    all_p = list(root.iter(W + "p"))
    para_id = op.get("para_id")
    occ = op.get("occurrence")
    if para_id is not None:
        want = str(para_id).upper()
        matches = [p for p in all_p if (_para_id_of(p) or "").upper() == want]
        desc = f"para_id={para_id!r}"
    elif op.get("text") is not None:
        needle = op["text"]
        matches = [p for p in all_p if _nonmath_text(p) == needle]
        desc = f"text={needle[:60]!r}"
    elif op.get("contains") is not None:
        needle = op["contains"]
        matches = [p for p in all_p if needle in _nonmath_text(p)]
        desc = f"contains={needle[:60]!r}"
    else:
        raise ValueError(f"op[{idx}] ({op.get('op')}): 缺少段落定位字段 (para_id / text / contains)")

    if occ is not None:
        if not isinstance(occ, int) or occ < 1 or occ > len(matches):
            raise ValueError(
                f"op[{idx}] ({op.get('op')}): occurrence={occ!r} 超出匹配范围 "
                f"(共 {len(matches)} 处匹配, {desc})"
            )
        return matches[occ - 1]
    if len(matches) != 1:
        raise ValueError(
            f"op[{idx}] ({op.get('op')}): 段落定位需唯一但匹配到 {len(matches)} 处 ({desc})；"
            "请改用 para_id、更精确的 text/contains 或指定 occurrence"
        )
    return matches[0]


def _find_caption_para(root: etree._Element, op: dict, idx: int) -> etree._Element:
    all_p = list(root.iter(W + "p"))
    old = op.get("old") if op.get("op") == "replace_caption" else None
    cap_contains = op.get("caption_contains")
    occ = op.get("occurrence")
    if old is not None:
        matches = [p for p in all_p if _nonmath_text(p) == old]
        desc = f"old={str(old)[:60]!r}"
    elif cap_contains is not None:
        matches = [p for p in all_p if cap_contains in _nonmath_text(p)]
        desc = f"caption_contains={str(cap_contains)[:60]!r}"
    elif op.get("old") is not None:
        matches = [p for p in all_p if str(op["old"]) in _nonmath_text(p)]
        desc = f"old={str(op['old'])[:60]!r}"
    else:
        raise ValueError(f"op[{idx}] ({op.get('op')}): 缺少题注定位字段 (old / caption_contains)")

    if occ is not None:
        if not isinstance(occ, int) or occ < 1 or occ > len(matches):
            raise ValueError(
                f"op[{idx}] ({op.get('op')}): occurrence={occ!r} 超出题注匹配范围 "
                f"(共 {len(matches)} 处, {desc})"
            )
        return matches[occ - 1]
    if len(matches) != 1:
        raise ValueError(
            f"op[{idx}] ({op.get('op')}): 题注定位需唯一但匹配到 {len(matches)} 处 ({desc})；"
            "请补充 caption_contains 精度或指定 occurrence"
        )
    return matches[0]


def _replace_caption(ctx: dict, op: dict, idx: int) -> dict:
    p = _find_caption_para(ctx["doc_root"], op, idx)
    new_text = op.get("new")
    if not isinstance(new_text, str):
        raise ValueError("缺少字符串 new 字段")
    before_math = [t.text or "" for t in p.iter(M + "t")]
    before_drawings = len(list(p.iter(W + "drawing")))
    replace_w_text_only(p, new_text)
    if [t.text or "" for t in p.iter(M + "t")] != before_math or len(list(p.iter(W + "drawing"))) != before_drawings:
        raise RuntimeError("安全护栏触发，m:t 或 drawing 发生变化")
    ctx["dirty"].add(_DOC_PART)
    return {"para_id": _para_id_of(p), "new_text": new_text[:80]}


def _replace_paragraph(ctx: dict, op: dict, idx: int) -> dict:
    p = _find_para(ctx["doc_root"], op, idx)
    if _has_math(p):
        raise ValueError(
            "目标段落包含 m:oMath/m:oMathPara 公式，默认拒绝整段替换以保护公式；"
            "请改用 replace_span 仅替换非数学文字"
        )
    new_text = op.get("new_text")
    if not isinstance(new_text, str):
        raise ValueError("缺少字符串 new_text 字段")
    mode = op.get("replace_mode", "runs")
    if mode not in ("runs", "w_text_only"):
        raise ValueError(f"不支持的 replace_mode={mode!r} (支持 'runs')")
    replace_w_text_only(p, new_text)
    ctx["dirty"].add(_DOC_PART)
    return {"para_id": _para_id_of(p), "replaced_chars": len(new_text)}


def _replace_span(ctx: dict, op: dict, idx: int) -> dict:
    p = _find_para(ctx["doc_root"], op, idx)
    old = op.get("old")
    new = op.get("new")
    if not isinstance(old, str) or not old or not isinstance(new, str):
        raise ValueError("需要提供非空字符串 old 与字符串 new")
    count = op.get("count", 1)
    allow_any = bool(op.get("allow_any_count", False))
    full = _nonmath_text(p)
    found = full.count(old)
    if not allow_any and found != count:
        raise ValueError(
            f"子串 {old!r} 在非数学文本中实际出现 {found} 次，与预期 count={count} 不符 "
            f"(para_id={_para_id_of(p)})"
        )
    if found == 0:
        raise ValueError(f"未找到子串 {old!r} (para_id={_para_id_of(p)})")
    before_math = [t.text or "" for t in p.iter(M + "t")]
    before_drawings = len(list(p.iter(W + "drawing")))
    nodes = _nonmath_wt_nodes(p)
    # Prefer in-place per-w:t replacement when occurrences do not cross run boundaries;
    # this preserves the exact text and formatting of untouched runs.
    if sum((t.text or "").count(old) for t in nodes) == found:
        for t in nodes:
            txt = t.text or ""
            if old in txt:
                _set_t_text(t, txt.replace(old, new))
    else:
        updated = full.replace(old, new)
        replace_w_text_only(p, updated)
    if [t.text or "" for t in p.iter(M + "t")] != before_math or len(list(p.iter(W + "drawing"))) != before_drawings:
        raise RuntimeError("内部护栏检测到 m:t 或 w:drawing 改变")
    ctx["dirty"].add(_DOC_PART)
    return {"para_id": _para_id_of(p), "occurrences": found, "old": old[:40], "new": new[:40]}


def _match_caption_text(pattern: str, text: str) -> bool:
    if not pattern:
        return False
    if pattern in text:
        return True
    try:
        return re.search(pattern, text) is not None
    except re.error:
        return False


def _resolve_table(root: etree._Element, op: dict) -> etree._Element:
    body = root.find(W + "body")
    if body is None:
        raise ValueError("document.xml 缺少 w:body")
    tables = [ch for ch in body if ch.tag == W + "tbl"]
    if op.get("table_index") is not None:
        ti = op["table_index"]
        if not isinstance(ti, int) or ti < 0 or ti >= len(tables):
            raise ValueError(f"table_index={ti!r} 越界 (body 直属表格共 {len(tables)} 个)")
        return tables[ti]
    cm = op.get("caption_match")
    if not cm:
        raise ValueError("需提供 table_index 或 caption_match")

    matched = []
    for tbl in tables:
        prev = tbl.getprevious()
        cap_text = ""
        while prev is not None:
            if prev.tag == W + "p":
                t = _nonmath_text(prev).strip()
                if t:
                    cap_text = t
                    break
            elif prev.tag == W + "tbl":
                break
            prev = prev.getprevious()
        if _match_caption_text(str(cm), cap_text):
            matched.append(tbl)
    if op.get("occurrence") is not None:
        occ = op["occurrence"]
        if not isinstance(occ, int) or occ < 1 or occ > len(matched):
            raise ValueError(f"occurrence={occ} 超出匹配范围 ({len(matched)})")
        return matched[occ - 1]
    if len(matched) != 1:
        raise ValueError(f"caption_match={cm!r} 匹配到 {len(matched)} 个表格，无法唯一定位")
    return matched[0]


def _set_cell_text(tc: etree._Element, value: str) -> None:
    ps = tc.findall(W + "p")
    if not ps:
        p = etree.Element(W + "p")
        tcpr = tc.find(W + "tcPr")
        if tcpr is not None:
            tcpr.addnext(p)
        else:
            tc.insert(0, p)
        ps = [p]
    first_p = ps[0]
    nodes = _nonmath_wt_nodes(first_p)
    if nodes:
        _set_t_text(nodes[0], value)
        for t in nodes[1:]:
            _set_t_text(t, "")
        for extra_p in ps[1:]:
            for t in _nonmath_wt_nodes(extra_p):
                _set_t_text(t, "")
        return

    runs = first_p.findall(W + "r")
    if runs:
        r = runs[0]
    else:
        r = etree.Element(W + "r")
        ppr = first_p.find(W + "pPr")
        rpr_src = ppr.find(W + "rPr") if ppr is not None else None
        if rpr_src is not None:
            r.append(copy.deepcopy(rpr_src))
        if ppr is not None:
            ppr.addnext(r)
        else:
            first_p.insert(0, r)
    t = etree.Element(W + "t")
    _set_t_text(t, value)
    r.append(t)


def _replace_table_headers(ctx: dict, op: dict, idx: int) -> dict:
    tbl = _resolve_table(ctx["doc_root"], op)
    headers = op.get("headers")
    if not isinstance(headers, list) or not headers or not all(isinstance(h, str) for h in headers):
        raise ValueError("headers 必须是非空字符串列表")
    rows = tbl.findall(W + "tr")
    if not rows:
        raise ValueError("目标表格没有 w:tr 行")
    cells = rows[0].findall(W + "tc")
    if len(cells) != len(headers):
        raise ValueError(f"headers 数量 ({len(headers)}) 与首行单元格数 ({len(cells)}) 不一致")
    math_before = [t.text or "" for t in tbl.iter(M + "t")]
    for tc, h in zip(cells, headers):
        _set_cell_text(tc, h)
    if [t.text or "" for t in tbl.iter(M + "t")] != math_before:
        raise RuntimeError("表头替换改变了表格 m:t")
    ctx["dirty"].add(_DOC_PART)
    return {"headers": headers, "row_cells": len(cells)}


def _resolve_rel_target(target: str, base_dir: str = "word") -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(base_dir, target))


def _rels_target_for(new_part: str, old_target: str) -> str:
    if old_target.startswith("/"):
        return "/" + new_part
    return posixpath.relpath(new_part, "word")


def _get_rels_root(ctx: dict) -> etree._Element:
    if ctx.get("rels_root") is None:
        data = ctx["parts"].get(_RELS_PART)
        if data is None:
            raise ValueError(f"文档缺少 {_RELS_PART}")
        ctx["rels_root"] = etree.fromstring(data, PARSER)
    return ctx["rels_root"]


def _get_ct_root(ctx: dict) -> etree._Element:
    if ctx.get("ct_root") is None:
        data = ctx["parts"].get(_CT_PART)
        if data is not None:
            ctx["ct_root"] = etree.fromstring(data, PARSER)
        else:
            ctx["ct_root"] = etree.Element(CT + "Types", nsmap={None: CT_NS})
    return ctx["ct_root"]


def _image_info(data: bytes) -> dict:
    with Image.open(io.BytesIO(data)) as im:
        im.load()
        dpi = im.info.get("dpi")
        dpi_pair = None
        if isinstance(dpi, (tuple, list)) and len(dpi) >= 2:
            try:
                dpi_pair = (float(dpi[0]), float(dpi[1]))
            except (TypeError, ValueError):
                dpi_pair = None
        return {"format": im.format, "size": (int(im.width), int(im.height)), "dpi": dpi_pair}


def _find_blip_rids_for_para(root: etree._Element, p: etree._Element, radius: int = 8) -> list[str]:
    rids: list[str] = []

    def _collect(scope) -> None:
        for blip in scope.iter(A + "blip"):
            rid = blip.get(R + "embed")
            if rid and rid not in rids:
                rids.append(rid)

    _collect(p)
    if rids:
        return rids

    all_p = list(root.iter(W + "p"))
    pos = next((i for i, x in enumerate(all_p) if x is p), None)
    if pos is None:
        return rids
    for step in range(1, radius + 1):
        for cand_i in (pos + step, pos - step):
            if 0 <= cand_i < len(all_p):
                _collect(all_p[cand_i])
        if rids:
            return rids
    return rids


def _update_extents(doc_root: etree._Element, rids: set[str], src_w: int, src_h: int,
                    width_cm: float | None) -> int:
    updated = 0
    for blip in doc_root.iter(A + "blip"):
        rid = blip.get(R + "embed")
        if not rid or rid not in rids:
            continue
        node = blip.getparent()
        container = None
        while node is not None:
            if node.tag in (WP + "inline", WP + "anchor"):
                container = node
                break
            node = node.getparent()
        if container is None:
            continue
        extent = container.find(WP + "extent")
        if extent is None:
            continue
        try:
            old_cx = int(extent.get("cx", "0"))
            old_cy = int(extent.get("cy", "0"))
        except ValueError:
            old_cx, old_cy = 0, 0
        if width_cm is not None:
            new_cx = int(round(float(width_cm) * 360000))
            new_cy = int(round(new_cx * src_h / src_w)) if src_w > 0 else old_cy
        else:
            new_cx = old_cx
            new_cy = int(round(new_cx * src_h / src_w)) if (src_w > 0 and new_cx > 0) else old_cy
        extent.set("cx", str(new_cx))
        extent.set("cy", str(new_cy))
        for sp_pr in container.iter(PIC + "spPr"):
            xfrm = sp_pr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm")
            if xfrm is not None:
                ext = xfrm.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ext")
                if ext is not None:
                    ext.set("cx", str(new_cx))
                    ext.set("cy", str(new_cy))
        updated += 1
    return updated


def _ensure_ct_default(ct_root: etree._Element, ext_no_dot: str, mime: str) -> None:
    for d in ct_root.findall(CT + "Default"):
        if (d.get("Extension") or "").lower() == ext_no_dot.lower():
            return
    el = etree.Element(CT + "Default")
    el.set("Extension", ext_no_dot)
    el.set("ContentType", mime)
    first_override = ct_root.find(CT + "Override")
    if first_override is not None:
        first_override.addprevious(el)
    else:
        ct_root.append(el)


def _replace_media(ctx: dict, op: dict, manifest: dict, idx: int) -> dict:
    parts = ctx["parts"]
    doc_root = ctx["doc_root"]
    src_path = Path(op["source"]) if op.get("source") else None
    if src_path is None or not src_path.is_file():
        raise ValueError(f"source 图片不存在: {op.get('source')!r}")
    src_bytes = src_path.read_bytes()
    try:
        src_info = _image_info(src_bytes)
    except Exception as e:
        raise ValueError(f"source 不是可识别的位图图片 ({src_path}): {e}") from e

    allow_rename = bool(op.get("allow_part_rename", manifest.get("allow_part_rename", False)))
    rels_root = _get_rels_root(ctx)

    rel_target_by_id: dict[str, str] = {}
    for rel in rels_root:
        if rel.get("Id") and rel.get("Target"):
            rel_target_by_id[rel.get("Id")] = rel.get("Target")

    located_rids: list[str] = []
    target_part = op.get("target_part")
    if target_part:
        part_name = str(target_part).lstrip("/")
        if any(op.get(k) is not None for k in ("para_id", "text", "contains")):
            p = _find_para(doc_root, op, idx)
            located_rids = [
                r for r in _find_blip_rids_for_para(doc_root, p)
                if rel_target_by_id.get(r) and _resolve_rel_target(rel_target_by_id[r]) == part_name
            ]
    else:
        if op.get("caption_match") is not None and not any(
            op.get(k) is not None for k in ("para_id", "text", "contains")
        ):
            cap_op = {
                "op": "replace_caption",
                "caption_contains": op["caption_match"],
                "occurrence": op.get("occurrence"),
            }
            p = _find_caption_para(doc_root, cap_op, idx)
        else:
            p = _find_para(doc_root, op, idx)
        located_rids = _find_blip_rids_for_para(doc_root, p)
        if not located_rids:
            raise ValueError("在目标段及其前后邻近段落未找到 <a:blip r:embed>")
        rid0 = located_rids[0]
        if rid0 not in rel_target_by_id:
            raise ValueError(f"drawing 引用的 rId={rid0} 在 {_RELS_PART} 中不存在")
        part_name = _resolve_rel_target(rel_target_by_id[rid0], "word")

    if part_name not in parts:
        raise ValueError(f"目标媒体部件不在包内: {part_name!r}")

    # All document relationships that currently point to the same media part.
    matching_rel_ids = []
    for rel in rels_root:
        rid = rel.get("Id")
        t = rel.get("Target")
        if not t or rel.get("TargetMode") == "External":
            continue
        if _resolve_rel_target(t, "word") != part_name:
            continue
        if located_rids and rid not in located_rids:
            continue
        matching_rel_ids.append(rid)
    if not located_rids:
        for blip in doc_root.iter(A + "blip"):
            rid = blip.get(R + "embed")
            if rid in matching_rel_ids and rid not in located_rids:
                located_rids.append(rid)

    orig_bytes = parts[part_name]
    orig_info = None
    try:
        orig_info = _image_info(orig_bytes)
    except Exception:
        orig_info = None  # e.g. EMF/WMF original unreadable by PIL -> skip dimension guard

    # 1. Pixel size & DPI guard BEFORE mutating parts/rels.
    allow_down = bool(op.get("allow_downscale", manifest.get("allow_downscale", False)))
    if orig_info is not None and not allow_down:
        ow, oh = orig_info["size"]
        sw, sh = src_info["size"]
        if sw < ow or sh < oh:
            raise ValueError(
                f"新图像素 {sw}x{sh} 低于原图 {ow}x{oh}；如确需降采样请显式设置 allow_downscale=True"
            )
        if orig_info["dpi"] and src_info["dpi"]:
            for axis, label in ((0, "x"), (1, "y")):
                od = orig_info["dpi"][axis]
                sd = src_info["dpi"][axis]
                if od > 0 and sd < od * 0.98:
                    raise ValueError(
                        f"新图 DPI({label})={sd:.1f} 低于原图 {od:.1f}；可通过 allow_downscale=True 放宽"
                    )

    # 2. Format consistency guard.
    orig_ext = "." + part_name.rsplit(".", 1)[-1].lower() if "." in part_name else ""
    expected_fmt = _FMT_BY_EXT.get(orig_ext)
    src_fmt = src_info["format"]
    fmt_ok = (src_fmt == expected_fmt) if expected_fmt is not None else False

    old_target_for_rel = next(
        (rel.get("Target") for rel in rels_root if rel.get("Id") in matching_rel_ids),
        "media/x",
    )
    written_part = part_name
    renamed = False
    if not fmt_ok:
        if not allow_rename:
            raise ValueError(
                f"图片格式护栏拒绝: 目标部件 {part_name} 后缀为 {orig_ext}，不允许直接用 {src_fmt} 字节覆盖；"
                "EMF/WMF/SVG 请使用专用 Drawing 替换逻辑，或在 op 中设置 allow_part_rename=True "
                "以新建正确格式部件并更新 rels 与 [Content_Types].xml"
            )
        new_ext = _EXT_BY_FMT.get(src_fmt, "." + str(src_fmt).lower())
        ext_no_dot = new_ext.lstrip(".")
        base_dir = posixpath.dirname(part_name) or "word/media"
        n = 1
        while True:
            cand = f"{base_dir}/image_new_{n}{new_ext}"
            if cand not in parts and cand != part_name:
                break
            n += 1
        parts[cand] = src_bytes
        written_part = cand
        renamed = True
        new_target = _rels_target_for(cand, old_target_for_rel)
        for rel in rels_root:
            if rel.get("Id") in matching_rel_ids:
                rel.set("Target", new_target)
        ctx["dirty"].add(_RELS_PART)
        ct_root = _get_ct_root(ctx)
        _ensure_ct_default(ct_root, ext_no_dot, _MIME_BY_EXT.get(ext_no_dot, f"image/{ext_no_dot}"))
        ctx["dirty"].add(_CT_PART)
    else:
        parts[part_name] = src_bytes

    # 3. Optional wp:extent update (default off -> layout unchanged).
    extent_count = 0
    if bool(op.get("update_extent", False)):
        rel_id_set = set(matching_rel_ids) or set(located_rids)
        extent_count = _update_extents(
            doc_root, rel_id_set, src_info["size"][0], src_info["size"][1], op.get("width_cm")
        )
        ctx["dirty"].add(_DOC_PART)

    return {
        "part": part_name,
        "written_part": written_part,
        "renamed": renamed,
        "rids": located_rids,
        "extent_updated": extent_count,
        "src_size": [src_info["size"][0], src_info["size"][1]],
        "format": src_info["format"],
    }


_XML_SERIALIZER = {
    _DOC_PART: "doc_root",
    _RELS_PART: "rels_root",
    _CT_PART: "ct_root",
}


def run_text_manifest(input_docx, output_docx, manifest: dict, report_path=None, work_dir=None) -> dict:
    """Execute a versioned batch text/caption/table-header/media manifest atomically."""
    t0 = time.perf_counter()
    in_path = Path(input_docx)
    out_path = Path(output_docx)
    if in_path.resolve() == out_path.resolve():
        raise ValueError(f"input_docx 与 output_docx 不能是同一文件: {in_path}")
    if not in_path.is_file():
        raise FileNotFoundError(f"input_docx 不存在: {in_path}")

    ops = manifest.get("ops", [])
    if not isinstance(ops, list):
        raise ValueError("manifest.ops 必须是列表")

    # Deterministic cache key: input bytes sha256 + canonical manifest + external source sha256s.
    input_sha = adk_common.sha256_file(in_path)
    source_hashes = []
    for i, op in enumerate(ops):
        if isinstance(op, dict) and op.get("source"):
            sp = Path(op["source"])
            if not sp.is_file():
                raise ValueError(f"op[{i}]: source 文件不存在: {sp}")
            source_hashes.append({"path": str(sp.resolve()), "sha256": adk_common.sha256_file(sp)})
    key_material = json.dumps(
        {"v": 1, "input_sha256": input_sha, "manifest": manifest, "sources": source_hashes},
        ensure_ascii=False, sort_keys=True, separators=(",", ":"),
    )
    cache_key = adk_common.sha256_bytes(key_material.encode("utf-8"))

    wdir = Path(work_dir) if work_dir is not None else out_path.parent / ".adk_text_cache"
    state_path = wdir / "text_manifest_cache.json"
    state = {}
    if state_path.is_file():
        try:
            state = json.loads(state_path.read_text(encoding="utf-8"))
        except Exception:
            state = {}

    out_exists = out_path.is_file()
    out_sha = adk_common.sha256_file(out_path) if out_exists else None
    if (
        state.get("last_key") == cache_key
        and out_exists
        and state.get("output_sha256") == out_sha
    ):
        if report_path:
            adk_common.atomic_write_json(report_path, {
                "ok": True, "cached": True, "ops": len(ops), "output": str(out_path),
                "elapsed_ms": round((time.perf_counter() - t0) * 1000, 3),
                "details": [],
            })
        return {"ok": True, "cached": True, "ops": len(ops), "output": str(out_path)}

    # Fresh in-memory build from pristine input (never build on top of possibly tampered output).
    parts = adk_opc.read_parts(in_path)
    if _DOC_PART not in parts:
        raise ValueError(f"输入不是有效的 Word 文档（缺少 {_DOC_PART}）: {in_path}")
    ctx = {
        "parts": parts,
        "doc_root": etree.fromstring(parts[_DOC_PART], PARSER),
        "rels_root": None,
        "ct_root": None,
        "dirty": set(),
    }
    details: list[dict] = []
    handlers = {
        "replace_paragraph": _replace_paragraph,
        "replace_span": _replace_span,
        "replace_caption": _replace_caption,
        "replace_table_headers": _replace_table_headers,
    }
    for i, op in enumerate(ops):
        if not isinstance(op, dict) or not op.get("op"):
            raise ValueError(f"op[{i}]: 每项 op 必须是含 'op' 字段的对象")
        kind = op["op"]
        try:
            if kind == "replace_media":
                if not op.get("source"):
                    raise ValueError("缺少 source 字段")
                info = _replace_media(ctx, op, manifest, i)
            elif kind in handlers:
                info = handlers[kind](ctx, op, i)
            else:
                raise ValueError(
                    f"不支持的 op 类型 {kind!r} (支持 replace_paragraph / replace_span / "
                    "replace_caption / replace_table_headers / replace_media)"
                )
        except Exception as e:
            msg = str(e)
            if msg.startswith(f"op[{i}]"):
                raise
            raise type(e)(f"op[{i}] ({kind}): {msg}") from None
        entry = {"index": i, "op": kind, "status": "applied"}
        entry.update(info)
        details.append(entry)

    for part_name, key in _XML_SERIALIZER.items():
        if part_name in ctx["dirty"] and ctx.get(key) is not None:
            parts[part_name] = etree.tostring(
                ctx[key], xml_declaration=True, encoding="UTF-8", standalone=True
            )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=out_path.name + ".", suffix=".docx.tmp", dir=str(out_path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        adk_opc.write_parts(parts, tmp_path)
        vres = adk_verify.verify_docx(tmp_path, baseline=str(in_path), expect_math_unchanged=True)
        if not (vres.get("ok") and vres.get("math_equal") is True):
            raise RuntimeError(
                f"OOXML 验证未通过，已取消写入: {json.dumps(vres, ensure_ascii=False)[:500]}"
            )

        # Backup an existing destination that is not the exact cached result of this manifest.
        do_backup = manifest.get("backup", True)
        if out_exists and do_backup:
            prev_managed = (
                state.get("output_sha256") == out_sha
                and state.get("last_key") == cache_key
            )
            if not prev_managed:
                adk_common.backup_file(out_path, backup_dir=out_path.parent / "backups")

        os.replace(str(tmp_path), str(out_path))
        new_out_sha = adk_common.sha256_file(out_path)
        adk_common.atomic_write_json(state_path, {
            "last_key": cache_key,
            "output_sha256": new_out_sha,
            "input_sha256": input_sha,
        })
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass

    elapsed_ms = round((time.perf_counter() - t0) * 1000, 3)
    if report_path:
        adk_common.atomic_write_json(report_path, {
            "ok": True, "cached": False, "ops": len(ops), "output": str(out_path),
            "elapsed_ms": elapsed_ms, "cache_key": cache_key, "verify": vres,
            "details": details,
        })
    return {"ok": True, "cached": False, "ops": len(ops), "output": str(out_path), "elapsed_ms": elapsed_ms}
