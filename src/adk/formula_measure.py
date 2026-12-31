"""基于 pdfminer 的 LibreOffice 渲染公式墨迹与编号位置测量（严格准出闭环用）。"""
from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

from pdfminer.high_level import extract_pages
from pdfminer.layout import LTChar, LTTextLine

from .common import atomic_write_json

_DEFAULT_TOK_RE = re.compile(r"^\s*[（(]\s*\d+(?:\s*[.．]\s*\d+)?\s*[）)]")


def _canon_num(s: str) -> str:
    s = (s or "").strip().replace("（", "(").replace("）", ")").replace("．", ".")
    return re.sub(r"\s+", "", s)


def _is_cjk(ch: str) -> bool:
    if not ch:
        return False
    cp = ord(ch[0]) if len(ch) == 1 else ord("a")
    return (0x2E80 <= cp <= 0x9FFF) or (0x3000 <= cp <= 0x303F) or (0xFF00 <= cp <= 0xFFEF)


def measure_pdf(
    pdf_path,
    out_json=None,
    text_width_tw: int = 9070,
    mid_right_tw: int = 7970,
    expected_numbers: list[str] | None = None,
    num_pattern: str | None = None,
) -> dict:
    """测量 PDF 中各编号公式的墨迹/编号坐标与行宽。

    tw 坐标均以左页边距 left_m 为 0；fy/ny 为距页面顶端的 pt 坐标（与参考 measure_lo_v2 一致）。
    """
    pdf_path = str(pdf_path)
    expected_map = None
    if expected_numbers is not None:
        expected_map = {_canon_num(n): n for n in expected_numbers}
    if num_pattern:
        pat = re.compile(num_pattern if not num_pattern.startswith("^") else num_pattern.strip("^$"))
    else:
        pat = _DEFAULT_TOK_RE

    pages = []
    for layout in extract_pages(pdf_path):
        H = layout.height
        lines = []
        stack = [layout]
        while stack:
            o = stack.pop()
            if isinstance(o, LTTextLine):
                cs = [c for c in o if isinstance(c, LTChar)]
                txt = "".join(c.get_text() for c in cs)
                n_cjk = sum(1 for t in txt if t.strip() and _is_cjk(t))
                lines.append({
                    "x0": o.x0, "x1": o.x1, "y0": H - o.y1, "y1": H - o.y0,
                    "txt": txt, "n_cjk": n_cjk,
                    "nch": len([c for c in cs if c.get_text().strip()]), "cs": cs,
                })
            elif hasattr(o, "__iter__"):
                for c in o:
                    stack.append(c)
        pages.append({"w": layout.width, "h": layout.height, "lines": lines})

    num_tokens = []
    for pi, p in enumerate(pages):
        seen = set()
        allc = []
        for ln in p["lines"]:
            for c in ln["cs"]:
                if id(c) not in seen:
                    seen.add(id(c))
                    allc.append(c)
        for c in allc:
            if c.get_text() not in ("(", "（"):
                continue
            near = [
                d for d in allc
                if abs(d.y0 - c.y0) < 2.5 and -0.5 <= (d.x0 - c.x0) and d.x0 - c.x0 < 70 and d.get_text().strip()
            ]
            near.sort(key=lambda d: d.x0)
            s = "".join(d.get_text() for d in near)
            m = pat.match(s)
            if not m:
                continue
            tok = m.group(0)
            picked = []
            pos = 0
            ok = True
            for ch in tok:
                if ch.isspace():
                    continue
                while pos < len(near) and near[pos].get_text() != ch:
                    pos += 1
                if pos >= len(near):
                    ok = False
                    break
                picked.append(near[pos])
                pos += 1
            if not ok or not picked:
                continue
            x0 = min(d.x0 for d in picked)
            x1 = max(d.x1 for d in picked)
            y0 = min(p["h"] - d.y1 for d in picked)
            y1 = max(p["h"] - d.y0 for d in picked)
            yc = (y0 + y1) / 2.0
            has_cjk_left = any(
                _is_cjk(d.get_text()) and abs(((p["h"] - d.y1 + p["h"] - d.y0) / 2.0) - yc) < 3.5
                and 0 <= (x0 - d.x1) < 150
                for d in allc if d.get_text().strip()
            )
            if has_cjk_left:
                continue
            ckey = _canon_num(tok)
            if expected_map is not None and ckey not in expected_map:
                continue
            key = expected_map[ckey] if expected_map is not None else ckey
            if any(t["page"] == pi and abs(t["y0"] - y0) < 2 and abs(t["x0"] - x0) < 3 for t in num_tokens):
                continue
            num_tokens.append({
                "num": key, "canon": ckey, "page": pi, "x0": x0, "x1": x1,
                "y0": y0, "y1": y1, "ids": {id(d) for d in picked},
            })

    by_num = {}
    for t in num_tokens:
        k = t["num"]
        if k not in by_num or t["x1"] > by_num[k]["x1"]:
            by_num[k] = t

    # 页边距与比例尺
    if by_num:
        right_m = Counter(round(v["x1"], 2) for v in by_num.values()).most_common(1)[0][0]
    else:
        right_m = round(text_width_tw * 0.05 + 71.0, 2)
    body_x0s = []
    for p in pages:
        thresh = p["w"] * 0.25
        for ln in p["lines"]:
            if ln["n_cjk"] >= 3 and ln["x0"] < thresh:
                body_x0s.append(round(ln["x0"], 1))
    left_m = Counter(body_x0s).most_common(1)[0][0] if body_x0s else (round(right_m - text_width_tw * 0.05, 1) if text_width_tw else 71.0)
    k_scale = (right_m - left_m) / float(text_width_tw) if (right_m - left_m) > 10 else 0.05

    results = {}
    by_page = {}
    for k, v in by_num.items():
        by_page.setdefault(v["page"], []).append(v)

    for pi, nlist in by_page.items():
        p = pages[pi]
        H = p["h"]
        body_bands = [(ln["y0"] - 2.5, ln["y1"] + 2.5) for ln in p["lines"] if ln["n_cjk"] >= 1]
        math_lines = []
        for ln in p["lines"]:
            if ln["n_cjk"] >= 1 or ln["nch"] == 0:
                continue
            if ln["y0"] > H - 95 and re.match(r"^\s*\d{1,3}\s*$", ln["txt"]):
                continue
            if ln["y1"] < 80:
                continue
            math_lines.append(ln)

        nlist.sort(key=lambda v: (v["y0"] + v["y1"]) / 2.0)
        for idx, info in enumerate(nlist):
            num = info["num"]
            nx0, nx1, ny0, ny1 = info["x0"], info["x1"], info["y0"], info["y1"]
            nyc = (ny0 + ny1) / 2.0
            b_top = (nlist[idx - 1]["y1"] + ny0) / 2.0 - 4.0 if idx > 0 else 60.0
            b_bot = (ny1 + nlist[idx + 1]["y0"]) / 2.0 + 4.0 if idx < len(nlist) - 1 else H - 95.0
            above_b = [b for b in body_bands if b[1] < nyc]
            below_b = [b for b in body_bands if b[0] > nyc]
            if above_b:
                b_top = max(b_top, max(b[1] for b in above_b) + 1.0)
            if below_b:
                b_bot = min(b_bot, min(b[0] for b in below_b) - 1.0)

            all_num_ids = set()
            for other in nlist:
                all_num_ids |= other["ids"]
            fcs = []
            for ln in math_lines:
                lcy = (ln["y0"] + ln["y1"]) / 2.0
                if not (b_top <= lcy <= b_bot):
                    continue
                for c in ln["cs"]:
                    if id(c) in all_num_ids or not c.get_text().strip():
                        continue
                    fcs.append(c)
            if not fcs:
                results[num] = {"page": pi + 1, "err": "no_frags"}
                continue

            fcs_sorted = sorted(fcs, key=lambda c: (H - (c.y0 + c.y1) / 2.0, c.x0))
            vlines = []
            for c in fcs_sorted:
                yc_c = H - (c.y0 + c.y1) / 2.0
                placed = False
                for vl in vlines:
                    if abs(vl["yc"] - yc_c) <= 5.0:
                        vl["cs"].append(c)
                        vl["yc"] = sum(H - (d.y0 + d.y1) / 2.0 for d in vl["cs"]) / len(vl["cs"])
                        placed = True
                        break
                if not placed:
                    vlines.append({"yc": yc_c, "cs": [c]})
            vlines.sort(key=lambda v: v["yc"])
            lw_list = [round((max(d.x1 for d in vl["cs"]) - min(d.x0 for d in vl["cs"])) / k_scale) for vl in vlines]

            fx0 = min(c.x0 for c in fcs)
            fx1 = max(c.x1 for c in fcs)
            fy0 = min(H - c.y1 for c in fcs)
            fy1 = max(H - c.y0 for c in fcs)
            tw = lambda x: (x - left_m) / k_scale
            fx0_tw, fx1_tw, nx0_tw, nx1_tw = tw(fx0), tw(fx1), tw(nx0), tw(nx1)
            w_tw = fx1_tw - fx0_tw
            gap_tw = nx0_tw - fx1_tw
            num_vert_ok = (fy0 - 2.0 <= nyc <= fy1 + 2.0) and (ny0 >= fy0 - 4.0) and (ny1 <= fy1 + 5.0)
            checks = {
                "flush_right": bool(abs(nx1 - right_m) <= 1.0),
                "num_vert_ok": bool(num_vert_ok),
            }
            results[num] = {
                "page": pi + 1,
                "fx0_tw": round(fx0_tw), "fx1_tw": round(fx1_tw), "w_tw": round(w_tw),
                "num_w_tw": round((nx1 - nx0) / k_scale), "cx_tw": round((fx0_tw + fx1_tw) / 2.0),
                "nx0_tw": round(nx0_tw), "nx1_tw": round(nx1_tw), "gap_tw": round(gap_tw),
                "fy0": round(fy0, 1), "fy1": round(fy1, 1), "ny0": round(ny0, 1), "ny1": round(ny1, 1),
                "n_lines": len(vlines), "max_line_w_tw": max(lw_list) if lw_list else 0,
                "line_ws": lw_list, "checks": checks,
            }

    out = {
        "left_m": left_m, "right_m": right_m, "k": k_scale, "pages": len(pages),
        "formulas": results,
    }
    if out_json is not None:
        atomic_write_json(out_json, out)
    return out
