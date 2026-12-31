"""公式排版严格准出闭环：build -> verify_ooxml -> soffice PDF -> measure_pdf -> 阈值判定/自动调参。"""
from __future__ import annotations

import copy
import json
import os
import shutil
import subprocess
import tempfile
import time
import uuid
from pathlib import Path

from .common import atomic_write_json, backup_file
from .verify_ooxml import verify_docx
from .formula_docx import build_formula_docx, FormulaBuildError
from .formula_measure import measure_pdf


def _find_soffice() -> str | None:
    s = shutil.which("soffice")
    if s:
        return s
    mac = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    return mac if os.path.exists(mac) else None


def _thresholds(spec: dict, text_w: int, col_w: list[int]) -> dict:
    scale = text_w / 9070.0
    mid_right = int(spec.get("mid_right_tw", text_w - col_w[2]))
    left_col = col_w[0]
    fx0_min_normal = int(round(spec.get("fx0_min", max(540 * scale, left_col + 30))))
    fx0_min_left = int(round(spec.get("fx0_min_left", max(1000 * scale, left_col + 30))))
    return {
        "scale": scale,
        "mid_right_tw": mid_right,
        "left_col_tw": left_col,
        "nx1_tol_tw": spec.get("nx1_tol_tw", 10),
        "nx0_min": int(spec.get("nx0_min", mid_right)),
        "fx0_min_normal": fx0_min_normal,
        "fx0_min_left": fx0_min_left,
        "fx1_max": mid_right - int(round(spec.get("right_margin_tw", 180 * scale))),
        "mlw_max": int(round(spec.get("max_line_w_tw_max", 5900 * scale))),
        "min_gap_tw": int(round(spec.get("min_gap_tw", 400 * scale))),
        "require_num_vert": bool(spec.get("require_num_vert", True)),
        "l_min": int(round(3600 * scale)),
        "il_min": int(round(3800 * scale)),
        "nl_min": int(round(3200 * scale)),
    }


def _judge(formula_numbers, wrap_info, forms: dict, th: dict) -> tuple[list[dict], dict]:
    fails = []
    max_nx1_err = 0
    min_fx0 = 10 ** 9
    max_fx1 = 0
    max_mlw = 0
    min_gap = 10 ** 9
    matched_count = 0

    for num in formula_numbers:
        v = forms.get(num)
        is_la = bool(wrap_info.get(num, {}).get("left_align"))
        fx0_min = th["fx0_min_left"] if is_la else th["fx0_min_normal"]
        if not v or "fx0_tw" not in v:
            fails.append({"num": num, "reasons": ["missing_in_pdf"], "metrics": v or {}})
            continue
        matched_count += 1
        nx1_err = abs(v["nx0_tw"] + v["num_w_tw"] - th["text_width_tw"])
        max_nx1_err = max(max_nx1_err, nx1_err)
        min_fx0 = min(min_fx0, v["fx0_tw"])
        max_fx1 = max(max_fx1, v["fx1_tw"])
        max_mlw = max(max_mlw, v.get("max_line_w_tw", 0))
        min_gap = min(min_gap, v["gap_tw"])

        bad = []
        if nx1_err > th["nx1_tol_tw"]:
            bad.append(f"nx1_err={nx1_err}")
        if v["nx0_tw"] < th["nx0_min"]:
            bad.append(f"nx0={v['nx0_tw']}")
        if v["fx0_tw"] < fx0_min:
            bad.append(f"fx0={v['fx0_tw']}")
        if v["fx1_tw"] > th["fx1_max"]:
            bad.append(f"fx1={v['fx1_tw']}")
        if v.get("max_line_w_tw", 0) > th["mlw_max"]:
            bad.append(f"maxlw={v.get('max_line_w_tw')}")
        if v["gap_tw"] < th["min_gap_tw"]:
            bad.append(f"gap={v['gap_tw']}")
        if th["require_num_vert"] and not v.get("checks", {}).get("num_vert_ok", False):
            bad.append("num_vert")
        if bad:
            fails.append({
                "num": num, "reasons": bad, "page": v.get("page"),
                "metrics": {
                    "fx0": v["fx0_tw"], "fx1": v["fx1_tw"], "w": v["w_tw"],
                    "nx0": v["nx0_tw"], "mlw": v.get("max_line_w_tw"), "gap": v["gap_tw"],
                    "n_lines": v.get("n_lines"),
                },
            })

    stats = {
        "matched": matched_count,
        "expected": len(formula_numbers),
        "max_nx1_err_tw": int(max_nx1_err),
        "min_fx0": int(min_fx0) if min_fx0 < 10 ** 9 else None,
        "max_fx1": int(max_fx1),
        "max_mlw": int(max_mlw),
        "min_gap": int(min_gap) if min_gap < 10 ** 9 else None,
    }
    if len(forms) != len(formula_numbers):
        fails.append({
            "num": "__count__",
            "reasons": [f"recognized={len(forms)} expected={len(formula_numbers)}"],
        })
    return fails, stats


def _render_qa_pages(pdf_path, qa_dir: Path, formula_numbers, wrap_info, forms, scale: float, max_pages: int = 40) -> list[str]:
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm or not Path(pdf_path).exists():
        return []
    qa_dir.mkdir(parents=True, exist_ok=True)
    la_pages, other_pages = [], []
    for num in formula_numbers:
        v = forms.get(num) or {}
        pg = v.get("page")
        if not pg:
            continue
        wi = wrap_info.get(num, {})
        if wi.get("left_align"):
            la_pages.append(pg)
        elif wi.get("wrapped") or v.get("max_line_w_tw", 0) > 4500 * scale:
            other_pages.append(pg)
    pages = []
    for p in la_pages + other_pages:
        if p not in pages:
            pages.append(p)
    pages.sort()
    if len(pages) > max_pages:
        # 优先保留左对齐页，其余均匀抽样
        la_set = sorted(set(la_pages))
        rest = [p for p in pages if p not in la_set]
        budget = max(0, max_pages - len(la_set))
        sampled = la_set + (rest[:budget] if len(la_set) >= max_pages else rest[::max(1, len(rest) // max(1, budget))][:budget])
        pages = sorted(set(sampled))[:max_pages]

    out_paths = []
    for pg in pages:
        prefix = qa_dir / f"page_{pg:03d}"
        for old in qa_dir.glob(f"page_{pg:03d}-*.png"):
            old.unlink(missing_ok=True)
        try:
            subprocess.run(
                [pdftoppm, "-r", "110", "-png", "-f", str(pg), "-l", str(pg), str(pdf_path), str(prefix)],
                capture_output=True, timeout=60,
            )
        except Exception:
            continue
        found = sorted(qa_dir.glob(f"page_{pg:03d}-*.png"))
        if found:
            out_paths.append(str(found[0]))
    return out_paths


def run_formula_pipeline(input_docx, output_docx, spec: dict | None = None, work_dir=None, max_iter: int = 6) -> dict:
    t0 = time.time()
    spec = copy.deepcopy(spec) if spec else {}
    in_path = Path(input_docx)
    out_path = Path(output_docx)
    if in_path.resolve() == out_path.resolve():
        raise ValueError(f"input_docx and output_docx must differ: {in_path}")
    if not in_path.exists():
        raise FileNotFoundError(str(in_path))

    if work_dir is None:
        wd = out_path.parent / ".adk_formula_work"
    else:
        wd = Path(work_dir)
    wd.mkdir(parents=True, exist_ok=True)

    if out_path.exists() and spec.get("backup", True):
        backup_file(out_path, out_path.parent / "backups")

    soffice = _find_soffice()
    if not soffice:
        return {"ok": False, "error": "soffice_not_found", "last_fails": [{"error": "LibreOffice soffice not found"}]}

    overrides = copy.deepcopy(spec.get("overrides") or {})
    max_iter = max(1, int(max_iter))
    lo_retries_left = 2
    last_fails: list = []
    history = []

    for it in range(1, max_iter + 1):
        spec_run = dict(spec)
        spec_run["overrides"] = overrides
        cand_docx = wd / f"cand_iter{it}.docx"

        try:
            bres = build_formula_docx(in_path, cand_docx, spec_run, work_dir=wd)
        except FormulaBuildError as e:
            last_fails = [{"num": e.num, "reasons": [f"build_error: {e}"]}]
            history.append({"iter": it, "stage": "build", "error": str(e)})
            if e.num:
                cur_ov = dict(overrides.get(e.num, {}))
                # 孤立行等断行畸形：收紧该式断行阈值重试
                base_l = int(cur_ov.get("limit", 5800))
                cur_ov["limit"] = max(3600, int(base_l * 0.88))
                cur_ov["inner_limit"] = max(3800, int(cur_ov.get("inner_limit", 5400) * 0.92))
                cur_ov["nary_limit"] = max(3200, int(cur_ov.get("nary_limit", 4200) * 0.92))
                overrides[e.num] = cur_ov
                continue
            return {"ok": False, "error": f"build_error: {e}", "last_fails": last_fails}
        except Exception as e:
            return {"ok": False, "error": f"build_error: {e}", "last_fails": last_fails}

        audit = json.loads(Path(bres["audit_path"]).read_text(encoding="utf-8"))
        formula_numbers = audit["formula_numbers"]
        wrap_info = audit["wrap_info"]
        text_w = bres["text_width_tw"]
        col_w = bres["cols"]
        th = _thresholds(spec, text_w, col_w)
        th["text_width_tw"] = text_w

        # 1) 自包含 XSD + 语义 + m:t 守恒校验
        vres = verify_docx(cand_docx, baseline=in_path, expect_math_unchanged=True)
        if not (vres.get("ok") and vres.get("math_equal", False)):
            last_fails = [{"num": "__verify__", "reasons": ["ooxml_verify_failed"], "verify": vres}]
            report = {
                "ok": False, "error": "ooxml_verify_failed", "iterations": it,
                "verify": vres, "last_fails": last_fails, "history": history,
            }
            atomic_write_json(wd / "pipeline_report.json", report)
            return {"ok": False, "error": "ooxml_verify_failed", "last_fails": last_fails}

        # 2) LibreOffice headless 转 PDF
        pdf_dir = wd / f"pdf_iter{it}"
        pdf_dir.mkdir(parents=True, exist_ok=True)
        profile_dir = wd / "lo_profiles" / f"p_{it}_{uuid.uuid4().hex[:8]}"
        profile_dir.mkdir(parents=True, exist_ok=True)
        pdf_path = pdf_dir / f"{cand_docx.stem}.pdf"
        lo_err = None
        try:
            r = subprocess.run(
                [soffice, "--headless", "--norestore", "--nolockcheck",
                 f"-env:UserInstallation=file://{profile_dir}",
                 "--convert-to", "pdf", "--outdir", str(pdf_dir), str(cand_docx)],
                capture_output=True, text=True, timeout=120,
            )
            if r.returncode != 0 or not pdf_path.exists():
                lo_err = f"lo_rc={r.returncode} stderr={r.stderr[-300:]!r} stdout={r.stdout[-300:]!r}"
        except subprocess.TimeoutExpired:
            lo_err = "lo_timeout_120s"
        finally:
            shutil.rmtree(profile_dir, ignore_errors=True)

        if lo_err is not None:
            history.append({"iter": it, "stage": "lo", "error": lo_err})
            if lo_retries_left > 0:
                lo_retries_left -= 1
                continue
            return {"ok": False, "error": f"lo_convert_failed: {lo_err}", "last_fails": [{"error": lo_err}]}

        # 3) 测量与严格准出判定
        m_json_path = wd / f"measure_iter{it}.json"
        meas = measure_pdf(
            pdf_path, out_json=m_json_path, text_width_tw=text_w, mid_right_tw=th["mid_right_tw"],
            expected_numbers=formula_numbers if formula_numbers else None,
        )
        forms = meas.get("formulas", {})
        fails, stats = _judge(formula_numbers, wrap_info, forms, th)
        last_fails = fails
        history.append({
            "iter": it, "stage": "measure", "pass": len(formula_numbers) - len(fails),
            "fails_count": len(fails), "stats": stats,
        })

        if not fails and stats["matched"] == stats["expected"] and len(forms) == stats["expected"]:
            # 成功：原子替换到 output_docx，再次 verify
            out_path.parent.mkdir(parents=True, exist_ok=True)
            tmp_out = out_path.parent / f".{out_path.name}.{uuid.uuid4().hex[:8]}.tmp"
            shutil.copyfile(cand_docx, tmp_out)
            os.replace(tmp_out, out_path)
            vfinal = verify_docx(out_path, baseline=in_path, expect_math_unchanged=True)
            if not (vfinal.get("ok") and vfinal.get("math_equal", False)):
                return {"ok": False, "error": "final_verify_failed", "last_fails": [{"verify": vfinal}]}

            tune_last = {}
            for num, wi in wrap_info.items():
                item = {
                    "limit": wi["limit"], "inner_limit": wi["inner_limit"], "nary_limit": wi["nary_limit"],
                }
                if wi.get("left_align"):
                    item["pad_left"] = wi["pad_left"]
                tune_last[num] = item
            atomic_write_json(wd / "formula_tune_last.json", tune_last)

            qa_pages = []
            if spec.get("render_qa", True):
                qa_pages = _render_qa_pages(
                    pdf_path, wd / "qa_pages", formula_numbers, wrap_info, forms, th["scale"],
                )

            elapsed = round(time.time() - t0, 2)
            report = {
                "ok": True, "iterations": it, "formulas": stats["expected"],
                "matched_formulas": stats["matched"], "matching_method": "exact_number_text",
                "left_align": bres["left_align_count"], "cols": col_w, "text_width_tw": text_w,
                "thresholds": {k: v for k, v in th.items()},
                "stats": stats, "verify": vfinal, "pdf": str(pdf_path),
                "pages": meas.get("pages"), "formulas_detail": forms, "wrap_info": wrap_info,
                "tune": tune_last, "qa_pages": qa_pages, "history": history,
                "elapsed_s": elapsed, "output": str(out_path),
            }
            report_path = wd / "pipeline_report.json"
            atomic_write_json(report_path, report)
            return {
                "ok": True, "iterations": it, "formulas": stats["expected"],
                "left_align": bres["left_align_count"],
                "max_nx1_err_tw": stats["max_nx1_err_tw"],
                "min_fx0": stats["min_fx0"], "max_fx1": stats["max_fx1"],
                "max_mlw": stats["max_mlw"], "min_gap": stats["min_gap"],
                "output": str(out_path), "report": str(report_path),
                "qa_pages": qa_pages, "elapsed_s": elapsed,
            }

        # 4) 自动闭环调参
        cur_overrides_repr = json.dumps(overrides, sort_keys=True, ensure_ascii=False)
        calib_path = wd / "left_align_calib.json"
        calib_data = {}
        if calib_path.exists():
            try:
                calib_data = json.loads(calib_path.read_text(encoding="utf-8")) or {}
            except Exception:
                calib_data = {}
        calib_changed = False

        for f in fails:
            num = f["num"]
            if num not in wrap_info:
                continue
            reasons = f.get("reasons", [])
            v = forms.get(num)
            wi = wrap_info[num]
            cur_ov = dict(overrides.get(num, {}))
            cur_l = int(cur_ov.get("limit", wi["limit"]))
            cur_il = int(cur_ov.get("inner_limit", wi["inner_limit"]))
            cur_nl = int(cur_ov.get("nary_limit", wi["nary_limit"]))
            fx0_min = th["fx0_min_left"] if wi.get("left_align") else th["fx0_min_normal"]

            too_wide = any(r.startswith(("maxlw=", "fx1=", "gap=")) for r in reasons)
            too_low_fx0 = any(r.startswith("fx0=") for r in reasons)

            if too_wide and v:
                mlw = max(1, int(v.get("max_line_w_tw", th["mlw_max"])))
                s = min(0.92, (th["mlw_max"] / mlw) * 0.96) if mlw > th["mlw_max"] else 0.92
                if any(r.startswith("fx1=") for r in reasons):
                    s = min(s, 0.92)
                new_l = max(th["l_min"], min(cur_l - 40 if cur_l > th["l_min"] else cur_l, int(cur_l * s)))
                new_il = max(th["il_min"], min(cur_il - 40 if cur_il > th["il_min"] else cur_il, int(cur_il * s)))
                new_nl = max(th["nl_min"], min(cur_nl - 40 if cur_nl > th["nl_min"] else cur_nl, int(cur_nl * s)))
                cur_ov["limit"], cur_ov["inner_limit"], cur_ov["nary_limit"] = new_l, new_il, new_nl
            elif too_low_fx0 and not wi.get("left_align"):
                # 普通公式左墨迹越界通常因行过宽：适度收紧 limit
                cur_ov["limit"] = max(th["l_min"], min(cur_l - 30 if cur_l > th["l_min"] else cur_l, int(cur_l * 0.93)))
                cur_ov["inner_limit"] = max(th["il_min"], int(cur_il * 0.96))

            if too_low_fx0 and wi.get("left_align"):
                # 左缩进偏小：写实测宽度供校准，同时递增显式 pad_left 确保下一轮确定改善
                if v:
                    calib_data[num] = {"w": v.get("w_tw")}
                    calib_changed = True
                cur_pad = int(wi.get("pad_left", 0))
                need = int(fx0_min - (v.get("fx0_tw", fx0_min) if v else fx0_min)) + 60
                new_pad = min(int(col_w[1] * 0.45), cur_pad + max(120, need))
                cur_ov["pad_left"] = new_pad

            if cur_ov:
                overrides[num] = cur_ov

        if calib_changed:
            atomic_write_json(calib_path, calib_data)

        # 防卡死：若调参配置与上一轮完全一致（无新动作）则提前返回结构化失败
        new_ov_repr = json.dumps(overrides, sort_keys=True, ensure_ascii=False)
        if new_ov_repr == cur_overrides_repr and not calib_changed:
            break

    report = {
        "ok": False, "error": "not_converged", "iterations": len(history),
        "last_fails": last_fails, "history": history,
        "elapsed_s": round(time.time() - t0, 2),
    }
    atomic_write_json(wd / "pipeline_report.json", report)
    return {"ok": False, "error": "not_converged", "last_fails": last_fails}
