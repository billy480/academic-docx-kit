#!/usr/bin/env python3
"""academic-docx-kit unified CLI.

Design goals:
- Every command prints ONE compact summary line (details go to --report JSON on disk).
- Never mutates input files in place; caller specifies --input and --output.
- Lazy imports per subcommand so startup stays <50ms for lightweight commands.
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import time
from pathlib import Path

from . import __version__

SRC_DIR = Path(__file__).resolve().parents[1]
TF_DIR = SRC_DIR / "thesis_fast"


def _load_json_arg(value: str | None):
    if not value:
        return None
    p = Path(value)
    if p.exists() and p.is_file():
        return json.loads(p.read_text(encoding="utf-8"))
    return json.loads(value)


def _summary_printer(name):
    from .common import compact_stdout
    return lambda **kw: compact_stdout("PASS" if kw.pop("ok", True) else "FAIL", cmd=name, **kw)


def _cmd_verify(args):
    from .verify_ooxml import verify_docx
    t0 = time.perf_counter()
    r = verify_docx(args.input, baseline=args.baseline, expect_math_unchanged=args.expect_math_unchanged)
    dt = round((time.perf_counter() - t0) * 1000, 1)
    r["elapsed_ms"] = dt
    if args.report:
        from .common import atomic_write_json
        atomic_write_json(args.report, r)
    _summary_printer("verify")(ok=r["ok"], xsd_new=r["xsd_new"], sem_new=r["sem_new"],
                              math_equal=r.get("math_equal", "n/a"), ms=dt,
                              sample=(r["xsd_sample"] or r["sem_sample"])[:1], report=args.report or "")
    return 0 if r["ok"] else 1


def _cmd_inspect(args):
    from lxml import etree
    from .common import W, M, W14, wt_text, atomic_write_json
    t0 = time.perf_counter()
    import zipfile
    with zipfile.ZipFile(str(Path(args.input).resolve())) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    body = root.find(W + "body")
    matches = []
    for p in body.iter(W + "p"):
        txt = wt_text(p).strip()
        if not txt:
            continue
        pid = p.get(W14 + "paraId", "")
        ok = False
        if args.para_id and pid in args.para_id:
            ok = True
        if args.contains and any(c in txt for c in args.contains):
            ok = True
        if args.regex:
            import re
            if re.search(args.regex, txt):
                ok = True
        if ok:
            in_math = len(list(p.iter(M + "oMath"))) > 0
            item = {"para_id": pid, "in_math": in_math, "text": txt[: args.snippet_chars]}
            matches.append(item)
    # budget cap
    out = []
    used = 0
    for m in matches:
        cost = len(json.dumps(m, ensure_ascii=False))
        if used + cost > args.max_chars and out:
            break
        out.append(m)
        used += cost
    res = {"status": "PASS" if len(out) == len(matches) else "TRUNCATED",
           "total_matches": len(matches), "returned": len(out), "matches": out}
    if args.report:
        atomic_write_json(args.report, res)
    print(json.dumps({"status": res["status"], "total": len(matches), "returned": len(out),
                      "ms": round((time.perf_counter() - t0) * 1000, 1), "report": args.report or "",
                      "items": out if not args.summary_only else "omitted"}, ensure_ascii=False, separators=(",", ":")))
    return 0


def _run_tf_cli(subcmd: str, rest: list[str]) -> int:
    """Delegate to battle-tested thesis_fast CLI with isolated sys.path for its flat imports."""
    code = (
        "import sys; sys.path.insert(0, %r); sys.path.insert(1, %r);"
        "from cli import main; sys.argv = ['thesis_fast'] + %r; main()"
    )
    sub_args = [subcmd] + rest
    # 默认只输出紧凑摘要（若用户显式传 --print-json 则尊重）
    env = dict(os.environ)
    env.pop("PYTHONPATH", None)
    proc = subprocess.run([sys.executable, "-c", code % (str(TF_DIR), str(SRC_DIR), sub_args)], env=env)
    return proc.returncode


def _tf_callable(subcmd: str):
    def _run(args):
        rest = list(getattr(args, "rest", []) or [])
        return _run_tf_cli(subcmd, rest)
    return _run


def _cmd_formula(args):
    from .formula_pipeline import run_formula_pipeline
    spec = _load_json_arg(args.spec) or {}
    r = run_formula_pipeline(args.input, args.output, spec=spec, work_dir=args.work_dir, max_iter=args.max_iter)
    _summary_printer("formula")(**{k: r[k] for k in ("ok", "iterations", "formulas", "left_align", "max_nx1_err_tw", "max_mlw", "min_gap", "elapsed_s") if k in r},
                                 **({} if r["ok"] else {"error": r.get("error", "")[:120]}))
    return 0 if r.get("ok") else 1


def _cmd_formula_build(args):
    from .formula_docx import build_formula_docx
    spec = _load_json_arg(args.spec) or {}
    r = build_formula_docx(args.input, args.output, spec=spec, work_dir=args.work_dir)
    _summary_printer("formula-build")(ok=r.get("ok", True), formulas=r.get("formula_count"), left_align=r.get("left_align_count"), audit=r.get("audit_path", ""))
    return 0 if r.get("ok", True) else 1


def _cmd_tables(args):
    from .tables_docx import format_tables
    spec = _load_json_arg(args.spec) or {}
    r = format_tables(args.input, args.output, spec=spec)
    _summary_printer("tables")(ok=r.get("ok", False), tables=r.get("tables"), overflow=r.get("overflow_risk_count"))
    return 0 if r.get("ok") else 1


def _cmd_split_table(args):
    from .split_table_docx import split_tables
    spec = _load_json_arg(args.spec) or {}
    r = split_tables(args.input, args.output, spec=spec)
    _summary_printer("split-table")(ok=r.get("ok", False), splits=r.get("splits_done"), created=r.get("created_tables"),
                                    renum_caps=r.get("renumbered_captions"), renum_refs=r.get("renumbered_refs"),
                                    f9_notice=r.get("ref_fields_notice"))
    return 0 if r.get("ok") else 1


def _cmd_text(args):
    from .text_docx import run_text_manifest
    manifest = _load_json_arg(args.manifest)
    if not isinstance(manifest, dict):
        raise SystemExit("text requires --manifest <json-file-or-inline-json>")
    r = run_text_manifest(args.input, args.output, manifest=manifest, report_path=args.report, work_dir=args.work_dir)
    _summary_printer("text")(ok=r.get("ok", False), ops=r.get("ops"), cached=r.get("cached", False), ms=r.get("elapsed_ms", ""))
    return 0 if r.get("ok") else 1


def _cmd_style_distill(args):
    from .style_gate import distill_style
    refs = args.reference
    spec = _load_json_arg(args.spec) or {}
    r = distill_style(refs, args.output, spec=spec)
    _summary_printer("style-distill")(ok=r.get("ok", False), paras=r.get("paras"), mean_sent=r.get("mean_sent_len"),
                                      p90_sent=r.get("p90_sent_len"), vocab=r.get("allowed_tokens"), profile=args.output)
    return 0 if r.get("ok") else 1


def _cmd_style_check(args):
    from .style_gate import check_style
    spec = _load_json_arg(args.spec) or {}
    r = check_style(args.input, profile_path=args.profile, spec=spec, report_path=args.report)
    ok = bool(r.get("pass"))
    _summary_printer("style-check")(ok=ok, paras=r.get("paras"), mean_sent=r.get("mean_sent_len"),
                                    hard=r.get("hard_violations"), warn=r.get("warnings"), report=args.report or "")
    return 0 if ok else 1


def _cmd_caps(args):
    from .capabilities import get_caps
    from .common import atomic_write_json
    res = get_caps(args.name, full=args.full)
    if args.report:
        atomic_write_json(args.report, res)
    import sys as _sys
    _sys.stdout.write(json.dumps(res, ensure_ascii=False, separators=(",", ":")) + "\n")
    return 0 if res.get("ok", True) else 1


def _cmd_layout(args):
    from .layout_docx import run_layout
    spec = _load_json_arg(args.spec) or {}
    r = run_layout(args.input, args.output, spec=spec, report_path=args.report)
    _summary_printer("layout")(**r, report=args.report or "")
    return 0 if r.get("ok") else 1


def _cmd_citations(args):
    from .cite_docx import run_cite_manifest
    m = _load_json_arg(args.manifest)
    if not isinstance(m, dict):
        raise ValueError("citations 需要 --manifest JSON 文件或内联 JSON")
    r = run_cite_manifest(args.input, args.output, manifest=m, report_path=args.report)
    _summary_printer("citations")(**r, report=args.report or "")
    return 0 if r.get("ok") else 1


def _cmd_refs_check(args):
    from .cite_docx import check_references
    from .common import atomic_write_json
    r = check_references(args.input, heading=args.heading, end_regex=args.end_regex, expected_count=args.expected_count)
    if args.report:
        atomic_write_json(args.report, r)
    _summary_printer("refs-check")(ok=r.get("ok", False), count=r.get("count"), seq_ok=r.get("seq_ok"),
                                   dups=r.get("duplicate_count"), fmt_err=r.get("format_error_count"),
                                   report=args.report or "")
    return 0 if r.get("ok") else 1


def _cmd_achievements(args):
    from .cite_docx import format_achievements
    spec = _load_json_arg(args.spec)
    if not isinstance(spec, dict):
        raise ValueError("achievements 需要 --spec JSON 文件或内联 JSON")
    r = format_achievements(args.input, args.output, spec=spec, report_path=args.report)
    _summary_printer("achievements")(**r, report=args.report or "")
    return 0 if r.get("ok") else 1


def build_parser():
    p = argparse.ArgumentParser(prog="adk", description="academic-docx-kit: Word/OMML 公式、三线表、图表中文化、文本事务与风格准出工具箱")
    p.add_argument("--version", action="version", version=f"academic-docx-kit {__version__}")
    sub = p.add_subparsers(dest="cmd", required=True)

    cp = sub.add_parser("caps", help="能力目录渐进式查询（紧凑 JSON）")
    cp.add_argument("--name")
    cp.add_argument("--full", action="store_true")
    cp.add_argument("--report")
    cp.set_defaults(func=_cmd_caps)

    lo = sub.add_parser("layout", help="题注纯黑/单倍行距/邻主体0磅/图片段后0磅/安全白边裁剪")
    lo.add_argument("-i", "--input", required=True)
    lo.add_argument("-o", "--output", required=True)
    lo.add_argument("--spec")
    lo.add_argument("--report")
    lo.set_defaults(func=_cmd_layout)

    ci = sub.add_parser("citations", help="跨 run 安全文本替换与上标引文插入（公式守恒）")
    ci.add_argument("-i", "--input", required=True)
    ci.add_argument("-o", "--output", required=True)
    ci.add_argument("--manifest", required=True)
    ci.add_argument("--report")
    ci.set_defaults(func=_cmd_citations)

    rc = sub.add_parser("refs-check", help="GB/T 7714 参考文献编号连续性/类型/年份/查重准出")
    rc.add_argument("-i", "--input", required=True)
    rc.add_argument("--heading", default="参考文献")
    rc.add_argument("--end-regex", default=r"^\s*(致\s*谢|攻读|附录|结束语|作者简介)")
    rc.add_argument("--expected-count", type=int, default=None)
    rc.add_argument("--report")
    rc.set_defaults(func=_cmd_refs_check)

    ac = sub.add_parser("achievements", help="攻读学位成果页结构化排版（本人加粗/全名/标签括号）")
    ac.add_argument("-i", "--input", required=True)
    ac.add_argument("-o", "--output", required=True)
    ac.add_argument("--spec", required=True)
    ac.add_argument("--report")
    ac.set_defaults(func=_cmd_achievements)

    v = sub.add_parser("verify", help="自包含 MCE+ISO XSD 与语义守恒校验")
    v.add_argument("-i", "--input", required=True)
    v.add_argument("--baseline")
    v.add_argument("--expect-math-unchanged", action="store_true")
    v.add_argument("--report")
    v.set_defaults(func=_cmd_verify)

    ins = sub.add_parser("inspect", help="按 para_id/子串/正则查找段落，受 token 预算约束返回")
    ins.add_argument("-i", "--input", required=True)
    ins.add_argument("--para-id", action="append")
    ins.add_argument("--contains", action="append")
    ins.add_argument("--regex")
    ins.add_argument("--max-chars", type=int, default=3000)
    ins.add_argument("--snippet-chars", type=int, default=160)
    ins.add_argument("--summary-only", action="store_true")
    ins.add_argument("--report")
    ins.set_defaults(func=_cmd_inspect)

    f = sub.add_parser("formula", help="公式排版+右编号+断行+左对齐严格准出闭环（命令行转 PDF 实测）")
    f.add_argument("-i", "--input", required=True)
    f.add_argument("-o", "--output", required=True)
    f.add_argument("--spec", help="JSON 文件路径或内联 JSON")
    f.add_argument("--work-dir")
    f.add_argument("--max-iter", type=int, default=6)
    f.set_defaults(func=_cmd_formula)

    fb = sub.add_parser("formula-build", help="只做一次公式排版构建（不跑 PDF 闭环）")
    fb.add_argument("-i", "--input", required=True)
    fb.add_argument("-o", "--output", required=True)
    fb.add_argument("--spec")
    fb.add_argument("--work-dir")
    fb.set_defaults(func=_cmd_formula_build)

    t = sub.add_parser("tables", help="三线表规范化、表宽自适应与单元格单行 noWrap")
    t.add_argument("-i", "--input", required=True)
    t.add_argument("-o", "--output", required=True)
    t.add_argument("--spec")
    t.set_defaults(func=_cmd_tables)

    st = sub.add_parser("split-table", help="按列值/行区间拆表并同步后续表号与正文引用")
    st.add_argument("-i", "--input", required=True)
    st.add_argument("-o", "--output", required=True)
    st.add_argument("--spec")
    st.set_defaults(func=_cmd_split_table)

    tx = sub.add_parser("text", help="正文/题注/表头/图片批量事务（缓存+防篡改+数学守恒）")
    tx.add_argument("-i", "--input", required=True)
    tx.add_argument("-o", "--output", required=True)
    tx.add_argument("--manifest", required=True)
    tx.add_argument("--report")
    tx.add_argument("--work-dir")
    tx.set_defaults(func=_cmd_text)

    sd = sub.add_parser("style-distill", help="蒸馏参考论文写作 DNA 画像")
    sd.add_argument("-r", "--reference", action="append", required=True, help="参考 docx/txt/md，可多次传入")
    sd.add_argument("-o", "--output", required=True, help="profile JSON 输出路径")
    sd.add_argument("--spec")
    sd.set_defaults(func=_cmd_style_distill)

    sc = sub.add_parser("style-check", help="按画像与去代码化规则检查文风准出")
    sc.add_argument("-i", "--input", required=True)
    sc.add_argument("--profile")
    sc.add_argument("--spec")
    sc.add_argument("--report")
    sc.set_defaults(func=_cmd_style_check)

    # thesis_fast 直通子命令（图片中文化、OCR 索引、PPT 预览）
    for name, subcmd, desc in (
        ("raster", "raster", "位图英文标签替换中文（像素护栏+缓存）"),
        ("media", "media", "图片 OCR 索引/审核记录/待审联系表"),
        ("render-ppt", "render-ppt", "PPT 页面 PDF/PNG 缓存渲染预览（非 Word 验证）"),
        ("fast-docx", "docx", "thesis_fast 原生 Drawing/媒体事务解包目录"),
        ("fast-pipeline", "pipeline", "thesis_fast 中文化+写回+审计+打包一体化"),
    ):
        sp = sub.add_parser(name, help=desc, add_help=False)
        sp.add_argument("rest", nargs=argparse.REMAINDER)
        sp.set_defaults(func=_tf_callable(subcmd))

    return p


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    parser = build_parser()
    args = parser.parse_args(argv)
    t0 = time.perf_counter()
    try:
        rc = int(args.func(args) or 0)
    except Exception as e:
        from .common import compact_stdout
        compact_stdout("ERROR", error=str(e)[:200])
        rc = 2
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
