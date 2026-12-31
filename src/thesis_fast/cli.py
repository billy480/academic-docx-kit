#!/usr/bin/env python3
"""Compact command-line entry point for reusable thesis workflows."""

from __future__ import annotations

import argparse
import json
import sys
import time
import traceback
from pathlib import Path

from common import atomic_write_json, compact_stdout


def _write_report(path: str | None, report: dict) -> None:
    if path:
        atomic_write_json(path, report)


def _inspect(args: argparse.Namespace) -> None:
    from lxml import etree
    from docx_batch import PARSER, DocumentIndex, paragraph_text

    started = time.perf_counter()
    tree = etree.parse(str(Path(args.document).resolve()), PARSER)
    index = DocumentIndex(tree.getroot())
    selected = []
    seen = set()
    for para_id in args.para_id or []:
        paragraph = index.paragraph(para_id)
        selected.append((para_id, paragraph))
        seen.add(id(paragraph))
    texts = [index.text(paragraph) for paragraph in index.paragraphs]
    for needle in args.contains or []:
        for paragraph, text in zip(index.paragraphs, texts):
            if id(paragraph) not in seen and needle in text:
                selected.append((paragraph.get("{http://schemas.microsoft.com/office/word/2010/wordml}paraId"), paragraph))
                seen.add(id(paragraph))
    matches = [
        {"para_id": para_id, "text": paragraph_text(paragraph)}
        for para_id, paragraph in selected[: args.limit]
    ]
    budgeted: list[dict[str, str]] = []
    for item in matches:
        candidate = [*budgeted, item]
        if len(json.dumps(candidate, ensure_ascii=False, separators=(",", ":"))) <= args.max_chars:
            budgeted.append(item)
        else:
            break
    report = {
        "status": "PASS", "paragraphs_indexed": len(index.paragraphs),
        "matches": len(selected), "returned": len(budgeted),
        "truncated": len(budgeted) < len(matches), "results": matches,
        "elapsed_ms": round((time.perf_counter() - started) * 1000, 3),
    }
    _write_report(args.report, report)
    if args.summary_only:
        compact_stdout("PASS", command="inspect", matches=len(selected), returned=len(budgeted), report=args.report or "none")
        return
    if len(budgeted) < len(matches):
        print(f"TRUNCATED shown={len(budgeted)} total={len(matches)} report={args.report or 'none'}", file=sys.stderr)
    print(json.dumps(budgeted, ensure_ascii=False, separators=(",", ":")))


def _media_cli(args: argparse.Namespace) -> None:
    from media_index import MediaIndex, build_contact_sheet

    index = MediaIndex(args.cache_dir)
    if args.media_action == "ingest":
        report = index.ingest(args.paths, ids=args.ids, use_ocr=not args.no_ocr)
        _write_report(args.report, report)
        if args.print_json:
            print(json.dumps(report, ensure_ascii=False, separators=(",", ":")))
        else:
            compact_stdout(
                "PASS", command="media.ingest", total=report["total"], ocr_new=report["ocr_new"],
                ocr_cached=report["ocr_cached"], ocr_errors=report["ocr_errors"],
                pending=report["pending_review"], report=args.report or "none",
            )
    elif args.media_action == "review":
        report = index.review(args.image, note=args.note, reviewed=not args.unreviewed, tags=args.tags, entry_id=args.ids)
        _write_report(args.report, report)
        compact_stdout("PASS", command="media.review", reviewed=report["reviewed"], note_chars=report["note_chars"])
    elif args.media_action == "query":
        report = index.query(
            contains=args.contains, pending_only=args.pending_only, ids=args.ids,
            include_ocr=args.include_ocr, limit=args.limit, max_chars=args.max_chars,
        )
        _write_report(args.report, report)
        if args.summary_only:
            compact_stdout("PASS", command="media.query", matched=report["matched"], returned=report["returned"], truncated=report["truncated"])
        else:
            print(json.dumps(report, ensure_ascii=False, separators=(",", ":")))
    elif args.media_action == "get":
        report = index.get(args.entry_id)
        _write_report(args.report, report)
        print(json.dumps(report, ensure_ascii=False, separators=(",", ":")))
    else:
        if args.pending:
            pending_items = index.query(pending_only=True, limit=1000000, max_chars=100000000)["items"]
            all_items = [(item["entry_id"], item["path"]) for item in pending_items]
        else:
            all_items = [(Path(path).stem, path) for path in args.paths]
        items = all_items[: args.limit] if args.limit is not None else all_items
        remaining = max(0, len(all_items) - len(items))
        report = build_contact_sheet(items, args.output)
        _write_report(args.report, {
            **report, "pending_total": len(all_items), "remaining": remaining,
            "items": [{"label": label, "path": str(path)} for label, path in items],
        })
        if remaining:
            print(f"SHEET_PARTIAL remaining={remaining} output={report['output']}", file=sys.stderr)
        compact_stdout(
            "PASS", command="media.sheet", images=report["images"], total=len(all_items), remaining=remaining,
            cached=report["cached"], output=report["output"],
        )


def _page_selection(values: list[str] | None) -> dict[str, list[int]] | None:
    if values is None:
        return None
    pages: dict[str, list[int]] = {}
    for value in values:
        key, separator, raw_pages = value.partition(":")
        if not separator:
            raise ValueError("--pages expects KEY:1,2-4")
        selected: list[int] = []
        if not raw_pages.strip():
            raise ValueError("--pages page list must not be empty")
        for part in raw_pages.split(","):
            part = part.strip()
            if not part:
                raise ValueError("--pages contains an empty page segment")
            if "-" in part:
                start, end = (int(number) for number in part.split("-", 1))
                if start < 1 or end < start:
                    raise ValueError(f"invalid page range: {part}")
                selected.extend(range(start, end + 1))
            else:
                page = int(part)
                if page < 1:
                    raise ValueError(f"invalid page number: {page}")
                selected.append(page)
        pages.setdefault(key, []).extend(selected)
    pages = {key: sorted(set(value)) for key, value in pages.items() if value}
    return pages


def _ppt_render_cli(args: argparse.Namespace) -> None:
    from ppt_render import render_presentations

    report = render_presentations(
        args.inputs, args.output_dir, args.cache_dir, pages=_page_selection(args.pages),
        dpi=args.dpi, workers=args.workers, soffice=args.soffice, pdftoppm=args.pdftoppm,
        contact_sheet=args.contact_sheet,
    )
    _write_report(args.report, report)
    if args.print_paths:
        print(json.dumps(report, ensure_ascii=False, separators=(",", ":")))
    else:
        compact_stdout(
            "PASS", command="render-ppt", docs=report["documents"], pages=report["requested_pages"],
            rendered=report["pages_rendered"], cached=report["pages_cached"], soffice=report["soffice_runs"],
            ms=report["elapsed_ms"], sheet=args.contact_sheet or "none", report=args.report or "none",
        )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Fast, guarded thesis image and DOCX tooling")
    parser.add_argument("--debug", action="store_true", help="show a full traceback on failure")
    subparsers = parser.add_subparsers(dest="command", required=True)

    raster = subparsers.add_parser("raster", help="render a raster localization manifest")
    raster.add_argument("manifest")
    raster.add_argument("--jobs", type=int, default=0, help="worker count; 0 (default) selects automatically")
    raster.add_argument("--no-cache", action="store_true")
    raster.add_argument("--report")

    docx = subparsers.add_parser("docx", help="apply a transaction to a new unpacked directory")
    docx.add_argument("manifest")
    docx.add_argument("--no-cache", action="store_true")
    docx.add_argument("--report", help="optional copy of the transaction report")

    audit = subparsers.add_parser("audit", help="independently audit a DOCX transaction")
    audit.add_argument("transaction_report")
    audit.add_argument("--report")

    pipeline = subparsers.add_parser("pipeline", help="run raster, DOCX, audit and optional pack/verify in one process")
    pipeline.add_argument("manifest")
    pipeline.add_argument("--report", help="optional path for the compact pipeline report")

    inspect = subparsers.add_parser("inspect", help="return only requested paragraphs, not the full XML")
    inspect.add_argument("document", help="path to unpacked word/document.xml")
    inspect.add_argument("--para-id", action="append")
    inspect.add_argument("--contains", action="append")
    inspect.add_argument("--limit", type=int, default=20)
    inspect.add_argument("--max-chars", type=int, default=6000)
    inspect.add_argument("--summary-only", action="store_true")
    inspect.add_argument("--report")

    media = subparsers.add_parser("media", help="content-addressed OCR, review notes and pending-only sheets")
    media_sub = media.add_subparsers(dest="media_action", required=True)

    ingest = media_sub.add_parser("ingest")
    ingest.add_argument("paths", nargs="+")
    ingest.add_argument("--id", action="append", dest="ids")
    ingest.add_argument("--no-ocr", action="store_true")
    ingest.add_argument("--print-json", action="store_true")
    ingest.add_argument("--report")

    review = media_sub.add_parser("review")
    review.add_argument("image")
    review.add_argument("--note", default="")
    review.add_argument("--unreviewed", action="store_true")
    review.add_argument("--tag", action="append", dest="tags")
    review.add_argument("--id", dest="ids")
    review.add_argument("--report")

    query = media_sub.add_parser("query")
    query.add_argument("--contains")
    query.add_argument("--pending-only", action="store_true")
    query.add_argument("--id", action="append", dest="ids")
    query.add_argument("--include-ocr", action="store_true")
    query.add_argument("--limit", type=int, default=20)
    query.add_argument("--max-chars", type=int, default=3000)
    query.add_argument("--summary-only", action="store_true")
    query.add_argument("--report")

    get = media_sub.add_parser("get")
    get.add_argument("entry_id")
    get.add_argument("--report")

    sheet = media_sub.add_parser("sheet")
    sheet.add_argument("paths", nargs="*")
    sheet.add_argument("--pending", action="store_true")
    sheet.add_argument("--limit", type=int, default=None, help="optional max items; if omitted, include all pending items")
    sheet.add_argument("--output", required=True)
    sheet.add_argument("--report")

    for media_parser in (ingest, review, query, get, sheet):
        media_parser.add_argument("--cache-dir", default=".thesis_fast_cache/media")

    render_ppt = subparsers.add_parser("render-ppt", help="cached PPT-only preview rendering (never use for Word QA)")
    render_ppt.add_argument("inputs", nargs="+")
    render_ppt.add_argument("--out-dir", dest="output_dir", required=True)
    render_ppt.add_argument("--cache-dir", default=".thesis_fast_cache/ppt")
    render_ppt.add_argument("--pages", action="append", help="KEY:1,2-4; repeat per deck/page selection")
    render_ppt.add_argument("--dpi", type=int, default=150)
    render_ppt.add_argument("--workers", type=int, default=4)
    render_ppt.add_argument("--soffice", default="soffice")
    render_ppt.add_argument("--pdftoppm", default="pdftoppm")
    render_ppt.add_argument("--contact-sheet")
    render_ppt.add_argument("--print-paths", action="store_true")
    render_ppt.add_argument("--report")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    arguments = list(sys.argv[1:] if argv is None else argv)
    if "--debug" in arguments[1:]:
        arguments.remove("--debug")
        arguments.insert(0, "--debug")
    args = parser.parse_args(arguments)
    try:
        if args.command == "raster":
            from raster import run_manifest as run_raster
            report = run_raster(args.manifest, jobs=args.jobs, use_cache=not args.no_cache)
            _write_report(args.report, report)
            compact_stdout(
                "PASS", command="raster", items=report["items"], rendered=report["rendered"],
                cached=report["cached"], ms=report["elapsed_ms"], report=args.report or "none",
            )
        elif args.command == "docx":
            from docx_batch import run_manifest as run_docx
            report = run_docx(args.manifest, use_cache=not args.no_cache)
            _write_report(args.report, report)
            compact_stdout(
                report["status"], command="docx", operations=len(report["operations"]),
                changed_parts=len(report["changed_parts"]), text_changes=report["text_change_count"],
                ms=report["elapsed_ms"], output=report["output_unpacked"],
            )
        elif args.command == "audit":
            from docx_batch import audit_from_report
            report = audit_from_report(args.transaction_report)
            _write_report(args.report, report)
            compact_stdout(
                "PASS", command="audit", changed_parts=report["changed_parts"],
                text_changes=report["text_changes"], media=report["media"], ms=report["elapsed_ms"],
            )
        elif args.command == "pipeline":
            from pipeline import run_pipeline
            report = run_pipeline(args.manifest)
            _write_report(args.report, report)
            compact_stdout(
                "PASS", command="pipeline", ms=report["elapsed_ms"],
                output=(report.get("package") or {}).get("output_docx") or report["docx"]["output_unpacked"],
                report=args.report or "none",
            )
        elif args.command == "media":
            _media_cli(args)
        elif args.command == "render-ppt":
            _ppt_render_cli(args)
        else:
            _inspect(args)
        return 0
    except Exception as error:
        if args.debug:
            traceback.print_exc()
        else:
            print(f"FAIL {type(error).__name__}: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
