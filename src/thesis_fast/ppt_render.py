#!/usr/bin/env python3
"""Incremental PPTX page preview renderer with PDF/page/contact-sheet caching.

This module is for PPT preview only; it must not be used for Word validation.
"""

from __future__ import annotations

import fcntl
import filecmp
import hashlib
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfReader

STATE_VERSION = 1
CONTACT_COLS = 3
CONTACT_CELL_WIDTH = 700
CONTACT_LABEL_HEIGHT = 28
CONTACT_PAD = 8
CONTACT_QUALITY = 90
_TAIL_CHARS = 1000
_TRAILING_NUM_RE = re.compile(r"(\d+)\.png$", re.IGNORECASE)


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _atomic_write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")) + "\n"
    descriptor, temporary = tempfile.mkstemp(prefix=f".{path.name}.", dir=path.parent)
    try:
        with os.fdopen(descriptor, "w", encoding="utf-8") as stream:
            stream.write(payload)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    except BaseException:
        try:
            os.unlink(temporary)
        except FileNotFoundError:
            pass
        raise


def _load_state(state_path: Path) -> dict[str, Any]:
    try:
        data = json.loads(state_path.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("pdfs"), dict):
            return data
    except (OSError, ValueError):
        pass
    return {"version": STATE_VERSION, "pdfs": {}}


def _error_tail(proc: subprocess.CompletedProcess[str], label: str) -> str:
    combined = f"{proc.stderr or ''}\n{proc.stdout or ''}".strip()
    return f"{label} failed (exit={proc.returncode}): {combined[-_TAIL_CHARS:]}"


def _contiguous_ranges(page_numbers: list[int]) -> list[tuple[int, int]]:
    if not page_numbers:
        return []
    ordered = sorted(set(page_numbers))
    ranges = [[ordered[0], ordered[0]]]
    for page in ordered[1:]:
        if page == ranges[-1][1] + 1:
            ranges[-1][1] = page
        else:
            ranges.append([page, page])
    return [(start, end) for start, end in ranges]


def _lookup_pages(
    pages: dict[str, list[int]] | None, source_arg: str | Path, source: Path
) -> tuple[bool, list[int] | None]:
    """Return (explicitly_given, page_list_or_None_for_all)."""
    if pages is None:
        return False, None
    candidates = [str(source_arg), str(source), str(source.resolve()), source.name]
    for key in candidates:
        if key in pages:
            value = pages[key]
            if value is None:
                return False, None
            return True, list(value)
    return False, None


def _render_range(
    pdftoppm: str,
    pdf_path: Path,
    start: int,
    end: int,
    dpi: int,
    targets: dict[int, Path],
    tmp_root: Path,
) -> int:
    work = Path(tempfile.mkdtemp(prefix="range-", dir=tmp_root))
    try:
        prefix = work / "page"
        cmd = [
            pdftoppm,
            "-png",
            "-r",
            str(dpi),
            "-f",
            str(start),
            "-l",
            str(end),
            str(pdf_path),
            str(prefix),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, errors="replace")
        if proc.returncode != 0:
            raise RuntimeError(_error_tail(proc, "pdftoppm"))

        generated: list[tuple[int, Path]] = []
        for candidate in work.glob("*.png"):
            match = _TRAILING_NUM_RE.search(candidate.name)
            if match:
                generated.append((int(match.group(1)), candidate))
        generated.sort(key=lambda item: item[0])
        expected_count = end - start + 1
        if len(generated) != expected_count:
            raise RuntimeError(
                f"pdftoppm produced {len(generated)} PNGs for pages {start}..{end}, expected {expected_count}"
            )
        page_labels = sorted(targets.keys())
        for (_, produced), page_num in zip(generated, page_labels):
            target = targets[page_num]
            with Image.open(produced) as image:
                image.verify()
            target.parent.mkdir(parents=True, exist_ok=True)
            os.replace(produced, target)
        return len(page_labels)
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _build_contact_sheet(image_paths: list[str], sheet_path: Path) -> None:
    sheet_path.parent.mkdir(parents=True, exist_ok=True)
    if not image_paths:
        # Minimal valid white JPEG even for an empty selection.
        canvas = Image.new("RGB", (CONTACT_CELL_WIDTH, CONTACT_LABEL_HEIGHT + 2 * CONTACT_PAD), "white")
        canvas.save(sheet_path, format="JPEG", quality=CONTACT_QUALITY)
        return

    cols = CONTACT_COLS
    cell_w = min(CONTACT_CELL_WIDTH, 2100 // cols)
    inner_w = cell_w - 2 * CONTACT_PAD
    font_path = Path("/System/Library/Fonts/Supplemental/Songti.ttc")
    font = ImageFont.truetype(str(font_path), 18) if font_path.is_file() else ImageFont.load_default()
    entries: list[tuple[str, int, Image.Image]] = []
    try:
        for path_str in image_paths:
            path = Path(path_str)
            with Image.open(path) as src:
                img = src.convert("RGB")
            scale = min(1.0, inner_w / img.width)
            new_size = (max(1, round(img.width * scale)), max(1, round(img.height * scale)))
            if new_size != img.size:
                img = img.resize(new_size, Image.Resampling.LANCZOS)
            entries.append((path.stem[-28:], img.height + CONTACT_LABEL_HEIGHT + 2 * CONTACT_PAD, img))

        rows = (len(entries) + cols - 1) // cols
        row_heights = [
            max(entries[r * cols + c][1] for c in range(cols) if r * cols + c < len(entries))
            for r in range(rows)
        ]
        canvas = Image.new("RGB", (cols * cell_w, sum(row_heights)), "white")
        draw = ImageDraw.Draw(canvas)
        y = 0
        for r in range(rows):
            row_h = row_heights[r]
            for c in range(cols):
                idx = r * cols + c
                if idx >= len(entries):
                    break
                label, _, img = entries[idx]
                x = c * cell_w
                draw.text((x + CONTACT_PAD, y + 2), label, fill=(0, 0, 0), font=font)
                canvas.paste(img, (x + (cell_w - img.width) // 2, y + CONTACT_LABEL_HEIGHT))
            y += row_h

        descriptor, temporary = tempfile.mkstemp(
            prefix=f".{sheet_path.stem}.", suffix=".jpg", dir=sheet_path.parent
        )
        os.close(descriptor)
        try:
            canvas.save(temporary, format="JPEG", quality=CONTACT_QUALITY)
            os.replace(temporary, sheet_path)
        finally:
            if os.path.exists(temporary):
                os.unlink(temporary)
    finally:
        for _, _, img in entries:
            img.close()


@contextmanager
def _locked(lock_path: Path):
    lock_path.parent.mkdir(parents=True, exist_ok=True)
    with lock_path.open("a+") as stream:
        fcntl.flock(stream.fileno(), fcntl.LOCK_EX)
        try:
            yield
        finally:
            fcntl.flock(stream.fileno(), fcntl.LOCK_UN)


def _render_presentations_unlocked(
    inputs: list[str | Path],
    output_dir: str | Path,
    cache_dir: str | Path,
    pages: dict[str, list[int]] | None = None,
    dpi: int = 150,
    workers: int = 4,
    soffice: str = "soffice",
    pdftoppm: str = "pdftoppm",
    contact_sheet: str | Path | None = None,
) -> dict:
    started = time.perf_counter()
    output_dir_path = Path(output_dir)
    cache_dir_path = Path(cache_dir)
    pdf_dir = cache_dir_path / "pdf"
    incoming_dir = cache_dir_path / "incoming"
    tmp_root = cache_dir_path / "tmp"
    state_path = cache_dir_path / "state.json"
    for directory in (output_dir_path, pdf_dir, incoming_dir, tmp_root):
        directory.mkdir(parents=True, exist_ok=True)

    state = _load_state(state_path)
    pdf_entries: dict[str, dict[str, Any]] = state.setdefault("pdfs", {})

    docs: list[dict[str, Any]] = []
    seen_sha_order: list[str] = []
    for item in inputs:
        source = Path(item).expanduser().resolve()
        if not source.is_file():
            raise FileNotFoundError(f"Input PPTX not found: {item}")
        sha = _sha256_file(source)
        explicit, page_list = _lookup_pages(pages, item, source)
        if explicit and page_list == []:
            continue  # Explicitly skipped: neither convert nor render.
        requested: list[int] | None
        if page_list is None:
            requested = None  # All pages, resolved once page_count is known.
        else:
            requested = sorted(set(int(p) for p in page_list))
        if sha not in seen_sha_order:
            seen_sha_order.append(sha)
        docs.append(
            {
                "source": source,
                "stem": source.stem,
                "sha": sha,
                "pages": requested,
            }
        )

    def pdf_entry_for(sha: str) -> tuple[Path | None, int | None]:
        entry = pdf_entries.get(sha) or {}
        candidate = Path(entry["pdf_path"]) if entry.get("pdf_path") else pdf_dir / f"{sha}.pdf"
        page_count = entry.get("page_count")
        valid_count = page_count if isinstance(page_count, int) and page_count >= 1 else None
        if candidate.is_file() and candidate.stat().st_size > 0:
            return candidate, valid_count
        fallback = pdf_dir / f"{sha}.pdf"
        if fallback.is_file() and fallback.stat().st_size > 0:
            return fallback, valid_count
        return None, valid_count

    # Validate early when page_count is already known, and fill missing page_count
    # from an existing known PDF before deciding which inputs need soffice.
    for doc in docs:
        sha = doc["sha"]
        pdf_path, page_count = pdf_entry_for(sha)
        if pdf_path is not None and page_count is None:
            try:
                page_count = len(PdfReader(str(pdf_path)).pages)
            except Exception:
                pdf_path = None  # Corrupt PDF: force re-conversion.
        if pdf_path is not None and page_count is not None:
            pdf_entries[sha] = {"page_count": page_count, "pdf_path": str(pdf_path)}
            if doc["pages"] is None:
                doc["pages"] = list(range(1, page_count + 1))
            bad = [p for p in doc["pages"] if p < 1 or p > page_count]
            if bad:
                raise ValueError(f"Pages {bad} out of range 1..{page_count} for {doc['source']}")
        else:
            pdf_entries.setdefault(sha, {})["pdf_path"] = str(pdf_dir / f"{sha}.pdf")

    to_convert: dict[str, Path] = {}
    for doc in docs:
        sha = doc["sha"]
        if sha in to_convert:
            continue
        entry = pdf_entries.get(sha) or {}
        pdf_path = Path(entry["pdf_path"]) if entry.get("pdf_path") else pdf_dir / f"{sha}.pdf"
        page_count = entry.get("page_count")
        has_pdf = pdf_path.is_file() and pdf_path.stat().st_size > 0
        has_count = isinstance(page_count, int) and page_count >= 1
        if not (has_pdf and has_count):
            to_convert[sha] = doc["source"]

    soffice_runs = 0
    if to_convert:
        incoming_paths: list[str] = []
        for sha, source in to_convert.items():
            incoming = incoming_dir / f"{sha}.pptx"
            if incoming.exists():
                incoming.unlink()
            try:
                os.link(source, incoming)
            except OSError:
                shutil.copy2(source, incoming)
            incoming_paths.append(str(incoming))
            expected_pdf = pdf_dir / f"{sha}.pdf"
            if expected_pdf.exists():
                expected_pdf.unlink()
            pdf_entries[sha] = {"pdf_path": str(expected_pdf)}

        cmd = [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(pdf_dir), *incoming_paths]
        proc = subprocess.run(cmd, capture_output=True, text=True, errors="replace")
        soffice_runs = 1
        if proc.returncode != 0:
            raise RuntimeError(_error_tail(proc, "soffice"))

        for sha in to_convert:
            pdf_path = pdf_dir / f"{sha}.pdf"
            if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
                raise RuntimeError(
                    f"soffice exited 0 but PDF missing: {str(pdf_path)[-_TAIL_CHARS:]}"
                )
            try:
                page_count = len(PdfReader(str(pdf_path)).pages)
            except Exception as exc:
                raise RuntimeError(f"Cannot read converted PDF {pdf_path}: {exc}") from exc
            pdf_entries[sha] = {"page_count": page_count, "pdf_path": str(pdf_path)}
        _atomic_write_json(state_path, state)

    # Resolve all-pages requests and validate ranges against final page_count.
    active_shas: set[str] = set()
    for doc in docs:
        sha = doc["sha"]
        active_shas.add(sha)
        entry = pdf_entries.get(sha) or {}
        page_count = entry.get("page_count")
        if not isinstance(page_count, int) or page_count < 1:
            raise RuntimeError(f"Missing page_count for {doc['source']}")
        if doc["pages"] is None:
            doc["pages"] = list(range(1, page_count + 1))
        bad = [p for p in doc["pages"] if p < 1 or p > page_count]
        if bad:
            raise ValueError(f"Pages {bad} out of range 1..{page_count} for {doc['source']}")
        doc["page_dir"] = cache_dir_path / "pages" / sha / f"dpi-{dpi}"

    pages_cached = 0
    missing_by_sha: dict[str, set[int]] = {sha: set() for sha in active_shas}
    for doc in docs:
        for page in doc["pages"]:
            target = doc["page_dir"] / f"page-{page:04d}.png"
            if target.is_file() and target.stat().st_size > 0:
                pages_cached += 1
            else:
                missing_by_sha[doc["sha"]].add(page)

    tasks: list[tuple[Path, int, int, dict[int, Path]]] = []
    for sha in seen_sha_order:
        missing = sorted(missing_by_sha.get(sha, ()))
        if not missing:
            continue
        pdf_path = Path(pdf_entries[sha]["pdf_path"])
        page_dir = cache_dir_path / "pages" / sha / f"dpi-{dpi}"
        for start, end in _contiguous_ranges(missing):
            targets = {p: page_dir / f"page-{p:04d}.png" for p in range(start, end + 1)}
            tasks.append((pdf_path, start, end, targets))

    pages_rendered = 0
    if tasks:
        with ThreadPoolExecutor(max_workers=max(1, int(workers))) as executor:
            futures = [
                executor.submit(_render_range, pdftoppm, pdf, s, e, dpi, targets, tmp_root)
                for pdf, s, e, targets in tasks
            ]
            for future in futures:
                pages_rendered += future.result()
        _atomic_write_json(state_path, state)

    output_files: list[str] = []
    for doc in docs:
        sha = doc["sha"]
        for page in doc["pages"]:
            cached_png = doc["page_dir"] / f"page-{page:04d}.png"
            out_png = output_dir_path / f"{doc['stem']}__{sha[:8]}__p{page:04d}.png"
            if not (out_png.is_file() and filecmp.cmp(cached_png, out_png, shallow=False)):
                shutil.copy2(cached_png, out_png)
            output_files.append(str(out_png.resolve()))

    sheet_out: str | None = None
    if contact_sheet is not None:
        sheet_path = Path(contact_sheet)
        if not sheet_path.is_absolute():
            sheet_path = (Path.cwd() / sheet_path).resolve()
        else:
            sheet_path = sheet_path.resolve()
        sidecar = sheet_path.with_name(sheet_path.name + ".cache.json")
        with _locked(sheet_path.with_name(f".{sheet_path.name}.lock")):
            params = {
                "cols": CONTACT_COLS, "cell_width": CONTACT_CELL_WIDTH,
                "label_height": CONTACT_LABEL_HEIGHT, "pad": CONTACT_PAD,
                "quality": CONTACT_QUALITY, "label_version": 2,
            }
            image_hashes = [_sha256_file(Path(p)) for p in output_files]
            key_material = json.dumps(
                {"images": image_hashes, "params": params}, sort_keys=True, separators=(",", ":")
            )
            cache_key = hashlib.sha256(key_material.encode("utf-8")).hexdigest()
            hit = False
            if sheet_path.is_file() and sheet_path.stat().st_size > 0:
                try:
                    sidecar_data = json.loads(sidecar.read_text(encoding="utf-8"))
                    hit = (
                        sidecar_data.get("key") == cache_key
                        and bool(sidecar_data.get("output_sha256"))
                        and _sha256_file(sheet_path) == sidecar_data.get("output_sha256")
                    )
                except (OSError, ValueError):
                    hit = False
            if not hit:
                _build_contact_sheet(output_files, sheet_path)
                _atomic_write_json(sidecar, {"key": cache_key, "output_sha256": _sha256_file(sheet_path)})
            sheet_out = str(sheet_path)

    # Persist any remaining state updates (e.g. PDF path bookkeeping).
    _atomic_write_json(state_path, state)

    elapsed_ms = int(round((time.perf_counter() - started) * 1000))
    return {
        "status": "PASS",
        "documents": len(inputs),
        "requested_pages": sum(len(doc["pages"]) for doc in docs),
        "soffice_runs": soffice_runs,
        "pages_rendered": pages_rendered,
        "pages_cached": pages_cached,
        "output_files": output_files,
        "contact_sheet": sheet_out,
        "elapsed_ms": elapsed_ms,
    }


def render_presentations(
    inputs: list[str | Path],
    output_dir: str | Path,
    cache_dir: str | Path,
    pages: dict[str, list[int]] | None = None,
    dpi: int = 150,
    workers: int = 4,
    soffice: str = "soffice",
    pdftoppm: str = "pdftoppm",
    contact_sheet: str | Path | None = None,
) -> dict:
    cache_path = Path(cache_dir)
    cache_path.mkdir(parents=True, exist_ok=True)
    with _locked(cache_path / "render.lock"):
        return _render_presentations_unlocked(
            inputs, output_dir, cache_dir, pages=pages, dpi=dpi, workers=workers,
            soffice=soffice, pdftoppm=pdftoppm, contact_sheet=contact_sheet,
        )
