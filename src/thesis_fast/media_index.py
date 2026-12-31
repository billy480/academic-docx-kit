#!/usr/bin/env python3
"""Content-addressed OCR and human-review index for local thesis images."""

from __future__ import annotations

import fcntl
import json
import os
import shutil
import subprocess
import sys
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

from common import atomic_write_json, canonical_json, sha256_file  # noqa: E402


def _build_contact_sheet_unlocked(items: list[tuple[str, str | Path]], output: str | Path) -> dict[str, Any]:
    """Build a cached JPEG sheet for a small pending-review selection."""
    from PIL import Image, ImageDraw, ImageFont

    target = Path(output).expanduser().resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    sidecar = target.with_name(f".{target.name}.media-sheet.json")
    resolved = [(label, Path(path).expanduser().resolve()) for label, path in items]
    key = hashlib_sha256(canonical_json({
        "items": [(label, str(path), sha256_file(path)) for label, path in resolved],
        "layout": "3col-1800-jpeg90-white-alpha-v2",
    }))
    if target.is_file() and sidecar.is_file():
        try:
            sidecar_data = json.loads(sidecar.read_text(encoding="utf-8"))
            if sidecar_data.get("key") == key and sha256_file(target) == sidecar_data.get("output_sha256"):
                return {"status": "PASS", "output": str(target), "images": len(resolved), "cached": True}
        except (ValueError, OSError):
            pass
    font_path = Path("/System/Library/Fonts/Supplemental/Songti.ttc")
    font = ImageFont.truetype(str(font_path), 20) if font_path.is_file() else ImageFont.load_default()
    cell_width, label_height, pad = 580, 34, 8
    columns = 3
    rendered: list[tuple[str, Image.Image]] = []
    try:
        for label, path in resolved:
            with Image.open(path) as opened:
                rgba = opened.convert("RGBA")
                background = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
                background.alpha_composite(rgba)
                image = background.convert("RGB")
            scale = min(1.0, (cell_width - 2 * pad) / max(1, image.width), 650 / max(1, image.height))
            size = (max(1, round(image.width * scale)), max(1, round(image.height * scale)))
            if size != image.size:
                image = image.resize(size, Image.Resampling.LANCZOS)
            rendered.append((label, image))
        rows = max(1, (len(rendered) + columns - 1) // columns)
        row_heights = [max([0] + [rendered[i][1].height + label_height + 2 * pad for i in range(r * columns, min(len(rendered), (r + 1) * columns))]) for r in range(rows)]
        canvas = Image.new("RGB", (columns * cell_width, max(80, sum(row_heights))), "white")
        draw = ImageDraw.Draw(canvas)
        y = 0
        for row in range(rows):
            for column in range(columns):
                index = row * columns + column
                if index >= len(rendered):
                    break
                label, image = rendered[index]
                x = column * cell_width
                draw.text((x + pad, y + 5), label[:36], fill="black", font=font)
                canvas.paste(image, (x + (cell_width - image.width) // 2, y + label_height))
            y += row_heights[row]
        temporary = target.with_name(f".{target.name}.{os.getpid()}.tmp.jpg")
        try:
            canvas.save(temporary, format="JPEG", quality=90)
            os.replace(temporary, target)
        finally:
            if temporary.exists():
                temporary.unlink()
        canvas.close()
    finally:
        for _, image in rendered:
            image.close()
    atomic_write_json(sidecar, {"key": key, "output_sha256": sha256_file(target)}, sync=False)
    return {"status": "PASS", "output": str(target), "images": len(resolved), "cached": False}


def build_contact_sheet(items: list[tuple[str, str | Path]], output: str | Path) -> dict[str, Any]:
    target = Path(output).expanduser().resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    lock_path = target.with_name(f".{target.name}.lock")
    with lock_path.open("a+") as lock_file:
        fcntl.flock(lock_file.fileno(), fcntl.LOCK_EX)
        try:
            return _build_contact_sheet_unlocked(items, output)
        finally:
            fcntl.flock(lock_file.fileno(), fcntl.LOCK_UN)


def hashlib_sha256(value: str) -> str:
    import hashlib
    return hashlib.sha256(value.encode("utf-8")).hexdigest()

OCRRunner = Callable[[list[Path]], dict[str, list[dict]]]


class _OCRUnavailable(Exception):
    pass


def _image_size(path: Path) -> tuple[int, int]:
    try:
        from PIL import Image

        with Image.open(path) as image:
            return int(image.width), int(image.height)
    except Exception:
        return 0, 0


def _clean_ocr(boxes: Any) -> list[dict[str, Any]]:
    cleaned: list[dict[str, Any]] = []
    if not isinstance(boxes, list):
        return cleaned
    for box in boxes:
        if not isinstance(box, dict):
            continue
        raw_bbox = box.get("bbox") or [0, 0, 0, 0]
        try:
            bbox = [int(round(float(value))) for value in raw_bbox][:4]
            if len(bbox) != 4:
                bbox = [0, 0, 0, 0]
        except (TypeError, ValueError):
            bbox = [0, 0, 0, 0]
        try:
            confidence = float(box.get("confidence", 0.0))
        except (TypeError, ValueError):
            confidence = 0.0
        cleaned.append(
            {
                "text": str(box.get("text", "")),
                "confidence": confidence,
                "bbox": bbox,
            }
        )
    return cleaned


class MediaIndex:
    def __init__(self, cache_dir: str | Path) -> None:
        self.cache_dir = Path(cache_dir).expanduser().resolve()
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.state_path = self.cache_dir / "state.json"
        self.lock_path = self.cache_dir / "lock"

    @contextmanager
    def _locked(self):
        with self.lock_path.open("a+") as lock_file:
            fcntl.flock(lock_file.fileno(), fcntl.LOCK_EX)
            try:
                yield
            finally:
                fcntl.flock(lock_file.fileno(), fcntl.LOCK_UN)

    def _read_state(self) -> dict[str, Any]:
        if not self.state_path.exists():
            return {"version": 1, "entries": {}, "images": {}}
        state = json.loads(self.state_path.read_text(encoding="utf-8"))
        state.setdefault("version", 1)
        state.setdefault("entries", {})
        state.setdefault("images", {})
        return state

    def _write_state(self, state: dict[str, Any]) -> None:
        atomic_write_json(self.state_path, state, sync=False)

    def _vision_binary(self) -> Path:
        if sys.platform != "darwin":
            raise _OCRUnavailable("non-darwin platform")
        swiftc = shutil.which("swiftc")
        if not swiftc:
            raise _OCRUnavailable("swiftc not found")
        source = _HERE / "vision_ocr.swift"
        binary = self.cache_dir / "bin" / "vision_ocr"
        build_lock = self.cache_dir / "bin" / "compile.lock"
        binary.parent.mkdir(parents=True, exist_ok=True)
        with build_lock.open("a+") as lock_file:
            fcntl.flock(lock_file.fileno(), fcntl.LOCK_EX)
            try:
                if binary.exists() and binary.stat().st_mtime >= source.stat().st_mtime:
                    return binary
                temp_binary = binary.with_name(f".{binary.name}.{os.getpid()}.tmp")
                try:
                    subprocess.run(
                        [swiftc, "-O", str(source), "-o", str(temp_binary)],
                        check=True,
                        capture_output=True,
                        text=True,
                        timeout=180,
                    )
                    os.replace(temp_binary, binary)
                finally:
                    if temp_binary.exists():
                        temp_binary.unlink()
            finally:
                fcntl.flock(lock_file.fileno(), fcntl.LOCK_UN)
        return binary

    def _run_builtin_ocr(
        self, sha_to_path: dict[str, Path]
    ) -> tuple[dict[str, list[dict]], dict[str, str]]:
        try:
            binary = self._vision_binary()
        except _OCRUnavailable:
            return {}, {sha: "unavailable" for sha in sha_to_path}
        except Exception as exc:
            return {}, {sha: f"error:{type(exc).__name__}" for sha in sha_to_path}

        ordered = list(sha_to_path.items())
        try:
            completed = subprocess.run(
                [str(binary), *[str(path) for _, path in ordered]],
                capture_output=True,
                text=True,
                timeout=max(180, 30 * len(ordered)),
            )
            payload = json.loads(completed.stdout)
            if not isinstance(payload, list):
                raise ValueError("vision_ocr returned non-array JSON")
        except subprocess.TimeoutExpired:
            return {}, {sha: "error:TimeoutExpired" for sha in sha_to_path}
        except Exception as exc:
            kind = type(exc).__name__
            return {}, {sha: f"error:{kind}" for sha in sha_to_path}

        by_index: dict[int, dict[str, Any]] = {}
        for item in payload:
            if isinstance(item, dict) and isinstance(item.get("index"), int):
                by_index[item["index"]] = item

        results: dict[str, list[dict]] = {}
        errors: dict[str, str] = {}
        for index, (sha, _path) in enumerate(ordered):
            item = by_index.get(index)
            if item is None:
                errors[sha] = "error:MissingResult"
            elif item.get("error"):
                errors[sha] = f"error:Vision:{str(item['error'])[:80]}"
            else:
                results[sha] = _clean_ocr(item.get("results", []))
        return results, errors

    def _run_runner(
        self, runner: OCRRunner, sha_to_path: dict[str, Path]
    ) -> tuple[dict[str, list[dict]], dict[str, str]]:
        results: dict[str, list[dict]] = {}
        errors: dict[str, str] = {}

        def run_one(sha: str, path: Path) -> None:
            try:
                single = runner([path])
                if sha in single and isinstance(single[sha], list):
                    results[sha] = _clean_ocr(single[sha])
                else:
                    errors[sha] = "error:MissingOCRResult"
            except Exception as exc:
                errors[sha] = f"error:{type(exc).__name__}"

        try:
            batch = runner([path for _, path in sha_to_path.items()])
        except Exception:
            for sha, path in sha_to_path.items():
                run_one(sha, path)
            return results, errors

        if not isinstance(batch, dict):
            for sha, path in sha_to_path.items():
                run_one(sha, path)
            return results, errors

        missing: dict[str, Path] = {}
        for sha, path in sha_to_path.items():
            if sha in batch and isinstance(batch[sha], list):
                results[sha] = _clean_ocr(batch[sha])
            else:
                missing[sha] = path
        for sha, path in missing.items():
            run_one(sha, path)
        return results, errors

    def ingest(
        self,
        paths: list[str | Path],
        ids: list[str] | None = None,
        use_ocr: bool = True,
        ocr_runner: OCRRunner | None = None,
    ) -> dict[str, Any]:
        if ids is not None and len(ids) != len(paths):
            raise ValueError("ids must have the same length as paths")

        resolved = [(str(Path(p).expanduser().resolve()), Path(p).expanduser().resolve()) for p in paths]
        sha_to_path: dict[str, Path] = {}
        hashes: list[str] = []
        for _abs_str, path in resolved:
            digest = sha256_file(path)
            hashes.append(digest)
            sha_to_path[digest] = path

        with self._locked():
            state = self._read_state()
            images = state["images"]
            to_ocr: dict[str, Path] = {}
            ocr_cached = 0
            for (abs_str, path), sha in zip(resolved, hashes):
                images.setdefault(
                    sha,
                    {
                        "sha256": sha,
                        "path": abs_str,
                        "width": 0,
                        "height": 0,
                        "ocr_status": "skipped",
                        "ocr": [],
                        "reviewed": False,
                        "note": "",
                        "tags": [],
                    },
                )
                record = images[sha]
                record["path"] = abs_str
                if record.get("width") in (None, 0) or record.get("height") in (None, 0):
                    width, height = _image_size(path)
                    record["width"] = width
                    record["height"] = height
                record.setdefault("tags", [])
                record.setdefault("note", "")
                record.setdefault("ocr", [])
                if use_ocr:
                    if record.get("ocr_status") == "ok":
                        ocr_cached += 1
                    else:
                        to_ocr[sha] = path

            # Map entry ids without relying on hash position.
            for index, ((abs_str, _path), sha) in enumerate(zip(resolved, hashes)):
                entry_id = ids[index] if ids is not None else abs_str
                state["entries"][entry_id] = sha
            self._write_state(state)

        # Run OCR outside the state lock so other readers/writers are not blocked.
        ocr_results: dict[str, list[dict]] = {}
        ocr_statuses: dict[str, str] = {}
        if use_ocr and to_ocr:
            if ocr_runner is not None:
                ocr_results, ocr_statuses = self._run_runner(ocr_runner, to_ocr)
            else:
                ocr_results, ocr_statuses = self._run_builtin_ocr(to_ocr)

        ocr_errors = 0
        with self._locked():
            state = self._read_state()
            images = state["images"]
            for sha in to_ocr:
                record = images.get(sha)
                if record is None:
                    continue
                # Last completed OCR for the same immutable content hash is equivalent and valid.
                if sha in ocr_results and sha not in ocr_statuses:
                    record["ocr"] = ocr_results[sha]
                    record["ocr_status"] = "ok"
                elif sha in ocr_statuses and ocr_statuses[sha] == "unavailable":
                    record["ocr"] = []
                    record["ocr_status"] = "unavailable"
                else:
                    record["ocr"] = []
                    record["ocr_status"] = ocr_statuses.get(sha, "error:OCRFailed")
                    ocr_errors += 1
            self._write_state(state)
            entries = state["entries"]
            pending = []
            for entry_id in sorted(entries):
                sha = entries[entry_id]
                record = images[sha]
                if not record.get("reviewed", False):
                    pending.append(
                        {
                            "entry_id": entry_id,
                            "path": record.get("path", ""),
                            "sha256": sha,
                            "ocr_status": record.get("ocr_status", "skipped"),
                            "ocr_count": len(record.get("ocr", [])),
                        }
                    )

        return {
            "status": "PASS",
            "total": len(paths),
            "ocr_new": len(to_ocr),
            "ocr_cached": ocr_cached,
            "ocr_errors": ocr_errors,
            "pending_review": len(pending),
            "pending": pending,
        }

    def review(
        self,
        image: str | Path,
        note: str = "",
        reviewed: bool = True,
        tags: list[str] | None = None,
        entry_id: str | None = None,
    ) -> dict[str, Any]:
        abs_path = str(Path(image).expanduser().resolve())
        path = Path(abs_path)
        sha = sha256_file(path)
        key = entry_id or abs_path

        with self._locked():
            state = self._read_state()
            if entry_id is None and key not in state["entries"]:
                existing = [
                    entry for entry, entry_sha in state["entries"].items()
                    if entry_sha == sha and state["images"][entry_sha].get("path") == abs_path
                ]
                if existing:
                    key = sorted(existing)[0]
            needs_ingest = sha not in state["images"] or key not in state["entries"]
        if needs_ingest:
            self.ingest([abs_path], ids=[key], use_ocr=False)

        with self._locked():
            state = self._read_state()
            record = state["images"][sha]
            record["path"] = abs_path
            record["reviewed"] = bool(reviewed)
            record["note"] = str(note)
            if tags is not None:
                record["tags"] = [str(tag) for tag in tags]
            state["entries"][key] = sha
            self._write_state(state)

        return {
            "status": "PASS",
            "sha256": sha,
            "reviewed": bool(reviewed),
            "note_chars": len(str(note)),
        }

    def query(
        self,
        contains: str | None = None,
        pending_only: bool = False,
        ids: list[str] | None = None,
        include_ocr: bool = False,
        limit: int = 50,
        max_chars: int = 6000,
    ) -> dict[str, Any]:
        needle = contains.lower() if contains is not None else None
        id_filter = set(ids) if ids is not None else None

        with self._locked():
            state = self._read_state()
            entries = state["entries"]
            images = state["images"]
            matched_items: list[dict[str, Any]] = []
            for entry_id in sorted(entries):
                if id_filter is not None and entry_id not in id_filter:
                    continue
                sha = entries[entry_id]
                record = images[sha]
                if pending_only and record.get("reviewed", False):
                    continue
                ocr = record.get("ocr", [])
                if needle is not None:
                    haystacks = [str(record.get("note", ""))]
                    haystacks.extend(str(tag) for tag in record.get("tags", []))
                    haystacks.extend(str(box.get("text", "")) for box in ocr)
                    if not any(needle in text.lower() for text in haystacks):
                        continue
                item: dict[str, Any] = {
                    "entry_id": entry_id,
                    "path": record.get("path", ""),
                    "sha256": sha[:12],
                    "reviewed": bool(record.get("reviewed", False)),
                    "note": record.get("note", ""),
                    "ocr_count": len(ocr),
                }
                if include_ocr:
                    item["ocr"] = [
                        {"text": box.get("text", ""), "bbox": box.get("bbox", [])}
                        for box in ocr
                    ]
                matched_items.append(item)

        matched = len(matched_items)
        budget = max(0, int(max_chars))
        item_cap = max(0, int(limit))
        items: list[dict[str, Any]] = []
        for candidate in matched_items[:item_cap]:
            trial = items + [candidate]
            result = {
                "items": trial,
                "matched": matched,
                "returned": len(trial),
                "truncated": len(trial) < matched,
            }
            if len(json.dumps(result, ensure_ascii=False)) <= budget:
                items.append(candidate)
            else:
                break

        result = {
            "items": items,
            "matched": matched,
            "returned": len(items),
            "truncated": len(items) < matched,
        }
        while items and len(json.dumps(result, ensure_ascii=False)) > budget + 200:
            items.pop()
            result["items"] = items
            result["returned"] = len(items)
            result["truncated"] = True
        return result

    def get(self, entry_id: str) -> dict[str, Any]:
        with self._locked():
            state = self._read_state()
            sha = state["entries"][entry_id]
            record = state["images"][sha]
            return {
                "entry_id": entry_id,
                "path": record.get("path", ""),
                "sha256": sha,
                "width": record.get("width", 0),
                "height": record.get("height", 0),
                "reviewed": bool(record.get("reviewed", False)),
                "note": record.get("note", ""),
                "tags": list(record.get("tags", [])),
                "ocr_status": record.get("ocr_status", "skipped"),
                "ocr": list(record.get("ocr", [])),
            }
