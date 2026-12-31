#!/usr/bin/env python3
"""Manifest-driven raster localization with strict pixel-safety gates."""

from __future__ import annotations

import hashlib
import json
import os
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any

from PIL import Image, ImageChops, ImageDraw, ImageFont

from common import TOOL_VERSION, atomic_write_json, canonical_json, file_stamp, resolve_path, sha256_file

RENDERER_VERSION = "raster-v2"
RGBA = tuple[int, int, int, int]
RECT = tuple[int, int, int, int]


def _rect(value: Any, size: tuple[int, int], name: str) -> RECT:
    if not isinstance(value, list) or len(value) != 4:
        raise ValueError(f"{name}: expected [left, top, right, bottom]")
    left, top, right, bottom = (int(number) for number in value)
    if not (0 <= left < right <= size[0] and 0 <= top < bottom <= size[1]):
        raise ValueError(f"{name}: rectangle {value} is outside image {size}")
    return left, top, right, bottom


def _color(value: Any) -> RGBA:
    if not isinstance(value, list) or len(value) not in (3, 4):
        raise ValueError("colors must be [r,g,b] or [r,g,b,a]")
    channels = [int(channel) for channel in value]
    if len(channels) == 3:
        channels.append(255)
    if any(channel < 0 or channel > 255 for channel in channels):
        raise ValueError(f"invalid color {value}")
    return tuple(channels)  # type: ignore[return-value]


_THREAD_LOCAL = threading.local()


def _font(path: str, size: int, index: int) -> ImageFont.FreeTypeFont:
    """Per-thread FreeTypeFont cache to avoid cross-thread font sharing."""
    cache: dict[tuple[str, int, int], ImageFont.FreeTypeFont] | None = getattr(_THREAD_LOCAL, "fonts", None)
    if cache is None:
        cache = {}
        _THREAD_LOCAL.fonts = cache
    key = (path, size, index)
    font = cache.get(key)
    if font is None:
        if len(cache) >= 64:
            cache.clear()
        font = ImageFont.truetype(path, size=size, index=index)
        cache[key] = font
    return font


def _difference_mask(before: Image.Image, after: Image.Image) -> Image.Image:
    channels = ImageChops.difference(before, after).split()
    mask = channels[0]
    for channel in channels[1:]:
        mask = ImageChops.lighter(mask, channel)
    return mask


def _outside_allowed(mask: Image.Image, rectangles: list[RECT]) -> bool:
    allowed = Image.new("L", mask.size, 0)
    draw = ImageDraw.Draw(allowed)
    for left, top, right, bottom in rectangles:
        draw.rectangle((left, top, right - 1, bottom - 1), fill=255)
    outside = ImageChops.multiply(mask, ImageChops.invert(allowed))
    return outside.getbbox() is not None


def _check_guard(source: Image.Image, guard: dict[str, Any], size: tuple[int, int]) -> None:
    rectangle = _rect(guard["rect"], size, "background_guard")
    expected = _color(guard.get("color", [255, 255, 255, 255]))
    tolerance = int(guard.get("tolerance", 0))
    crop = source.crop(rectangle)
    expected_image = Image.new("RGBA", crop.size, expected)
    difference = ImageChops.difference(crop, expected_image)
    if any(channel.getextrema()[1] > tolerance for channel in difference.split()):
        raise AssertionError(f"background guard failed at {list(rectangle)}")


def _cache_key(item: dict[str, Any], source_hash: str, previous_fonts: dict[str, Any] | None = None) -> tuple[str, dict[str, Any]]:
    fonts: dict[str, Any] = {}
    previous_fonts = previous_fonts or {}
    for label in item.get("labels", []):
        path = label["font"]
        stat = os.stat(path)
        old = previous_fonts.get(path, {})
        fingerprint = {"mtime_ns": stat.st_mtime_ns, "size": stat.st_size}
        if item.get("font_content_hash", False):
            if old.get("mtime_ns") == stat.st_mtime_ns and old.get("size") == stat.st_size and old.get("sha256"):
                fingerprint["sha256"] = old["sha256"]
            else:
                fingerprint["sha256"] = sha256_file(path)
        fonts[path] = fingerprint
    payload = {
        "tool": TOOL_VERSION,
        "renderer": RENDERER_VERSION,
        "item": item,
        "source_sha256": source_hash,
        "font_fingerprints": fonts,
    }
    key = hashlib.sha256(canonical_json(payload).encode("utf-8")).hexdigest()
    return key, fonts


def _normalize_item(raw: dict[str, Any], spec_file: Path) -> dict[str, Any]:
    item = dict(raw)
    for field in ("id", "source", "output"):
        if field not in item:
            raise ValueError(f"raster item missing {field}")
    item["source"] = str(resolve_path(spec_file, item["source"]))
    item["output"] = str(resolve_path(spec_file, item["output"]))
    if "labels" in item:
        item["labels"] = [
            {**label, "font": str(resolve_path(spec_file, label["font"]))}
            for label in item["labels"]
        ]
    return item


def _render(item: dict[str, Any], source_hash: str | None = None) -> tuple[Image.Image, dict[str, Any]]:
    source_path = Path(item["source"])
    source_hash = source_hash or sha256_file(source_path)
    expected_hash = item.get("source_sha256")
    if expected_hash and source_hash != expected_hash:
        raise AssertionError(f"{item['id']}: source hash differs from manifest")

    with Image.open(source_path) as opened:
        source = opened.convert("RGBA")
        source_info = dict(opened.info)
        source_format = opened.format
    if item.get("size") and list(source.size) != list(item["size"]):
        raise AssertionError(f"{item['id']}: expected size {item['size']}, got {source.size}")

    for guard in item.get("background_guards", []):
        _check_guard(source, guard, source.size)

    erase_rectangles = [_rect(value, source.size, "erase") for value in item.get("erase", [])]
    protected_rectangles = [_rect(value, source.size, "protect") for value in item.get("protect", [])]
    result = source.copy()
    draw = ImageDraw.Draw(result)
    fills = item.get("erase_fills", [[255, 255, 255, 255]] * len(erase_rectangles))
    if len(fills) != len(erase_rectangles):
        raise ValueError(f"{item['id']}: erase_fills must match erase count")
    for rectangle, fill in zip(erase_rectangles, fills):
        left, top, right, bottom = rectangle
        draw.rectangle((left, top, right - 1, bottom - 1), fill=_color(fill))

    text_boxes: list[tuple[str, RECT]] = []
    for label in item.get("labels", []):
        text = str(label["text"])
        if not text.strip():
            raise ValueError(f"{item['id']}: empty label")
        font_path = label["font"]
        font_size = int(label["size"])
        font = _font(font_path, font_size, int(label.get("font_index", 0)))
        anchor = label.get("anchor", "mm")
        angle = float(label.get("angle", 0))
        position = (float(label["at"][0]), float(label["at"][1]))
        bounds = _rect(label["bounds"], source.size, "label.bounds") if "bounds" in label else (0, 0, *source.size)
        if angle % 360:
            if anchor != "mm":
                raise ValueError(f"{item['id']}: rotated labels require anchor='mm'")
            left0, top0, right0, bottom0 = font.getbbox(text)
            pad = 4
            patch = Image.new("RGBA", (right0 - left0 + 2 * pad, bottom0 - top0 + 2 * pad), (0, 0, 0, 0))
            patch_draw = ImageDraw.Draw(patch)
            patch_draw.text(
                (pad - left0, pad - top0), text, font=font,
                fill=_color(label.get("color", [0, 0, 0, 255])), anchor="la",
            )
            rotated = patch.rotate(angle, expand=True, resample=Image.Resampling.BICUBIC)
            alpha_box = rotated.getchannel("A").getbbox()
            if alpha_box:
                rotated = rotated.crop(alpha_box)
            width, height = rotated.size
            left = round(position[0] - width / 2)
            top = round(position[1] - height / 2)
            box = (left, top, left + width, top + height)
        else:
            box = draw.textbbox(position, text, font=font, anchor=anchor)
        if box[0] < bounds[0] or box[1] < bounds[1] or box[2] > bounds[2] or box[3] > bounds[3]:
            raise AssertionError(f"{item['id']}: label {text!r} does not fit {bounds}: {box}")
        normalized_box = (int(box[0]), int(box[1]), int(box[2]), int(box[3]))
        for other, previous in text_boxes:
            if max(box[0], previous[0]) < min(box[2], previous[2]) and max(box[1], previous[1]) < min(box[3], previous[3]):
                raise AssertionError(f"{item['id']}: labels {other!r} and {text!r} overlap")
        text_boxes.append((text, normalized_box))
        if angle % 360:
            result.paste(rotated, (left, top), rotated)
        else:
            draw.text(position, text, font=font, fill=_color(label.get("color", [0, 0, 0, 255])), anchor=anchor)

    for rectangle in protected_rectangles:
        if source.crop(rectangle).tobytes() != result.crop(rectangle).tobytes():
            raise AssertionError(f"{item['id']}: protected pixels changed at {list(rectangle)}")
    difference = _difference_mask(source, result)
    if _outside_allowed(difference, erase_rectangles):
        raise AssertionError(f"{item['id']}: pixels changed outside authorized erase regions")
    if not erase_rectangles and difference.getbbox() is not None:
        raise AssertionError(f"{item['id']}: no erase region was authorized")

    dpi = item.get("dpi", source_info.get("dpi", (144, 144)))
    if len(dpi) != 2 or min(float(value) for value in dpi) <= 0:
        raise ValueError(f"{item['id']}: invalid dpi")
    original_dpi = source_info.get("dpi")
    if original_dpi and any(float(new) + 0.02 < float(old) for new, old in zip(dpi, original_dpi)):
        raise AssertionError(f"{item['id']}: output DPI would decrease")

    details = {
        "id": item["id"],
        "source_sha256": source_hash,
        "source_format": source_format,
        "size": list(source.size),
        "dpi": [float(value) for value in dpi],
        "protected_regions": [list(value) for value in protected_rectangles],
        "changed_regions": [list(value) for value in erase_rectangles],
        "text_boxes": [{"text": text, "bbox": list(box)} for text, box in text_boxes],
        "outside_authorized_pixels": 0,
        "protected_pixels_identical": True,
    }
    result.info["dpi"] = tuple(dpi)
    return result, details


def _try_file_stamp(path: Path) -> list[int] | None:
    try:
        return file_stamp(path)
    except OSError:
        return None


def process_item(raw_item: dict[str, Any], spec_file: Path, use_cache: bool = True) -> dict[str, Any]:
    started = time.perf_counter()
    item = _normalize_item(raw_item, spec_file)
    source_path = Path(item["source"])
    output = Path(item["output"])
    if output.resolve() == source_path.resolve():
        raise ValueError(f"{item['id']}: output must not overwrite source image ({output})")
    try:
        if os.path.samefile(source_path, output):
            raise ValueError(f"{item['id']}: output must not overwrite source image ({output})")
    except OSError:
        pass
    cache_path = output.with_name(f".{output.name}.thesis-fast-cache.json")
    cache: dict[str, Any] = {}
    if use_cache and output.is_file() and cache_path.is_file():
        try:
            loaded = json.loads(cache_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                cache = loaded
        except (ValueError, OSError):
            cache = {}

    source_stamp = _try_file_stamp(source_path) if cache else None
    output_stamp = _try_file_stamp(output) if cache else None

    # Fast path: reuse content hashes while strong stamps match; otherwise re-hash.
    if (
        source_stamp is not None
        and cache.get("source_stamp") == source_stamp
        and isinstance(cache.get("source_sha256"), str)
    ):
        source_hash = cache["source_sha256"]
    else:
        source_hash = sha256_file(source_path)

    key, fonts = _cache_key(item, source_hash, cache.get("fonts"))
    expected_output_hash = cache.get("output_sha256")
    output_hash: str | None = None
    if cache.get("key") == key and isinstance(expected_output_hash, str):
        try:
            if output_stamp is not None and cache.get("output_stamp") == output_stamp:
                output_hash = expected_output_hash
            else:
                output_hash = sha256_file(output)
        except OSError:
            output_hash = None

    if output_hash is not None and output_hash == expected_output_hash:
        refreshed = {
            "key": key,
            "output_sha256": output_hash,
            "source_sha256": source_hash,
            "fonts": fonts,
            "source_stamp": _try_file_stamp(source_path) or source_stamp,
            "output_stamp": _try_file_stamp(output) or output_stamp,
        }
        if refreshed != cache:
            atomic_write_json(cache_path, refreshed, sync=False)
        return {
            "id": item["id"], "status": "cached", "output": str(output),
            "output_sha256": output_hash, "cache_key": key,
            "elapsed_ms": round((time.perf_counter() - started) * 1000, 3),
        }

    image, details = _render(item, source_hash)
    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = output.with_name(f".{output.name}.{os.getpid()}.tmp")
    try:
        image.save(temporary, format="PNG", dpi=image.info["dpi"], optimize=False)
        with Image.open(temporary) as check:
            check.load()
            if check.size != image.size:
                raise AssertionError(f"{item['id']}: saved image size changed")
        temporary.replace(output)
    finally:
        if temporary.exists():
            temporary.unlink()
    output_hash = sha256_file(output)
    atomic_write_json(
        cache_path,
        {
            "key": key,
            "output_sha256": output_hash,
            "source_sha256": source_hash,
            "fonts": fonts,
            "source_stamp": file_stamp(source_path),
            "output_stamp": file_stamp(output),
        },
        sync=False,
    )
    details.update({
        "status": "rendered", "output": str(output), "output_sha256": output_hash,
        "cache_key": key, "elapsed_ms": round((time.perf_counter() - started) * 1000, 3),
    })
    return details


def run_manifest(spec_file: str | Path, jobs: int = 0, use_cache: bool = True) -> dict[str, Any]:
    spec_path = Path(spec_file).resolve()
    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    if spec.get("version") != 1 or not isinstance(spec.get("items"), list) or not spec["items"]:
        raise ValueError("raster manifest requires version=1 and a non-empty items list")
    identifiers = [item.get("id") for item in spec["items"]]
    if len(set(identifiers)) != len(identifiers):
        raise ValueError("raster item ids must be unique")
    sources = [str(resolve_path(spec_path, item["source"]).resolve()) for item in spec["items"]]
    outputs = [str(resolve_path(spec_path, item["output"]).resolve()) for item in spec["items"]]
    if len(set(outputs)) != len(outputs):
        raise ValueError("raster output paths must be unique")
    source_set = set(sources)
    conflicts = [output for output in outputs if output in source_set]
    if conflicts:
        raise ValueError(f"raster output paths must not overwrite source images: {conflicts}")
    items = spec["items"]
    if jobs <= 0:
        workers = min(max(1, os.cpu_count() or 1), 32, len(items))
    else:
        workers = min(jobs, len(items))
    started = time.perf_counter()
    if workers > 1:
        with ThreadPoolExecutor(max_workers=workers) as pool:
            results = list(pool.map(lambda item: process_item(item, spec_path, use_cache), items))
    else:
        results = [process_item(item, spec_path, use_cache) for item in items]
    return {
        "status": "PASS", "tool_version": TOOL_VERSION, "items": len(results),
        "rendered": sum(item["status"] == "rendered" for item in results),
        "cached": sum(item["status"] == "cached" for item in results),
        "elapsed_ms": round((time.perf_counter() - started) * 1000, 3), "results": results,
        "jobs": workers,
    }
