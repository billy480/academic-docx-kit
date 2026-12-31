#!/usr/bin/env python3
"""Single-parse, single-commit OOXML batch editing on an unpacked copy."""

from __future__ import annotations

import ctypes
import difflib
import hashlib
import json
import os
import shutil
import sys
import time
import uuid
from collections import Counter, OrderedDict, defaultdict
from io import BytesIO
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image

from common import (
    TOOL_VERSION, atomic_write_bytes, atomic_write_json, canonical_json, file_stamp,
    package_manifest, resolve_path, sha256_bytes, sha256_file,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_NS = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_NS}}}"
W14 = f"{{{W14_NS}}}"
NS = {"w": W_NS, "w14": W14_NS, "m": M_NS}
PARSER = etree.XMLParser(remove_blank_text=False, huge_tree=True)
FORBIDDEN_TAGS = {
    W + name for name in (
        "drawing", "pict", "object", "fldChar", "instrText", "delInstrText", "fldSimple",
        "footnoteReference", "endnoteReference", "tab", "br", "cr", "sym", "ins", "del",
        "moveFrom", "moveTo",
    )
} | {f"{{{M_NS}}}oMath", f"{{{M_NS}}}oMathPara"}
TEXT_OPERATIONS = {"replace_paragraph", "replace_span", "replace_caption", "replace_table_headers"}
MEDIA_TARGET_FORMATS = {
    ".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".gif": "GIF",
    ".bmp": "BMP", ".tif": "TIFF", ".tiff": "TIFF",
}
_MANIFEST_CACHE: OrderedDict[str, tuple[dict[str, str], dict[str, list[int]]]] = OrderedDict()


def paragraph_text(paragraph: etree._Element) -> str:
    return "".join(node.text or "" for node in paragraph.iter(W + "t"))


def _structure_digest(root: etree._Element, mask_text: bool = True) -> str:
    """Stream the same structural fields as a hash without allocating a full-tree tuple."""
    digest = hashlib.blake2b(digest_size=32)

    def feed_text(value: str | None) -> None:
        if value is None:
            digest.update(b"N")
            return
        encoded = value.encode("utf-8")
        digest.update(b"S" + len(encoded).to_bytes(4, "big") + encoded)

    stack: list[tuple[etree._Element | None, bool]] = [(root, False)]
    while stack:
        element, exiting = stack.pop()
        if exiting:
            digest.update(b")")
            continue
        assert element is not None
        digest.update(b"(")
        feed_text(element.tag)
        attributes = sorted(
            (key, value) for key, value in element.attrib.items()
            if not (mask_text and element.tag == W + "t" and key == f"{{{XML_NS}}}space")
        )
        digest.update(len(attributes).to_bytes(4, "big"))
        for key, value in attributes:
            feed_text(key)
            feed_text(value)
        feed_text(None if mask_text and element.tag == W + "t" else element.text)
        stack.append((None, True))
        children = [child for child in element if isinstance(child.tag, str)]
        stack.extend((child, False) for child in reversed(children))
    return digest.hexdigest()


def _signature(element: etree._Element, mask_text: bool = False) -> str:
    """Backward-compatible private name; returns a streaming digest."""
    return _structure_digest(element, mask_text=mask_text)


_CLONEFILE = None
if sys.platform == "darwin":
    try:
        _CLONEFILE = ctypes.CDLL(None).clonefile
        _CLONEFILE.argtypes = [ctypes.c_char_p, ctypes.c_char_p, ctypes.c_uint32]
        _CLONEFILE.restype = ctypes.c_int
    except (AttributeError, OSError):
        _CLONEFILE = None


def _clone_copy_file(source: str, destination: str) -> str:
    if _CLONEFILE is not None and _CLONEFILE(os.fsencode(source), os.fsencode(destination), 0) == 0:
        return destination
    return shutil.copy2(source, destination)


def _copy_package_tree(source: Path, destination: Path) -> None:
    try:
        shutil.copytree(source, destination, copy_function=_clone_copy_file)
    except BaseException:
        shutil.rmtree(destination, ignore_errors=True)
        raise


def _set_text(node: etree._Element, text: str) -> None:
    node.text = text
    key = f"{{{XML_NS}}}space"
    if text[:1].isspace() or text[-1:].isspace():
        node.set(key, "preserve")
    else:
        node.attrib.pop(key, None)


def _node_for_position(spans: list[tuple[int, int]], position: int, prefer_left: bool = False) -> int:
    if not spans:
        raise AssertionError("paragraph has no text nodes")
    if prefer_left and position > 0:
        position -= 1
    for index, (start, end) in enumerate(spans):
        if start <= position < end:
            return index
    return 0 if position == 0 else len(spans) - 1


def replace_preserving_runs(paragraph: etree._Element, revised: str) -> None:
    """Change only w:t values; retain every run and non-text XML node."""
    nodes = list(paragraph.iter(W + "t"))
    if not nodes:
        raise AssertionError("cannot revise a paragraph with no w:t node")
    original = "".join(node.text or "" for node in nodes)
    if original == revised:
        return
    spans: list[tuple[int, int]] = []
    offset = 0
    for node in nodes:
        spans.append((offset, offset + len(node.text or "")))
        offset += len(node.text or "")
    pieces: list[list[str]] = [[] for _ in nodes]
    matcher = difflib.SequenceMatcher(None, original, revised, autojunk=False)
    for operation, i1, i2, j1, j2 in matcher.get_opcodes():
        if operation == "equal":
            for index, (start, end) in enumerate(spans):
                left, right = max(i1, start), min(i2, end)
                if left < right:
                    pieces[index].append(revised[j1 + left - i1:j1 + right - i1])
        elif operation == "delete":
            continue
        else:
            index = _node_for_position(spans, i1, prefer_left=operation == "insert")
            pieces[index].append(revised[j1:j2])
    before = _signature(paragraph, mask_text=True)
    for node, values in zip(nodes, pieces):
        _set_text(node, "".join(values))
    if paragraph_text(paragraph) != revised or _signature(paragraph, mask_text=True) != before:
        raise AssertionError("run-preserving replacement failed its structural invariant")


class DocumentIndex:
    """Build once: O(1) paraId/text lookup and cached paragraph strings."""

    def __init__(self, root: etree._Element):
        self.root = root
        self.paragraphs = list(root.iter(W + "p"))
        self.by_id: dict[str, etree._Element] = {}
        self.by_text: dict[str, list[etree._Element]] = defaultdict(list)
        self._text_cache: dict[etree._Element, str] = {}
        for paragraph in self.paragraphs:
            para_id = paragraph.get(W14 + "paraId")
            if para_id:
                if para_id in self.by_id:
                    raise AssertionError(f"duplicate paraId {para_id}")
                self.by_id[para_id] = paragraph
            text = paragraph_text(paragraph)
            self._text_cache[paragraph] = text
            self.by_text[text].append(paragraph)

    def text(self, paragraph: etree._Element) -> str:
        return self._text_cache[paragraph]

    def refresh(self, paragraph: etree._Element) -> None:
        old_text = self._text_cache[paragraph]
        new_text = paragraph_text(paragraph)
        if old_text == new_text:
            return
        self.by_text[old_text].remove(paragraph)
        if not self.by_text[old_text]:
            del self.by_text[old_text]
        self.by_text[new_text].append(paragraph)
        self._text_cache[paragraph] = new_text

    def paragraph(self, para_id: str) -> etree._Element:
        try:
            return self.by_id[para_id]
        except KeyError as error:
            raise AssertionError(f"unknown paraId {para_id}") from error

    def unique_text(self, text: str) -> etree._Element:
        matches = self.by_text.get(text, [])
        if len(matches) != 1:
            raise AssertionError(f"expected one paragraph {text!r}, found {len(matches)}")
        return matches[0]


def _plain_paragraph(paragraph: etree._Element, allow_table: bool = False) -> None:
    if not allow_table and any(ancestor.tag == W + "tbl" for ancestor in paragraph.iterancestors()):
        raise AssertionError("table paragraph requires an explicit table operation")
    blocked = sorted({etree.QName(node).localname for node in paragraph.iter() if node.tag in FORBIDDEN_TAGS})
    if blocked:
        raise AssertionError("non-plain paragraph refused: " + ",".join(blocked))


def _unique_caption(index: DocumentIndex, caption: str) -> etree._Element:
    paragraph = index.unique_text(caption)
    if paragraph.getparent().tag != W + "body":
        raise AssertionError(f"caption is not a direct body paragraph: {caption}")
    return paragraph


def _apply_paragraph(index: DocumentIndex, operation: dict[str, Any]) -> str:
    paragraph = index.paragraph(operation["para_id"])
    _plain_paragraph(paragraph, bool(operation.get("allow_table", False)))
    current = index.text(paragraph)
    original = operation["original"]
    revised = operation["revised"]
    if current == revised:
        return "already_applied"
    if current != original:
        raise AssertionError(f"{operation['id']}: original text does not match #{operation['para_id']}")
    replace_preserving_runs(paragraph, revised)
    index.refresh(paragraph)
    return "applied"


def _apply_span(index: DocumentIndex, operation: dict[str, Any]) -> str:
    if operation["old"] == operation["new"]:
        raise ValueError(f"{operation['id']}: old and new text must differ")
    paragraph = index.paragraph(operation["para_id"])
    _plain_paragraph(paragraph, bool(operation.get("allow_table", False)))
    current = index.text(paragraph)
    old, new = operation["old"], operation["new"]
    expected = int(operation.get("expected", 1))
    count = current.count(old)
    if count == 0 and current.count(new) == expected:
        return "already_applied"
    if count != expected:
        raise AssertionError(f"{operation['id']}: expected {expected} occurrences, found {count}")
    replace_preserving_runs(paragraph, current.replace(old, new))
    index.refresh(paragraph)
    return "applied"


def _apply_caption(index: DocumentIndex, operation: dict[str, Any]) -> str:
    old, new = operation["old"], operation["new"]
    if old == new:
        raise ValueError(f"{operation['id']}: old and new captions must differ")
    old_matches = index.by_text.get(old, [])
    if not old_matches:
        paragraph = _unique_caption(index, new)
        _plain_paragraph(paragraph)
        return "already_applied"
    if len(old_matches) != 1:
        raise AssertionError(f"{operation['id']}: caption is not unique")
    paragraph = index.unique_text(old)
    _plain_paragraph(paragraph)
    replace_preserving_runs(paragraph, new)
    index.refresh(paragraph)
    return "applied"


def _apply_table_headers(index: DocumentIndex, operation: dict[str, Any]) -> str:
    caption = _unique_caption(index, operation["caption"])
    table = caption.getnext()
    if table is None or table.tag != W + "tbl":
        raise AssertionError(f"{operation['id']}: no table immediately follows caption")
    rows = [child for child in table if child.tag == W + "tr"]
    row_index = int(operation.get("row", 0))
    if row_index >= len(rows):
        raise AssertionError(f"{operation['id']}: table row does not exist")
    mapping = operation["mapping"]
    if any(old == new for old, new in mapping.items()):
        raise ValueError(f"{operation['id']}: table header mappings must change text")
    count = 0
    already = 0
    for cell in [child for child in rows[row_index] if child.tag == W + "tc"]:
        paragraphs = list(cell.iter(W + "p"))
        if len(paragraphs) != 1:
            continue
        paragraph = paragraphs[0]
        current = index.text(paragraph)
        if current in mapping:
            _plain_paragraph(paragraph, allow_table=True)
            replace_preserving_runs(paragraph, mapping[current])
            index.refresh(paragraph)
            count += 1
        elif current in mapping.values():
            already += 1
    expected = int(operation["expected"])
    if count != expected:
        if count == 0 and already == expected:
            return "already_applied"
        raise AssertionError(f"{operation['id']}: expected {expected} replacements, got {count}")
    return "applied"


def _package_manifest(root: Path) -> dict[str, str]:
    return package_manifest(root)[0]


def _media_operation(
    raw: dict[str, Any],
    spec_file: Path,
    input_root: Path,
    input_manifest: dict[str, str],
) -> tuple[dict[str, Any], bytes]:
    operation = dict(raw)
    part = operation["part"]
    if Path(part).is_absolute() or ".." in Path(part).parts or not part.startswith("word/media/"):
        raise ValueError(f"{operation['id']}: media part must stay under word/media")
    extension = Path(part).suffix.lower()
    expected_format = MEDIA_TARGET_FORMATS.get(extension)
    if expected_format is None:
        raise ValueError(f"{operation['id']}: unsupported target media format {part}")
    operation["source"] = str(resolve_path(spec_file, operation["source"]))
    target = input_root / part
    if not target.is_file() or part not in input_manifest:
        raise FileNotFoundError(target)
    if operation.get("target_sha256") and input_manifest[part] != operation["target_sha256"]:
        raise AssertionError(f"{operation['id']}: target media hash differs from manifest")
    source_bytes = Path(operation["source"]).read_bytes()
    if operation.get("source_sha256") and sha256_bytes(source_bytes) != operation["source_sha256"]:
        raise AssertionError(f"{operation['id']}: source media hash differs from manifest")
    with Image.open(BytesIO(source_bytes)) as image:
        source_format = image.format
        image.verify()
    if source_format != expected_format:
        raise ValueError(
            f"{operation['id']}: source image format {source_format} does not match "
            f"target {part} (expected {expected_format})"
        )
    operation["source_format"] = source_format
    return operation, source_bytes


def _report_paths_match(previous_report: dict[str, Any], input_root: Path, output_root: Path) -> bool:
    try:
        return (
            Path(previous_report["input_unpacked"]).resolve() == input_root
            and Path(previous_report["output_unpacked"]).resolve() == output_root
        )
    except (KeyError, TypeError, ValueError, OSError):
        return False


def run_manifest(spec_file: str | Path, use_cache: bool = True) -> dict[str, Any]:
    started = time.perf_counter()
    spec_path = Path(spec_file).resolve()
    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    if spec.get("version") != 1 or not spec.get("operations"):
        raise ValueError("DOCX manifest requires version=1 and operations")
    identifiers = [operation.get("id") for operation in spec["operations"]]
    if any(not value for value in identifiers) or len(set(identifiers)) != len(identifiers):
        raise ValueError("DOCX operation ids must be present and unique")
    input_root = resolve_path(spec_path, spec["input_unpacked"])
    output_root = resolve_path(spec_path, spec["output_unpacked"])
    if input_root == output_root or input_root in output_root.parents or output_root in input_root.parents:
        raise ValueError("input_unpacked and output_unpacked must be separate, non-nested directories")
    report_path = output_root.with_name(f".{output_root.name}.thesis-fast-report.json")
    previous_report = None
    if report_path.is_file():
        try:
            loaded_report = json.loads(report_path.read_text(encoding="utf-8"))
            if isinstance(loaded_report, dict):
                previous_report = loaded_report
        except (ValueError, OSError):
            previous_report = None
    input_key = str(input_root)
    memory_previous = _MANIFEST_CACHE.get(input_key)
    input_manifest, input_stamps = package_manifest(
        input_root,
        (previous_report.get("input_manifest") if previous_report else None) or (memory_previous[0] if memory_previous else None),
        (previous_report.get("input_stamps") if previous_report else None) or (memory_previous[1] if memory_previous else None),
    )
    _MANIFEST_CACHE[input_key] = (input_manifest, input_stamps)
    _MANIFEST_CACHE.move_to_end(input_key)
    while len(_MANIFEST_CACHE) > 4:
        _MANIFEST_CACHE.popitem(last=False)

    media_source_paths = sorted({
        str(resolve_path(spec_path, operation["source"]))
        for operation in spec["operations"]
        if operation.get("type") == "replace_media"
    })
    previous_media_sources = (previous_report.get("media_sources") or {}) if previous_report else {}
    media_source_hashes: dict[str, str] = {}
    media_source_stamps: dict[str, list[int]] = {}
    media_sources_record: dict[str, dict[str, Any]] = {}
    for source_path in media_source_paths:
        stamp = file_stamp(source_path)
        remembered = previous_media_sources.get(source_path)
        if isinstance(remembered, dict) and remembered.get("stamp") == stamp and remembered.get("sha256"):
            digest = remembered["sha256"]
        else:
            digest = sha256_file(source_path)
            after = file_stamp(source_path)
            if after != stamp:
                digest = sha256_file(source_path)
                stamp = file_stamp(source_path)
        media_source_hashes[source_path] = digest
        media_source_stamps[source_path] = stamp
        media_sources_record[source_path] = {"sha256": digest, "stamp": stamp}

    cache_key = hashlib.sha256(canonical_json({
        "tool": TOOL_VERSION, "spec": spec, "input": input_manifest,
        "media_source_hashes": media_source_hashes,
    }).encode("utf-8")).hexdigest()

    paths_match = bool(previous_report and _report_paths_match(previous_report, input_root, output_root))
    previous_output_manifest = previous_report.get("output_manifest") if (previous_report and paths_match) else None
    current_output_manifest = None
    current_output_stamps = None
    output_untouched = False
    if output_root.is_dir() and not output_root.is_symlink() and isinstance(previous_output_manifest, dict):
        current_output_manifest, current_output_stamps = package_manifest(
            output_root, previous_output_manifest, previous_report.get("output_stamps"),
        )
        output_untouched = current_output_manifest == previous_output_manifest

    if (
        use_cache and output_root.is_dir() and previous_report and paths_match
        and previous_report.get("cache_key") == cache_key and output_untouched
    ):
        if current_output_stamps != previous_report.get("output_stamps") or input_stamps != previous_report.get("input_stamps"):
            refreshed = dict(previous_report)
            refreshed.update({
                "input_stamps": input_stamps, "output_stamps": current_output_stamps,
                "media_sources": media_sources_record,
            })
            atomic_write_json(report_path, refreshed, sync=False)
        cached = dict(previous_report)
        cached["status"] = "CACHED"
        cached["elapsed_ms"] = round((time.perf_counter() - started) * 1000, 3)
        return cached

    had_output = output_root.exists() or output_root.is_symlink()
    if had_output:
        replaceable = (
            output_root.is_dir() and not output_root.is_symlink()
            and previous_report is not None and paths_match and output_untouched
            and (previous_report.get("cache_key") != cache_key or not use_cache)
        )
        if not replaceable:
            raise FileExistsError(f"output exists without a valid cache: {output_root}")

    staging = output_root.with_name(f".{output_root.name}.tmp-{os.getpid()}-{uuid.uuid4().hex}")
    _copy_package_tree(input_root, staging)
    try:
        document_path = staging / "word/document.xml"
        if spec.get("document_sha256") and input_manifest["word/document.xml"] != spec["document_sha256"]:
            raise AssertionError("document.xml hash differs from manifest")
        tree = etree.parse(str(document_path), PARSER)
        root = tree.getroot()
        index = DocumentIndex(root)
        before_structure = _structure_digest(root, mask_text=True)
        before_math = [node.text or "" for node in root.iter(f"{{{M_NS}}}t")]
        original_text_values = [node.text or "" for node in root.iter(W + "t")]
        operations: list[dict[str, Any]] = []
        expected_parts: set[str] = set()
        media_results: list[dict[str, Any]] = []
        document_dirty = False

        for raw in spec["operations"]:
            operation = dict(raw)
            kind = operation.get("type")
            if kind in TEXT_OPERATIONS:
                if kind == "replace_paragraph":
                    state = _apply_paragraph(index, operation)
                elif kind == "replace_span":
                    state = _apply_span(index, operation)
                elif kind == "replace_caption":
                    state = _apply_caption(index, operation)
                else:
                    state = _apply_table_headers(index, operation)
                if state == "applied":
                    expected_parts.add("word/document.xml")
                    document_dirty = True
                operations.append({"id": operation["id"], "type": kind, "status": state})
            elif kind == "replace_media":
                operation, source_bytes = _media_operation(raw, spec_path, input_root, input_manifest)
                target = staging / operation["part"]
                media_state = "applied" if source_bytes != target.read_bytes() else "already_applied"
                if media_state == "applied":
                    target.write_bytes(source_bytes)
                    expected_parts.add(operation["part"])
                media_results.append({
                    "id": operation["id"], "part": operation["part"],
                    "source_sha256": sha256_bytes(source_bytes),
                    "target_sha256": input_manifest[operation["part"]],
                    "source_format": operation["source_format"],
                })
                operations.append({"id": operation["id"], "type": kind, "status": media_state})
            else:
                raise ValueError(f"unsupported operation type {kind!r}")

        if _structure_digest(root, mask_text=True) != before_structure:
            raise AssertionError("non-text XML structure changed")
        if before_math != [node.text or "" for node in root.iter(f"{{{M_NS}}}t")]:
            raise AssertionError("math text changed")
        if document_dirty:
            document_bytes = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            document_path.write_bytes(document_bytes)

        new_nodes = list(root.iter(W + "t"))
        if len(original_text_values) != len(new_nodes):
            raise AssertionError("text-node count changed")
        text_changes = Counter(
            (old_text, node.text or "") for old_text, node in zip(original_text_values, new_nodes)
            if old_text != (node.text or "")
        )
        output_manifest, output_stamps = package_manifest(staging)
        changed_parts = {name for name in input_manifest.keys() | output_manifest.keys() if input_manifest.get(name) != output_manifest.get(name)}
        if changed_parts != expected_parts:
            raise AssertionError(f"changed parts {sorted(changed_parts)} != authorized {sorted(expected_parts)}")
        if set(input_manifest) != set(output_manifest):
            raise AssertionError("package part list changed")

        report = {
            "status": "PASS", "tool_version": TOOL_VERSION, "cache_key": cache_key,
            "input_unpacked": str(input_root), "output_unpacked": str(output_root),
            "operations": operations, "changed_parts": sorted(changed_parts),
            "expected_text_changes": [
                {"old": old, "new": new, "count": count}
                for (old, new), count in sorted(text_changes.items())
            ],
            "text_change_count": sum(text_changes.values()),
            "non_text_structure_equal": True, "math_text_equal": True,
            "media": media_results, "output_manifest": output_manifest,
            "input_manifest": input_manifest, "input_stamps": input_stamps,
            "output_stamps": output_stamps, "media_sources": media_sources_record,
            "elapsed_ms": round((time.perf_counter() - started) * 1000, 3),
        }
        # Commit only after staging passed every build and verification gate.
        original_report_bytes = report_path.read_bytes() if report_path.is_file() else None
        backup: Path | None = None
        trash: Path | None = None
        old_moved = False
        new_moved = False
        report_written = False
        try:
            if had_output:
                backup = output_root.with_name(f".{output_root.name}.backup-{os.getpid()}-{uuid.uuid4().hex}")
                os.replace(output_root, backup)
                old_moved = True
            os.replace(staging, output_root)
            new_moved = True
            # Save the report outside the package; opc must never pack tool metadata.
            atomic_write_json(report_path, report)
            report_written = True
        except BaseException:
            try:
                if new_moved:
                    if old_moved and backup is not None and backup.exists():
                        trash = output_root.with_name(f".{output_root.name}.trash-{os.getpid()}-{uuid.uuid4().hex}")
                        os.replace(output_root, trash)
                        os.replace(backup, output_root)
                        shutil.rmtree(trash, ignore_errors=True)
                    else:
                        shutil.rmtree(output_root, ignore_errors=True)
                elif old_moved and backup is not None and backup.exists():
                    os.replace(backup, output_root)
                if original_report_bytes is not None:
                    atomic_write_bytes(report_path, original_report_bytes)
                elif report_written and report_path.exists():
                    report_path.unlink()
            except BaseException:
                pass
            raise
        if backup is not None:
            shutil.rmtree(backup, ignore_errors=True)
        return report
    except BaseException:
        shutil.rmtree(staging, ignore_errors=True)
        raise


def _parts(root: Path) -> dict[str, Path]:
    return {str(path.relative_to(root)): path for path in root.rglob("*") if path.is_file()}


def audit_from_report(report_file: str | Path) -> dict[str, Any]:
    """Independently reopen output; no trust in the editor's in-memory tree."""
    started = time.perf_counter()
    report_path = Path(report_file).resolve()
    report = json.loads(report_path.read_text(encoding="utf-8"))
    input_root = Path(report["input_unpacked"])
    output_root = Path(report["output_unpacked"])
    report_stamp = file_stamp(report_path)
    audit_state_path = report_path.with_name(f".{report_path.name}.audit-state.json")
    if report.get("cache_key") and audit_state_path.is_file():
        try:
            state = json.loads(audit_state_path.read_text(encoding="utf-8"))
        except (ValueError, OSError):
            state = {}
        if state.get("report_stamp") == report_stamp and state.get("cache_key") == report["cache_key"]:
            current_input, input_stamps = package_manifest(
                input_root, state.get("input_manifest"), state.get("input_stamps"),
            )
            current_output, output_stamps = package_manifest(
                output_root, state.get("output_manifest"), state.get("output_stamps"),
            )
            if current_input == state.get("input_manifest") and current_output == state.get("output_manifest"):
                return {
                    "status": "PASS", "changed_parts": len(report["changed_parts"]),
                    "text_changes": report["text_change_count"], "media": len(report.get("media", [])),
                    "elapsed_ms": round((time.perf_counter() - started) * 1000, 3),
                }

    old_parts, new_parts = _parts(input_root), _parts(output_root)
    if old_parts.keys() != new_parts.keys():
        raise AssertionError("audit: package part list differs")
    old_hashes = {name: sha256_file(path) for name, path in old_parts.items()}
    new_hashes = {name: sha256_file(path) for name, path in new_parts.items()}
    changed = {name for name in old_parts if old_hashes[name] != new_hashes[name]}
    if changed != set(report["changed_parts"]):
        raise AssertionError(f"audit: unauthorized changed parts {sorted(changed)}")
    if "word/document.xml" in changed:
        old_root = etree.parse(str(old_parts["word/document.xml"]), PARSER).getroot()
        new_root = etree.parse(str(new_parts["word/document.xml"]), PARSER).getroot()
        if _structure_digest(old_root, mask_text=True) != _structure_digest(new_root, mask_text=True):
            raise AssertionError("audit: non-text XML structure differs")
        old_nodes, new_nodes = list(old_root.iter(W + "t")), list(new_root.iter(W + "t"))
        if len(old_nodes) != len(new_nodes):
            raise AssertionError("audit: text-node count differs")
        actual = Counter(
            (old.text or "", new.text or "") for old, new in zip(old_nodes, new_nodes)
            if (old.text or "") != (new.text or "")
        )
        expected = Counter({(entry["old"], entry["new"]): entry["count"] for entry in report["expected_text_changes"]})
        if actual != expected:
            raise AssertionError("audit: text changes differ from transaction report")
    for media in report.get("media", []):
        with Image.open(new_parts[media["part"]]) as image:
            image.verify()
        if new_hashes[media["part"]] != media["source_sha256"]:
            raise AssertionError(f"audit: media hash differs for {media['part']}")
    if report.get("cache_key"):
        atomic_write_json(
            audit_state_path,
            {
                "report_stamp": file_stamp(report_path), "cache_key": report["cache_key"],
                "input_manifest": old_hashes,
                "input_stamps": {name: file_stamp(path) for name, path in old_parts.items()},
                "output_manifest": new_hashes,
                "output_stamps": {name: file_stamp(path) for name, path in new_parts.items()},
            },
            sync=False,
        )
    return {
        "status": "PASS", "changed_parts": len(changed),
        "text_changes": report["text_change_count"], "media": len(report.get("media", [])),
        "elapsed_ms": round((time.perf_counter() - started) * 1000, 3),
    }
