#!/usr/bin/env python3
"""Shared, dependency-light helpers for thesis document tooling."""

from __future__ import annotations

import hashlib
import json
import os
import tempfile
from pathlib import Path
from typing import Any

TOOL_VERSION = "1.1.0"


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: str | Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def canonical_json(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def load_json(path: str | Path) -> Any:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def atomic_write_bytes(path: str | Path, data: bytes, sync: bool = True) -> None:
    """Write beside the destination and atomically replace it after success."""
    destination = Path(path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    descriptor, temporary = tempfile.mkstemp(prefix=f".{destination.name}.", dir=destination.parent)
    try:
        with os.fdopen(descriptor, "wb") as stream:
            stream.write(data)
            stream.flush()
            if sync:
                os.fsync(stream.fileno())
        os.replace(temporary, destination)
    except BaseException:
        try:
            os.unlink(temporary)
        except FileNotFoundError:
            pass
        raise


def atomic_write_json(path: str | Path, value: Any, sync: bool = True) -> None:
    # Compact JSON cuts report size and disk I/O without changing its parsed content.
    payload = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")) + "\n"
    atomic_write_bytes(path, payload.encode("utf-8"), sync=sync)


def file_stamp(path: str | Path) -> list[int]:
    """Strong metadata stamp used to reuse a previously computed content hash."""
    stat = Path(path).stat()
    return [stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns, stat.st_ino]


def package_manifest(
    root: str | Path,
    previous_hashes: dict[str, str] | None = None,
    previous_stamps: dict[str, list[int]] | None = None,
) -> tuple[dict[str, str], dict[str, list[int]]]:
    """Hash package files once; reuse only hashes backed by identical strong stamps."""
    root_path = Path(root)
    previous_hashes = previous_hashes or {}
    previous_stamps = previous_stamps or {}
    hashes: dict[str, str] = {}
    stamps: dict[str, list[int]] = {}
    paths = sorted(path for path in root_path.rglob("*") if path.is_file())
    for path in paths:
        relative = str(path.relative_to(root_path))
        before = file_stamp(path)
        stamps[relative] = before
        if previous_stamps.get(relative) == before and previous_hashes.get(relative):
            hashes[relative] = previous_hashes[relative]
            continue
        digest = sha256_file(path)
        after = file_stamp(path)
        if after != before:
            digest = sha256_file(path)
            after = file_stamp(path)
            if after != file_stamp(path):
                raise OSError(f"file changed while hashing: {path}")
            stamps[relative] = after
        hashes[relative] = digest
    return hashes, stamps


def resolve_path(base_file: str | Path, value: str | Path) -> Path:
    path = Path(value).expanduser()
    if not path.is_absolute():
        path = Path(base_file).resolve().parent / path
    return path.resolve()


def compact_stdout(status: str, **fields: Any) -> None:
    """One stable line for agent/human consumption; details stay in reports."""
    suffix = " ".join(f"{key}={value}" for key, value in fields.items())
    print(f"{status} {suffix}".rstrip())
