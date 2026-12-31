"""Minimal self-contained OPC (.docx zip) unpack / deterministic atomic pack."""
from __future__ import annotations

import os
import shutil
import tempfile
import zipfile
from pathlib import Path


def read_parts(docx_path: str | Path) -> dict[str, bytes]:
    with zipfile.ZipFile(str(docx_path), "r") as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


def write_parts(parts: dict[str, bytes], out_docx: str | Path) -> None:
    out_docx = Path(out_docx)
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    names = sorted(parts)
    if "[Content_Types].xml" in parts:
        names = ["[Content_Types].xml"] + [n for n in names if n != "[Content_Types].xml"]
    fd, tmp = tempfile.mkstemp(prefix=out_docx.name + ".", suffix=".tmp", dir=str(out_docx.parent))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            for n in names:
                z.writestr(n, parts[n])
        os.replace(tmp, out_docx)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def patch_docx(input_docx: str | Path, out_docx: str | Path, updated_xml: dict[str, bytes]) -> None:
    """Copy input docx and replace only named XML parts (all other parts byte-identical)."""
    parts = read_parts(input_docx)
    for k, v in updated_xml.items():
        parts[k] = v
    write_parts(parts, out_docx)


def unpack_docx(docx_path: str | Path, out_dir: str | Path) -> Path:
    out_dir = Path(out_dir)
    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(docx_path), "r") as z:
        z.extractall(out_dir)
    return out_dir
