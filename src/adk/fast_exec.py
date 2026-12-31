"""Deterministic fast execution primitives for thesis/DOCX pipelines.

Purpose (zero capability loss):
- Content-addressed LibreOffice PDF cache: identical DOCX bytes are never rendered twice.
  A cross-process flock serializes soffice runs so parallel agents never corrupt the profile.
- Single-pass PDF layout model: pdfminer parses a PDF ONCE and exposes page text containers
  (legacy-compatible), LTTextLine line items with glyph ink bounds, and LTImage boxes.
  Cached by PDF SHA-256 on disk and in memory, eliminating repeated 2.5s full-PDF parses.
- Atomic writes & content-deduplicated backups: no half-written DOCX ever reaches a viewer.
- External-edit / office-lock guard: detects WPS/Word re-saves and open lock files before patching.
- Compact receipts & token estimation helpers to keep model-visible context tiny.
"""
from __future__ import annotations

import fcntl
import hashlib
import io
import json
import os
import pickle
import shutil
import subprocess
import tempfile
import time
import zipfile
from pathlib import Path
from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
DEFAULT_SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
PDF_MODEL_VERSION = 4

_PDF_MODEL_MEM: dict[str, dict] = {}


def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def sha256_file(path: str | os.PathLike) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def est_tokens(text: str) -> int:
    """Transparent estimator: ceil(1 per CJK char + 0.25 per non-CJK char), never rounds down."""
    import math
    cjk = sum(1 for c in text if "\u4e00" <= c <= "\u9fff")
    return math.ceil(cjk + (len(text) - cjk) / 4.0)


def atomic_write_bytes(path: str | os.PathLike, data: bytes) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=f".{p.name}.", dir=str(p.parent))
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, p)
    except Exception:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


def atomic_write_json(path: str | os.PathLike, obj) -> None:
    atomic_write_bytes(path, json.dumps(obj, ensure_ascii=False, indent=1).encode("utf-8"))


def atomic_copy_file(src: str | os.PathLike, dst: str | os.PathLike) -> None:
    atomic_write_bytes(dst, Path(src).read_bytes())


def office_lock_present(docx_path: str | os.PathLike) -> list[str]:
    p = Path(docx_path)
    cands = [p.parent / f"~${p.name}", p.parent / f".~lock.{p.name}#"]
    return [str(c) for c in cands if c.exists()]


class StateGuard:
    """Tracks last pipeline-produced SHA-256 to detect external WPS/Word saves."""

    def __init__(self, state_path: str | os.PathLike, backup_dir: str | os.PathLike | None = None):
        self.state_path = Path(state_path)
        self.backup_dir = Path(backup_dir) if backup_dir else None

    def load(self) -> dict:
        if not self.state_path.exists():
            return {}
        return json.loads(self.state_path.read_text(encoding="utf-8"))

    def status(self, docx_path: str | os.PathLike) -> dict:
        st = self.load()
        cur = sha256_file(docx_path)
        locks = office_lock_present(docx_path)
        return {
            "tracked": bool(st),
            "docx_sha256": cur,
            "state_sha256": st.get("docx_sha256", ""),
            "state_match": bool(st) and st.get("docx_sha256") == cur,
            "external_modified": bool(st) and st.get("docx_sha256") != cur,
            "lock_present": bool(locks),
            "locks": locks,
        }

    def backup_once(self, docx_path: str | os.PathLike) -> str:
        assert self.backup_dir is not None, "backup_dir not configured"
        sha = sha256_file(docx_path)
        p = Path(docx_path)
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        out = self.backup_dir / f"{p.stem}_自动去重备份_{sha[:8]}.docx"
        if not out.exists():
            atomic_copy_file(p, out)
        return str(out)

    def commit(self, docx_path: str | os.PathLike, extra: dict | None = None) -> dict:
        data = {
            "docx_sha256": sha256_file(docx_path),
            "committed_unix": round(time.time(), 3),
        }
        if extra:
            data.update(extra)
        atomic_write_json(self.state_path, data)
        return data


class PdfRenderCache:
    """Content-addressed PDF cache with cross-process soffice locking."""

    def __init__(self, cache_dir: str | os.PathLike, soffice: str = DEFAULT_SOFFICE,
                 profile: str = "/tmp/lo_profile_adk_fast_exec"):
        self.cache_dir = Path(cache_dir)
        self.pdf_dir = self.cache_dir / "pdf"
        self.pdf_dir.mkdir(parents=True, exist_ok=True)
        self.soffice = soffice
        self.profile = profile
        self.soffice_calls = 0
        self.cache_hits = 0

    def convert(self, docx_path: str | os.PathLike, target_pdf: str | os.PathLike) -> tuple[str, bool]:
        """Render docx to target_pdf (atomically). Returns (target_pdf, cache_hit)."""
        key = sha256_file(docx_path)
        cpdf = self.pdf_dir / f"{key}.pdf"
        cmeta = self.pdf_dir / f"{key}.json"

        def _valid_cached() -> bool:
            if not (cpdf.exists() and cmeta.exists()):
                return False
            try:
                m = json.loads(cmeta.read_text(encoding="utf-8"))
                return m.get("pdf_sha256") == sha256_file(cpdf) and m.get("docx_sha256") == key
            except Exception:
                return False

        if _valid_cached():
            self.cache_hits += 1
            atomic_copy_file(cpdf, target_pdf)
            return str(target_pdf), True

        # Serialize LibreOffice runs across concurrent agents/processes
        lock_path = self.cache_dir / "soffice.lock"
        with open(lock_path, "w") as lf:
            fcntl.flock(lf.fileno(), fcntl.LOCK_EX)
            # Double-check under lock (another process may have rendered it)
            if _valid_cached():
                self.cache_hits += 1
                atomic_copy_file(cpdf, target_pdf)
                return str(target_pdf), True
            with tempfile.TemporaryDirectory(prefix="lo_conv_") as td:
                cmd = [self.soffice, "--headless", f"-env:UserInstallation=file://{self.profile}",
                       "--convert-to", "pdf", "--outdir", td, str(Path(docx_path).resolve())]
                r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
                self.soffice_calls += 1
                produced = Path(td) / (Path(docx_path).stem + ".pdf")
                if r.returncode != 0 or not produced.exists():
                    raise RuntimeError(f"soffice failed ({r.returncode}): {r.stderr[-300:] or r.stdout[-300:]}")
                data = produced.read_bytes()
                atomic_write_bytes(cpdf, data)
                atomic_write_json(cmeta, {"docx_sha256": key, "pdf_sha256": sha256_bytes(data)})
            atomic_copy_file(cpdf, target_pdf)
        return str(target_pdf), False


def _norm(s: str | None) -> str:
    return "".join((s or "").split())


def _roman_to_int(s: str) -> int:
    vals = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    total = 0
    prev = 0
    for ch in reversed(s):
        v = vals[ch]
        if v < prev:
            total -= v
        else:
            total += v
            prev = v
    return total


def _build_pdf_model(pdf_path: str) -> dict:
    import re
    from pdfminer.high_level import extract_pages
    from pdfminer.layout import LTTextContainer, LTTextLine, LTFigure, LTImage, LTChar

    pages, line_pages, img_pages = [], [], []

    def _walk_imgs(e, out):
        if isinstance(e, LTImage):
            out.append((e.x0, e.y0, e.x1, e.y1))
        elif isinstance(e, LTFigure):
            for c in e:
                _walk_imgs(c, out)

    def _walk_lines(e, out):
        if isinstance(e, LTTextLine):
            t = e.get_text().strip()
            if t:
                chs = [c for c in e if isinstance(c, LTChar) and c.get_text().strip()]
                ink_top = max(c.y1 for c in chs) if chs else e.y1
                ink_bot = min(c.y0 for c in chs) if chs else e.y0
                out.append((e.x0, e.y0, e.x1, e.y1, _norm(t), ink_top, ink_bot))
        elif isinstance(e, LTTextContainer):
            for c in e:
                _walk_lines(c, out)

    for pg in extract_pages(pdf_path):
        lines = []
        lims = []
        imgs = []
        for el in pg:
            _walk_lines(el, lims)
            if isinstance(el, (LTImage, LTFigure)):
                _walk_imgs(el, imgs)
            if isinstance(el, LTTextContainer):
                t = el.get_text().strip()
                if t:
                    lines.append((el.x0, el.y0, el.x1, el.y1, t))
        foot_cands = [(x0, y0, x1, y1, t.strip()) for (x0, y0, x1, y1, t) in lines
                      if y0 < 76.5 and re.fullmatch(r"\d+|[IVXLCDM]+", t.strip())]
        foot = ""
        if foot_cands:
            foot_cands.sort(key=lambda x: min(abs(x[1] - 49.0), abs(x[1] - 72.9)))
            foot = foot_cands[0][4]
        content_lines = []
        for (x0, y0, x1, y1, t) in lines:
            if foot_cands and any(abs(y0 - fy) < 1.0 and t.strip() == ft for (_, fy, _, _, ft) in foot_cands):
                continue
            content_lines.append((x0, y0, x1, y1, t))
        content_lines.sort(key=lambda x: (-round(x[1], 0), x[0]))
        joined = "".join(x[4] for x in content_lines)
        pages.append({
            "w": pg.width, "h": pg.height, "foot": foot,
            "norm_text": _norm(joined), "norm_with_foot": _norm(joined + foot),
            "lines": content_lines, "foot_cands": foot_cands,
        })
        line_pages.append(lims)
        img_pages.append(imgs)

    return {"version": PDF_MODEL_VERSION, "pages": pages, "line_pages": line_pages, "img_pages": img_pages}


def get_pdf_model(pdf_path: str | os.PathLike, cache_dir: str | os.PathLike | None = None) -> dict:
    """Parse a PDF once; subsequent consumers reuse the exact model (memory + sha-keyed disk)."""
    sha = sha256_file(pdf_path)
    if sha in _PDF_MODEL_MEM:
        m = dict(_PDF_MODEL_MEM[sha])
        m["from_cache"] = True
        return m
    pdir = Path(cache_dir) if cache_dir else Path(tempfile.gettempdir()) / "adk_pdf_model_cache"
    pdir.mkdir(parents=True, exist_ok=True)
    pf = pdir / f"{sha}_v{PDF_MODEL_VERSION}.pkl"
    if pf.exists():
        try:
            with open(pf, "rb") as f:
                m = pickle.load(f)
            if m.get("version") == PDF_MODEL_VERSION:
                _PDF_MODEL_MEM[sha] = m
                out = dict(m)
                out["from_cache"] = True
                return out
        except Exception:
            pass
    m = _build_pdf_model(str(pdf_path))
    atomic_write_bytes(pf, pickle.dumps(m, protocol=4))
    _PDF_MODEL_MEM[sha] = m
    out = dict(m)
    out["from_cache"] = False
    return out


def replace_text_in_docx(src_docx: str | os.PathLike, dst_docx: str | os.PathLike,
                         old: str, new: str, expect_count: int = 1) -> dict:
    """Single-node w:t text replacement via raw-byte splice inside w:t text nodes.

    Refuses cross-run spans or wrong occurrence counts. Unchanged bytes of word/document.xml
    (including empty-tag style like <w:t></w:t>) are preserved byte-for-byte.
    Writes dst_docx atomically.
    """
    import re
    from xml.sax.saxutils import escape
    assert old != "", "empty old string forbidden"
    src_p = Path(src_docx)
    tmp_out = src_p.with_name(f".{src_p.name}.tmp_patch_{os.getpid()}.docx")
    esc_old = escape(old).encode("utf-8")
    esc_new = escape(new).encode("utf-8")
    need_preserve = new.startswith(" ") or new.endswith(" ") or new.startswith("\t") or new.endswith("\t")

    with zipfile.ZipFile(src_p) as zin:
        xml_bytes = zin.read("word/document.xml")
        # Schema + cross-run guard via lxml (never serialized back)
        doc = etree.fromstring(xml_bytes)
        node_hits = sum((t.text or "").count(old) for t in doc.iter(W + "t"))
        para_hits = 0
        for p in doc.iter(W + "p"):
            para_hits += "".join(t.text or "" for t in p.iter(W + "t")).count(old)
        if node_hits != expect_count or para_hits != expect_count:
            raise ValueError(f"replace_text guard: node_hits={node_hits}, para_hits={para_hits}, expect={expect_count} "
                             "(refuse cross-run span or wrong occurrence count)")

        # Raw-byte splice strictly inside <w:t>...</w:t> inner text (w:t never nests in OOXML)
        wt_re = re.compile(rb"(<w:t(?=[ >])[^>]*>)(.*?)(</w:t>)", re.DOTALL)
        pieces = []
        last = 0
        raw_hits = 0
        for m in wt_re.finditer(xml_bytes):
            cnt = m.group(2).count(esc_old)
            if not cnt:
                continue
            open_tag, inner, close_tag = m.group(1), m.group(2), m.group(3)
            if need_preserve and b"xml:space=" not in open_tag:
                open_tag = open_tag[:-1] + b' xml:space="preserve">'
            pieces.append(xml_bytes[last:m.start()])
            pieces.append(open_tag + inner.replace(esc_old, esc_new) + close_tag)
            last = m.end()
            raw_hits += cnt
        if raw_hits != expect_count:
            raise ValueError(f"replace_text raw splice count mismatch: raw={raw_hits}, expect={expect_count}")
        pieces.append(xml_bytes[last:])
        new_xml = b"".join(pieces)

        fd, tmpz = tempfile.mkstemp(prefix=".zpatch_", dir=str(tmp_out.parent))
        os.close(fd)
        try:
            with zipfile.ZipFile(tmpz, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = new_xml if item.filename == "word/document.xml" else zin.read(item.filename)
                    zout.writestr(item, data)
            os.replace(tmpz, tmp_out)
        except Exception:
            if os.path.exists(tmpz):
                os.remove(tmpz)
            raise
    atomic_copy_file(tmp_out, dst_docx)
    tmp_out.unlink(missing_ok=True)
    return {"old": old, "new": new, "count": raw_hits,
            "document_xml_sha256": sha256_bytes(new_xml)}
