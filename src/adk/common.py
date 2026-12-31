"""Shared OOXML constants, schema child ordering, atomic IO and compact CLI output."""
from __future__ import annotations

import ctypes
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

W = "{%s}" % W_NS
M = "{%s}" % M_NS
A = "{%s}" % A_NS
R = "{%s}" % R_NS
W14 = "{%s}" % W14_NS
MC = "{%s}" % MC_NS
REL = "{%s}" % REL_NS
CT = "{%s}" % CT_NS

NSMAP = {"w": W_NS, "m": M_NS, "r": R_NS, "a": A_NS, "w14": W14_NS}
PARSER = etree.XMLParser(remove_blank_text=False, huge_tree=True)

# ISO 29500 sequence orders (factual schema element order)
ORDERS = {
    "pPr": ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
            "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
            "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
            "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
            "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
            "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
            "sectPr", "pPrChange"],
    "tblPr": ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
              "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
              "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription",
              "tblPrChange"],
    "trPr": ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit",
             "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden", "ins", "del", "trPrChange"],
    "tcPr": ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap",
             "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers",
             "cellIns", "cellDel", "cellMerge", "tcPrChange"],
    "rPr": ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
            "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish",
            "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight",
            "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
            "eastAsianLayout", "specVanish", "oMath", "rPrChange"],
    "tblBorders": ["top", "left", "start", "bottom", "right", "end", "insideH", "insideV"],
    "tcBorders": ["top", "left", "start", "bottom", "right", "end", "insideH", "insideV"],
    "tblCellMar": ["top", "left", "start", "bottom", "right", "end"],
    "oMathParaPr": ["jc"],
    "mathPr": ["mathFont", "brkBin", "brkBinSub", "smallFrac", "dispDef", "lMargin", "rMargin",
               "defJc", "preSp", "postSp", "interSp", "intraSp", "wrapIndent", "wrapRight",
               "intLim", "naryLim"],
}


def localname(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def w_tag(local: str) -> str:
    return W + local if not local.startswith("{") else local


def m_tag(local: str) -> str:
    return M + local if not local.startswith("{") else local


def insert_ord(parent: etree._Element, child: etree._Element) -> etree._Element:
    """Insert child into parent respecting the ISO 29500 sequence order of parent's tag."""
    plocal = localname(parent)
    clocal = localname(child)
    order = ORDERS.get(plocal)
    parent.insert(len(parent), child)
    if not order or clocal not in order:
        return child
    target_rank = order.index(clocal)
    rank = {name: i for i, name in enumerate(order)}
    children = list(parent)
    for idx, ch in enumerate(children):
        if ch is child:
            continue
        r = rank.get(localname(ch), 10_000)
        if r > target_rank and ch.getparent() is parent:
            ch.addprevious(child)
            break
    return child


def ensure_child(parent: etree._Element, local_or_clark: str, ns: str = W_NS) -> etree._Element:
    tag = local_or_clark if local_or_clark.startswith("{") else f"{{{ns}}}{local_or_clark}"
    found = parent.find(tag)
    if found is not None:
        return found
    el = etree.Element(tag)
    return insert_ord(parent, el)


def wt_text(p: etree._Element) -> str:
    return "".join(t.text or "" for t in p.iter(W + "t"))


def mt_text(el: etree._Element) -> str:
    return "".join(t.text or "" for t in el.iter(M + "t"))


def full_text(p: etree._Element) -> str:
    return "".join(t.text or "" for t in p.iter(W + "t"))


def sha256_file(path: str | Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def clone_or_copy(src: str | Path, dst: str | Path) -> None:
    """APFS clonefile when available, otherwise normal file copy."""
    src, dst = str(src), str(dst)
    Path(dst).parent.mkdir(parents=True, exist_ok=True)
    if sys.platform == "darwin":
        try:
            libc = ctypes.CDLL("libc.dylib")
            if libc.clonefile(src.encode(), dst.encode(), 0) == 0:
                return
        except Exception:
            pass
    shutil.copy2(src, dst)


def atomic_write_json(path: str | Path, obj) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=path.name + ".", dir=str(path.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(obj, f, ensure_ascii=False, indent=1)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def atomic_write_bytes(path: str | Path, data: bytes) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=path.name + ".", dir=str(path.parent))
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def backup_file(src: str | Path, backup_dir: str | Path | None = None) -> str | None:
    src = Path(src)
    if not src.exists():
        return None
    import datetime
    bdir = Path(backup_dir) if backup_dir else src.parent / "backups"
    bdir.mkdir(parents=True, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out = bdir / f"{src.stem}_backup_{ts}{src.suffix}"
    clone_or_copy(src, out)
    return str(out)


def compact_stdout(status: str, **kv) -> None:
    """Print one compact line; structured values kept short so agent token cost stays tiny."""
    parts = [status]
    for k, v in kv.items():
        if isinstance(v, (dict, list)):
            s = json.dumps(v, ensure_ascii=False, separators=(",", ":"))
            if len(s) > 600:
                s = s[:600] + "…"
        else:
            s = str(v)
            if any(ch.isspace() for ch in s):
                s = json.dumps(s, ensure_ascii=False)
        parts.append(f"{k}={s}")
    print(" ".join(parts))


def replace_preserving_runs(paragraph: etree._Element, new_text: str) -> None:
    """Replace visible text of a normal text paragraph while keeping run structure & formatting.
    Refuses paragraphs containing math/drawings (caller must gate)."""
    runs_t = []
    for r in paragraph.iter(W + "r"):
        anc = r.getparent()
        in_math = False
        while anc is not None and anc is not paragraph:
            if anc.tag in (M + "oMath", M + "oMathPara"):
                in_math = True
                break
            anc = anc.getparent()
        if not in_math:
            for t in r.findall(W + "t"):
                runs_t.append(t)
    if not runs_t:
        raise ValueError("paragraph has no writable w:t runs")
    runs_t[0].text = new_text
    runs_t[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for t in runs_t[1:]:
        t.text = ""
