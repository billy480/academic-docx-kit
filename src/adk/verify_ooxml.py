"""Self-contained OOXML gate: MCE preprocessing + ISO 29500 XSD + semantic safety checks.

No external plugin code or paths required. Schemas are bundled under repo `schemas/`
(Apache-2.0; see schemas/LICENSE-Apache-2.0.txt and schemas/NOTICE.md).
"""
from __future__ import annotations

import copy
import re
from collections import Counter
from pathlib import Path
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

W = "{%s}" % W_NS
M = "{%s}" % M_NS
R = "{%s}" % R_NS
MC = "{%s}" % MC_NS

REPO_ROOT = Path(__file__).resolve().parents[2]
SCH = REPO_ROOT / "schemas"

_WML = SCH / "iso29500/wml.xsd"
ROOT_SCHEMA = {
    **{f"{{{W}}}{t}": _WML for t in (
        "document", "hdr", "ftr", "footnotes", "endnotes", "comments",
        "styles", "numbering", "settings", "fonts", "webSettings", "glossaryDocument")},
    "{http://schemas.microsoft.com/office/word/2012/wordml}commentsEx": SCH / "microsoft/wml-2012.xsd",
    "{http://schemas.microsoft.com/office/word/2012/wordml}people": SCH / "microsoft/wml-2012.xsd",
    "{http://schemas.microsoft.com/office/word/2016/wordml/cid}commentsIds": SCH / "microsoft/wml-cid-2016.xsd",
    "{http://schemas.microsoft.com/office/word/2018/wordml/cex}commentsExtensible": SCH / "microsoft/wml-cex-2018.xsd",
    "{http://schemas.openxmlformats.org/drawingml/2006/main}theme": SCH / "iso29500/dml-main.xsd",
    "{http://schemas.openxmlformats.org/drawingml/2006/chart}chartSpace": SCH / "iso29500/dml-chart.xsd",
    **{"{http://schemas.openxmlformats.org/drawingml/2006/diagram}" + t: SCH / "iso29500/dml-diagram.xsd"
       for t in ("dataModel", "layoutDef", "styleDef", "colorsDef")},
    f"{{{CT_NS}}}Types": SCH / "opc/opc-contentTypes.xsd",
    f"{{{REL_NS}}}Relationships": SCH / "opc/opc-relationships.xsd",
    "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}Properties":
        SCH / "iso29500/shared-documentPropertiesExtended.xsd",
    "{http://schemas.openxmlformats.org/officeDocument/2006/custom-properties}Properties":
        SCH / "iso29500/shared-documentPropertiesCustom.xsd",
}

_SCHEMA_CACHE: dict[str, etree.XMLSchema | None] = {}


def _get_schema(path: Path):
    key = str(path)
    if key not in _SCHEMA_CACHE:
        if not path.exists():
            _SCHEMA_CACHE[key] = None
        else:
            try:
                _SCHEMA_CACHE[key] = etree.XMLSchema(etree.parse(str(path)))
            except (etree.XMLSchemaParseError, etree.XMLSyntaxError, OSError):
                _SCHEMA_CACHE[key] = None
    return _SCHEMA_CACHE[key]


def _strip_tree_inplace(el: etree._Element, ignorable_uris: set[str], root_uri: str | None) -> None:
    # Resolve lexical mc:Ignorable on this element (prefixes -> URIs)
    ign_attr = el.get(MC + "Ignorable")
    if ign_attr:
        for prefix in ign_attr.split():
            uri = (el.nsmap or {}).get(prefix)
            if uri and uri != root_uri:
                ignorable_uris = ignorable_uris | {uri}

    for attr_name in list(el.attrib):
        a_q = etree.QName(attr_name)
        if a_q.namespace == MC_NS or (a_q.namespace and a_q.namespace in ignorable_uris and a_q.namespace != root_uri):
            del el.attrib[attr_name]

    for ch in list(el):
        if not isinstance(ch.tag, str):
            continue
        c_q = etree.QName(ch)
        # mc:AlternateContent -> take mc:Fallback branch children
        if c_q.namespace == MC_NS and c_q.localname == "AlternateContent":
            fb = ch.find(MC + "Fallback")
            if fb is not None:
                idx = list(el).index(ch)
                for fb_child in list(fb):
                    fb.remove(fb_child)
                    el.insert(idx, fb_child)
                    idx += 1
                    if isinstance(fb_child.tag, str):
                        _strip_tree_inplace(fb_child, ignorable_uris, root_uri)
            el.remove(ch)
            continue
        if c_q.namespace and c_q.namespace in ignorable_uris and c_q.namespace != root_uri:
            el.remove(ch)
            continue
        _strip_tree_inplace(ch, ignorable_uris, root_uri)


def mce_strip(root: etree._Element) -> etree._Element:
    c = copy.deepcopy(root)
    root_uri = etree.QName(c).namespace
    _strip_tree_inplace(c, set(), root_uri)
    # Drop any leftover mc: namespace attributes/elements (e.g. mc:ProcessContent attribute already removed)
    return c


def _norm_msg(msg: str) -> str:
    s = re.sub(r"0x[0-9a-fA-F]+", "0x", str(msg))
    s = re.sub(r"line \d+", "line N", s)
    return s[:220]


def _load_all(src) -> dict[str, bytes]:
    p = Path(src)
    if p.is_dir():
        return {str(f.relative_to(p)).replace("\\", "/"): f.read_bytes()
                for f in sorted(p.rglob("*")) if f.is_file()}
    import zipfile
    with zipfile.ZipFile(str(p)) as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


def _check_once(src, do_xsd: bool = True) -> tuple[list[str], list[str], int]:
    files = _load_all(src)
    xsd_bad: list[str] = []
    sem_bad: list[str] = []
    parsed: dict[str, etree._Element] = {}

    for name, data in files.items():
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                parsed[name] = etree.fromstring(data)
            except Exception as e:
                sem_bad.append(f"{name}: XML parse failed {e}")
                continue

    n_xsd = 0
    for name, root in parsed.items():
        schema_path = ROOT_SCHEMA.get(root.tag)
        if do_xsd and schema_path is not None:
            sch = _get_schema(schema_path)
            if sch is not None:
                cleaned = mce_strip(root)
                if not sch.validate(cleaned):
                    for err in sch.error_log[:30]:
                        xsd_bad.append(f"{name}: {err.message[:180]}")

    # paraId uniqueness
    for name, root in parsed.items():
        pids = [p.get("{http://schemas.microsoft.com/office/word/2010/wordml}paraId")
                for p in root.iter(W + "p")]
        pids = [x for x in pids if x]
        if len(pids) != len(set(pids)):
            sem_bad.append(f"{name}: duplicate w14:paraId ({len(pids)-len(set(pids))} duplicates)")

        # bookmark pairing and start-before-end order
        starts = Counter(b.get(W + "id") for b in root.iter(W + "bookmarkStart"))
        ends = Counter(b.get(W + "id") for b in root.iter(W + "bookmarkEnd"))
        if starts != ends:
            sem_bad.append(f"{name}: bookmarkStart/End mismatch")

    # document-specific checks
    doc = parsed.get("word/document.xml")
    if doc is not None:
        # fldChar begin/end balance
        types = [f.get(W + "fldCharType") for f in doc.iter(W + "fldChar")]
        depth = 0
        min_depth = 0
        for t in types:
            if t == "begin":
                depth += 1
            elif t == "end":
                depth -= 1
                min_depth = min(min_depth, depth)
        if depth != 0 or min_depth < 0:
            sem_bad.append(f"word/document.xml: fldChar imbalance depth={depth} min={min_depth}")

        # rels r:id/r:embed existence & targets
        rels_root = parsed.get("word/_rels/document.xml.rels")
        if rels_root is not None:
            rel_ids = {r.get("Id") for r in rels_root}
            for el in doc.iter():
                for ak in (R + "id", R + "embed", R + "link"):
                    v = el.get(ak)
                    if v and v not in rel_ids:
                        sem_bad.append(f"missing rel id {v}")
                        break
            part_set = set(files)
            for r in rels_root:
                target = r.get("Target", "")
                mode = r.get("TargetMode")
                if mode == "External" or not target or "://" in target or target.startswith("mailto:"):
                    continue
                if target.startswith("/"):
                    resolved = target.lstrip("/")
                else:
                    import posixpath
                    resolved = posixpath.normpath(posixpath.join("word", target))
                if resolved not in part_set:
                    sem_bad.append(f"missing rel target part {resolved}")

        # [Content_Types].xml coverage
        ct_root = parsed.get("[Content_Types].xml")
        if ct_root is not None:
            overrides = {o.get("PartName") for o in ct_root.iter(f"{{{CT_NS}}}Override")}
            defaults = {d.get("Extension", "").lower() for d in ct_root.iter(f"{{{CT_NS}}}Default")}
            for name in files:
                if name == "[Content_Types].xml" or name.endswith(".rels"):
                    continue
                if ("/" + name) not in overrides and name.rsplit(".", 1)[-1].lower() not in defaults:
                    sem_bad.append(f"[Content_Types] missing coverage for {name}")

    n_pass = sum(1 for name, root in parsed.items() if root.tag in ROOT_SCHEMA and not xsd_bad)
    # n_parts_xsd reported as count of parts routed to schema
    routed = sum(1 for root in parsed.values() if root.tag in ROOT_SCHEMA)
    return list(Counter(xsd_bad).keys()), list(Counter(sem_bad).keys()), routed


def verify_docx(src, baseline=None, expect_math_unchanged: bool = False, max_report: int = 5) -> dict:
    """Return compact verification dict. ok=True means zero new XSD/semantic errors."""
    bad_x, bad_s, routed = _check_once(src, do_xsd=True)
    base_x, base_s = [], []
    if baseline is not None:
        try:
            bx, bs, _ = _check_once(baseline, do_xsd=True)
            cx, cs = Counter(bx), Counter(bs)
            keep_x, keep_s = [], []
            for x in bad_x:
                if cx[x]:
                    cx[x] -= 1
                else:
                    keep_x.append(x)
            for s in bad_s:
                if cs[s]:
                    cs[s] -= 1
                else:
                    keep_s.append(s)
            bad_x, bad_s = keep_x, keep_s
            base_x, base_s = bx, bs
        except Exception as e:
            bad_s = bad_s + [f"baseline read failed: {e}"]

    math_eq = None
    if expect_math_unchanged and baseline is not None:
        f_cur, f_base = _load_all(src), _load_all(baseline)
        dc = etree.fromstring(f_cur["word/document.xml"])
        db = etree.fromstring(f_base["word/document.xml"])
        t_cur = [t.text or "" for t in dc.iter(M + "t")]
        t_base = [t.text or "" for t in db.iter(M + "t")]
        math_eq = (t_cur == t_base)
        if not math_eq:
            bad_s.append("math m:t sequence changed")

    ok = (len(bad_x) == 0 and len(bad_s) == 0)
    res = {
        "ok": ok,
        "xsd_new": len(bad_x),
        "sem_new": len(bad_s),
        "parts_xsd": routed,
        "xsd_sample": bad_x[:max_report],
        "sem_sample": bad_s[:max_report],
    }
    if math_eq is not None:
        res["math_equal"] = math_eq
    return res
