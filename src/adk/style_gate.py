"""Chinese academic writing DNA distillation and style / de-code gate.

Privacy & copyright by construction: profiles store ONLY statistical indicators,
short phrase frequencies, four-character collocations and an English token
whitelist — never reference paragraphs or sentences. Snippets shown by the gate
come exclusively from the target document and are truncated to 80 characters.
"""
from __future__ import annotations

import json
import math
import re
from collections import Counter
from pathlib import Path

from lxml import etree

from . import common as adk_common
from . import opc as adk_opc
from . import text_docx as adk_text

W = adk_common.W
M = adk_common.M
W14 = adk_common.W14
PARSER = adk_common.PARSER

DEFAULT_CONNECTORS = [
    "本文", "通过", "基于", "针对", "其中", "因此", "从而", "进而", "同时", "此外",
    "考虑到", "对于", "当…时", "如图", "如表", "由式", "结果表明", "可以看出",
    "不同于", "与之相比", "为此", "具体而言", "需要指出",
]

DEFAULT_CODE_TERMS = [
    "twips", "dxa", "paraId", "tblPr", "tcPr", "pPr", "oMathPara", "eqArr", "nary",
    "m:m", "xml", "json", "YAML", "kwargs", "args", "stdout", "stderr", "limit_tw",
    "cfg", "manifest", "CLI", "GUI",
]

# Software names that are legitimate in engineering theses by default.
DEFAULT_SOFTWARE_WHITELIST = ["Python", "MATLAB", "C++", "Java"]

DEFAULT_CLICHE_LIST = ["赋能", "抓手", "众所周知", "不言而喻"]
DEFAULT_REPEAT_PHRASES = ["需要指出的是"]

_SENT_SPLIT_RE = re.compile(r"[。！？；]+")
_WS_RE = re.compile(r"\s+")
_TOKEN_RE = re.compile(r"[A-Za-z][A-Za-z0-9+.-]*")
_SNAKE_RE = re.compile(r"[A-Za-z]+_[A-Za-z0-9_]+")
_SUBSCRIPT_RE = re.compile(r"^[A-Za-z]_[0-9A-Za-z]{1,3}$")
_CAMEL_RE = re.compile(r"\b[a-z][A-Za-z0-9]*[A-Z][A-Za-z0-9]*\b")
_LOWER_PHRASE_RE = re.compile(r"\b[a-z]{2,}(?:\s+[a-z]{2,})+\b")
_CJK_RUN_RE = re.compile(r"[\u4e00-\u9fff]{4,}")
_REF_ITEM_RE = re.compile(r"^\s*\[\d+\]")


def _percentile(values: list[float], q: float) -> float:
    if not values:
        return 0.0
    s = sorted(values)
    if len(s) == 1:
        return float(s[0])
    pos = (len(s) - 1) * q
    lo = int(math.floor(pos))
    hi = int(math.ceil(pos))
    if lo == hi:
        return float(s[lo])
    return float(s[lo] + (s[hi] - s[lo]) * (pos - lo))


def _mean(values: list[float]) -> float:
    return float(sum(values) / len(values)) if values else 0.0


def _has_ancestor_tag(el, tag: str, stop=None) -> bool:
    anc = el.getparent()
    while anc is not None and anc is not stop:
        if anc.tag == tag:
            return True
        anc = anc.getparent()
    return False


def _nonmath_text(p) -> str:
    return "".join(t.text or "" for t in adk_text._nonmath_wt_nodes(p))


def _is_caption(text: str) -> bool:
    s = text.lstrip()
    return bool(re.match(r"^(图|表)(?:\s|　|\d)", s))


def _docx_reference_paras(path: Path, min_chars: int) -> tuple[list[str], str]:
    parts = adk_opc.read_parts(path)
    doc_xml = parts.get("word/document.xml")
    if doc_xml is None:
        raise ValueError(f"参考文档缺少 word/document.xml: {path}")
    root = etree.fromstring(doc_xml, PARSER)
    all_ps = list(root.iter(W + "p"))
    # Whitelist tokens can appear anywhere in the thesis (tables/captions included).
    all_visible_text = "\n".join("".join(t.text or "" for t in p.iter(W + "t")) for p in all_ps)

    kept: list[str] = []
    for p in all_ps:
        if _has_ancestor_tag(p, W + "tc"):
            continue
        raw_wt = "".join(t.text or "" for t in p.iter(W + "t"))
        nonmath = _nonmath_text(p).strip()
        math_txt = "".join(t.text or "" for t in p.iter(M + "t"))
        if math_txt and len(re.sub(r"\s+", "", math_txt)) > 0.4 * max(len(re.sub(r"\s+", "", raw_wt)), 1):
            continue
        if _is_caption(nonmath) or _REF_ITEM_RE.match(nonmath):
            continue
        # Skip styled headings where style name hints at heading/title.
        pstyle = p.find(W + "pPr/" + W + "pStyle")
        if pstyle is not None:
            val = (pstyle.get(W + "val") or "").lower()
            if "heading" in val or "标题" in val or "title" in val:
                continue
        if len(nonmath) < min_chars:
            continue
        kept.append(nonmath)
    return kept, all_visible_text


def _txt_lines(path: Path) -> list[str]:
    raw = path.read_text(encoding="utf-8-sig", errors="replace")
    out = []
    in_code_fence = False
    for line in raw.splitlines():
        s = line.strip()
        if s.startswith("```"):
            in_code_fence = not in_code_fence
            continue
        if in_code_fence or not s:
            continue
        if path.suffix.lower() == ".md":
            s = re.sub(r"^#{1,6}\s*", "", s).strip()
            if s.startswith("|") or re.fullmatch(r"[-:|\s]+", s):
                continue
        if s:
            out.append(s)
    return out


def _sentences_of(paras: list[str]) -> list[str]:
    sents = []
    for p in paras:
        for piece in _SENT_SPLIT_RE.split(p):
            s = _WS_RE.sub("", piece)
            if s:
                sents.append(s)
    return sents


def _as_paths(paths) -> list[Path]:
    if isinstance(paths, (str, Path)):
        return [Path(paths)]
    return [Path(p) for p in paths]


def distill_style(reference_paths, profile_out, spec: dict | None = None) -> dict:
    """Distill aggregate writing style statistics and token whitelist from reference works."""
    spec = spec or {}
    paths = _as_paths(reference_paths)
    if not paths:
        raise ValueError("reference_paths 为空")

    min_chars = int(spec.get("min_para_chars", 25))
    min_token_freq = int(spec.get("min_token_freq", 1))
    top_n = int(spec.get("top_n_connectors", spec.get("top_n", 30)))
    top_colloc = int(spec.get("top_collocations", 20))

    ref_paras: list[str] = []
    all_text_parts: list[str] = []
    for p in paths:
        if not p.is_file():
            raise FileNotFoundError(f"参考文件不存在: {p}")
        suffix = p.suffix.lower()
        if suffix == ".docx":
            paras, all_txt = _docx_reference_paras(p, min_chars)
            ref_paras.extend(paras)
            all_text_parts.append(all_txt)
        elif suffix in (".txt", ".md"):
            lines = _txt_lines(p)
            all_text_parts.append("\n".join(lines))
            ref_paras.extend(s for s in lines if len(s) >= min_chars and not _is_caption(s) and not _REF_ITEM_RE.match(s))
        else:
            raise ValueError(f"不支持的参考文件格式 {suffix} (支持 .docx/.txt/.md): {p}")

    all_text = "\n".join(all_text_parts)
    sents = _sentences_of(ref_paras)
    sent_lens = [float(len(s)) for s in sents]
    para_lens = [float(len(_WS_RE.sub("", p))) for p in ref_paras]

    # Connector / academic skeleton frequencies (phrase-level only, never full sentences).
    conn_counts: dict[str, int] = {}
    for conn in DEFAULT_CONNECTORS:
        if conn == "当…时":
            c = sum(len(re.findall(r"当[^。！？；，]{1,30}时", p)) for p in ref_paras)
        else:
            c = sum(p.count(conn) for p in ref_paras)
        if c > 0:
            conn_counts[conn] = c
    top_connectors = dict(sorted(conn_counts.items(), key=lambda kv: (-kv[1], kv[0]))[:top_n])

    # Frequent four-character CJK collocations (generic, max 4 chars each).
    colloc_counter: Counter[str] = Counter()
    for p in ref_paras:
        for run in _CJK_RUN_RE.findall(p):
            for i in range(len(run) - 3):
                colloc_counter[run[i:i + 4]] += 1
    min_colloc_freq = int(spec.get("min_collocation_freq", 2))
    collocation_items = [
        (k, v) for k, v in colloc_counter.items() if v >= min_colloc_freq
    ]
    collocation_items.sort(key=lambda kv: (-kv[1], kv[0]))
    four_char_collocations = dict(collocation_items[:top_colloc])

    # English / acronym whitelist: original casing forms, matched case-insensitively at gate time.
    tokens = _TOKEN_RE.findall(all_text)
    tok_counter = Counter(tokens)
    by_lower: dict[str, Counter] = {}
    for tok, cnt in tok_counter.items():
        by_lower.setdefault(tok.lower(), Counter())[tok] = cnt
    allowed_tokens = []
    for lower_tok, variants in sorted(by_lower.items()):
        if sum(variants.values()) >= min_token_freq:
            # Keep the most frequent original casing form.
            best = sorted(variants.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]
            allowed_tokens.append(best)

    cliche_candidates = list(dict.fromkeys(DEFAULT_CLICHE_LIST + ["闭环", "综上所述", "总而言之"]))
    cliche_counts = {c: all_text.count(c) for c in cliche_candidates if all_text.count(c) > 0}

    mean_sent = _mean(sent_lens)
    p50_sent = _percentile(sent_lens, 0.50)
    p90_sent = _percentile(sent_lens, 0.90)
    profile = {
        "version": 1,
        "stats": {
            "paras": len(ref_paras),
            "sentences": len(sents),
            "mean_sent_len": round(mean_sent, 2),
            "p50_sent_len": round(p50_sent, 2),
            "p90_sent_len": round(p90_sent, 2),
            "mean_para_len": round(_mean(para_lens), 2),
            "p90_para_len": round(_percentile(para_lens, 0.90), 2),
        },
        # Top-level mirrors for convenient downstream lookup.
        "paras": len(ref_paras),
        "sentences": len(sents),
        "mean_sent_len": round(mean_sent, 2),
        "p50_sent_len": round(p50_sent, 2),
        "p90_sent_len": round(p90_sent, 2),
        "mean_para_len": round(_mean(para_lens), 2),
        "p90_para_len": round(_percentile(para_lens, 0.90), 2),
        "top_connectors": top_connectors,
        "four_char_collocations": four_char_collocations,
        "allowed_tokens": allowed_tokens,
        "cliche_whitelist": [k for k in cliche_counts.keys()],
        "spec": {
            "min_para_chars": min_chars,
            "min_token_freq": min_token_freq,
            "top_n_connectors": top_n,
        },
    }
    adk_common.atomic_write_json(profile_out, profile)
    return {
        "ok": True,
        "profile": str(profile_out),
        "paras": len(ref_paras),
        "mean_sent_len": round(mean_sent, 2),
        "p90_sent_len": round(p90_sent, 2),
        "allowed_tokens": len(allowed_tokens),
    }


def _extract_target_paras(target_path: Path, spec: dict) -> list[tuple[str | None, str]]:
    """Return list of (para_id, visible_nonmath_text) for target checking."""
    min_chars = int(spec.get("min_para_chars", 0))
    inc = spec.get("include_regex")
    exc = spec.get("exclude_regex")
    inc_list = [inc] if isinstance(inc, str) else list(inc or [])
    exc_list = [exc] if isinstance(exc, str) else list(exc or [])
    para_ids = spec.get("para_ids")
    para_id_set = {str(x).upper() for x in para_ids} if para_ids else None

    raw: list[tuple[str | None, str]] = []
    suffix = target_path.suffix.lower()
    if suffix == ".docx":
        parts = adk_opc.read_parts(target_path)
        doc_xml = parts.get("word/document.xml")
        if doc_xml is None:
            raise ValueError(f"目标文档缺少 word/document.xml: {target_path}")
        root = etree.fromstring(doc_xml, PARSER)
        for p in root.iter(W + "p"):
            pid = adk_text._para_id_of(p)
            if para_id_set is not None and (pid or "").upper() not in para_id_set:
                continue
            txt = _nonmath_text(p).strip()
            raw.append((pid, txt))
    elif suffix in (".txt", ".md"):
        for s in _txt_lines(target_path):
            raw.append((None, s))
    else:
        raise ValueError(f"不支持的目标文件格式 {suffix} (支持 .docx/.txt/.md): {target_path}")

    out = []
    for pid, txt in raw:
        if not txt or len(txt) < min_chars:
            continue
        if inc_list and not any(re.search(pat, txt) for pat in inc_list):
            continue
        if exc_list and any(re.search(pat, txt) for pat in exc_list):
            continue
        out.append((pid, txt))
    return out


def _term_regex(term: str) -> re.Pattern:
    return re.compile(r"(?<![A-Za-z0-9_])" + re.escape(term) + r"(?![A-Za-z0-9_])", re.IGNORECASE)


def check_style(target_path, profile_path=None, spec: dict | None = None, report_path=None) -> dict:
    """Run code-term, AI-cliche and rhythm checks against target text."""
    spec = spec or {}
    target_path = Path(target_path)
    if not target_path.is_file():
        raise FileNotFoundError(f"目标文件不存在: {target_path}")

    profile = None
    ref_mean = None
    ref_p90 = None
    profile_tokens: list[str] = []
    cliche_whitelist: set[str] = set()
    if profile_path is not None:
        profile_path = Path(profile_path)
        if not profile_path.is_file():
            raise FileNotFoundError(f"profile 文件不存在: {profile_path}")
        profile = json.loads(profile_path.read_text(encoding="utf-8"))
        stats = profile.get("stats") if isinstance(profile.get("stats"), dict) else {}
        ref_mean = profile.get("mean_sent_len", stats.get("mean_sent_len"))
        ref_p90 = profile.get("p90_sent_len", stats.get("p90_sent_len"))
        profile_tokens = list(profile.get("allowed_tokens") or [])
        cliche_whitelist = set(profile.get("cliche_whitelist") or [])

    allowed_lower = {
        t.lower() for t in (
            list(profile_tokens)
            + list(DEFAULT_SOFTWARE_WHITELIST)
            + list(spec.get("allowed_tokens", []))
            + list(spec.get("whitelist", []))
            + list(spec.get("extra_whitelist", []))
        ) if isinstance(t, str)
    }

    code_terms = list(spec.get("code_terms", DEFAULT_CODE_TERMS)) + list(spec.get("extra_code_terms", []))
    code_patterns = [(term, _term_regex(term)) for term in code_terms if isinstance(term, str) and term]
    cliche_list = list(spec.get("cliche_list", DEFAULT_CLICHE_LIST))
    repeat_phrases = list(spec.get("repeat_phrases", DEFAULT_REPEAT_PHRASES))

    max_sent_chars = int(spec.get("max_sentence_chars", 180))
    max_long_allowed = int(spec.get("max_long_sentences", 0))
    max_hard_allowed = int(spec.get("max_hard_violations", 0))
    max_warnings = spec.get("max_warnings")
    tol_ratio = float(spec.get("sent_len_tol_ratio", 0.45))
    p90_ratio = float(spec.get("sent_len_p90_ratio", 1.5))
    min_eng_len = int(spec.get("min_english_word_len", 4))
    eng_hard = bool(spec.get("hard_english_words", False)) or spec.get("english_word_level") == "hard"

    paras = _extract_target_paras(target_path, spec)
    issues: list[dict] = []

    def _add(severity: str, itype: str, para_idx: int, pid: str | None, message: str, snippet: str = "") -> None:
        issues.append({
            "type": itype,
            "severity": severity,
            "para_index": para_idx,
            "para_id": pid,
            "message": message[:120],
            "snippet": snippet[:80],
        })

    all_sentence_lens: list[int] = []
    long_sentences: list[tuple[int, str | None, int, str]] = []

    for pidx, (pid, text) in enumerate(paras):
        # 1. snake_case identifiers (allow single-letter math subscripts like x_1).
        for m in _SNAKE_RE.finditer(text):
            tok = m.group(0)
            if _SUBSCRIPT_RE.match(tok) or tok.lower() in allowed_lower:
                continue
            _add("hard", "snake_case", pidx, pid, f"蛇形命名 {tok!r} 出现在正文中", text[max(0, m.start() - 20):m.end() + 40])

        # 2. camelCase identifiers (uppercase acronyms such as PCA do not match).
        for m in _CAMEL_RE.finditer(text):
            tok = m.group(0)
            if tok.lower() in allowed_lower:
                continue
            _add("hard", "camelCase", pidx, pid, f"驼峰代码标识符 {tok!r} 出现在正文中", text[max(0, m.start() - 20):m.end() + 40])

        # 3. Explicit code / OOXML formatting terms (case-insensitive, whitelist wins).
        hard_spans: list[tuple[int, int]] = []
        for term, pat in code_patterns:
            if term.lower() in allowed_lower:
                continue
            for m in pat.finditer(text):
                hard_spans.append((m.start(), m.end()))
                _add("hard", "code_terms", pidx, pid, f"代码/排版术语 {term!r} 不宜出现在正文", text[max(0, m.start() - 20):m.end() + 40])

        # Also avoid redundant soft warnings on spans already flagged as snake/camel.
        for m in _SNAKE_RE.finditer(text):
            hard_spans.append((m.start(), m.end()))
        for m in _CAMEL_RE.finditer(text):
            hard_spans.append((m.start(), m.end()))

        def _covered(s: int, e: int) -> bool:
            return any(s < he and e > hs for hs, he in hard_spans)

        # 4. Non-whitelisted English words / consecutive lowercase English phrases in Chinese prose.
        phrase_spans: list[tuple[int, int]] = []
        for m in _LOWER_PHRASE_RE.finditer(text):
            words = re.findall(r"[a-z]+", m.group(0))
            if all(w in allowed_lower for w in words):
                continue
            phrase_spans.append((m.start(), m.end()))
            _add("hard" if eng_hard else "warning", "english_word_in_cn", pidx, pid,
                 f"中文句中混入连续英文短语 {m.group(0)!r} (不在参考白名单)", text[max(0, m.start() - 16):m.end() + 32])

        for m in _TOKEN_RE.finditer(text):
            tok = m.group(0).rstrip(".")
            if len(tok) < min_eng_len:
                continue
            if tok.lower() in allowed_lower:
                continue
            if _covered(m.start(), m.end()):
                continue
            if any(s <= m.start() and m.end() <= e for s, e in phrase_spans):
                continue
            _add("hard" if eng_hard else "warning", "english_word_in_cn", pidx, pid,
                 f"正文出现白名单外英文词 {tok!r}（若非通用术语建议译为中文）", text[max(0, m.start() - 20):m.end() + 40])

        # 5. Gentle AI-cliche / repetitive-phrase checks (soft warnings).
        for c in cliche_list:
            if not c or c not in text:
                continue
            if c in cliche_whitelist:
                continue  # Reference thesis itself uses this expression.
            note = "（参考论文未使用该表达）" if profile is not None else ""
            _add("warning", "ai_cliche", pidx, pid, f"慎用套话/商业黑话 {c!r}{note}，建议改为具体学术表述", text)
        for rp in repeat_phrases:
            if rp and text.count(rp) >= 2:
                _add("warning", "ai_cliche", pidx, pid, f"口头禅 {rp!r} 单段重复 {text.count(rp)} 次", text)

        # 6. Formatting noise: repeated Chinese punctuation or >=2 consecutive spaces.
        if re.search(r"[，。；：！？、]{2,}", re.sub(r"……|——", "", text)) or re.search(r"[ ]{2,}", text):
            m = re.search(r"([，。；：！？、])\1+|[ ]{2,}", text)
            snip = text[max(0, (m.start() if m else 0) - 20):(m.end() if m else 0) + 40]
            _add("warning", "format_noise", pidx, pid, "检测到重复标点或非数学区连续多余空格", snip)

        # Sentence lengths for rhythm & long-sentence gate.
        for piece in _SENT_SPLIT_RE.split(text):
            s_clean = _WS_RE.sub("", piece)
            if not s_clean:
                continue
            L = len(s_clean)
            all_sentence_lens.append(L)
            if L > max_sent_chars:
                long_sentences.append((pidx, pid, L, piece))

    # Long sentences: first max_long_allowed tolerated as warnings, excess are hard.
    for i, (pidx, pid, L, raw_piece) in enumerate(long_sentences):
        sev = "warning" if i < max_long_allowed else "hard"
        _add(sev, "long_sentence", pidx, pid, f"超长句长度 {L} 字 > {max_sent_chars} 字，建议拆分", raw_piece[:70])

    # Rhythm comparison against distilled profile (soft warnings).
    mean_sent = _mean([float(x) for x in all_sentence_lens])
    p90_sent = _percentile([float(x) for x in all_sentence_lens], 0.90)
    if ref_mean and float(ref_mean) > 0 and all_sentence_lens:
        if abs(mean_sent - float(ref_mean)) / float(ref_mean) > tol_ratio:
            direction = "偏长" if mean_sent > float(ref_mean) else "偏短（碎句偏多）"
            _add("warning", "sent_len_deviation", -1, None,
                 f"平均句长 {mean_sent:.1f} 较参考均值 {float(ref_mean):.1f} {direction}（容差 ±{tol_ratio:.0%}）", "")
    if ref_p90 and float(ref_p90) > 0 and all_sentence_lens:
        if p90_sent > float(ref_p90) * p90_ratio:
            _add("warning", "sent_len_p90_high", -1, None,
                 f"P90 句长 {p90_sent:.1f} 高于参考 P90 ({float(ref_p90):.1f}) 的 {p90_ratio} 倍", "")

    hard_issues = [it for it in issues if it["severity"] == "hard"]
    warn_issues = [it for it in issues if it["severity"] == "warning"]
    hard_types: dict[str, int] = {}
    for it in hard_issues:
        hard_types[it["type"]] = hard_types.get(it["type"], 0) + 1
    hard_types = dict(sorted(hard_types.items()))

    hard_violations = len(hard_issues)
    n_warnings = len(warn_issues)
    passed = hard_violations <= max_hard_allowed
    if max_warnings is not None and n_warnings > int(max_warnings):
        passed = False

    ordered_for_top = hard_issues + warn_issues
    top_issues = [
        f"[{it['type']}] {it['message']} | {it['snippet']}"[:80]
        for it in ordered_for_top[:8]
    ]

    compact = {
        "pass": bool(passed),
        "paras": len(paras),
        "sentences": len(all_sentence_lens),
        "mean_sent_len": round(mean_sent, 2),
        "ref_mean_sent_len": round(float(ref_mean), 2) if ref_mean is not None else None,
        "p90_sent_len": round(p90_sent, 2),
        "ref_p90_sent_len": round(float(ref_p90), 2) if ref_p90 is not None else None,
        "hard_violations": hard_violations,
        "warnings": n_warnings,
        "hard_types": hard_types,
        "top_issues": top_issues,
    }
    if report_path is not None:
        adk_common.atomic_write_json(report_path, {
            **compact,
            "issues": issues,
            "target": str(target_path),
            "profile": str(profile_path) if profile_path is not None else None,
        })
    return compact
