# -*- coding: utf-8 -*-
"""evidence.py — locator grammar, resolution and evidence-fidelity engine.

CONTRACT §8 module (owner: evidence-core).  Pure, deterministic, stdlib-only.
No I/O and no side effects at import time.

Public API (stable; consumed by gates D / E / F in validate.py)
==============================================================
    parse_locator(text)          -> {"kind","label","sub"}
    resolve(locator, paper)      -> {"ok","id","page","label","span_text","reason"}
    verbatim_in(quote, span)     -> bool           (whitespace normalisation only)
    numeric_tokens(text)         -> [NumToken(raw, value, unit), ...]
    check_fidelity(page_text, evidence_list, paper)
                                 -> {"ok","violations":[{"token","unit","locator","why"}],"stats":{...}}
    check_no_fabrication(outline, paper)
                                 -> {"ok","violations":[{"page","locator","kind","why"}],"stats":{...}}
    check_dangling(outline, paper)                    # gate D convenience
    check_outline(outline, paper)                     # {"D","E","F"} convenience
    page_text(page)                                   # claim + bullets, canonical order

*paper* is an already-parsed §4.2 ``paper.json`` dict; nothing here touches the disk.
*evidence_list* entries may be dicts (``{"locator","quote","kind"}``) or bare locator strings.

Locator grammar (all accepted spellings)
=======================================
    figure    Fig. 2 / Fig 2b / Figure 2 / Figures 2a-b / fig. S3 / F2
    table     Table 1 / Tab. 1 / Tbl. S1 / Tables 2 / T1
    section   Sec. 3.2 / Section 3.2 / §3.2 / "Section Methods" / S1
    equation  Eq. 1 / Eqn. (1) / Equation 2 / Eqs. 1-2 / E1
    page      p. 5 / pp. 5-6 / Page 5

Resolution span_text (what gate E checks a quote / number against)
==================================================================
CONTRACT r2 §4.2 is authoritative: ``paper.text`` is the single normalised
concatenation of the source, every ``text_span=[start,end]`` is an offset pair into
it, ``paper.page_texts[N-1]`` is the text of page N, and ``figures[].span_text`` /
``tables[].span_text`` are what a quote is compared against.  Resolution order is:

    figure    figures[].span_text; else label + caption + referencing paragraphs
    table     tables[].span_text;  else label + caption + flattened cells
    equation  label + the equation text + referencing paragraphs
    section   paper.text[s:e] from sections[].text_span; else its paragraphs
    page      paper.page_texts[N-1]; else pages[].text_span; else page paragraphs

Text assembled by this module is only a fallback for a paper.json that omits those
r2 fields, so a resolver never silently returns an empty span.

Violation ``why`` strings are named and machine-parsable, e.g.
``locator_does_not_resolve: label_not_in_paper: no figure 9 (paper has 1, 2, 3, 4)``,
``quote_not_verbatim_in_span``, ``numeric_token_absent_from_cited_spans``,
``numeric_formatting_differs_from_source: source has "1,234"``,
``unit_missing_in_page_text: source has "1.5 mM"``,
``schematic_figure_presented_as_data``.

Number scanning notes
=====================
* A digit sequence directly preceded by an alphanumeric character is not a token
  ("p53", "IL-6", "H2O2", "OD600" are identifiers, not quantities).
* The page's own locator strings and bracketed citation markers are removed before
  scanning, so the "2" of "Fig. 2b" is never reported as a fabricated number.
* Bare 4-digit years 1900-2099 preceded by a citation context ("et al.", "(", ",")
  are skipped and counted in ``stats.skipped`` with reason ``citation_year``.
"""

from __future__ import annotations

import collections
import json
import re
import sys

sys.dont_write_bytecode = True

VERSION = "r1"

__all__ = [
    "VERSION",
    "NumToken",
    "norm_ws",
    "verbatim_in",
    "parse_locator",
    "resolve",
    "numeric_tokens",
    "check_fidelity",
    "check_no_fabrication",
    "check_dangling",
    "check_outline",
    "page_text",
    "text_slice",
]


# --------------------------------------------------------------------------- #
# normalisation
# --------------------------------------------------------------------------- #

_WS_RE = re.compile(r"\s+", re.UNICODE)


def norm_ws(text):
    """Collapse every run of unicode whitespace to one space and strip the ends."""
    if text is None:
        return ""
    return _WS_RE.sub(" ", str(text)).strip()


def verbatim_in(quote, span_text):
    """True iff *quote* is a substring of *span_text* modulo whitespace only."""
    q = norm_ws(quote)
    if not q:
        return False
    return q in norm_ws(span_text)


# --------------------------------------------------------------------------- #
# locator grammar
# --------------------------------------------------------------------------- #

_KIND_ALIASES = (
    ("figure", ("figures", "figure", "figs", "fig")),
    ("table", ("tables", "table", "tbls", "tbl", "tab")),
    ("equation", ("equations", "equation", "eqns", "eqn", "eqs", "eq")),
    ("section", ("sections", "section", "secs", "sec")),
    ("page", ("pages", "page", "pp", "p")),
)
# CJK aliases: the organizer's cases are Chinese-authored, so 图 1 / 表 2 / 式 (3) / 页 5
# must be citable.  Longest first so 公式 wins over 式 and 章节 over 节.
_KIND_ALIASES_CJK = (
    ("equation", ("公式", "式")),
    ("figure", ("图",)),
    ("table", ("表",)),
    ("section", ("章节", "节")),
    ("page", ("页",)),
)
_WORD_KIND = {}
for _k, _aliases in _KIND_ALIASES:
    for _w in _aliases:
        _WORD_KIND[_w] = _k
for _k, _aliases in _KIND_ALIASES_CJK:
    for _w in _aliases:
        _WORD_KIND[_w] = _k
_ID_PREFIX_KIND = {"f": "figure", "t": "table", "e": "equation", "s": "section", "p": "page"}

_NUMBER_RE = re.compile(r"^\s*(s\s*\d+|\d+(?:\.\d+)*)", re.IGNORECASE)
_PANEL_RE = re.compile(r"^\s*\(?([a-z])(?:\s*[-–—]\s*([a-z]))?\)?", re.IGNORECASE)
_BARE_ID_RE = re.compile(r"^(f|t|e|s|p)\s*\.?\s*(s?\d+[a-z]?(?:\s*[-–]\s*[a-z])?)$", re.IGNORECASE)
_STRIP_BRACKETS_RE = re.compile(r"^[\[\(]\s*|\s*[\]\)]$")
_SECTION_NUMBER_RE = re.compile(r"^\s*(\d+(?:\.\d+)*)")
_LEAD_WORD_RE = re.compile(r"^([A-Za-z]+)\s*\.?\s*[,:]?\s*(.*)$", re.DOTALL)
_LEAD_CJK_RE = re.compile(r"^(公式|章节|图|表|式|节|页)\s*\.?\s*[:：]?\s*(.*)$", re.DOTALL)
_CJK_ORDINAL_RE = re.compile(r"^第\s*(\d+(?:\.\d+)*)\s*(章节|节|页)\s*(.*)$", re.DOTALL)
_CJK_SEARCH_RE = re.compile(r"(公式|章节|图|表|式|节|页)")
_LATIN_SEARCH_RE = re.compile(
    r"\b(figures|figure|figs|fig|tables|table|tbls|tbl|tab|equations|equation|eqns|eqn"
    r"|eqs|eq|sections|section|secs|sec|pages|page|pp|p)\b\.?", re.IGNORECASE)


def _split_number(number):
    """Normalise a parsed number: 's3' -> 'S3', ' 2 ' -> '2'."""
    n = str(number).replace(" ", "")
    if n[:1].lower() == "s" and n[1:].isdigit():
        return "S" + n[1:]
    return n


def _locate_kind(cooked, raw):
    """(kind, rest) from any accepted spelling; (None, "") when unrecognised.

    Handles a leading kind word (latin or CJK), ``第 3 节`` / ``第 2 页``, a kind word
    appearing later in the string ("as shown in Fig. 2"), and bare id forms (F2/T1).
    """
    m = _CJK_ORDINAL_RE.match(cooked)
    if m:
        kind = "page" if m.group(2) == "页" else "section"
        return kind, (m.group(1) + " " + norm_ws(m.group(3))).strip()
    m = _LEAD_CJK_RE.match(cooked)
    if m:
        return _WORD_KIND.get(m.group(1)), m.group(2).strip()
    m = _LEAD_WORD_RE.match(cooked)
    if m:
        kind = _WORD_KIND.get(m.group(1).lower())
        if kind:
            return kind, m.group(2).strip()
    best = None
    for rx in (_CJK_SEARCH_RE, _LATIN_SEARCH_RE):
        m2 = rx.search(cooked)
        if m2 and (best is None or m2.start() < best[0]):
            best = (m2.start(), m2.end(), m2.group(1))
    if best is not None:
        kind = _WORD_KIND.get(best[2]) or _WORD_KIND.get(best[2].lower())
        if kind:
            return kind, cooked[best[1]:].strip()
    m = _BARE_ID_RE.match(raw)
    if m:
        return _ID_PREFIX_KIND[m.group(1).lower()], m.group(2).strip()
    return None, ""


def _parse_full(text):
    """Rich locator parse.  Returns None when nothing parseable is found."""
    raw = norm_ws(text)
    if not raw:
        return None
    cooked = norm_ws(raw.replace("§", " sec "))
    kind, rest = _locate_kind(cooked, raw)
    if kind is None:
        return {"kind": None, "label": None, "sub": None, "number": None,
                "title": None, "raw": raw}
    rest = _STRIP_BRACKETS_RE.sub("", rest).strip()
    number = None
    title = None
    sub = None
    label = None
    if kind == "section":
        mn = _NUMBER_RE.match(rest)
        if mn:
            number = _split_number(mn.group(1))
            title = norm_ws(rest[mn.end():]) or None
        else:
            title = norm_ws(rest) or None
        if number and title:
            label = "Section %s %s" % (number, title)
        elif number:
            label = "Section %s" % number
        elif title:
            label = "Section %s" % title
    else:
        mn = _NUMBER_RE.match(rest)
        if not mn:
            return {"kind": kind, "label": None, "sub": None, "number": None,
                    "title": None, "raw": raw}
        number = _split_number(mn.group(1))
        mp = _PANEL_RE.match(rest[mn.end():])
        if mp:
            sub = mp.group(1).lower()
            if mp.group(2):
                sub += "-" + mp.group(2).lower()
        label = {"figure": "Figure ", "table": "Table ", "equation": "Equation ",
                 "page": "Page "}.get(kind, "") + number
    return {"kind": kind, "label": label, "sub": sub, "number": number,
            "title": title, "raw": raw}


def parse_locator(text):
    """Grammar entry point: text -> {"kind","label","sub"} (all None when unparsable)."""
    info = _parse_full(text)
    if not info:
        return {"kind": None, "label": None, "sub": None}
    return {"kind": info["kind"], "label": info["label"], "sub": info["sub"]}


# --------------------------------------------------------------------------- #
# number scanning
# --------------------------------------------------------------------------- #

_NUM_SRC = r"(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+\.\d+|\.\d+|\d+)"
_EXP_SRC = (r"(?:\^\s*[-−+]?\d+"
            r"|\s*[×x]\s*10\s*(?:\^?\s*[-−+]?\d+|[⁻⁺]?[⁰¹²³⁴⁵⁶⁷⁸⁹]+)"
            r"|[eE][-+]?\d+|[⁻⁺]?[⁰¹²³⁴⁵⁶⁷⁸⁹]+)")
_PFX_SRC = r"(?:[pP]\s*[<>=]\s*|[nN]\s*=\s*|<=|>=|≤|≥|±|\+|-|−|~|≈|<|>)"
_UNIT_SRC = r"[A-Za-zµμ°%‰²³][A-Za-z0-9µμ°%/·.²³\-]*"
_SCAN_RE = re.compile(
    r"(?P<pfx>" + _PFX_SRC + r")?"
    r"(?P<num>" + _NUM_SRC + r")"
    r"(?P<exp>" + _EXP_SRC + r")?"
    r"(?P<unit>[ \u00a0]?[\-‑]?" + _UNIT_SRC + r")?"
)

_SUP_DIGITS = {
    "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4",
    "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9",
    "⁻": "-", "⁺": "+",
}

# SI prefixes and bases let the scanner recognise e.g. mM / µL / kHz / mg/mL
# without a hand-maintained list; _UNIT_EXTRAS covers counts and customary units.
_UNIT_PREFIXES = ("da", "Y", "Z", "E", "P", "T", "G", "M", "k", "h", "d", "c",
                  "m", "u", "µ", "μ", "n", "p", "f", "a", "z", "y")
_UNIT_BASES = {"m", "g", "L", "l", "s", "A", "V", "W", "J", "K", "N", "C", "F",
               "Hz", "Pa", "Wb", "T", "H", "S", "Bq", "Gy", "Sv", "lm", "lx",
               "mol", "kat", "Da", "bar", "atm", "eV", "B", "G", "q", "M", "t", "d",
               "Å", "Ω", "ohm"}
_UNIT_EXTRAS = {
    "%", "‰", "°", "°c", "°f", "fold", "x", "×", "u", "iu", "cfu", "pfu", "rpm",
    "cpm", "dpm", "min", "mins", "h", "hr", "hrs", "d", "day", "days", "wk",
    "week", "weeks", "month", "months", "yr", "yrs", "y", "year", "years",
    "s-1", "h-1", "min-1", "ppm", "ppb", "ppt", "wt%", "vol%", "mol%", "v/v",
    "w/v", "w/w", "psi", "torr", "ntu", "a.u.", "au", "rfu", "od", "od600",
    "cells", "events", "counts", "reads", "copies", "patients", "subjects",
    "mice", "rats", "samples", "replicates", "trials", "runs", "frames",
    "images", "slices", "fields", "spots", "wells", "colonies", "clones",
    "genes", "proteins", "peptides", "bases", "pairs", "kbp", "bp", "kb", "mb",
    "gb", "nt", "aa", "mosm", "osmol", "eq", "equiv", "orfu", "fiu", "miu",
    "alu", "lux", "lx", "db", "dbm",
    # Magnitude words. Without these, "850 million" scans as the bare number 850 with no
    # unit, so "850 billion" matched the source's "850" digits exactly and the 1000x error
    # passed gate E with no violation at all (red-team finding RT-02, reproduced by lead).
    "thousand", "million", "billion", "trillion", "mn", "bn",
}
_UNIT_EXTRAS_CI = frozenset(u.lower() for u in _UNIT_EXTRAS)
_UNIT_STOP = frozenset((
    "in", "at", "to", "of", "as", "by", "is", "are", "was", "were", "and", "or",
    "the", "a", "an", "be", "it", "we", "he", "she", "they", "no", "not", "on",
    "so", "if", "do", "does", "am", "pm", "vs", "et", "al", "per", "has", "had",
    "for", "with", "from", "that", "this", "than", "then", "but", "its", "our",
    "may", "can", "will", "also", "when", "where", "which", "while", "about",
))


def _is_unit_simple(u):
    if not u:
        return False
    if u.lower() in _UNIT_EXTRAS_CI or u in _UNIT_EXTRAS:
        return True
    if u in _UNIT_BASES:
        return True
    for p in _UNIT_PREFIXES:
        if u.startswith(p) and len(u) > len(p) and u[len(p):] in _UNIT_BASES:
            return True
    return False


def _is_unit(cand):
    u = norm_ws(cand)
    if not u or len(u) > 12 or u.lower() in _UNIT_STOP:
        return False
    if "/" in u:
        left, right = u.split("/", 1)
        return _is_unit_simple(left) and _is_unit_simple(right)
    return _is_unit_simple(u)


def _to_value(numtext, exptext):
    """Numeric value.  ``10^-3`` is 10**-3; ``1.5x10^-3`` is a mantissa x power."""
    try:
        val = float(str(numtext).replace(",", ""))
    except (TypeError, ValueError):
        return None
    if not exptext:
        return val
    compact = re.sub(r"\s+", "", str(exptext))
    mantissa_mode = ("×10" in compact or "x10" in compact or "X10" in compact
                     or re.match(r"^[eE][-+]?\d+$", compact) is not None)
    e = compact.replace("×10", "").replace("x10", "").replace("X10", "")
    for k, d in _SUP_DIGITS.items():
        e = e.replace(k, d)
    e = e.replace("^", "").replace("−", "-").strip()
    if e[:1] in ("e", "E"):
        e = e[1:]
    e = e.replace("+", "")
    try:
        ei = int(e)
    except ValueError:
        return val
    if abs(ei) > 100:
        return val
    try:
        if mantissa_mode:
            return val * (10.0 ** ei)
        return val ** ei
    except (OverflowError, ZeroDivisionError, ValueError):
        return val


_Hit = collections.namedtuple(
    "_Hit", "raw value unit start end numtext exptext pfx"
)
NumToken = collections.namedtuple("NumToken", "raw value unit")


def _scan(text):
    """Internal rich scan: list of ``_Hit`` with character offsets."""
    s = str(text or "")
    hits = []
    pos = 0
    n = len(s)
    while pos < n:
        m = _SCAN_RE.match(s, pos)
        if not m or not m.group("num"):
            pos += 1
            continue
        if m.start() > 0 and s[m.start() - 1].isalnum():
            pos = max(pos + 1, m.end("num"))
            continue
        numtext = m.group("num")
        exptext = m.group("exp") or ""
        unit_raw = m.group("unit") or ""
        dash = ""
        had_space = False
        u = unit_raw
        if u[:1] in (" ", "\u00a0"):
            had_space = True
            u = u[1:]
        if u[:1] in ("-", "‑"):
            dash = "-"
            u = u[1:]
        pfx = m.group("pfx") or ""
        num_start = m.start("num")
        num_end = m.end("exp") or m.end("num")
        unit = ""
        if u:
            # a sentence-final period must not turn "mM" into the non-unit "mM."
            stripped = u.rstrip(".,;:")
            if stripped and stripped != u and _is_unit(stripped):
                cand, tail = stripped, u[len(stripped):]
            elif _is_unit(u):
                cand, tail = u, ""
            else:
                cand, tail = "", ""
            if cand and cand.lower() not in _UNIT_STOP:
                unit = cand
                pos = max(m.end() - len(tail), num_end, pos + 1)
            else:
                pos = max(num_end, pos + 1)
        else:
            pos = max(num_end, pos + 1)
        raw = re.sub(r"\s+", "", pfx) + numtext + re.sub(r"\s+", "", exptext)
        if unit:
            if dash:
                raw += "-" + unit
            elif had_space:
                raw += " " + unit
            else:
                raw += unit
        hits.append(_Hit(raw=raw, value=_to_value(numtext, exptext), unit=unit,
                         start=num_start, end=num_end, numtext=numtext,
                         exptext=exptext, pfx=pfx))
    return hits


def numeric_tokens(text):
    """All numeric tokens in *text* as ``NumToken(raw, value, unit)`` tuples."""
    return [NumToken(h.raw, h.value, h.unit) for h in _scan(text)]


def _unit_key(u):
    s = norm_ws(u).replace("μ", "µ")
    # Singularise a plain English plural so a page's "1.8 day" matches a source's "1.8 days".
    # Without this, the value+unit guard in check_fidelity turns a legitimate plural into a
    # violation (caught by selftest's clean_all_pass case). The rule is symmetric and never
    # touches abbreviations such as "s" (seconds), "ss", or units ending in "s" that are
    # themselves the canonical form ("kbp", "osmol").
    if len(s) > 3 and s.endswith("s") and not s.endswith("ss"):
        base = s[:-1]
        if base and base.lower() not in _UNIT_STOP:
            s = base
    return s


def _same_value(a, b):
    if a is None or b is None:
        return a is None and b is None
    if a == b:
        return True
    scale = max(1.0, abs(a), abs(b))
    return abs(a - b) <= 1e-9 * scale


# --------------------------------------------------------------------------- #
# paper index + resolution
# --------------------------------------------------------------------------- #

_SPAN_MAX = 8000
_REF_PARA_LIMIT = 3


def _item_number(item, kind):
    """Canonical number for a paper item: label first, then id ('F2' -> '2')."""
    lab = item.get("label")
    if lab:
        info = _parse_full(lab)
        if info and info.get("number") and (info.get("kind") in (None, kind)):
            return info["number"]
    iid = item.get("id")
    if iid:
        m = re.match(r"^[A-Za-z]*\s*(s?\d+)\b", str(iid).strip(), re.IGNORECASE)
        if m:
            return _split_number(m.group(1))
    return None


def _sort_key(item):
    return (item.get("page") or 0, str(item.get("id") or ""), str(item.get("label") or ""))


def _index(paper):
    paper = paper or {}
    idx = {
        "figure": {}, "table": {}, "equation": {},
        "section_by_id": {}, "section_by_num": {}, "section_list": [],
        "paras_by_page": {}, "paras_by_section": {},
    }
    for kind, key in (("figure", "figures"), ("table", "tables"),
                      ("equation", "equations")):
        for it in (paper.get(key) or []):
            if not isinstance(it, dict):
                continue
            num = _item_number(it, kind)
            if num:
                idx[kind].setdefault(num, []).append(it)
    for kind in ("figure", "table", "equation"):
        for lst in idx[kind].values():
            lst.sort(key=_sort_key)
    for s in (paper.get("sections") or []):
        if not isinstance(s, dict):
            continue
        idx["section_list"].append(s)
        sid = s.get("id")
        if sid is not None:
            idx["section_by_id"][str(sid).strip().lower()] = s
        mnum = _SECTION_NUMBER_RE.match(str(s.get("title") or ""))
        if mnum:
            idx["section_by_num"].setdefault(mnum.group(1), s)
    idx["section_list"].sort(key=lambda s: (s.get("page") or 0, str(s.get("id") or "")))
    for p in (paper.get("paragraphs") or []):
        if not isinstance(p, dict):
            continue
        pg = p.get("page")
        if pg is not None:
            idx["paras_by_page"].setdefault(pg, []).append(p)
        sec = p.get("section_id")
        if sec is not None:
            idx["paras_by_section"].setdefault(str(sec).strip().lower(), []).append(p)
    for key in ("paras_by_page", "paras_by_section"):
        for lst in idx[key].values():
            lst.sort(key=lambda p: (p.get("page") or 0, str(p.get("id") or "")))
    return idx


def _clip(text):
    t = str(text or "")
    return t if len(t) <= _SPAN_MAX else t[:_SPAN_MAX]


def _item_caption(item):
    cap = item.get("caption")
    if cap:
        return str(cap)
    return ""


def _flatten_cells(item):
    cells = item.get("cells")
    if not cells:
        return ""
    rows = []
    for row in cells[:20]:
        if isinstance(row, (list, tuple)):
            rows.append(" | ".join(norm_ws(c) for c in row[:12]))
        else:
            rows.append(norm_ws(row))
    return "\n".join(rows)


def _ref_paras(idx, kind, number, limit=_REF_PARA_LIMIT):
    word = {"figure": r"fig(?:ure)?s?\.?", "table": r"tab(?:le)?s?\.?",
            "equation": r"eq(?:uation)?s?\.?"}.get(kind)
    if not word or not number:
        return []
    pat = re.compile(r"\b" + word + r"\s*\.?\s*\(?\s*" + re.escape(str(number)) + r"\b",
                     re.IGNORECASE)
    out = []
    for lst in idx["paras_by_page"].values():
        for p in lst:
            if pat.search(str(p.get("text") or "")):
                out.append(str(p.get("text") or ""))
                if len(out) >= limit:
                    return out
    return out


def _text_slice(paper, span):
    """paper.text[s:e] for a §4.2 r2 text_span; None when unusable."""
    text = paper.get("text")
    if not isinstance(text, str) or not text or not span:
        return None
    try:
        start = int(span[0])
        end = int(span[1])
    except (TypeError, ValueError, IndexError):
        return None
    if start < 0 or end <= start or start >= len(text):
        return None
    return text[start:min(end, len(text))]


def text_slice(paper, span):
    """Public form of the §4.2 r2 span slicer: ``paper.text[start:end]`` or ''."""
    return _text_slice(paper, span) or ""


def _span_for(idx, paper, kind, item):
    # r2: figures[].span_text / tables[].span_text are authoritative.
    raw_span = item.get("span_text")
    if isinstance(raw_span, str) and raw_span.strip():
        return _clip(raw_span)
    parts = []
    lab = item.get("label")
    if lab:
        parts.append(str(lab))
    if kind == "table":
        cap = _item_caption(item)
        if cap:
            parts.append(cap)
        flat = _flatten_cells(item)
        if flat:
            parts.append(flat)
    elif kind == "figure":
        cap = _item_caption(item)
        if cap:
            parts.append(cap)
        parts.extend(_ref_paras(idx, "figure", _item_number(item, "figure")))
    elif kind == "equation":
        txt = item.get("text")
        if txt:
            parts.append(str(txt))
        parts.extend(_ref_paras(idx, "equation", _item_number(item, "equation")))
    return _clip("\n".join(x for x in parts if x))


def _page_span(idx, paper, page):
    # r2: page_texts[N-1] first (index 0 == page 1), then pages[].text_span.
    page_texts = paper.get("page_texts")
    if isinstance(page_texts, list) and isinstance(page, int) and 1 <= page <= len(page_texts):
        pt = page_texts[page - 1]
        if isinstance(pt, str) and pt.strip():
            return _clip(pt)
    for pe in (paper.get("pages") or []):
        if isinstance(pe, dict) and pe.get("page") == page:
            sliced = _text_slice(paper, pe.get("text_span"))
            if sliced:
                return _clip(sliced)
    parts = []
    for p in idx["paras_by_page"].get(page, []):
        txt = p.get("text")
        if txt:
            parts.append(str(txt))
    items = []
    for kind, key in (("figure", "figures"), ("table", "tables"), ("equation", "equations")):
        for it in (paper.get(key) or []):
            if isinstance(it, dict) and it.get("page") == page:
                items.append((str(it.get("id") or ""), kind, it))
    items.sort()
    for _iid, kind, it in items:
        lab = it.get("label")
        if lab:
            parts.append(str(lab))
        if kind == "table":
            flat = _flatten_cells(it)
            if flat:
                parts.append(flat)
        elif kind == "equation":
            txt = it.get("text")
            if txt:
                parts.append(str(txt))
        else:
            cap = _item_caption(it)
            if cap:
                parts.append(cap)
    return _clip("\n".join(x for x in parts if x))


def _section_span(idx, paper, sec):
    # r2: sections[].text_span indexes paper.text.
    sliced = _text_slice(paper, sec.get("text_span"))
    if sliced:
        return _clip(sliced)
    parts = []
    sid = str(sec.get("id") or "").strip().lower()
    for p in idx["paras_by_section"].get(sid, []):
        txt = p.get("text")
        if txt:
            parts.append(str(txt))
    if not parts and sec.get("page") is not None:
        return _page_span(idx, paper, sec.get("page"))
    return _clip("\n".join(parts))


def _fail(reason, label=None, page=None, iid=None):
    return {"ok": False, "id": iid, "page": page, "label": label,
            "span_text": "", "reason": reason}


def _resolve_with_index(locator, paper, idx):
    out = {"ok": False, "id": None, "page": None, "label": None,
           "span_text": "", "reason": None}
    if isinstance(locator, dict):
        locator = locator.get("locator") or locator.get("label") or ""
    raw = norm_ws(locator)
    if not raw:
        out["reason"] = "empty_locator"
        return out
    info = _parse_full(raw)
    if info is None:
        out["reason"] = "unparsable_locator"
        return out
    kind = info.get("kind")
    out["label"] = info.get("label")
    if kind is None:
        out["reason"] = "unknown_locator_kind: %s" % raw
        return out

    if kind == "page":
        num = info.get("number")
        if not num or not num.isdigit():
            out["reason"] = "locator_number_missing"
            return out
        pg = int(num)
        out["id"] = "P%d" % pg
        out["page"] = pg
        pc = paper.get("page_count")
        if pc is not None:
            try:
                pcn = int(pc)
                if pg < 1 or pg > pcn:
                    # failure: never leave a half-filled id/page for a caller that
                    # forgets to check `ok`.
                    out["id"] = None
                    out["page"] = None
                    out["reason"] = ("page_out_of_range: page %d outside 1..%d"
                                     % (pg, pcn))
                    return out
            except (TypeError, ValueError):
                pass
        out["span_text"] = _page_span(idx, paper, pg)
        out["ok"] = True
        return out

    if kind == "section":
        sec = None
        num = info.get("number")
        if num:
            sec = idx["section_by_num"].get(str(num))
        title = info.get("title")
        if sec is None and title:
            tl = title.strip().lower()
            for s in idx["section_list"]:
                st = str(s.get("title") or "").strip().lower()
                if st and (tl == st or tl in st or st in tl):
                    sec = s
                    break
        if sec is None and title:
            sec = idx["section_by_id"].get(title.strip().lower())
        if sec is None and num and not title and num.isdigit():
            # "Section 3" against an unnumbered paper: ordinal interpretation.
            n = int(num)
            if 1 <= n <= len(idx["section_list"]):
                sec = idx["section_list"][n - 1]
        if sec is None:
            have = ", ".join(str(s.get("id") or s.get("title") or "?")
                             for s in idx["section_list"]) or "none"
            out["reason"] = "section_not_found: no section %s (paper has %s)" % (raw, have)
            return out
        out["id"] = sec.get("id")
        out["page"] = sec.get("page")
        out["label"] = sec.get("title") or info.get("label")
        out["span_text"] = _section_span(idx, paper, sec)
        out["ok"] = True
        return out

    # figure / table / equation
    num = info.get("number")
    if not num:
        out["reason"] = "locator_number_missing"
        return out
    cands = idx[kind].get(num) or []
    if not cands:
        have = ", ".join(sorted(idx[kind].keys())) or "none"
        out["reason"] = ("label_not_in_paper: no %s %s (paper has %s)"
                         % (kind, num, have))
        return out
    item = cands[0]
    out["id"] = item.get("id")
    out["page"] = item.get("page")
    out["label"] = item.get("label") or info.get("label")
    out["span_text"] = _span_for(idx, paper, kind, item)
    out["ok"] = True
    return out


def resolve(locator, paper):
    """Resolve one locator against *paper*.  Never raises for missing parts."""
    return _resolve_with_index(locator, paper, _index(paper))


# --------------------------------------------------------------------------- #
# evidence lists / page text
# --------------------------------------------------------------------------- #

def _as_evidence_list(evidence):
    if not evidence:
        return []
    if isinstance(evidence, dict):
        evidence = evidence.get("evidence")
        if evidence is None:
            return []
    out = []
    for e in evidence:
        if isinstance(e, dict):
            out.append(e)
        elif isinstance(e, str):
            out.append({"locator": e})
    return out


def page_text(page):
    """Canonical page body text: the claim followed by every bullet text."""
    if not isinstance(page, dict):
        return ""
    parts = [page.get("claim") or ""]
    for b in (page.get("bullets") or []):
        if isinstance(b, dict):
            parts.append(b.get("text") or "")
        elif isinstance(b, str):
            parts.append(b)
    return norm_ws(" ".join(str(p) for p in parts if p))


def _outline_pages(outline):
    if not isinstance(outline, dict):
        return []
    pages = [p for p in (outline.get("pages") or []) if isinstance(p, dict)]
    if all(p.get("index") is not None for p in pages):
        pages = sorted(pages, key=lambda p: p.get("index"))
    return pages


_CITE_RE = re.compile(r"\[\s*\d+(?:\s*[,;–\-]\s*\d+)*\s*\]")


def _strip_locators(page_text_value, evs, extra_labels=()):
    """Remove the page's own locator strings, their canonical labels and citation
    markers before scanning numbers: a label number is validated by gates D/F, not E."""
    t = norm_ws(page_text_value)
    drop = []
    for e in evs:
        loc = e.get("locator") if isinstance(e, dict) else e
        drop.append(norm_ws(loc))
        info = _parse_full(loc)
        if info and info.get("label"):
            drop.append(norm_ws(info["label"]))
    for lab in extra_labels:
        drop.append(norm_ws(lab))
    for s in sorted(set(x for x in drop if x), key=len, reverse=True):
        t = t.replace(s, " ")
    return norm_ws(_CITE_RE.sub(" ", t))


def _resolved_labels(evs, paper, idx):
    """Canonical labels of everything the page cites (used for number-stripping)."""
    labels = []
    for e in evs:
        loc = e.get("locator") if isinstance(e, dict) else e
        res = _resolve_with_index(loc, paper, idx)
        if res.get("ok") and res.get("label"):
            labels.append(res["label"])
    return labels


def _skip_reason(hit, text):
    if hit.value is None:
        return "unparsable_value"
    if hit.unit:
        return None
    val = hit.value
    if float(val).is_integer() and 1900 <= int(val) <= 2099:
        left = text[max(0, hit.start - 16):hit.start]
        if re.search(r"(et\s+al\.?|\(|,)\s*$", left, re.IGNORECASE):
            return "citation_year"
    return None


def _find_value_in_spans(hit, spans):
    """(span_index, hit) for the same value; exact-unit match wins."""
    best = None
    for i, span in enumerate(spans):
        for sh in _scan(span):
            if _same_value(sh.value, hit.value):
                if _unit_key(sh.unit) == _unit_key(hit.unit):
                    return (i, sh)
                if best is None:
                    best = (i, sh)
    return best


# --------------------------------------------------------------------------- #
# gates D / E / F
# --------------------------------------------------------------------------- #

def check_fidelity(page_text_value, evidence_list, paper):
    """Gate E: quotes verbatim in their span; every page number verbatim in the spans."""
    evs = _as_evidence_list(evidence_list)
    idx = _index(paper)
    violations = []
    spans = []
    locators = []
    quotes = []
    for e in evs:
        loc = e.get("locator") if isinstance(e, dict) else e
        locn = norm_ws(loc)
        res = _resolve_with_index(loc, paper, idx)
        if not res["ok"]:
            violations.append({
                "token": None, "unit": None, "locator": locn,
                "why": "locator_does_not_resolve: " + str(res.get("reason") or "unresolved")})
            continue
        spans.append(res.get("span_text") or "")
        locators.append(locn)
        quote = norm_ws(e.get("quote")) if isinstance(e, dict) else ""
        if quote:
            quotes.append(quote)
            if not verbatim_in(quote, res.get("span_text")):
                violations.append({"token": None, "unit": None, "locator": locn,
                                   "why": "quote_not_verbatim_in_span"})
        else:
            violations.append({"token": None, "unit": None, "locator": locn,
                               "why": "quote_missing"})

    allowed_set = set()
    for s in list(spans) + list(quotes):
        for h in _scan(s):
            allowed_set.add(norm_ws(h.raw))
    allowed_sub = norm_ws("\n".join(list(spans) + list(quotes)))
    # Scanned source tokens, used by the guarded substring acceptance below.
    allowed_tokens = list(_scan(allowed_sub))

    strip_labels = [res_label for res_label in _resolved_labels(evs, paper, idx)]
    scan_text = _strip_locators(page_text_value, evs, strip_labels)
    stats = {
        "page_text_chars": len(norm_ws(page_text_value)),
        "evidence": len(evs), "resolved": len(spans), "span_chars": len(allowed_sub),
        "tokens_total": 0, "tokens_checked": 0, "tokens_ok": 0, "tokens_skipped": 0,
        "skipped": [], "violations": len(violations),
    }
    hits = _scan(scan_text)
    stats["tokens_total"] = len(hits)
    if not spans:
        for h in hits:
            violations.append({"token": h.raw, "unit": h.unit,
                               "locator": ";".join(locators),
                               "why": "no_cited_span_available"})
        stats["violations"] = len(violations)
        return {"ok": not violations, "violations": violations, "stats": stats}
    loc_all = ";".join(locators)
    for h in hits:
        skip = _skip_reason(h, scan_text)
        if skip:
            stats["tokens_skipped"] += 1
            stats["skipped"].append({"token": h.raw, "why": skip})
            continue
        stats["tokens_checked"] += 1
        rawn = norm_ws(h.raw)
        if rawn and rawn in allowed_set:
            stats["tokens_ok"] += 1
            continue
        if rawn and len(rawn) >= 4 and rawn in allowed_sub:
            # A bare character-substring match is NOT sufficient evidence. This branch used to
            # accept any >=4-character page token contained in the cited text, which let a WRONG
            # number pass: "2,500 cells" against source "12,500 cells", "0.823" against "0.8234",
            # "1,000 reads" against "51,000 reads" all reported ok=True with zero violations, so
            # gate E's promise ("a page must not display a number it cannot cite") was defeated.
            # (Red-team finding RT-01; independently reproduced by the lead.)
            # The substring form is kept only for genuine layout artefacts (a line break inside a
            # source token), and must additionally agree on numeric VALUE and unit.
            if any(
                _unit_key(s2.unit) == _unit_key(h.unit) and _values_equal(s2.value, h.value)
                for s2 in allowed_tokens
            ):
                stats["tokens_ok"] += 1
                continue
        found = _find_value_in_spans(h, spans)
        if found is not None:
            i, src = found
            loc = locators[i] if i < len(locators) else loc_all
            if _unit_key(src.unit) == _unit_key(h.unit):
                why = 'numeric_formatting_differs_from_source: source has "%s"' % src.raw
            elif not h.unit:
                why = 'unit_missing_in_page_text: source has "%s"' % src.raw
            else:
                why = 'unit_differs_from_source: source has "%s"' % src.raw
            violations.append({"token": h.raw, "unit": h.unit, "locator": loc, "why": why})
            continue
        violations.append({"token": h.raw, "unit": h.unit, "locator": loc_all,
                           "why": "numeric_token_absent_from_cited_spans"})
    stats["violations"] = len(violations)
    return {"ok": not violations, "violations": violations, "stats": stats}


def _measurement_text(page):
    return page_text(page)


def _values_equal(a, b, rel=1e-9):
    """Numeric equality for the value/unit fidelity comparison.

    Deliberately exact to a relative tolerance: a *different* value is a violation even when
    the page's token is a character substring of the source's token.
    """
    try:
        fa, fb = float(a), float(b)
    except (TypeError, ValueError):
        return False
    return abs(fa - fb) <= max(rel, rel * max(abs(fa), abs(fb)))


def check_dangling(outline, paper):
    """Gate D: every non-title page cites >= 1 locator that resolves; zero dangling refs."""
    idx = _index(paper)
    violations = []
    cited = 0
    pages = _outline_pages(outline)
    for p in pages:
        if p.get("role") == "title":
            continue
        resolved_here = 0
        for e in _as_evidence_list(p.get("evidence")):
            loc = e.get("locator") if isinstance(e, dict) else e
            locn = norm_ws(loc)
            res = _resolve_with_index(loc, paper, idx)
            if res["ok"]:
                resolved_here += 1
                cited += 1
            else:
                violations.append({
                    "page": p.get("index"), "locator": locn,
                    "why": "dangling_reference: " + str(res.get("reason") or "unresolved")})
        if resolved_here == 0:
            violations.append({"page": p.get("index"), "locator": None,
                               "why": "no_resolving_evidence_locator"})
    return {"ok": not violations, "violations": violations,
            "stats": {"pages": len(pages), "cited_resolved": cited}}


def _asset_id(asset):
    s = norm_ws(asset)
    if not s or s.lower() in ("none", "null", "n/a"):
        return None
    m = re.match(r"^(f|t|e)\s*(\d+)$", s, re.IGNORECASE)
    if m:
        return m.group(1).upper() + m.group(2)
    m2 = re.search(r"fig[-_]?([A-Za-z]?\d+)", s, re.IGNORECASE)
    if m2:
        return "F" + m2.group(1)
    m3 = re.search(r"tab(?:le)?[-_]?([A-Za-z]?\d+)", s, re.IGNORECASE)
    if m3:
        return "T" + m3.group(1)
    if s.lower().endswith((".png", ".jpg", ".jpeg", ".svg", ".emf")):
        return s
    return s


def _find_assets(paper, asset_id):
    """(figure_item|None, table_item|None) whose id/label/asset_path match *asset_id*."""
    if not asset_id:
        return (None, None)
    aid = norm_ws(asset_id).lower()
    fig = tab = None
    for it in (paper.get("figures") or []):
        if not isinstance(it, dict):
            continue
        keys = (str(it.get("id") or "").lower(), norm_ws(it.get("label") or "").lower(),
                str(it.get("asset_path") or "").lower())
        if aid == keys[0] or aid == keys[1] or aid in keys[2] or any(k and k in aid for k in keys[:2]):
            fig = it
            break
    for it in (paper.get("tables") or []):
        if not isinstance(it, dict):
            continue
        keys = (str(it.get("id") or "").lower(), norm_ws(it.get("label") or "").lower())
        if aid == keys[0] or aid == keys[1]:
            tab = it
            break
    return (fig, tab)


def check_no_fabrication(outline, paper):
    """Gate F: cited labels exist; the declared visual mode matches the real asset kind."""
    idx = _index(paper)
    violations = []
    n_vis = 0
    pages = _outline_pages(outline)
    for p in pages:
        i = p.get("index")
        for e in _as_evidence_list(p.get("evidence")):
            loc = e.get("locator") if isinstance(e, dict) else e
            locn = norm_ws(loc)
            info = _parse_full(locn)
            res = _resolve_with_index(locn, paper, idx)
            if not res["ok"]:
                violations.append({
                    "page": i, "locator": locn,
                    "kind": info.get("kind") if info else None,
                    "why": "cited_label_absent_from_paper: "
                           + str(res.get("reason") or "unresolved")})
        vis = p.get("visual") or {}
        mode = vis.get("mode")
        asset_id = _asset_id(vis.get("asset"))
        if mode and mode != "none":
            n_vis += 1
        fig, tab = _find_assets(paper, asset_id)
        kinds_of_page = " ".join([page_text(p) or ""])
        has_measurement = any(h.unit for h in _scan(kinds_of_page))
        if mode == "schematic" and asset_id:
            if tab is not None:
                violations.append({"page": i, "locator": None, "kind": "visual",
                                   "why": "visual_mode_schematic_but_asset_is_table: %s" % asset_id})
            elif fig is not None:
                if str(fig.get("kind") or "") in ("raster", "vector"):
                    violations.append({"page": i, "locator": None, "kind": "visual",
                                       "why": "schematic_visual_points_to_data_asset: %s" % asset_id})
                elif has_measurement:
                    violations.append({"page": i, "locator": None, "kind": "visual",
                                       "why": "schematic_visual_carries_quantity_claims: %s" % asset_id})
        if mode == "figure" and tab is not None:
            violations.append({"page": i, "locator": None, "kind": "visual",
                               "why": "visual_mode_figure_but_asset_is_table: %s" % asset_id})
        if mode == "table" and fig is not None:
            violations.append({"page": i, "locator": None, "kind": "visual",
                               "why": "visual_mode_table_but_asset_is_figure: %s" % asset_id})
        if mode == "figure" and fig is not None and has_measurement:
            if str(fig.get("kind") or "").lower() == "schematic":
                violations.append({"page": i, "locator": None, "kind": "visual",
                                   "why": "schematic_figure_presented_as_data: %s" % asset_id})
    return {"ok": not violations, "violations": violations,
            "stats": {"pages": len(pages), "visuals": n_vis,
                      "violations": len(violations)}}


def check_outline(outline, paper):
    """Convenience wrapper: {"D","E","F"} gate reports for an outline.json dict."""
    pages = _outline_pages(outline)
    d = check_dangling(outline, paper)
    f = check_no_fabrication(outline, paper)
    e_viol = []
    e_stats = {"pages_checked": 0, "tokens_checked": 0, "violations": 0}
    for p in pages:
        if p.get("role") == "title":
            continue
        e_stats["pages_checked"] += 1
        rep = check_fidelity(page_text(p), _as_evidence_list(p.get("evidence")), paper)
        for v in rep["violations"]:
            vv = dict(v)
            vv["page"] = p.get("index")
            e_viol.append(vv)
        e_stats["tokens_checked"] += rep["stats"].get("tokens_checked", 0)
    e_stats["violations"] = len(e_viol)
    return {"D": d, "E": {"ok": not e_viol, "violations": e_viol, "stats": e_stats}, "F": f}


# --------------------------------------------------------------------------- #
# CLI (one JSON object on stdout; exit 0 ok / 1 violations / 2 usage / 3 failed)
# --------------------------------------------------------------------------- #

def _load_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _emit(obj, code):
    sys.stdout.write(json.dumps(obj, ensure_ascii=False, sort_keys=True) + "\n")
    return code


def _cli(argv):
    import argparse
    ap = argparse.ArgumentParser(prog="evidence.py", description="evidence engine (stdlib only)")
    sub = ap.add_subparsers(dest="cmd")
    p_tok = sub.add_parser("tokens", help="numeric_tokens(text)")
    p_tok.add_argument("--text", default=None)
    p_tok.add_argument("--file", default=None)
    p_res = sub.add_parser("resolve", help="resolve(locator, paper)")
    p_res.add_argument("--locator", required=True)
    p_res.add_argument("--paper", required=True)
    p_fid = sub.add_parser("fidelity", help="check_fidelity(page_text, evidence, paper)")
    p_fid.add_argument("--page-text", dest="page_text", required=True)
    p_fid.add_argument("--evidence", default=None, help="JSON string or file path")
    p_fid.add_argument("--paper", required=True)
    p_fab = sub.add_parser("fabrication", help="check_no_fabrication(outline, paper)")
    p_fab.add_argument("--outline", required=True)
    p_fab.add_argument("--paper", required=True)
    args = ap.parse_args(argv)
    try:
        if args.cmd == "tokens":
            text = args.text
            if args.file:
                with open(args.file, "r", encoding="utf-8") as fh:
                    text = fh.read()
            toks = [{"raw": t.raw, "value": t.value, "unit": t.unit}
                    for t in numeric_tokens(text or "")]
            return _emit({"cmd": "tokens", "n": len(toks), "tokens": toks}, 0)
        if args.cmd == "resolve":
            paper = _load_json(args.paper)
            res = resolve(args.locator, paper)
            return _emit({"cmd": "resolve", "locator": args.locator, "result": res},
                         0 if res["ok"] else 1)
        if args.cmd == "fidelity":
            paper = _load_json(args.paper)
            evidence = args.evidence or "[]"
            if evidence.lstrip()[:1] not in ("[", "{"):
                evidence = _load_json(evidence)
            else:
                evidence = json.loads(evidence)
            rep = check_fidelity(args.page_text, evidence, paper)
            rep = {"cmd": "fidelity", "ok": rep["ok"], "violations": rep["violations"],
                   "stats": rep["stats"]}
            return _emit(rep, 0 if rep["ok"] else 1)
        if args.cmd == "fabrication":
            outline = _load_json(args.outline)
            paper = _load_json(args.paper)
            rep = check_no_fabrication(outline, paper)
            rep = {"cmd": "fabrication", "ok": rep["ok"], "violations": rep["violations"],
                   "stats": rep["stats"]}
            return _emit(rep, 0 if rep["ok"] else 1)
    except (OSError, ValueError, TypeError, KeyError) as exc:
        return _emit({"cmd": args.cmd, "status": "failed",
                      "error": "%s: %s" % (type(exc).__name__, exc)}, 3)
    ap.print_help(sys.stderr)
    return 2


if __name__ == "__main__":
    sys.exit(_cli(sys.argv[1:]))
