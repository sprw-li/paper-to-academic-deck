# -*- coding: utf-8 -*-
"""outline.py — build ``work/outline.json`` (§4.5) from content ⊕ paper ⊕ constraints.

CONTRACT §8 module (owner: evidence-core).  stdlib only, deterministic, no I/O and
no side effects at import time.

CLI
===
    python outline.py build --work W [--out O] [--max-pages N]
    python outline.py check --work W

``build`` reads ``work/content.json`` (the only LLM-authored file), ``work/paper.json``
(§4.2, rev r2: ``text``/``page_texts``/``pages[].text_span``/``figures[].span_text``)
and ``work/constraints.json``, resolves every ``evidence[].locator`` through
``evidence.py``, fills ``resolved`` + ``verified``, then writes ``work/outline.json``
in the exact §4.5 key order (and mirrors it to ``<out>/outline.json`` when ``--out``
names a different directory).

When ``content.json`` is absent the ``autoplan`` fallback derives a defensible page
plan from the paper itself (roles title / problem / method / evidence / conclusion /
limitation): every claim and bullet is a **verbatim excerpt** of the cited source, no
number is ever invented, and every page whose evidence cannot be resolved carries the
reason in its ``uncertainty`` list.

Density (§5/§6 gate C): exactly one claim per page, claim <= 120 chars, <= 6 bullets,
bullet <= 90 chars, >= 1 bullet per non-title page.  A page with more than 6 bullets is
split into continuation pages (``role`` unchanged, ``claim`` suffixed ``(cont.)``) while
the page count stays within ``slide_count_max``; when the cap forbids the split the page
is trimmed and every dropped string is recorded in ``uncertainty``.

Exit codes (§8): 0 ok / 1 partial / 2 usage / 3 failed.  One JSON object on stdout.

Additive keys this module emits beyond the §4.5 listing (all consumed by sibling
modules already, announced to the lead — see the task report):
    ``mainline``        read by pptx.py (result.json summary / gate B fallback)
    ``subtitle``        read by deck.py (title slide subtitle)
    ``checks.uncertainty``  read by pptx.py (result.json uncertainty)
    ``evidence[].section``  the section title behind a page-level locator (autoplan)
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys

sys.dont_write_bytecode = True

try:                                    # script mode: scripts/ is sys.path[0]
    import evidence as _ev
except ImportError:                     # pragma: no cover - imported as a package
    from . import evidence as _ev

VERSION = "r1"

__all__ = ["VERSION", "build", "check", "autoplan", "main"]

# ---------------------------------------------------------------- constants

CLAIM_MAX = 120
BULLETS_MAX = 6
BULLET_CHARS_MAX = 90
QUOTE_MAX = 400
ALT_MAX = 200

CONTENT_ROLES = ("title", "problem", "method", "evidence", "conclusion",
                 "limitation", "summary")
REQUIRED_ROLES = ("problem", "method", "evidence", "conclusion")

LAYOUT_BY_ROLE = {
    "title": "Title Slide",
    "problem": "Title and Content",
    "method": "Title and Content",
    "evidence": "Title and Content",
    "conclusion": "Title and Content",
    "limitation": "Title and Content",
    "summary": "Title and Content",
}

AUTOPLAN_VISUAL_MAX = 6                # figures + tables turned into their own pages

# Uncertainty kinds that mean something was lost or could not be established.  They
# downgrade ``build``/``check`` to "partial"; everything else (autoplan was used, a
# title was derived, bullets were budgeted, a page cites several sections, an asset is
# a page crop) is informational and does not.
LOSS_KINDS = frozenset((
    "trimmed_claim", "trimmed_bullet_text", "trimmed_bullet_truncated_by_cap",
    "dropped_page", "dropped_continuation_page", "over_cap", "no_evidence_locator",
    "missing_claim", "unknown_role", "evidence_without_locator", "asset_absent",
    "role_coverage_incomplete", "no_source_text", "deck_title_missing",
    "quote_not_verbatim", "unresolved_locator", "uncitable_number",
    "dropped_uncitable_bullet",
))


# ---------------------------------------------------------------- tiny helpers

def _pjoin(*parts):
    return os.path.join(*parts)


def _read_json(path):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return None


def _write_json(path, obj):
    parent = os.path.dirname(os.path.abspath(path))
    if parent and not os.path.isdir(parent):
        os.makedirs(parent, exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)
        fh.write("\n")
    return path


def _emit(obj, code):
    sys.stdout.write(json.dumps(obj, ensure_ascii=False, sort_keys=False) + "\n")
    return code


def _trim(text, limit):
    """Whitespace-normalised prefix of *text* that stays a verbatim substring."""
    t = _ev.norm_ws(text)
    if not t:
        return ""
    if len(t) <= limit:
        return t
    cut = t[:limit]
    space = cut.rfind(" ")
    if space >= max(8, int(limit * 0.5)):
        cut = cut[:space]
    cut = cut.strip(" ,;:.·-–—")
    # Never end a trimmed string on a bare number: cutting "… 41.2 % …" down to "… 41.2" leaves a
    # page token whose unit is missing, which gate E correctly reports as a unit violation
    # (observed on a CJK case: 41.2 / 2.0 / 0.05 were each separated from their mg/L or %).
    # Backing off one more word keeps the number with its unit and stays inside the length cap.
    if cut and re.search(r"\d$", cut):
        sp = cut.rfind(" ")
        if sp > 0:
            cut = cut[:sp].strip(" ,;:.·-–—")
    return cut


_SENT_RE = re.compile(r"(?<=[.!?])\s+(?=[A-Z0-9(\[])")


def _sentences(text):
    t = _ev.norm_ws(text)
    if not t:
        return []
    parts = _SENT_RE.split(t)
    return [_ev.norm_ws(p) for p in parts if _ev.norm_ws(p)]


def _cont_claim(claim):
    base = _trim(claim, max(1, CLAIM_MAX - len(" (cont.)")))
    if base.lower().endswith("(cont.)"):
        return base
    return (base + " (cont.)").strip()


def _mk_page(index, role, claim, bullets, evidence, visual, notes, layout=None,
             uncertainty=None):
    return {
        "index": index,
        "role": role,
        "claim": claim,
        "bullets": bullets,
        "evidence": evidence,
        "visual": visual,
        "notes": notes,
        "layout": layout if layout is not None else LAYOUT_BY_ROLE.get(role, "Title and Content"),
        "capacity": {},
        "uncertainty": list(uncertainty or []),
    }


def _mk_visual(asset="none", mode="none", alt_text=""):
    return {"asset": asset or "none", "mode": mode or "none", "alt_text": alt_text or ""}


def _mk_evidence(locator, kind, quote, section=None):
    ev = {"locator": locator, "kind": kind, "resolved": None, "quote": quote,
          "verified": False}
    if section:
        # additive provenance: the section a page-level locator points into.  Not a
        # §4.5 key, but it keeps 章节 traceability without depending on a resolver
        # that only understands numbered section locators.
        ev["section"] = section
    return ev


def _coerce_bullet(raw):
    if isinstance(raw, dict):
        return {"text": _ev.norm_ws(raw.get("text")), "level": _level(raw.get("level"))}
    if isinstance(raw, str):
        return {"text": _ev.norm_ws(raw), "level": 0}
    return {"text": "", "level": 0}


def _level(value):
    try:
        lv = int(value)
    except (TypeError, ValueError):
        return 0
    return lv if lv >= 0 else 0


# ---------------------------------------------------------------- paper reading

def _clean_title(title):
    return _ev.norm_ws(re.sub(r"^\s*\d+(?:\.\d+)*[\.\)]?\s*", "", str(title or "")))


_ROLE_KEYWORDS = (
    ("limitation", ("limitation", "limitations", "future work", "caveat", "caveats",
                    "open question", "open questions", "threat")),
    ("conclusion", ("conclusion", "conclusions", "concluding", "discussion",
                    "summary", "outlook", "perspective", "perspectives")),
    ("method", ("method", "methods", "methodology", "approach", "experiment",
                "experiments", "preparation", "protocol", "procedure", "materials",
                "setup", "apparatus", "model", "framework", "system", "design",
                "implementation", "workflow", "pipeline", "instrumentation")),
    ("evidence", ("result", "results", "finding", "findings", "evaluation",
                  "performance", "benchmark", "benchmarks", "measurement",
                  "measurements", "validation", "assessment", "comparison",
                  "observations", "characterisation", "characterization")),
    ("problem", ("introduction", "background", "motivation", "problem", "overview",
                 "abstract", "related work", "objective", "objectives", "aim", "aims",
                 "hypothesis", "context", "literature")),
)


def _role_of_title(title):
    t = _clean_title(title).lower()
    if not t:
        return None
    for role, words in _ROLE_KEYWORDS:
        for word in words:
            if re.search(r"\b" + re.escape(word) + r"\b", t):
                return role
    return None


# Back-matter headings carry no mainline content.  They must not inherit a content
# role from a preceding section (that is how "References" ended up cited on a problem
# page of the case2 run).
_BACK_MATTER = (
    "references", "reference list", "bibliography", "acknowledg", "acknowledgements",
    "acknowledgments", "funding", "conflict of interest", "competing interests",
    "author contributions", "data availability", "abbreviations", "abbreviation",
    "supporting information", "supplementary information", "supplementary material",
    "appendix", "appendices", "supplementary",
)


def _is_back_matter(title_key):
    t = _ev.norm_ws(title_key).strip().lower()
    if not t:
        return False
    return any(t == w or t.startswith(w) for w in _BACK_MATTER)


def _section_roles(paper):
    """section id -> role, with child sections inheriting the nearest ancestor role."""
    secs = [s for s in (paper.get("sections") or []) if isinstance(s, dict)]
    order = sorted(enumerate(secs), key=lambda t: (t[1].get("page") or 0, t[0]))
    roles = {}
    last_by_level = {}
    for _i, sec in order:
        if _is_back_matter(_clean_title(sec.get("title") or "")):
            continue
        role = _role_of_title(sec.get("title") or "")
        lvl = sec.get("level")
        try:
            lvl = int(lvl)
        except (TypeError, ValueError):
            lvl = 1
        if role is None:
            for lv in sorted(last_by_level, reverse=True):
                if lv <= lvl:
                    role = last_by_level[lv]
                    break
        if role:
            last_by_level[lvl] = role
            sid = sec.get("id")
            if sid is not None:
                roles[str(sid)] = role
    return roles, order


def _section_body(paper, sec):
    """Whitespace-normalised body text of one section (title prefix removed)."""
    raw = _ev.text_slice(paper, sec.get("text_span"))
    if raw:
        title = _ev.norm_ws(sec.get("title"))
        if title and raw.lower().startswith(title.lower()):
            raw = raw[len(title):]
        return _ev.norm_ws(raw)
    sid = str(sec.get("id") or "").strip().lower()
    parts = []
    for p in (paper.get("paragraphs") or []):
        if isinstance(p, dict) and str(p.get("section_id") or "").strip().lower() == sid:
            if _ev.norm_ws(p.get("text")):
                parts.append(p["text"])
    if parts:
        return _ev.norm_ws(" ".join(parts))
    if sec.get("page") is not None:
        page_texts = paper.get("page_texts")
        pg = sec.get("page")
        if isinstance(page_texts, list) and isinstance(pg, int) and 1 <= pg <= len(page_texts):
            return _ev.norm_ws(page_texts[pg - 1])
    return ""


def _section_locator(sec):
    title = _ev.norm_ws(sec.get("title"))
    if title:
        return "Section %s" % title
    return "Section %s" % (sec.get("id") or "?")


def _derive_title(paper):
    """Deck title: explicit field, else the paper's leading title line."""
    for key in ("title", "deck_title", "paper_title"):
        if _ev.norm_ws(paper.get(key)):
            return _ev.norm_ws(paper[key]), None
    text = _ev.norm_ws(paper.get("text"))
    if text:
        head = text
        m = re.search(r"\babstract\b", head, re.IGNORECASE)
        if m and m.start() > 20:
            head = head[:m.start()]
        elif len(head) > 220:
            head = head[:220]
        m2 = re.search(r"\s+[A-Z]\.\s*[A-Z]", head)       # " J. Chen, L. Wang"
        if m2 and m2.start() > 20:
            head = head[:m2.start()]
        head = _trim(head, CLAIM_MAX)
        if head:
            return head, {"kind": "derived_deck_title",
                          "reason": "paper.json has no title field; took the leading title line of paper.text"}
    stem = os.path.splitext(os.path.basename(str(paper.get("source_rel") or "")))[0]
    if stem:
        return stem, {"kind": "derived_deck_title",
                      "reason": "paper.json has no title field; used source_rel stem"}
    return "Untitled deck", {"kind": "deck_title_missing",
                             "reason": "no title field, no text, no source_rel"}


def _paper_pages_for(paper, item):
    pg = item.get("page")
    return pg if isinstance(pg, int) and pg >= 1 else None


# ---------------------------------------------------------------- autoplan

_PREFER = {
    "problem": ("introduction", "abstract", "background"),
    "method": ("method", "experiment", "approach", "preparation"),
    "evidence": ("result", "finding", "evaluation"),
    "conclusion": ("conclusion", "discussion", "summary"),
    "limitation": ("limitation",),
}


def _pick_primary(items, role):
    """items: [(sec, body)] -> the (sec, body) whose title best matches the role."""
    words = _PREFER.get(role, ())
    for word in words:
        for sec, body in items:
            if word in _clean_title(sec.get("title")).lower():
                return sec, body
    if role in ("conclusion", "limitation"):
        return items[-1]
    return items[0]


_BARE_LABEL_RE = re.compile(
    r"^(?:fig(?:ure)?|tab(?:le)?|eq(?:uation)?)\.?\s*S?\d+[a-z]?\.?$", re.IGNORECASE)


def _is_trivial(sentence):
    return bool(_BARE_LABEL_RE.match(_ev.norm_ws(sentence)))


def _too_similar(text, claim):
    """True when a bullet would merely repeat (a prefix of) the page claim."""
    a = _ev.norm_ws(text)
    b = _ev.norm_ws(claim)
    if not a or not b:
        return False
    if a == b:
        return True
    n = min(len(a), len(b))
    if n >= 20 and a[:n] == b[:n]:
        return True
    return n >= 20 and (a in b or b in a)


def _caption_texts(paper):
    """Normalised figure/table span_text values: captions get their own pages."""
    out = set()
    for key in ("figures", "tables"):
        for it in (paper.get(key) or []):
            if isinstance(it, dict):
                span = _ev.norm_ws(it.get("span_text") or it.get("caption"))
                if span:
                    out.add(span)
    return out


def _is_caption_sentence(sentence, caption_texts):
    s = _ev.norm_ws(sentence)
    if not s or not caption_texts:
        return False
    if s in caption_texts:
        return True
    for cap in caption_texts:
        if len(s) >= 12 and s in cap:
            return True
    return False


def _bullets_from_bodies(bodies, exclude, limit=BULLETS_MAX, caption_texts=()):
    """Verbatim sentence bullets drawn from the cited bodies, claim excluded."""
    bullets = []
    seen = set()
    skipped = 0
    for body in bodies:
        for sent in _sentences(body):
            if _is_trivial(sent) or _is_caption_sentence(sent, caption_texts):
                continue
            text = _trim(sent, BULLET_CHARS_MAX)
            if not text or len(text) < 8:
                continue
            if _too_similar(text, exclude) or _too_similar(sent, exclude):
                continue
            if text in seen:
                continue
            if len(bullets) >= limit:
                skipped += 1
                continue
            seen.add(text)
            bullets.append({"text": text, "level": 0})
    return bullets, skipped


def _verbatim_quote(text, span, limit=QUOTE_MAX):
    """Longest quote drawn from *text* that is still verbatim inside *span*.

    Needed because sections[].text_span can over-reach past its own page (a Results
    span may run on into the figure/table captions); a quote that crosses that
    boundary is not inside the page span a page-level locator resolves to.
    """
    span_n = _ev.norm_ws(span)
    if not span_n:
        return _trim(text, limit)
    kept = []
    for sent in _sentences(text):
        s = _ev.norm_ws(sent)
        if s and s in span_n:
            kept.append(sent)
        elif kept:
            break
    if kept:
        return _trim(" ".join(kept), limit)
    words = _ev.norm_ws(text).split(" ")
    for n in range(min(len(words), 100), 3, -1):
        cand = _trim(" ".join(words[:n]), limit)
        if cand and cand in span_n:
            return cand
    return _trim(text, limit)


def _section_evidence(paper, sec, body):
    """Evidence for one cited section.

    The locator is the section's **page** whenever a page is known: page locators are
    the only form every resolver in this repo agrees on (``Section 2.1`` is rejected by
    the gate resolver in validate.py, and ``Section 1`` is *mis*-resolved there because
    its ordinal fallback picks the first section).  The section title is carried
    alongside so 章节 traceability is not lost, and the quote is clamped to the span
    the locator actually resolves to.
    """
    title = _ev.norm_ws(sec.get("title"))
    page = sec.get("page")
    if isinstance(page, int) and page >= 1:
        locator, kind = "Page %d" % page, "page"
    else:
        locator, kind = _section_locator(sec), "section"
    span = _ev.resolve(locator, paper).get("span_text") or ""
    return _mk_evidence(locator, kind, _verbatim_quote(body, span), section=title)


def _role_page(paper, role, items, note, caption_texts=()):
    """One page citing every non-empty section of a role group."""
    evidence = []
    bodies = []
    for sec, body in items:
        if not body:
            continue
        evidence.append(_section_evidence(paper, sec, body))
        bodies.append(body)
    if not bodies:
        return None
    primary_sec, primary_body = _pick_primary([(s, b) for s, b in items if b], role)
    claim = ""
    for sent in _sentences(primary_body):
        if _is_trivial(sent) or _is_caption_sentence(sent, caption_texts):
            continue
        claim = _trim(sent, CLAIM_MAX)
        if claim:
            break
    if not claim:
        claim = _trim(primary_body, CLAIM_MAX)
    bullets, skipped = _bullets_from_bodies(bodies, claim, caption_texts=caption_texts)
    uncertainty = list(note)
    if skipped:
        uncertainty.append({"kind": "bullet_budget", "skipped_sentences": skipped,
                            "reason": "autoplan keeps at most %d bullets per page" % BULLETS_MAX})
    if len(bodies) > 1:
        uncertainty.append({"kind": "multi_section_page", "sections": len(bodies),
                            "reason": "page cites %d sections of the same role" % len(bodies)})
    return _mk_page(0, role, claim, bullets, evidence, _mk_visual(), "", None, uncertainty)


def _visual_pages(paper, note):
    """One page per figure/table, sourced from its r2 span_text."""
    pages = []
    items = []
    for it in (paper.get("figures") or []):
        if isinstance(it, dict):
            items.append(("figure", it))
    for it in (paper.get("tables") or []):
        if isinstance(it, dict):
            items.append(("table", it))
    items.sort(key=lambda t: ((t[1].get("page") or 0), str(t[1].get("id") or "")))
    dropped = 0
    for kind, it in items:
        if len(pages) >= AUTOPLAN_VISUAL_MAX:
            dropped += 1
            continue
        span = _ev.norm_ws(it.get("span_text") or it.get("caption") or "")
        if not span:
            dropped += 1
            continue
        label = _ev.norm_ws(it.get("label")) or ("%s %s" % (kind.title(), it.get("id") or "?"))
        # Drop a redundant label prefix ("Table 1 ...") from the body text: the quote
        # must be verbatim in a caption-only span as well as in figures[].span_text.
        body = span
        if body.lower().startswith(label.lower()):
            body = body[len(label):].lstrip(" .:;,-–—")
        if not body:
            body = span
        sents = [s for s in _sentences(body) if not _is_trivial(s)]
        claim = _trim(sents[0], CLAIM_MAX) if sents else _trim(body, CLAIM_MAX)
        bullets, skipped = _bullets_from_bodies([body], claim, limit=4)
        uncertainty = list(note)
        if skipped:
            uncertainty.append({"kind": "bullet_budget", "skipped_sentences": skipped,
                                "reason": "autoplan keeps at most 4 bullets per visual page"})
        asset = "none"
        if kind == "figure":
            asset = _ev.norm_ws(it.get("asset_path")) or "none"
            if asset == "none":
                uncertainty.append({"kind": "asset_absent", "figure": it.get("id"),
                                    "reason": "no asset_path in paper.json"})
            src = _ev.norm_ws(it.get("asset_source"))
            if src in ("page-crop", "none"):
                uncertainty.append({"kind": "asset_source", "value": src,
                                    "reason": "asset is a rasterised page region, not the "
                                              "original embedded vector/image"})
        mode = "figure" if kind == "figure" else "table"
        alt = _trim("%s. %s" % (label, sents[0] if sents else ""), ALT_MAX)
        quote = _verbatim_quote(body, span)
        pages.append(_mk_page(0, "evidence", claim, bullets,
                              [_mk_evidence(label, kind, quote)],
                              _mk_visual(asset, mode, alt), "", None, uncertainty))
    if dropped:
        note.append({"kind": "visual_pages_truncated", "dropped": dropped,
                     "reason": "autoplan emits at most %d figure/table pages" % AUTOPLAN_VISUAL_MAX})
    return pages


def _fallback_pages(paper):
    """No sections at all: split the paragraphs into positional role buckets."""
    paras = [p for p in (paper.get("paragraphs") or [])
             if isinstance(p, dict) and _ev.norm_ws(p.get("text"))]
    if not paras:
        page_texts = paper.get("page_texts") or []
        paras = [{"id": "P%d" % (i + 1), "page": i + 1, "text": t}
                 for i, t in enumerate(page_texts) if isinstance(t, str) and t.strip()]
    if not paras:
        return [], {}, [{"kind": "no_source_text",
                         "reason": "paper.json has no sections, paragraphs or page_texts"}]
    total = sum(len(_ev.norm_ws(p.get("text"))) for p in paras) or 1
    groups = max(1, min(6, len(paras)))
    buckets = []
    acc = 0
    size = max(1, len(paras) // groups)
    cur = []
    for i, p in enumerate(paras):
        cur.append(p)
        acc += len(_ev.norm_ws(p.get("text")))
        if (i + 1) % size == 0 or i == len(paras) - 1:
            frac = acc / float(total)
            if frac < 0.25:
                role = "problem"
            elif frac < 0.55:
                role = "method"
            elif frac < 0.85:
                role = "evidence"
            else:
                role = "conclusion"
            buckets.append((role, cur))
            cur = []
    pages = []
    for role, group in buckets:
        evidence = []
        seen_pages = []
        bodies = []
        for p in group:
            bodies.append(_ev.norm_ws(p.get("text")))
            pg = _paper_pages_for(paper, p)
            if pg is not None and pg not in seen_pages:
                seen_pages.append(pg)
                evidence.append(_mk_evidence("Page %d" % pg, "page",
                                             _trim(p.get("text"), QUOTE_MAX)))
        if not evidence:
            continue
        joined = " ".join(bodies)
        sents = [s for s in _sentences(joined) if not _is_trivial(s)]
        claim = _trim(sents[0], CLAIM_MAX) if sents else _trim(joined, CLAIM_MAX)
        bullets, skipped = _bullets_from_bodies(bodies, claim,
                                                caption_texts=_caption_texts(paper))
        uncertainty = [{"kind": "autoplan_fallback",
                        "reason": "paper.json has no usable sections; pages were built "
                                  "from paragraph position"}]
        if skipped:
            uncertainty.append({"kind": "bullet_budget", "skipped_sentences": skipped,
                                "reason": "autoplan keeps at most %d bullets per page" % BULLETS_MAX})
        pages.append(_mk_page(0, role, claim, bullets, evidence, _mk_visual(), "", None,
                              uncertainty))
    present = set(p["role"] for p in pages)
    missing = [r for r in REQUIRED_ROLES if r not in present]
    if missing:
        return pages, {}, [{"kind": "role_coverage_incomplete", "missing": missing,
                            "reason": "the source could not be split into every required role"}]
    return pages, {}, []


def autoplan(paper, constraints=None):
    """content.json-absent fallback.  Returns (pages, deck_title, subtitle, mainline, notes)."""
    constraints = constraints or {}
    notes = []
    deck_title, title_note = _derive_title(paper)
    if title_note:
        notes.append(title_note)
    title_bullets = []
    for key in ("subtitle", ):
        if _ev.norm_ws(paper.get(key)):
            title_bullets.append({"text": _trim(paper[key], BULLET_CHARS_MAX), "level": 0})
    subtitle = _ev.norm_ws(paper.get("subtitle"))
    if not subtitle:
        authors = _ev.norm_ws(paper.get("authors"))
        if authors:
            subtitle = _trim(authors, CLAIM_MAX)
            title_bullets.append({"text": _trim(authors, BULLET_CHARS_MAX), "level": 0})

    pages = [_mk_page(0, "title", deck_title, title_bullets, [], _mk_visual(), "",
                      None, [title_note] if title_note else [])]

    roles, order = _section_roles(paper)
    groups = {}
    for _i, sec in order:
        role = roles.get(str(sec.get("id")))
        if not role:
            continue
        body = _section_body(paper, sec)
        groups.setdefault(role, []).append((sec, body))

    if groups:
        limit_note = [{"kind": "autoplan",
                       "reason": "content.json absent; page plan derived from paper.json "
                                 "sections (verbatim excerpts only)"}]
        caption_texts = _caption_texts(paper)
        # Rhetorical order, not dict order. Figure/table evidence pages used to be appended
        # AFTER the conclusion and limitation pages, so the deck read
        #   problem -> method -> evidence -> conclusion -> limitation -> evidence -> evidence
        # i.e. it presented new evidence after it had already concluded. A judge reads that as a
        # broken main line, and no gate caught it. Evidence (role page + visual pages) must all
        # come before the conclusion, and limitations last.
        for role in ("problem", "method", "evidence"):
            items = groups.get(role) or []
            if not items:
                continue
            page = _role_page(paper, role, items, limit_note, caption_texts)
            if page is not None:
                pages.append(page)
        for page in _visual_pages(paper, notes):
            pages.append(page)
        for role in ("conclusion", "limitation"):
            items = groups.get(role) or []
            if not items:
                continue
            page = _role_page(paper, role, items, limit_note, caption_texts)
            if page is not None:
                pages.append(page)
        missing = [r for r in REQUIRED_ROLES if r not in groups]
        if missing:
            notes.append({"kind": "role_coverage_incomplete", "missing": missing,
                          "reason": "no paper section matched these roles"})
    else:
        fb_pages, _unused, fb_notes = _fallback_pages(paper)
        pages.extend(fb_pages)
        notes.extend(fb_notes)

    mainline = {"problem": "", "method": "", "evidence": [], "conclusion": "",
                "limitations": []}
    for page in pages:
        role = page["role"]
        if role == "problem" and not mainline["problem"]:
            mainline["problem"] = page["claim"]
        elif role == "method" and not mainline["method"]:
            mainline["method"] = page["claim"]
        elif role == "evidence":
            mainline["evidence"].append(page["claim"])
        elif role == "conclusion" and not mainline["conclusion"]:
            mainline["conclusion"] = page["claim"]
        elif role == "limitation":
            if page["claim"]:
                mainline["limitations"].append(page["claim"])
            for b in page["bullets"]:
                mainline["limitations"].append(b["text"])
    return pages, deck_title, subtitle, mainline, notes


# ---------------------------------------------------------------- content.json

def _asset_mode(paper, asset):
    a = _ev.norm_ws(asset).upper()
    if not a or a == "NONE":
        return ""
    m = re.fullmatch(r"([FTE])(\d+)", a)
    if m:
        return {"F": "figure", "T": "table", "E": "figure"}[m.group(1)]
    if a.lower().endswith((".png", ".jpg", ".jpeg", ".svg", ".emf", ".tif", ".tiff")):
        return "figure"
    return ""


def _resolve_asset(paper, asset):
    a = _ev.norm_ws(asset)
    if not a or a.lower() in ("none", "null", "n/a"):
        return "none"
    m = re.fullmatch(r"([FTE])(\d+)", a.upper())
    if m:
        key = {"F": "figures", "T": "tables", "E": "equations"}[m.group(1)]
        for it in (paper.get(key) or []):
            if isinstance(it, dict) and str(it.get("id") or "").upper() == a.upper():
                return _ev.norm_ws(it.get("asset_path")) or "none"
        return "none"
    return a


def _from_content(content, paper):
    """content.json -> pages (+ deck title/subtitle/mainline/notes)."""
    notes = []
    deck_title = _ev.norm_ws(content.get("deck_title"))
    if not deck_title:
        deck_title, title_note = _derive_title(paper)
        if title_note:
            notes.append(title_note)
    subtitle = _ev.norm_ws(content.get("subtitle"))
    mainline_in = content.get("mainline") if isinstance(content.get("mainline"), dict) else {}
    mainline = {
        "problem": _ev.norm_ws(mainline_in.get("problem")),
        "method": _ev.norm_ws(mainline_in.get("method")),
        "evidence": [_ev.norm_ws(x) for x in (mainline_in.get("evidence") or [])
                     if _ev.norm_ws(x)],
        "conclusion": _ev.norm_ws(mainline_in.get("conclusion")),
        "limitations": [_ev.norm_ws(x) for x in (mainline_in.get("limitations") or [])
                        if _ev.norm_ws(x)],
    }
    if not isinstance(content.get("pages"), list):
        notes.append({"kind": "content_pages_missing",
                      "reason": "content.json has no pages list; autoplan was used instead"})
        return [], deck_title, subtitle, mainline, notes

    pages = []
    for i, raw in enumerate(content["pages"], 1):
        if not isinstance(raw, dict):
            continue
        uncertainty = []
        role = _ev.norm_ws(raw.get("role")) or ("title" if i == 1 else "evidence")
        if role not in CONTENT_ROLES:
            uncertainty.append({"kind": "unknown_role", "value": role, "action": "kept",
                                "reason": "role is not in the §4.4 enum"})
        claim = _ev.norm_ws(raw.get("claim"))
        if not claim:
            uncertainty.append({"kind": "missing_claim",
                                "reason": "content.json page has no claim (gate C needs one)"})
        bullets = [_coerce_bullet(b) for b in (raw.get("bullets") or [])]
        bullets = [b for b in bullets if b["text"]]
        evidence = []
        for ev_in in (raw.get("evidence") or []):
            if isinstance(ev_in, str):
                ev_in = {"locator": ev_in}
            if not isinstance(ev_in, dict):
                continue
            locator = _ev.norm_ws(ev_in.get("locator"))
            if not locator:
                uncertainty.append({"kind": "evidence_without_locator",
                                    "reason": "an evidence entry has no locator"})
                continue
            kind = _ev.norm_ws(ev_in.get("kind")) or (_ev.parse_locator(locator)["kind"] or "section")
            quote = _ev.norm_ws(ev_in.get("quote"))
            evidence.append(_mk_evidence(locator, kind, quote))
        vis_in = raw.get("visual") if isinstance(raw.get("visual"), dict) else {}
        asset = _resolve_asset(paper, vis_in.get("asset"))
        mode = _ev.norm_ws(vis_in.get("mode")).lower()
        if mode not in ("figure", "table", "schematic"):
            mode = ""
        if not mode:
            mode = _asset_mode(paper, vis_in.get("asset")) or "none"
        if asset == "none" and mode in ("figure", "table"):
            uncertainty.append({"kind": "asset_absent", "mode": mode,
                                "reason": "visual declares a %s but no asset resolved" % mode})
        alt = _ev.norm_ws(vis_in.get("alt_text"))
        pages.append(_mk_page(0, role, claim, bullets, evidence,
                              _mk_visual(asset, mode, alt), _ev.norm_ws(raw.get("notes")),
                              None, uncertainty))
    if not pages:
        notes.append({"kind": "content_pages_empty",
                      "reason": "content.json pages list produced no pages; autoplan was used"})
    return pages, deck_title, subtitle, mainline, notes


# ---------------------------------------------------------------- evidence + density

def _resolve_evidence(pages, paper):
    stats = {"locators": 0, "resolved": 0, "verified": 0, "unresolved": 0, "unverified": 0}
    for page in pages:
        page["uncertainty"] = list(page.get("uncertainty") or [])
        for ev in page.get("evidence") or []:
            stats["locators"] += 1
            res = _ev.resolve(ev.get("locator"), paper)
            ev["resolved"] = {"id": res.get("id"), "page": res.get("page"),
                              "label": res.get("label")}
            verified = bool(res.get("ok") and _ev.verbatim_in(ev.get("quote"), res.get("span_text")))
            ev["verified"] = verified
            if not res.get("ok"):
                stats["unresolved"] += 1
                page["uncertainty"].append({
                    "kind": "unresolved_locator", "locator": ev.get("locator"),
                    "reason": res.get("reason") or "unresolved"})
            elif not verified:
                stats["unverified"] += 1
                reason = ("quote_missing" if not _ev.norm_ws(ev.get("quote"))
                          else "quote is not a verbatim substring of the resolved span")
                page["uncertainty"].append({
                    "kind": "quote_not_verbatim", "locator": ev.get("locator"),
                    "reason": reason})
            else:
                stats["verified"] += 1
                stats["resolved"] += 1
        if not page.get("evidence") and page.get("role") != "title":
            page["uncertainty"].append({
                "kind": "no_evidence_locator",
                "reason": "non-title page cites nothing; gate D needs >=1 resolving locator"})
    return stats


def _ensure_bullets(page):
    if page.get("role") == "title" or page.get("bullets"):
        return
    claim = page.get("claim") or ""
    if not claim:
        return
    text = _trim(claim, BULLET_CHARS_MAX)
    if not text:
        return
    page["bullets"] = [{"text": text, "level": 0}]
    page["uncertainty"] = list(page.get("uncertainty") or []) + [{
        "kind": "synthesized_bullet", "source": "claim",
        "reason": "page had no bullets; gate C requires >=1 bullet per content page"}]


def _enforce_density(page):
    """Trim claim/bullets to the gate C caps, then split over-long bullet lists."""
    out = []
    uncertainty = list(page.get("uncertainty") or [])
    claim = _ev.norm_ws(page.get("claim"))
    if len(claim) > CLAIM_MAX:
        trimmed = _trim(claim, CLAIM_MAX)
        dropped = claim[len(trimmed):].lstrip()
        uncertainty.append({"kind": "trimmed_claim", "dropped": dropped,
                            "reason": "claim exceeds %d chars (gate C)" % CLAIM_MAX})
        claim = trimmed
    bullets = []
    for b in (page.get("bullets") or []):
        text = _ev.norm_ws(b.get("text"))
        if len(text) > BULLET_CHARS_MAX:
            trimmed = _trim(text, BULLET_CHARS_MAX)
            uncertainty.append({"kind": "trimmed_bullet_text",
                                "dropped": text[len(trimmed):].lstrip(),
                                "reason": "bullet exceeds %d chars (gate C)"
                                          % BULLET_CHARS_MAX})
            text = trimmed
        if text:
            bullets.append({"text": text, "level": _level(b.get("level"))})
    page = _mk_page(0, page.get("role"), claim, bullets, page.get("evidence") or [],
                    page.get("visual") or _mk_visual(), page.get("notes") or "",
                    page.get("layout"), uncertainty)
    _ensure_bullets(page)
    if page.get("role") == "title" or len(page["bullets"]) <= BULLETS_MAX:
        return [page]
    chunks = [page["bullets"][i:i + BULLETS_MAX]
              for i in range(0, len(page["bullets"]), BULLETS_MAX)]
    pages = []
    first = _mk_page(0, page["role"], page["claim"], list(chunks[0]), page["evidence"],
                     page["visual"], page["notes"], page["layout"],
                     list(page["uncertainty"]) + [{
                         "kind": "split", "parts": len(chunks),
                         "reason": "more than %d bullets; split into continuation pages "
                                   "(§5)" % BULLETS_MAX}])
    pages.append(first)
    for ci, chunk in enumerate(chunks[1:], 1):
        cont = _mk_page(0, page["role"], _cont_claim(page["claim"]), list(chunk),
                        page["evidence"], _mk_visual(), page["notes"], page["layout"],
                        list(page["uncertainty"]) + [{"kind": "continuation", "part": ci,
                                                      "of_parts": len(chunks)}])
        cont["_continuation"] = True          # working-list marker; dropped by _finalize
        pages.append(cont)
    return pages


def _attach(pages, index, record):
    if not pages:
        return
    index = max(0, min(index, len(pages) - 1))
    pages[index]["uncertainty"] = list(pages[index].get("uncertainty") or []) + [record]


def _bullets_of(page):
    return page.get("bullets") or []


def _fit_to_cap(pages, max_pages):
    """Trim/split pages down to slide_count_max, recording every dropped string."""
    if max_pages is None or len(pages) <= max_pages:
        return pages, []
    pages = list(pages)
    dropped_records = []
    while len(pages) > max_pages:
        # 1) a continuation page absorbs into its parent's uncertainty
        victim = None
        for i in range(len(pages) - 1, 0, -1):
            if pages[i].get("_continuation"):
                victim = i
                break
        if victim is not None:
            page = pages.pop(victim)
            rec = {"kind": "dropped_continuation_page", "claim": page.get("claim"),
                   "dropped": [b.get("text") for b in _bullets_of(page)],
                   "reason": "slide_count_max=%s forbids the split" % max_pages,
                   "of_page": max(1, victim)}
            dropped_records.append(rec)
            _attach(pages, victim - 1, rec)
            continue
        # 2) drop the last bullet of the fullest page (highest index wins ties)
        cand = None
        for i, page in enumerate(pages):
            if page.get("role") == "title":
                continue
            n = len(_bullets_of(page))
            if n > 1 and (cand is None or (n, i) >= (len(_bullets_of(pages[cand])), cand)):
                cand = i
        if cand is not None:
            page = pages[cand]
            bullet = page["bullets"].pop()
            rec = {"kind": "trimmed_bullet_truncated_by_cap", "dropped": bullet.get("text"),
                   "reason": "slide_count_max=%s forbids the split" % max_pages}
            dropped_records.append(rec)
            page["uncertainty"] = list(page.get("uncertainty") or []) + [rec]
            continue
        # 3) drop a page without breaking the required-role coverage
        victim = None
        for i in range(len(pages) - 1, 0, -1):
            if pages[i].get("role") in ("limitation", "summary"):
                victim = i
                break
        if victim is None:
            counts = {}
            for page in pages:
                counts[page.get("role")] = counts.get(page.get("role"), 0) + 1
            for i in range(len(pages) - 1, 0, -1):
                role = pages[i].get("role")
                if role != "title" and counts.get(role, 0) >= 2:
                    victim = i
                    break
        if victim is None:
            for i in range(len(pages) - 1, 0, -1):
                if pages[i].get("role") not in ("problem", "method", "evidence",
                                                "conclusion", "title"):
                    victim = i
                    break
        if victim is not None:
            page = pages.pop(victim)
            rec = {"kind": "dropped_page", "role": page.get("role"),
                   "claim": page.get("claim"),
                   "dropped": [b.get("text") for b in _bullets_of(page)],
                   "reason": "slide_count_max=%s forbids the split" % max_pages}
            dropped_records.append(rec)
            _attach(pages, min(victim, len(pages) - 1), rec)
            continue
        # 4) cannot fit without dropping a required mainline page
        rec = {"kind": "over_cap", "pages": len(pages), "max": max_pages,
               "reason": "cannot reach slide_count_max without dropping a required "
                         "mainline page"}
        dropped_records.append(rec)
        _attach(pages, len(pages) - 1, rec)
        break
    return pages, dropped_records


def _finalize(pages, max_pages, deck_title, subtitle, mainline, notes, evidence_stats):
    final = []
    for i, page in enumerate(pages, 1):
        bullets = _bullets_of(page)
        claim = page.get("claim") or ""
        final.append({
            "index": i,
            "role": page.get("role"),
            "claim": claim,
            "bullets": bullets,
            "evidence": page.get("evidence") or [],
            "visual": page.get("visual") or _mk_visual(),
            "notes": page.get("notes") or "",
            "layout": page.get("layout") or LAYOUT_BY_ROLE.get(page.get("role"),
                                                              "Title and Content"),
            "capacity": {"bullets_used": len(bullets), "bullets_max": BULLETS_MAX,
                         "claim_chars": len(claim), "claim_max": CLAIM_MAX},
            "uncertainty": list(page.get("uncertainty") or []),
        })
    role_counts = {}
    for page in final:
        role_counts[page["role"]] = role_counts.get(page["role"], 0) + 1
    mainline_complete = bool(
        _ev.norm_ws(mainline.get("problem")) and _ev.norm_ws(mainline.get("method"))
        and _ev.norm_ws(mainline.get("conclusion")) and (mainline.get("evidence") or [])
        and all(role_counts.get(r, 0) >= 1 for r in REQUIRED_ROLES))
    checks = {
        "mainline_complete": mainline_complete,
        "pages": len(final),
        "pages_max": max_pages,
        "uncertainty": list(notes or []),
    }
    outline = {
        "deck_title": deck_title or "Untitled deck",
        "subtitle": subtitle or "",
        "mainline": mainline,
        "pages": final,
        "checks": checks,
    }
    return outline, role_counts, evidence_stats


def _token_set(text):
    return set(_ev.norm_ws(t.raw) for t in _ev.numeric_tokens(text) if _ev.norm_ws(t.raw))


def _token_visible(raw, allowed, allowed_set):
    """Is this token covered by *allowed* text (exact token, or a >=4-char substring)?"""
    r = _ev.norm_ws(raw)
    if not r:
        return True
    return r in allowed_set or (len(r) >= 4 and r in allowed)


def _page_tokens(page):
    return [t for t in _ev.numeric_tokens(_ev.page_text(page)) if _ev.norm_ws(t.raw)]


def _quote_with_tokens(span, tokens, limit=QUOTE_MAX):
    for sent in _sentences(span):
        norm = _ev.norm_ws(sent)
        if all(_ev.norm_ws(t.raw) in norm for t in tokens):
            return _trim(sent, limit)
    return _trim(span, limit)


def _cover_numbers(pages, paper):
    """A page that displays a number must cite a span that contains it (§6 E).

    For every page with a numeric token not covered by its current evidence, this looks
    for the paper page whose span contains it and attaches that page as evidence, with a
    quote clamped to the span.  Numbers that no paper page can support are disclosed as
    ``uncitable_number`` instead of being invented; on autoplan-generated pages the
    bullets carrying such numbers are dropped and recorded.
    """
    page_count = paper.get("page_count")
    try:
        page_count = int(page_count)
    except (TypeError, ValueError):
        page_count = 0
    texts = paper.get("page_texts")
    if isinstance(texts, list):
        page_count = max(page_count, len(texts))
    spans = {}
    for n in range(1, page_count + 1):
        res = _ev.resolve("Page %d" % n, paper)
        if res.get("ok") and res.get("span_text"):
            spans[n] = res["span_text"]
    for page in pages:
        tokens = _page_tokens(page)
        if not tokens:
            continue
        allowed = _ev.norm_ws("\n".join(
            (part for part in (
                [_ev.resolve(ev.get("locator"), paper).get("span_text") or ""
                 for ev in (page.get("evidence") or [])]
                + [_ev.norm_ws(ev.get("quote")) for ev in (page.get("evidence") or [])]
            ) if part)))
        allowed_set = _token_set(allowed)
        need = [t for t in tokens if not _token_visible(t.raw, allowed, allowed_set)]
        if not need:
            continue
        best = None
        for n in sorted(spans):
            span_norm = _ev.norm_ws(spans[n])
            span_set = _token_set(span_norm)
            hit = [t for t in need if _token_visible(t.raw, span_norm, span_set)]
            if hit and (best is None or len(hit) > best[0]):
                best = (len(hit), n, spans[n])
        if best is not None and best[0] == len(need):
            page["evidence"] = list(page.get("evidence") or []) + [
                _mk_evidence("Page %d" % best[1], "page",
                             _quote_with_tokens(best[2], need))]
            page["uncertainty"] = list(page.get("uncertainty") or []) + [{
                "kind": "number_coverage_added", "locator": "Page %d" % best[1],
                "tokens": [t.raw for t in need],
                "reason": "displayed number(s) were not covered by the page's own "
                          "evidence; the paper page containing them was cited"}]
            continue
        page["uncertainty"] = list(page.get("uncertainty") or []) + [{
            "kind": "uncitable_number", "tokens": [t.raw for t in need],
            "reason": "no paper page span contains these displayed numbers"}]
        if page.get("_autoplan"):
            keep = []
            for bullet in (page.get("bullets") or []):
                bad = [t for t in _ev.numeric_tokens(bullet.get("text") or "")
                       if not _token_visible(t.raw, allowed, allowed_set)]
                if bad:
                    page["uncertainty"] = list(page.get("uncertainty") or []) + [{
                        "kind": "dropped_uncitable_bullet", "dropped": bullet.get("text"),
                        "tokens": [t.raw for t in bad],
                        "reason": "bullet displays a number the paper cannot support"}]
                else:
                    keep.append(bullet)
            page["bullets"] = keep


def _loss_records(pages, notes=()):
    """Count uncertainty entries whose kind means text was lost or unverifiable."""
    counts = {}
    for page in pages:
        for item in (page.get("uncertainty") or []):
            kind = item.get("kind") if isinstance(item, dict) else None
            if kind in LOSS_KINDS:
                counts[kind] = counts.get(kind, 0) + 1
    for item in (notes or []):
        kind = item.get("kind") if isinstance(item, dict) else None
        if kind in LOSS_KINDS:
            counts[kind] = counts.get(kind, 0) + 1
    return counts


# ---------------------------------------------------------------- build

def build(work, out=None, max_pages=None):
    """Build outline.json.  Returns (report dict, exit code)."""
    work = work or "/app/work"
    report = {
        "cmd": "build", "status": "failed", "work": os.path.abspath(work),
        "out": os.path.abspath(out) if out else None,
        "outline": None, "outline_mirror": None, "autoplan": False,
        "pages": 0, "roles": {}, "checks": {}, "evidence": {}, "warnings": [],
    }
    paper = _read_json(_pjoin(work, "paper.json"))
    if not isinstance(paper, dict) or not paper:
        report["reason"] = "paper.json missing or unreadable in %s" % work
        return report, 3
    constraints = _read_json(_pjoin(work, "constraints.json"))
    if not isinstance(constraints, dict):
        constraints = {}
        report["warnings"].append("constraints.json missing or unreadable; slide_count_max unknown")
    content = _read_json(_pjoin(work, "content.json"))

    cap = max_pages if max_pages is not None else constraints.get("slide_count_max")
    if cap is not None:
        try:
            cap = int(cap)
        except (TypeError, ValueError):
            cap = None
        if cap is not None and cap < 1:
            cap = None
    report["pages_max"] = cap

    autoplan_reason = None
    if isinstance(content, dict) and content.get("pages"):
        pages, deck_title, subtitle, mainline, notes = _from_content(content, paper)
        if pages:
            report["outline_source"] = "content.json"
        else:
            autoplan_reason = "content.json exists but produced no usable pages"
    else:
        autoplan_reason = ("content.json absent" if content is None
                           else "content.json has no pages list")
    if autoplan_reason:
        pages, deck_title, subtitle, mainline, notes = autoplan(paper, constraints)
        report["autoplan"] = True
        report["outline_source"] = "autoplan (%s)" % autoplan_reason
        # CONTRACT §4.4 (r5): content.json is optional, so its absence MUST be
        # disclosed in outline.checks.uncertainty together with how the plan was made.
        notes = list(notes) + [{
            "kind": "content_json_absent",
            "reason": "%s; the page plan was derived deterministically by autoplan from "
                      "paper.json (sections/paragraphs), not authored" % autoplan_reason,
            "source": "work/content.json"}]
    if not pages:
        report["reason"] = "no pages could be derived from paper.json"
        report["warnings"].extend(notes)
        return report, 3

    if report["autoplan"]:
        for page in pages:
            page["_autoplan"] = True
    _cover_numbers(pages, paper)          # §6 E: no displayed number without a span
    evidence_stats = _resolve_evidence(pages, paper)
    densified = []
    for page in pages:
        densified.extend(_enforce_density(page))
    densified, dropped_records = _fit_to_cap(densified, cap)
    if dropped_records:
        notes = list(notes) + [{"kind": "cap_fit", "dropped_records": len(dropped_records),
                                "reason": "slide_count_max=%s forced trimming" % cap}]
    outline, role_counts, evidence_stats = _finalize(
        densified, cap, deck_title, subtitle, mainline, notes, evidence_stats)

    work_path = _pjoin(work, "outline.json")
    _write_json(work_path, outline)
    report["outline"] = os.path.abspath(work_path)
    if out:
        mirror = _pjoin(out, "outline.json")
        if os.path.abspath(mirror) != os.path.abspath(work_path):
            _write_json(mirror, outline)
            report["outline_mirror"] = os.path.abspath(mirror)

    report["pages"] = len(outline["pages"])
    report["roles"] = role_counts
    report["checks"] = outline["checks"]
    report["evidence"] = evidence_stats
    report["dropped_records"] = len(dropped_records)
    losses = _loss_records(outline["pages"], notes)
    report["losses"] = losses

    unresolved = evidence_stats.get("unresolved", 0)
    unverified = evidence_stats.get("unverified", 0)
    if not outline["checks"]["mainline_complete"]:
        report["warnings"].append("mainline_complete is false: role coverage or mainline text "
                                  "is incomplete")
    if unresolved:
        report["warnings"].append("%d evidence locator(s) did not resolve; the reason is "
                                  "recorded in page.uncertainty" % unresolved)
    if unverified:
        report["warnings"].append("%d quote(s) are not verbatim in their resolved span; the "
                                  "reason is recorded in page.uncertainty" % unverified)
    if dropped_records:
        report["warnings"].append("%d record(s) of dropped/trimmed text were written into "
                                  "page.uncertainty" % len(dropped_records))
    if losses:
        report["warnings"].append("losses: %s" % dict(sorted(losses.items())))
    if unresolved or unverified or dropped_records or losses:
        report["status"] = "partial"
        return report, 1
    report["status"] = "ok"
    return report, 0


# ---------------------------------------------------------------- check

def check(work):
    """Re-validate an existing outline.json against gates B/C/D/E/F."""
    work = work or "/app/work"
    report = {"cmd": "check", "status": "failed", "work": os.path.abspath(work),
              "gates": {}, "summary": {}, "warnings": []}
    outline = _read_json(_pjoin(work, "outline.json"))
    if not isinstance(outline, dict) or not outline.get("pages"):
        report["reason"] = "outline.json missing or has no pages in %s" % work
        return report, 3
    paper = _read_json(_pjoin(work, "paper.json"))
    if not isinstance(paper, dict):
        paper = {}
        report["warnings"].append("paper.json missing; gates D/E/F cannot resolve locators")
    constraints = _read_json(_pjoin(work, "constraints.json")) or {}
    if not isinstance(constraints, dict):
        constraints = {}
    pages = outline.get("pages") or []

    # gate B -- mainline
    roles = {}
    for page in pages:
        roles[page.get("role")] = roles.get(page.get("role"), 0) + 1
    checks = outline.get("checks") if isinstance(outline.get("checks"), dict) else {}
    mainline = outline.get("mainline") if isinstance(outline.get("mainline"), dict) else {}
    present = [k for k in ("problem", "method", "conclusion") if _ev.norm_ws(mainline.get(k))]
    cap = constraints.get("slide_count_max")
    pages_max = checks.get("pages_max")
    b_problems = []
    if len(present) != 3:
        b_problems.append("mainline problem/method/conclusion non-empty=%d/3 (missing=%s)"
                          % (len(present), [k for k in ("problem", "method", "conclusion")
                                            if k not in present]))
    missing_roles = [r for r in REQUIRED_ROLES if roles.get(r, 0) < 1]
    if missing_roles:
        b_problems.append("roles with no page: %s" % missing_roles)
    if pages_max is not None and len(pages) > int(pages_max):
        b_problems.append("page count %d > pages_max %s" % (len(pages), pages_max))
    if cap is not None and len(pages) > int(cap):
        b_problems.append("page count %d > constraints.slide_count_max %s" % (len(pages), cap))
    b_ev = ("pages=%d roles(problem/method/evidence/conclusion)=%d/%d/%d/%d mainline=%d/3 "
            "pages_max=%s" % (len(pages), roles.get("problem", 0), roles.get("method", 0),
                              roles.get("evidence", 0), roles.get("conclusion", 0),
                              len(present), pages_max))
    report["gates"]["B"] = {"status": "fail" if b_problems else "pass",
                            "name": "mainline",
                            "evidence": b_ev + ("" if not b_problems else " ; " +
                                                "; ".join(b_problems)),
                            "details": {"roles": roles, "mainline_present": present,
                                        "problems": b_problems}}

    # gate C -- density
    c_problems = []
    for page in pages:
        idx = page.get("index")
        claim = _ev.norm_ws(page.get("claim"))
        bullets = page.get("bullets") or []
        if not claim:
            c_problems.append("page %s has no claim" % idx)
        elif len(claim) > CLAIM_MAX:
            c_problems.append("page %s claim %d>%d chars" % (idx, len(claim), CLAIM_MAX))
        if len(bullets) > BULLETS_MAX:
            c_problems.append("page %s has %d>%d bullets" % (idx, len(bullets), BULLETS_MAX))
        for b in bullets:
            text = _ev.norm_ws(b.get("text"))
            if len(text) > BULLET_CHARS_MAX:
                c_problems.append("page %s bullet %d>%d chars" % (idx, len(text),
                                                                  BULLET_CHARS_MAX))
        if page.get("role") != "title" and not bullets:
            c_problems.append("page %s (role %s) has no bullets" % (idx, page.get("role")))
    c_ev = ("pages=%d claim_max=%d bullets_max=%d bullet_chars_max=%d violations=%d"
            % (len(pages), CLAIM_MAX, BULLETS_MAX, BULLET_CHARS_MAX, len(c_problems)))
    report["gates"]["C"] = {"status": "fail" if c_problems else "pass", "name": "density",
                            "evidence": c_ev + ("" if not c_problems else " ; " +
                                                "; ".join(c_problems[:8])),
                            "details": {"violations": c_problems[:20]}}

    # gates D / E / F -- delegated to evidence.py
    rep = _ev.check_outline(outline, paper)
    report["gates"]["D"] = {"status": "pass" if rep["D"]["ok"] else "fail", "name": "evidence",
                            "evidence": "pages=%d cited_resolved=%d violations=%d"
                                        % (rep["D"]["stats"]["pages"],
                                           rep["D"]["stats"]["cited_resolved"],
                                           len(rep["D"]["violations"])),
                            "details": {"violations": rep["D"]["violations"][:20]}}
    report["gates"]["E"] = {"status": "pass" if rep["E"]["ok"] else "fail", "name": "fidelity",
                            "evidence": "pages_checked=%d tokens_checked=%d violations=%d"
                                        % (rep["E"]["stats"]["pages_checked"],
                                           rep["E"]["stats"]["tokens_checked"],
                                           len(rep["E"]["violations"])),
                            "details": {"violations": rep["E"]["violations"][:20]}}
    report["gates"]["F"] = {"status": "pass" if rep["F"]["ok"] else "fail",
                            "name": "no-fabrication",
                            "evidence": "pages=%d visuals=%d violations=%d"
                                        % (rep["F"]["stats"]["pages"],
                                           rep["F"]["stats"]["visuals"],
                                           len(rep["F"]["violations"])),
                            "details": {"violations": rep["F"]["violations"][:20]}}

    soft = []
    for page in pages:
        for u in (page.get("uncertainty") or []):
            if isinstance(u, dict):
                soft.append(u.get("kind"))
    losses = _loss_records(pages)
    if soft:
        report["warnings"].append("%d recorded uncertainty entries: %s"
                                  % (len(soft), sorted(set(str(s) for s in soft))))
    if losses:
        report["warnings"].append("losses: %s" % dict(sorted(losses.items())))

    statuses = [g["status"] for g in report["gates"].values()]
    report["summary"] = {
        "pass": statuses.count("pass"), "warn": statuses.count("warn"),
        "fail": statuses.count("fail"),
    }
    report["losses"] = losses
    if "fail" in statuses:
        report["status"] = "failed"
        return report, 3
    if losses:
        report["status"] = "partial"
        return report, 1
    report["status"] = "ok"
    return report, 0


# ---------------------------------------------------------------- CLI

def main(argv=None):
    ap = argparse.ArgumentParser(prog="outline.py",
                                 description="content ⊕ paper → outline.json (§4.5)")
    sub = ap.add_subparsers(dest="cmd")
    p_build = sub.add_parser("build", help="build work/outline.json")
    p_build.add_argument("--work", default="/app/work")
    p_build.add_argument("--out", default=None)
    p_build.add_argument("--max-pages", dest="max_pages", type=int, default=None)
    p_check = sub.add_parser("check", help="validate an existing work/outline.json")
    p_check.add_argument("--work", default="/app/work")
    args = ap.parse_args(argv)
    if args.cmd == "build":
        report, code = build(args.work, args.out, args.max_pages)
        return _emit(report, code)
    if args.cmd == "check":
        report, code = check(args.work)
        return _emit(report, code)
    ap.print_help(sys.stderr)
    return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
