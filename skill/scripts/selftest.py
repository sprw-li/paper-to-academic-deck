#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""selftest.py — injected-defect negative tests for the gates in validate.py.

This file is deliberately **self-contained**: it builds its own tiny but *real* artefact
set (a genuine .pptx opened by python-pptx, a genuine multi-page .pdf read back by pypdf,
real PNG previews) instead of depending on modules other owners are still writing.  The
point is to prove the gate engine CATCHES each injected defect, with the observation shown.

    python scripts/selftest.py             # exit 0 only if every case is caught
    python scripts/selftest.py --case density_over_bullets
    python scripts/selftest.py --list

Each row of the table is one *negative* test: a defect is injected into an otherwise clean
fixture and the named gate must go `fail` (or `warn` where the contract says warn) **with a
measured number in its evidence**.  A test that cannot observe the defect is a FAIL of this
suite — a silent pass is the bug this suite exists to prevent.
"""
from __future__ import annotations

import sys

sys.dont_write_bytecode = True

import argparse
import json
import os
import re
import shutil
from pathlib import Path

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)                   # <task>/work/submission  (the submission root)
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import validate  # noqa: E402  (our own module; import-safe by contract §8)

# Scratch MUST live outside the submission tree: the platform caps the submission at 50
# UTF-8 text files / 2 MB, so a fixture written under submission/ would break the structure
# gate (this was a real defect reported by lead: 512 stray files).  `__file__` is
# <task>/work/submission/scripts/selftest.py -> parents[3] is <task>.
TASK_ROOT = Path(__file__).resolve().parents[3]
SCRATCH = TASK_ROOT / "work" / "verify" / "verify-own" / "selftest"
SUBMISSION_ROOT = Path(ROOT).resolve()
if "submission" in SCRATCH.parts or SUBMISSION_ROOT in SCRATCH.resolve().parents:
    raise SystemExit("FATAL: selftest scratch %s is inside the submission tree" % SCRATCH)

# --------------------------------------------------------------------------- #
# real binary artefacts (no stubs: gates must open/read them for real)
# --------------------------------------------------------------------------- #
def minimal_pdf(n_pages):
    """A valid n-page PDF, readable by pypdf (no external renderer available locally)."""
    obj = {}
    kids = " ".join("%d 0 R" % (3 + 2 * i) for i in range(n_pages))
    obj[1] = b"<< /Type /Catalog /Pages 2 0 R >>"
    obj[2] = ("<< /Type /Pages /Count %d /Kids [%s] >>" % (n_pages, kids)).encode("ascii")
    for i in range(n_pages):
        p, c = 3 + 2 * i, 4 + 2 * i
        obj[p] = ("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents %d 0 R >>"
                  % c).encode("ascii")
        stream = b"BT /F1 10 Tf 20 100 Td (slide) Tj ET"
        obj[c] = (("<< /Length %d >>\n" % len(stream)).encode("ascii") + stream + b"\nendstream")
    out = b"%PDF-1.4\n"
    offsets = {}
    for k in sorted(obj):
        offsets[k] = len(out)
        out += ("%d 0 obj\n" % k).encode("ascii") + obj[k] + b"\nendobj\n"
    xref = len(out)
    mx = max(obj)
    out += ("xref\n0 %d\n" % (mx + 1)).encode("ascii") + b"0000000000 65535 f \n"
    for k in range(1, mx + 1):
        out += ((("%010d 00000 n \n" % offsets[k]) if k in offsets
                 else "0000000000 65535 f \n").encode("ascii"))
    out += ("trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n"
            % (mx + 1, xref)).encode("ascii")
    return out


_FALLBACK_PNG = bytes.fromhex(
    "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
    "0000000a49444154789c6360000002000100fdff03fa0000000049454e44ae426082")


def png_bytes(w=64, h=48):
    try:
        import io
        from PIL import Image
        buf = io.BytesIO()
        Image.new("RGB", (w, h), (250, 250, 250)).save(buf, "PNG")
        return buf.getvalue()
    except Exception:                                   # noqa: BLE001
        return _FALLBACK_PNG


def build_pptx(path, n_slides, template_path=None):
    """A real deck (optionally built from the template) — returns layout names used."""
    Presentation = validate.import_python_pptx().Presentation
    prs = Presentation(template_path) if template_path else Presentation()
    layout = prs.slide_layouts[1]                        # "Title and Content"
    names = []
    for i in range(n_slides):
        slide = prs.slides.add_slide(layout)
        try:
            slide.shapes.title.text = "Slide %d" % (i + 1)
        except Exception:                                # noqa: BLE001
            pass
        names.append(layout.name)
    prs.save(path)
    return names


def make_template(path):
    """Template with a measurable identity marker (16:9 canvas) so gate G can prove the deck
    was really built from the template rather than from the coincidentally compatible
    python-pptx default (same layout names, 10 x 7.5 in canvas)."""
    prs = validate.import_python_pptx().Presentation()
    prs.slide_width, prs.slide_height = int(13.333 * 914400), int(7.5 * 914400)
    prs.save(path)


# --------------------------------------------------------------------------- #
# the clean fixture
# --------------------------------------------------------------------------- #
DECK_TITLE = "Enzyme activity and fibrosis in chronic kidney disease"

PAPER = {
    "source_rel": "paper.pdf", "page_count": 5, "language": "en",
    "sections": [
        {"id": "S1", "title": "1. Introduction", "page": 1, "level": 1, "text_span": [0, 60]},
        {"id": "S2", "title": "2. Methods", "page": 2, "level": 1, "text_span": [61, 140]},
        {"id": "S3", "title": "3. Results", "page": 4, "level": 1, "text_span": [141, 260]},
        {"id": "S4", "title": "4. Limitations", "page": 5, "level": 1, "text_span": [261, 320]},
    ],
    "paragraphs": [
        {"id": "P1", "page": 1, "section_id": "S1",
         "text": "Chronic kidney disease affects 850 million people worldwide."},
        {"id": "P2", "page": 2, "section_id": "S2",
         "text": "We measured enzyme activity in 24 samples."},
        {"id": "P3", "page": 2, "section_id": "S2",
         "text": "Enzyme activity reached 12.4 U/mL at pH 7.4 after 30 min."},
        {"id": "P4", "page": 3, "section_id": "S3",
         "text": "The treated group showed a 38 % reduction in fibrosis score."},
        {"id": "P5", "page": 3, "section_id": "S3",
         "text": "Expression of HIF-1alpha increased 2.5 fold."},
        {"id": "P6", "page": 4, "section_id": "S3",
         "text": "Adverse events occurred in 3 of 24 patients."},
        {"id": "P7", "page": 4, "section_id": "S3",
         "text": "The intervention reduced hospital stay by 1.8 days."},
        {"id": "P8", "page": 5, "section_id": "S4",
         "text": "A limitation is the small sample size of 24 patients."},
    ],
    "figures": [
        {"id": "F1", "label": "Figure 1", "page": 2, "caption": "Figure 1. Study workflow.",
         "kind": "schematic", "asset_path": None, "asset_source": "none",
         "bbox": None, "confidence": 0.0},
        {"id": "F2", "label": "Figure 2", "page": 3,
         "caption": "Figure 2. Enzyme activity reached 12.4 U/mL at pH 7.4 after 30 min in 24 samples.",
         "kind": "raster", "asset_path": "work/assets/fig-F2.png", "asset_source": "page-crop",
         "bbox": [0, 0, 1, 1], "confidence": 0.7},
    ],
    "tables": [
        {"id": "T1", "label": "Table 1", "page": 4,
         "caption": "Table 1. Adverse events occurred in 3 of 24 patients.",
         "cells": [["Group", "n", "Events"], ["Treated", "12", "1"], ["Control", "12", "2"]],
         "n_rows": 3, "n_cols": 3},
    ],
    "equations": [{"id": "E1", "label": "Eq. 1", "page": 3, "text": "y = 2.5 x + 1.2"}],
}

OUTPUT_CONTRACT = {
    "case_id": "", "deck_pptx": "", "deck_pdf": "", "preview_pngs": [], "outline": "",
    "evidence_map": "", "speaker_notes": "", "status": "", "uncertainty": [],
    "change_log": [], "sources": [], "summary": "", "title": "", "language": "",
}

NOTES = {
    2: ("Open with the burden of disease: a chronic, progressive condition, and the audience "
        "should leave with a sense of scale. The following slide explains how activity was "
        "measured, so flag that all numbers here come from the source text."),
    3: ("Explain the measurement strategy and the cohort. Stress that assay conditions matter "
        "for comparability across groups, and that the next slide reports what was observed."),
    4: ("This is the pivotal quantitative result. Point at the curve, note the plateau, and "
        "remind the audience that these values are read directly from the figure caption. Ask "
        "whether the effect size is clinically relevant."),
    5: ("Present the two supporting observations: the histological score and the expression "
        "change. Note that the accompanying table lists safety events, which answers a "
        "separate question, then hand over to the limitations slide."),
    6: ("Close on what the study cannot claim. The cohort is small, so the effect estimates are "
        "imprecise. Invite questions about external validity and state explicitly that no "
        "causal claim is made here."),
}

# role, claim, bullets, evidence[(locator, kind, quote)], visual, notes
PAGE_SPECS = [
    ("title", DECK_TITLE,
     ["Interim analysis of the cohort"],
     [], {"asset": "none", "mode": "none"}, NOTES.get(1, "")),
    ("problem", "Chronic kidney disease affects 850 million people worldwide.",
     ["850 million people affected", "Fibrosis drives progression", "Need for early markers"],
     [("Section 1", "section",
       "Chronic kidney disease affects 850 million people worldwide.")],
     {"asset": "none", "mode": "none"}, NOTES[2]),
    ("method", "We measured enzyme activity in 24 samples.",
     ["24 samples analysed", "Assay at pH 7.4 for 30 min"],
     [("Section 2", "section", "We measured enzyme activity in 24 samples.")],
     {"asset": "none", "mode": "none"}, NOTES[3]),
    ("evidence", "Enzyme activity reached 12.4 U/mL at pH 7.4 after 30 min.",
     ["12.4 U/mL at pH 7.4", "Assay time 30 min"],
     [("Fig. 2b", "figure",
       "Enzyme activity reached 12.4 U/mL at pH 7.4 after 30 min in 24 samples.")],
     {"asset": "work/assets/fig-F2.png", "mode": "figure"}, NOTES[4]),
    ("evidence", "The treated group showed a 38 % reduction in fibrosis score.",
     ["38 % reduction vs control", "2.5 fold increase in HIF-1alpha"],
     [("Section 3", "section", "The treated group showed a 38 % reduction in fibrosis score."),
      ("Table 1", "table", "Table 1. Adverse events occurred in 3 of 24 patients.")],
     {"asset": "T1", "mode": "table"}, NOTES[5]),
    ("conclusion", "The intervention reduced hospital stay by 1.8 days.",
     ["1.8 day shorter stay", "Adverse events in 3 of 24 patients", "Small sample: 24 patients"],
     [("Section 3", "section", "The intervention reduced hospital stay by 1.8 days."),
      ("Section 4", "section", "A limitation is the small sample size of 24 patients.")],
     {"asset": "none", "mode": "none"}, NOTES[6]),
]

MAINLINE = {
    "problem": "Chronic kidney disease affects 850 million people worldwide and fibrosis drives progression.",
    "method": "Enzyme activity was measured in 24 samples at pH 7.4 for 30 min.",
    "evidence": ["12.4 U/mL at pH 7.4", "38 % reduction in fibrosis score"],
    "conclusion": "Hospital stay fell by 1.8 days with adverse events in 3 of 24 patients.",
    "limitations": ["Small sample size of 24 patients"],
}


def _r2_paper(paper):
    """Give the fixture the CONTRACT §4.2 fields the delegated engine needs.

    `evidence.py` is authoritative for gates D/E/F (r8), and it computes spans from
    `paper.text` + offset pairs (`sections[].text_span`, `pages[].text_span`) and from the
    per-item `span_text` of figures/tables.  A fixture without those fields would only
    exercise the fallback path, so they are derived here exactly as `ingest.py` emits them.
    """
    paras = paper.get("paragraphs") or []
    order = sorted(paras, key=lambda p: (p.get("page") or 0, str(p.get("id"))))
    text, spans = "", {}
    for p in order:
        if text:
            text += " "
        start = len(text)
        text += str(p.get("text") or "")
        spans[p["id"]] = [start, len(text)]
    paper["text"] = text
    page_spans, page_texts = {}, []
    for p in order:
        pg = p.get("page")
        s, e = spans[p["id"]]
        if pg not in page_spans:
            page_spans[pg] = [s, e]
        else:
            page_spans[pg] = [min(page_spans[pg][0], s), max(page_spans[pg][1], e)]
    maxpage = max(list(page_spans) + [0])
    for pg in range(1, maxpage + 1):
        sp = page_spans.get(pg)
        page_texts.append(text[sp[0]:sp[1]] if sp else "")
    paper["pages"] = [{"page": pg, "text_span": page_spans[pg]}
                      for pg in sorted(page_spans)]
    paper["page_texts"] = page_texts
    for s in paper.get("sections") or []:
        members = [p["id"] for p in order if p.get("section_id") == s.get("id")]
        if members:
            s["text_span"] = [min(spans[m][0] for m in members),
                              max(spans[m][1] for m in members)]
    for f in paper.get("figures") or []:
        f["span_text"] = " ".join(x for x in (f.get("label"), f.get("caption")) if x)
    for t in paper.get("tables") or []:
        cells = []
        for row in t.get("cells") or []:
            cells.append(" ".join(str(c) for c in row) if isinstance(row, (list, tuple)) else str(row))
        t["span_text"] = " ".join(x for x in ([t.get("caption")] + cells) if x)
    return paper


def base_fixture():
    """Mutable fixture description.  Injectors mutate this before it is written."""
    pages = []
    for i, (role, claim, bullets, ev, visual, notes) in enumerate(PAGE_SPECS, 1):
        pages.append({"index": i, "role": role, "claim": claim,
                      "bullets": [{"text": b, "level": 0} for b in bullets],
                      "evidence": [{"locator": l, "kind": k, "quote": q} for l, k, q in ev],
                      "visual": visual, "notes": notes, "layout": "Title and Content",
                      "capacity": {"bullets_used": len(bullets), "bullets_max": 6,
                                   "claim_chars": len(claim), "claim_max": 120},
                      "uncertainty": []})
    n = len(PAGE_SPECS)
    result = {"case_id": "SYNTHETIC-001", "status": "ok",
              "deliverables": {"deck_pptx": "deck.pptx", "deck_pdf": "deck.pdf",
                               "previews": ["preview/slide-%02d.png" % i for i in range(1, n + 1)],
                               "outline": "outline.json", "evidence_map": "evidence_map.json",
                               "change_record": "change_record.json"},
              "output_contract_unmapped": [],
              "sources": [{"rel": "paper.pdf", "sha256": "0" * 64, "pages": 5}],
              "uncertainty": ["preview rendered via soffice in the fixture environment"],
              "change_record": [{"at": "2026-11-23T00:00:00Z", "what": "fixture deck built",
                                 "why": "selftest baseline"}],
              "audit": {"gates": {}, "render": {"method": "soffice", "faithful": True}}}
    # fill every output_contract key with a non-empty value so gate A is exercised, not bypassed
    result.update({
        "case_id": "SYNTHETIC-001", "deck_pptx": "deck.pptx", "deck_pdf": "deck.pdf",
        "preview_pngs": ["preview/slide-%02d.png" % i for i in range(1, n + 1)],
        "outline": "outline.json", "evidence_map": "evidence_map.json",
        "speaker_notes": "notes.json", "status": "ok",
        "uncertainty": ["preview rendered via soffice in the fixture environment"],
        "change_log": [{"at": "2026-11-23T00:00:00Z", "what": "fixture deck built",
                        "why": "selftest baseline"}],
        "sources": [{"rel": "paper.pdf", "sha256": "0" * 64, "pages": 5}],
        "summary": {"problem": MAINLINE["problem"], "method": MAINLINE["method"],
                    "conclusion": MAINLINE["conclusion"]},
        "title": DECK_TITLE, "language": "en",
    })
    return {
        "pages": pages, "n_slides": n, "pdf_pages": n,
        "paper": _r2_paper(json.loads(json.dumps(PAPER))),
        "constraints": {"case_id": "SYNTHETIC-001", "audience": "clinical researchers",
                        "duration_min": 10, "slide_count_max": 12, "slide_count_min": None,
                        "language": "en", "template_rel": "template.pptx",
                        "starting_deck_rel": None,
                        "output_contract": json.loads(json.dumps(OUTPUT_CONTRACT)),
                        "raw_hints": [], "unknowns": []},
        "content": {"deck_title": DECK_TITLE, "subtitle": "Interim analysis",
                    "audience": "clinical researchers",
                    "mainline": json.loads(json.dumps(MAINLINE)),
                    "pages": [{"role": p["role"], "claim": p["claim"], "bullets": p["bullets"],
                               "evidence": p["evidence"], "visual": p["visual"],
                               "notes": p["notes"]} for p in pages]},
        "outline": {"deck_title": DECK_TITLE, "mainline": json.loads(json.dumps(MAINLINE)),
                    "pages": json.loads(json.dumps(pages)),
                    "checks": {"mainline_complete": True, "pages": n, "pages_max": 12}},
        "deck_report": {"template_rel": "template.pptx",
                        "slides": [{"index": p["index"], "layout": "Title and Content",
                                    "placeholder_used": True,
                                    "shapes": [{"kind": "title", "chars": 8, "font_pt": 28}],
                                    "overflow": False, "theme_overridden": False} for p in pages],
                        "theme": {"name": "Office Theme",
                                  "fonts": {"major": "Calibri Light", "minor": "Calibri"},
                                  "overrides": []},
                        "assets_placed": [{"slide": 4, "asset": "fig-F2.png",
                                           "source": "page-crop"}]},
        "render_report": {"method": "soffice", "faithful_pptx_render": True, "pdf": "deck.pdf",
                          "pdf_pages": n,
                          "pngs": ["preview/slide-%02d.png" % i for i in range(1, n + 1)],
                          "png_dpi": 144,
                          "fonts": {"embedded": ["Calibri"], "missing": [], "fallback_used": []},
                          "fallbacks": []},
        "result": result,
        "skip_json": [], "skip_binary": [],
    }


def write_fixture(fx, work, out):
    for d in (work, out):
        if os.path.isdir(d):
            shutil.rmtree(d)
        os.makedirs(d)
    os.makedirs(os.path.join(out, "preview"), exist_ok=True)

    # real binaries
    template = os.path.join(work, "template.pptx")
    try:
        make_template(template)
        # `deck_from_default` injects the "template exists but was ignored" defect: the deck is
        # then built from the built-in default, whose layout NAMES coincide with the template's
        # (both derive from the Office default) — only the canvas size differs.
        base = None if fx.get("deck_from_default") else template
        layout_names = build_pptx(os.path.join(out, "deck.pptx"), fx["n_slides"], base)
        for s, name in zip(fx["deck_report"]["slides"], layout_names):
            s["layout"] = name
    except Exception as exc:                            # noqa: BLE001
        # NO silent degradation: a fixture without a real deck would make gate G untested
        raise RuntimeError("fixture build failed (python-pptx): %s: %s" % (type(exc).__name__, exc))
    with open(os.path.join(out, "deck.pdf"), "wb") as fh:
        fh.write(minimal_pdf(fx["pdf_pages"]))
    for i in range(1, fx["n_slides"] + 1):
        with open(os.path.join(out, "preview", "slide-%02d.png" % i), "wb") as fh:
            fh.write(png_bytes())
    for name in list(fx["skip_binary"]):
        p = os.path.join(out, name) if "." in os.path.basename(name) else os.path.join(work, name)
        if os.path.isfile(p):
            os.remove(p)

    for name in ("paper", "constraints", "content", "outline", "deck_report", "render_report"):
        if name + ".json" in fx["skip_json"]:
            continue
        with open(os.path.join(work, name + ".json"), "w", encoding="utf-8", newline="\n") as fh:
            json.dump(fx[name], fh, ensure_ascii=False, indent=1)
    with open(os.path.join(work, "case.json"), "w", encoding="utf-8", newline="\n") as fh:
        json.dump({"case_id": "SYNTHETIC-001", "output_contract":
                   fx["constraints"]["output_contract"]}, fh, ensure_ascii=False, indent=1)
    if "result.json" not in fx["skip_json"]:
        with open(os.path.join(out, "result.json"), "w", encoding="utf-8", newline="\n") as fh:
            json.dump(fx["result"], fh, ensure_ascii=False, indent=1)


# --------------------------------------------------------------------------- #
# injectors
# --------------------------------------------------------------------------- #
def _p(fx, index):
    return fx["outline"]["pages"][index - 1]


def inj_fabricated_number(fx):
    _p(fx, 4)["claim"] = "Enzyme activity reached 99.9 U/mL at pH 7.4 after 30 min."


def inj_fabricated_unit(fx):
    _p(fx, 6)["bullets"][0]["text"] = "1.8 weeks shorter stay"


def inj_dangling_figure(fx):
    _p(fx, 4)["evidence"][0]["locator"] = "Fig. 9"


def inj_quote_not_verbatim(fx):
    _p(fx, 2)["evidence"][0]["quote"] = "Chronic kidney disease affects 900 million people worldwide."


def inj_two_claims(fx):
    _p(fx, 2)["claim"] = ["Chronic kidney disease affects 850 million people worldwide.",
                          "Fibrosis drives disease progression."]


def inj_over_bullets(fx):
    for extra in ("Extra bullet one", "Extra bullet two", "Extra bullet three",
                  "Extra bullet four", "Extra bullet five"):
        _p(fx, 2)["bullets"].append({"text": extra, "level": 0})


def inj_long_bullet(fx):
    _p(fx, 3)["bullets"].append({"text": "This bullet is deliberately far too long for a "
                                         "single line of slide body text and must be flagged",
                                 "level": 0})


def inj_long_claim(fx):
    _p(fx, 4)["claim"] = ("This claim sentence is deliberately written to exceed the one hundred "
                          "and twenty character limit that the frozen contract imposes on every "
                          "single slide claim in the deck")


def inj_no_evidence(fx):
    _p(fx, 2)["evidence"] = []


def inj_notes_copy_body(fx):
    p = _p(fx, 2)
    p["notes"] = (str(p["claim"]) + " " + " ".join(b["text"] for b in p["bullets"]) +
                  " " + str(p["claim"]) + " " + " ".join(b["text"] for b in p["bullets"]))


def inj_notes_short(fx):
    _p(fx, 3)["notes"] = "Too short."


def inj_notes_empty(fx):
    _p(fx, 5)["notes"] = ""


def inj_over_cap(fx):
    fx["constraints"]["slide_count_max"] = 4


def inj_mainline_no_conclusion(fx):
    # gate B accepts the mainline from outline.json or content.json, so blank it in both:
    # otherwise the gate would legitimately read the copy that still has a conclusion.
    fx["content"]["mainline"]["conclusion"] = ""
    fx["outline"]["mainline"]["conclusion"] = ""


def inj_contract_key_missing(fx):
    fx["result"].pop("deck_pdf", None)
    fx["constraints"]["output_contract"]["deck_pdf"] = ""


def inj_contract_key_unmapped(fx):
    fx["result"]["deck_pdf"] = None
    fx["result"]["output_contract_unmapped"] = ["deck_pdf"]
    fx["constraints"]["output_contract"]["deck_pdf"] = ""


def inj_invalid_status(fx):
    fx["result"]["status"] = "finished"


def inj_schematic_visual_as_data(fx):
    _p(fx, 4)["visual"] = {"asset": "F1", "mode": "schematic"}


def inj_schematic_kind_as_data(fx):
    for f in fx["paper"]["figures"]:
        if f["id"] == "F2":
            f["kind"] = "schematic"


def inj_render_pages_lie(fx):
    fx["render_report"]["pdf_pages"] = fx["n_slides"] + 3


def inj_pdf_page_mismatch(fx):
    fx["pdf_pages"] = fx["n_slides"] - 1
    fx["render_report"]["pdf_pages"] = fx["n_slides"] - 1


def inj_png_missing(fx):
    fx["render_report"]["pngs"] = fx["render_report"]["pngs"][:3]


def inj_theme_overrides(fx):
    fx["deck_report"]["theme"]["overrides"] = [{"slide": i, "what": "explicit font size"}
                                               for i in range(1, 6)]


def inj_overflow(fx):
    fx["deck_report"]["slides"][2]["overflow"] = True


def inj_deck_missing(fx):
    fx["skip_binary"].append("deck.pptx")


def inj_template_ignored(fx):
    """Template exists and is named in constraints.json, but the deck was built from the
    built-in default: layout names coincide, only the measured canvas size differs."""
    fx["deck_from_default"] = True


def inj_pdf_missing(fx):
    fx["skip_binary"].append("deck.pdf")


def inj_internal_layout_lie(fx):
    fx["render_report"]["method"] = "internal-layout"
    fx["render_report"]["faithful_pptx_render"] = True


def inj_paper_missing(fx):
    fx["skip_json"].append("paper.json")


def inj_pages_missing(fx):
    fx["skip_json"] += ["outline.json", "content.json"]


def inj_change_record_empty(fx):
    fx["result"]["change_record"] = []
    fx["result"]["change_log"] = []


def inj_content_absent_disclosed(fx):
    """§4.4: content.json optional, but the plan must disclose `content_json_absent`."""
    fx["skip_json"].append("content.json")
    fx["outline"]["checks"]["uncertainty"] = [
        {"kind": "content_json_absent",
         "derived": "autoplan from paper headings (fixture)"}]


def inj_content_absent_undisclosed(fx):
    fx["skip_json"].append("content.json")
    fx["outline"]["checks"]["uncertainty"] = [{"kind": "derived_deck_title"}]


def inj_no_number_pair(fx):
    """Strip every number from the deck so gate E has nothing to exercise -> warn, not pass."""
    for p in fx["outline"]["pages"]:
        p["claim"] = re.sub(r"\d+(?:\.\d+)?", "", str(p["claim"])).replace("  ", " ").strip()
        for b in p["bullets"]:
            b["text"] = re.sub(r"\d+(?:\.\d+)?", "", b["text"]).replace("  ", " ").strip()


# name, target gate, expected status, injector, evidence substring
CASES = [
    ("fabricated_number",        "E", "fail", inj_fabricated_number,        "not verbatim"),
    ("fabricated_unit",          "E", "fail", inj_fabricated_unit,          "weeks"),
    ("quote_not_verbatim",       "E", "fail", inj_quote_not_verbatim,       "quote(s) not verbatim"),
    ("no_number_pair",           "E", "warn", inj_no_number_pair,           "unexercised"),
    ("dangling_figure_ref",      "D", "fail", inj_dangling_figure,          "dangling"),
    ("page_without_evidence",    "D", "fail", inj_no_evidence,              "cite no evidence"),
    ("paper_json_missing",       "D", "fail", inj_paper_missing,            "paper.json"),
    ("pages_missing",            "C", "fail", inj_pages_missing,            "0 pages"),
    ("two_claims_on_page",       "C", "fail", inj_two_claims,               ">1 claim"),
    ("over_six_bullets",         "C", "fail", inj_over_bullets,             "over 6 bullets"),
    ("over_long_bullet",         "C", "fail", inj_long_bullet,              "over limit"),
    ("over_long_claim",          "C", "fail", inj_long_claim,               "over limit"),
    ("slide_count_over_cap",     "B", "fail", inj_over_cap,                 "slide_count_max"),
    ("mainline_no_conclusion",   "B", "fail", inj_mainline_no_conclusion,   "conclusion"),
    ("contract_key_missing",     "A", "fail", inj_contract_key_missing,     "undeclared-missing"),
    ("contract_key_unmapped",    "A", "warn", inj_contract_key_unmapped,    "unmapped disclosure"),
    ("invalid_status",           "A", "fail", inj_invalid_status,           "not in {ok,partial,failed}"),
    ("schematic_visual_as_data", "F", "fail", inj_schematic_visual_as_data, "schematic as data"),
    ("schematic_kind_as_data",   "F", "fail", inj_schematic_kind_as_data,   "schematic as data"),
    ("notes_copy_body",          "H", "fail", inj_notes_copy_body,          "copy page body"),
    ("notes_too_short",          "H", "fail", inj_notes_short,              "notes < 40"),
    ("notes_empty",              "H", "fail", inj_notes_empty,              "empty notes"),
    ("render_pages_lie",         "I", "fail", inj_render_pages_lie,         "untruthful"),
    ("pdf_page_mismatch",        "I", "fail", inj_pdf_page_mismatch,        "!= slides"),
    ("png_missing",              "I", "fail", inj_png_missing,              "need one per slide"),
    ("pdf_missing",              "I", "fail", inj_pdf_missing,              "deck.pdf not found"),
    ("internal_layout_lie",      "I", "fail", inj_internal_layout_lie,      "not truthful"),
    ("theme_overrides",          "G", "fail", inj_theme_overrides,          "theme overrides"),
    ("slide_overflow",           "G", "fail", inj_overflow,                 "overflow flags true"),
    ("deck_pptx_missing",        "G", "fail", inj_deck_missing,             "deck.pptx missing"),
    ("template_ignored_by_deck", "G", "fail", inj_template_ignored,         "template IGNORED"),
    ("change_record_empty",      "J", "fail", inj_change_record_empty,      "change_record is empty"),
    # §4.4 both directions: with the disclosure gate B is silent; without it, it warns
    ("content_absent_disclosed", "B", "pass", inj_content_absent_disclosed, "mainline=3/3"),
    ("content_absent_undisclosed", "B", "warn", inj_content_absent_undisclosed, "content_json_absent"),
]


# --------------------------------------------------------------------------- #
# runner
# --------------------------------------------------------------------------- #
class Result(object):
    def __init__(self, name, ok, note):
        self.name, self.ok, self.note = name, ok, note


def _run_fixture(fx, name, write=False):
    work = os.path.join(SCRATCH, name, "work")
    out = os.path.join(SCRATCH, name, "out")
    write_fixture(fx, work, out)
    return validate.run(work, out, write=write)


def _has_number(text):
    return bool(re.search(r"\d", str(text or "")))


def case_negative(name, gate, expect_status, injector, expect_sub):
    fx = base_fixture()
    if injector:
        injector(fx)
    res = _run_fixture(fx, name, write=False)
    statuses = {g["id"]: g["status"] for g in res["gates"]}
    ev = res["gate_evidence"].get(gate, "")
    got = statuses.get(gate)
    problems = []
    if got != expect_status:
        problems.append("gate %s status=%s expected %s" % (gate, got, expect_status))
    if expect_sub and expect_sub not in ev:
        problems.append("evidence lacks %r" % expect_sub)
    if not _has_number(ev):
        problems.append("evidence carries no measured number")
    note = "gate %s=%s exit=%d | %s" % (gate, got, res["exit_code"], ev[:150])
    return Result(name, not problems, "; ".join(problems) + " | " + note if problems else note)


def case_clean():
    """Positive control: the same fixture, run twice, must be all-pass on the 2nd run."""
    name = "clean_all_pass"
    fx = base_fixture()
    work = os.path.join(SCRATCH, name, "work")
    out = os.path.join(SCRATCH, name, "out")
    write_fixture(fx, work, out)
    r1 = validate.run(work, out, write=True)
    r2 = validate.run(work, out, write=True)
    problems = []
    if r2["summary"]["fail"] or r2["summary"]["warn"]:
        problems.append("2nd run not all-pass: %s" % r2["summary"])
    if r2["exit_code"] != 0:
        problems.append("2nd run exit=%d" % r2["exit_code"])
    if r1["summary"]["pass"] < 8:
        problems.append("1st run only %d pass (fixture expected >=8): %s"
                        % (r1["summary"]["pass"], r1["summary"]))
    for gid, ev in r2["gate_evidence"].items():
        st = [g["status"] for g in r2["gates"] if g["id"] == gid][0]
        if st == "pass" and not _has_number(ev):
            problems.append("gate %s pass without a number" % gid)
    # artefacts the task requires this file to produce
    rep = os.path.join(work, "validation_report.json")
    evm = os.path.join(out, "evidence_map.json")
    for p in (rep, evm):
        if not os.path.isfile(p):
            problems.append("missing artefact %s" % p)
    if os.path.isfile(rep):
        with open(rep, encoding="utf-8") as fh:
            got = json.load(fh)
        if len(got.get("gates") or []) != 10:
            problems.append("validation_report has %d gates (expected 10)"
                            % len(got.get("gates") or []))
        if [g["id"] for g in got["gates"]] != list("ABCDEFGHIJ"):
            problems.append("gate ids not A..J in order")
    if os.path.isfile(evm):
        with open(evm, encoding="utf-8") as fh:
            em = json.load(fh)
        pages = em.get("pages") or []
        if len(pages) != fx["n_slides"]:
            problems.append("evidence_map pages=%d expected %d" % (len(pages), fx["n_slides"]))
        if not any(p.get("locators") for p in pages):
            problems.append("evidence_map has no locator rows")
    note = "run1=%s run2=%s exit2=%d" % (r1["summary"], r2["summary"], r2["exit_code"])
    return Result(name, not problems, "; ".join(problems) + " | " + note if problems else note)


def case_reproducibility_diff():
    """J must catch a second run whose outline.json changed, with no uncertainty disclosure."""
    name = "reproducibility_diff"
    fx = base_fixture()
    work = os.path.join(SCRATCH, name, "work")
    out = os.path.join(SCRATCH, name, "out")
    write_fixture(fx, work, out)
    validate.run(work, out, write=True)                  # records the baseline
    p = os.path.join(work, "outline.json")
    with open(p, encoding="utf-8") as fh:
        doc = json.load(fh)
    doc["pages"][1]["bullets"].append({"text": "Late addition", "level": 0})
    with open(p, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(doc, fh, ensure_ascii=False, indent=1)
    res = validate.run(work, out, write=True)
    statuses = {g["id"]: g["status"] for g in res["gates"]}
    ev = res["gate_evidence"]["J"]
    problems = []
    if statuses.get("J") != "fail":
        problems.append("gate J status=%s expected fail" % statuses.get("J"))
    if "NOT byte-identical" not in ev:
        problems.append("evidence lacks 'NOT byte-identical': %s" % ev[:200])
    note = "gate J=%s exit=%d | %s" % (statuses.get("J"), res["exit_code"], ev[:160])
    return Result(name, not problems, "; ".join(problems) + " | " + note if problems else note)


def case_invariant():
    """The 'no pass without a measured number' invariant must itself be enforced."""
    name = "invariant_pass_needs_number"
    problems, notes = [], []
    try:
        validate._gate("Z", "probe", "pass", "everything looks fine")
        problems.append("_gate accepted a pass with no measured number")
    except ValueError as exc:
        notes.append("raised ValueError (%s)" % str(exc)[:80])
    g = validate._gate("Z", "probe", "pass", "checked 7 artefacts")
    notes.append("numeric pass accepted: %r" % g["evidence"])
    g2 = validate._enforce_number_invariant([{"id": "Z", "name": "probe", "status": "pass",
                                              "evidence": "no digits", "details": {}}])
    if g2[0]["status"] != "fail":
        problems.append("_enforce_number_invariant did not downgrade a silent pass")
    else:
        notes.append("post-hoc downgrade -> %s" % g2[0]["status"])
    return Result(name, not problems, "; ".join(problems) + " | " + "; ".join(notes)
                  if problems else "; ".join(notes))


def case_engine_pin():
    """CONTRACT §6 r8: gates D/E/F must resolve through evidence.py.

    Two independent resolver implementations previously disagreed on `Section 1`
    (mine: S1 Abstract; evidence.py: S1 Introduction).  This pins the gate's verdict to the
    engine's for the locator families that diverged, and asserts the delegation is in effect.
    """
    problems, notes = [], []
    engine, why = validate.evidence_engine()
    if engine is None:
        problems.append("evidence.py engine is NOT in use: %s" % why)
    paper = _r2_paper(json.loads(json.dumps(PAPER)))
    locators = ["Section 1", "Section Abstract", "Section 2.1", "Page 2", "Fig. 9",
                "Fig. 2b", "Table 1"]
    for loc in locators:
        mine = validate.resolve_locator(loc, paper)
        theirs = engine.resolve(loc, paper) if engine is not None else {}
        same = (bool(mine.get("ok")) == bool(theirs.get("ok"))
                and (not mine.get("ok")
                     or (str(mine.get("id")) == str(theirs.get("id"))
                         and str(mine.get("page")) == str(theirs.get("page")))))
        notes.append("%s: gate ok=%s id=%s | evidence ok=%s id=%s %s"
                     % (loc, mine.get("ok"), mine.get("id"), theirs.get("ok"), theirs.get("id"),
                        "" if same else "  <<< DIVERGENT"))
        if not same:
            problems.append("gate and evidence.py disagree on %r" % loc)
    return Result("evidence_engine_pinned", not problems,
                  ("; ".join(problems) + " | " if problems else "all %d locators agree | " % len(locators))
                  + " ; ".join(notes[:4]))


def case_resolver_api():
    """A couple of direct §7 resolver probes so a regression is caught here too."""
    problems, notes = [], []
    ctx = {"deliverables": {"deck_pptx": "out/deck.pptx"}, "case_id": "X", "status": "ok"}
    fam, val, _r = validate.resolve_contract_key("演示文稿", ctx)
    if fam != "deck_path" or val != "out/deck.pptx":
        problems.append("CJK 演示文稿 -> %r/%r" % (fam, val))
    notes.append("演示文稿 -> %s=%s" % (fam, val))
    fam, val, _r = validate.resolve_contract_key("zorblatt_frobnication", ctx)
    if fam is not None or not isinstance(val, dict) or val.get("key") != "zorblatt_frobnication":
        problems.append("unknown key -> %r/%r" % (fam, val))
    notes.append("unknown -> fam=%s honest_dict=%s" % (fam, isinstance(val, dict)))
    return Result("resolver_api", not problems, "; ".join(problems) + " | " + "; ".join(notes)
                  if problems else "; ".join(notes))


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--case", action="append", default=[], help="run only these cases")
    ap.add_argument("--list", action="store_true")
    args = ap.parse_args(argv)

    if args.list:
        for name, gate, st, _inj, sub in CASES:
            print("  %-26s gate=%-2s expect=%-4s evidence=%r" % (name, gate, st, sub))
        print("  %-26s %s" % ("clean_all_pass", "positive control"))
        print("  %-26s %s" % ("reproducibility_diff", "gate J"))
        print("  %-26s %s" % ("invariant_pass_needs_number", "engine invariant"))
        print("  %-26s %s" % ("resolver_api", "§7 resolver"))
        return 0

    if os.path.isdir(SCRATCH):
        shutil.rmtree(SCRATCH)
    os.makedirs(SCRATCH, exist_ok=True)

    selected = set(args.case)
    results = []
    if not selected or "clean_all_pass" in selected:
        results.append(case_clean())
    for name, gate, st, inj, sub in CASES:
        if selected and name not in selected:
            continue
        try:
            results.append(case_negative(name, gate, st, inj, sub))
        except Exception as exc:                        # noqa: BLE001
            results.append(Result(name, False, "harness error %s: %s" % (type(exc).__name__, exc)))
    if not selected or "reproducibility_diff" in selected:
        results.append(case_reproducibility_diff())
    if not selected or "invariant_pass_needs_number" in selected:
        results.append(case_invariant())
    if not selected or "resolver_api" in selected:
        results.append(case_resolver_api())
    if not selected or "evidence_engine_pinned" in selected:
        try:
            results.append(case_engine_pin())
        except Exception as exc:                        # noqa: BLE001
            results.append(Result("evidence_engine_pinned", False,
                                  "harness error %s: %s" % (type(exc).__name__, exc)))

    width = max(len(r.name) for r in results)
    print("=" * 100)
    print("SELFTEST — injected-defect negative tests for gates A..J (ARMI2611000071v2)")
    print("=" * 100)
    for r in results:
        print("[%s] %-*s %s" % ("PASS" if r.ok else "FAIL", width, r.name, r.note))
    n_pass = sum(1 for r in results if r.ok)
    print("-" * 100)
    print("RESULT: %d/%d PASS  (negative tests are the product: each injected defect must be CAUGHT)"
          % (n_pass, len(results)))
    print(json.dumps({"pass": n_pass, "total": len(results),
                      "failed": [r.name for r in results if not r.ok]}, ensure_ascii=False))
    return 0 if n_pass == len(results) else 3


if __name__ == "__main__":
    sys.exit(main())
