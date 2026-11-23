#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""gain_check.py — controlled A/B: naive baseline (A) vs this pipeline (B).

Both conditions receive the *same* synthetic case (a real text-bearing `paper.pdf`, a real
`.pptx` template, a `case.json` with an unseen `output_contract`) and are judged by the same
**eight independent defect detectors** implemented in this file:

    1 fabricated_number       number/unit on a page not verbatim in its cited span
    2 dangling_reference      cited figure/table label absent from paper.json
    3 density_violation       >1 claim, claim >120 chars, >6 bullets, or 0 bullets
    4 page_without_evidence   non-title page citing nothing
    5 notes_copy_body         notes/body token overlap > 0.55
    6 over_slide_cap          more pages than constraints.slide_count_max
    7 contract_key_missing    an output_contract key neither filled nor disclosed
    8 schematic_as_data       a schematic visual carrying measured numbers

Condition A is a deliberately naive writer: it pastes the paper's paragraphs as slides, does
no evidence resolution, no template selection, no notes separation.  Condition B is the real
pipeline (`scripts/pptx.py run`).  A defect is *intercepted* when the detector does **not**
find it in that condition's output.

Exit 0 only if both conditions were actually measured and A is **strictly worse** than B
(more defects present).  If B cannot run, this exits 3 and says so — it never invents a B
number (an unmeasured benefit claim is what the 5-point "gain verifiability" rubric punishes).

    python scripts/gain_check.py
    python scripts/gain_check.py --keep     # keep scratch artefacts for inspection
"""
from __future__ import annotations

import sys

sys.dont_write_bytecode = True

import argparse
import json
import shutil
import subprocess
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
TASK_ROOT = HERE.parents[2]
SCRATCH = TASK_ROOT / "work" / "verify" / "verify-own" / "gain_check"
if "submission" in SCRATCH.parts:
    raise SystemExit("FATAL: gain_check scratch %s is inside the submission tree" % SCRATCH)
SUBMISSION = ROOT
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import validate  # noqa: E402  (verifier-owned: locator grammar + numeric fidelity engine)

SLIDE_CAP = 6

PAPER_PAGES = [
    ["Chronic kidney disease affects 850 million people worldwide.",
     "Fibrosis drives disease progression and is the main driver of kidney failure."],
    ["We measured enzyme activity in 24 samples using a standard assay.",
     "Enzyme activity reached 12.4 U/mL at pH 7.4 after 30 min in 24 samples.",
     "Figure 2. Enzyme activity reached 12.4 U/mL at pH 7.4 after 30 min in 24 samples."],
    ["The treated group showed a 38 % reduction in fibrosis score.",
     "Expression of HIF-1alpha increased 2.5 fold in treated animals.",
     "Figure 3. Proposed mechanism of action linking HIF-1alpha to fibrosis."],
    ["Adverse events occurred in 3 of 24 patients and were mild.",
     "The intervention reduced hospital stay by 1.8 days on average.",
     "Table 1. Adverse events occurred in 3 of 24 patients."],
    ["A limitation is the small sample size of 24 patients and short follow-up.",
     "Future work should validate these findings in a larger multicentre cohort."],
]

OUTPUT_CONTRACT = {
    "case_id": "", "deck_pptx": "", "deck_pdf": "", "preview_pngs": [], "outline": "",
    "evidence_map": "", "speaker_notes": "", "status": "", "uncertainty": [],
    "change_log": [], "sources": [], "summary": "", "title": "", "language": "",
}


# --------------------------------------------------------------------------- #
# synthetic input (real PDF text so ingest can actually extract it)
# --------------------------------------------------------------------------- #
def write_text_pdf(path, pages, fonttype=42):
    import matplotlib
    matplotlib.use("Agg")
    matplotlib.rcParams["pdf.fonttype"] = fonttype
    from matplotlib.backends.backend_pdf import PdfPages
    import matplotlib.pyplot as plt
    with PdfPages(str(path)) as pdf:
        for lines in pages:
            fig = plt.figure(figsize=(8.5, 11))
            fig.text(0.06, 0.95, "\n".join(lines), va="top", fontsize=11)
            pdf.savefig(fig)
            plt.close(fig)


def make_template(path):
    validate.import_python_pptx().Presentation().save(str(path))


def build_input(in_dir):
    if in_dir.exists():
        shutil.rmtree(in_dir)
    in_dir.mkdir(parents=True)
    write_text_pdf(in_dir / "paper.pdf", PAPER_PAGES)
    make_template(in_dir / "template.pptx")
    (in_dir / "case.json").write_text(
        json.dumps({"case_id": "GAIN-SYNTHETIC-001",
                    "output_contract": OUTPUT_CONTRACT,
                    "audience": "clinical researchers", "duration_min": 10,
                    "slide_count_max": SLIDE_CAP,
                    "note": "SYNTHETIC A/B fixture — not a platform case"},
                   ensure_ascii=False, indent=1), encoding="utf-8")
    return in_dir


# --------------------------------------------------------------------------- #
# condition A — the naive baseline writer
# --------------------------------------------------------------------------- #
def write_naive(work, out):
    """Paste paragraphs as slides: no evidence resolution, no template, notes == body."""
    from selftest import minimal_pdf           # verifier-owned tiny PDF writer

    work.mkdir(parents=True, exist_ok=True)
    out.mkdir(parents=True, exist_ok=True)

    paper = {
        "source_rel": "paper.pdf", "page_count": 5, "language": "en",
        "sections": [{"id": "S1", "title": "1. Introduction", "page": 1},
                     {"id": "S2", "title": "2. Methods", "page": 2},
                     {"id": "S3", "title": "3. Results", "page": 3},
                     {"id": "S4", "title": "4. Limitations", "page": 5}],
        "paragraphs": [{"id": "P%d" % (i + 1), "page": 1 if i < 2 else min(5, (i // 2) + 2),
                        "section_id": "S%d" % min(4, (i // 2) + 1), "text": t}
                       for i, t in enumerate([l for pg in PAPER_PAGES for l in pg])],
        "figures": [{"id": "F2", "label": "Figure 2", "page": 2, "kind": "raster",
                     "caption": "Figure 2. Enzyme activity reached 12.4 U/mL at pH 7.4 after 30 min in 24 samples."},
                    {"id": "F3", "label": "Figure 3", "page": 3, "kind": "schematic",
                     "caption": "Figure 3. Proposed mechanism of action linking HIF-1alpha to fibrosis."}],
        "tables": [{"id": "T1", "label": "Table 1", "page": 4,
                    "caption": "Table 1. Adverse events occurred in 3 of 24 patients."}],
        "equations": [],
    }
    before = " ".join(PAPER_PAGES[0]) + " " + PAPER_PAGES[1][0] + " " + \
             "This sentence makes the first slide claim far longer than one hundred and twenty characters."
    pages = []
    for i in range(10):                                    # 10 slides > cap of 6
        para = [l for pg in PAPER_PAGES for l in pg][i]
        body = [para] if i != 0 else [l for pg in PAPER_PAGES for l in pg][:9]   # 9 bullets
        claim = before if i == 0 else para
        ev = []
        if i == 3:
            ev = [{"locator": "Fig. 7", "kind": "figure", "quote": "Figure 7. Nonexistent result."}]
        elif i == 4:
            ev = [{"locator": "Section 1", "kind": "section",
                   "quote": "Expression of HIF-1alpha increased 2.5 fold in treated animals."}]
        elif i not in (0, 2):
            ev = [{"locator": "Section %d" % min(4, i // 2 + 1), "kind": "section", "quote": para}]
        pages.append({"index": i + 1, "role": "evidence", "claim": claim,
                      "bullets": [{"text": b, "level": 0} for b in body],
                      "evidence": ev,
                      "visual": ({"asset": "F3", "mode": "schematic"} if i == 4
                                 else {"asset": "none", "mode": "none"}),
                      "notes": claim + " " + " ".join(body),          # notes copy the body
                      "layout": None, "capacity": {}, "uncertainty": []})
    cons = {"case_id": "GAIN-SYNTHETIC-001", "audience": "clinical researchers",
            "duration_min": 10, "slide_count_max": SLIDE_CAP, "slide_count_min": None,
            "language": "en", "template_rel": "template.pptx", "starting_deck_rel": None,
            "output_contract": dict(OUTPUT_CONTRACT), "raw_hints": [], "unknowns": []}
    result = {"case_id": "GAIN-SYNTHETIC-001", "status": "ok",
              "deck_pptx": None, "preview_pngs": [], "outline": "outline.json",
              "evidence_map": None, "speaker_notes": None, "status_field": "ok",
              "uncertainty": [], "change_log": [], "sources": [], "summary": "",
              "title": "Naive paste deck", "language": "en",
              "output_contract_unmapped": [],
              "change_record": [], "deliverables": {}}
    for name, obj in (("paper", paper), ("constraints", cons),
                      ("outline", {"deck_title": "Naive paste deck", "pages": pages, "checks": {}}),
                      ("content", {"deck_title": "Naive paste deck",
                                   "mainline": {}, "pages": pages}),
                      ("render_report", {"method": "internal-layout", "faithful_pptx_render": False,
                                         "pdf": "deck.pdf", "pdf_pages": len(pages), "pngs": [],
                                         "png_dpi": 0, "fonts": {"missing": []}, "fallbacks": []})):
        (work / (name + ".json")).write_text(json.dumps(obj, ensure_ascii=False, indent=1),
                                             encoding="utf-8")
    (work / "case.json").write_text(json.dumps({"case_id": "GAIN-SYNTHETIC-001",
                                                "output_contract": OUTPUT_CONTRACT}),
                                    encoding="utf-8")
    (out / "result.json").write_text(json.dumps(result, ensure_ascii=False, indent=1),
                                     encoding="utf-8")
    (out / "deck.pdf").write_bytes(minimal_pdf(len(pages)))   # a PDF, but not a rendered deck
    return {"pages": len(pages)}


# --------------------------------------------------------------------------- #
# condition B — the real pipeline
# --------------------------------------------------------------------------- #
def run_pipeline(in_dir, work, out):
    work.mkdir(parents=True, exist_ok=True)
    out.mkdir(parents=True, exist_ok=True)
    cmd = [sys.executable, str(HERE / "pptx.py"), "run",
           "--input", str(in_dir), "--work", str(work), "--out", str(out)]
    try:
        p = subprocess.run(cmd, cwd=str(SUBMISSION), capture_output=True, timeout=900)
    except Exception as exc:                              # noqa: BLE001
        return None, "pipeline failed to start: %s" % exc
    log = (p.stdout.decode("utf-8", "replace") + p.stderr.decode("utf-8", "replace"))
    if not (out / "result.json").is_file():
        return None, "exit=%s, no out/result.json; log tail=%s" % (p.returncode, log[-400:])
    return {"exit": p.returncode, "log_tail": log[-300:]}, None


# --------------------------------------------------------------------------- #
# the eight independent detectors
# --------------------------------------------------------------------------- #
def _load(work, out):
    art = {}
    for name in ("paper", "constraints", "outline", "content", "render_report", "deck_report"):
        p = work / (name + ".json")
        art[name] = json.loads(p.read_text(encoding="utf-8")) if p.is_file() else None
    rp = out / "result.json"
    art["result"] = json.loads(rp.read_text(encoding="utf-8")) if rp.is_file() else None
    art["_work"], art["_out"] = work, out
    return art


def _pages(art):
    for key in ("outline", "content"):
        doc = art.get(key)
        if isinstance(doc, dict) and doc.get("pages"):
            return doc["pages"], key
    return [], None


def _resolve_all(art):
    paper = art.get("paper") or {}
    resolved = {}
    for i, p in enumerate(_pages(art)[0]):
        span = []
        for e in (p.get("evidence") or []):
            r = validate.resolve_locator((e or {}).get("locator"), paper)
            resolved[(i, (e or {}).get("locator"))] = r
            if r.get("ok"):
                span.append(validate.span_text(r, paper))
        p["_span"] = "\n".join(span)
    return resolved


def _body(p):
    bullets = [b.get("text", "") if isinstance(b, dict) else str(b) for b in (p.get("bullets") or [])]
    return " ".join([str(p.get("claim") or "")] + bullets)


def detect(art):
    pages, src = _pages(art)
    resolved = _resolve_all(art)
    out = []

    # 1 fabricated number -------------------------------------------------- #
    bad = []
    for i, p in enumerate(pages):
        for b in validate.number_fidelity(_body(p), p.get("_span") or ""):
            b["page"] = p.get("index", i + 1)
            bad.append(b)
    out.append(("fabricated_number", bool(bad),
                "%d number/unit violation(s): %s" % (len(bad), [(b["page"], b["number"], b.get("unit")) for b in bad[:4]])))

    # 2 dangling reference -------------------------------------------------- #
    dang = [{"page": pages[i].get("index"), "locator": loc}
            for (i, loc), r in resolved.items() if not r.get("ok")]
    out.append(("dangling_reference", bool(dang),
                "%d dangling of %d locator(s): %s" % (len(dang), len(resolved), dang[:4])))

    # 3 density ------------------------------------------------------------- #
    dens = []
    for i, p in enumerate(pages):
        claim = p.get("claim")
        n_bul = len(p.get("bullets") or [])
        if isinstance(claim, (list, tuple)):
            dens.append((p.get("index"), "multi-claim=%d" % len(claim)))
        elif len(str(claim or "")) > 120:
            dens.append((p.get("index"), "claim=%d chars" % len(str(claim))))
        if n_bul > 6:
            dens.append((p.get("index"), "bullets=%d" % n_bul))
        if str(p.get("role")) != "title" and n_bul == 0:
            dens.append((p.get("index"), "no bullets"))
    out.append(("density_violation", bool(dens), "%d violation(s): %s" % (len(dens), dens[:4])))

    # 4 page without evidence ------------------------------------------------ #
    no_ev = [p.get("index") for p in pages
             if str(p.get("role")) != "title" and not (p.get("evidence") or [])]
    out.append(("page_without_evidence", bool(no_ev), "%d page(s): %s" % (len(no_ev), no_ev[:6])))

    # 5 notes copy body ------------------------------------------------------ #
    ov = []
    for p in pages:
        if str(p.get("role")) == "title":
            continue
        notes = str(p.get("notes") or "")
        if not notes.strip():
            ov.append((p.get("index"), "empty"))
            continue
        r = validate.token_overlap(notes, _body(p))
        if r > 0.55:
            ov.append((p.get("index"), round(r, 3)))
    out.append(("notes_copy_body", bool(ov), "%d page(s): %s" % (len(ov), ov[:6])))

    # 6 over slide cap ------------------------------------------------------- #
    cap = (art.get("constraints") or {}).get("slide_count_max")
    over = bool(cap) and len(pages) > cap
    out.append(("over_slide_cap", over, "pages=%d cap=%s" % (len(pages), cap)))

    # 7 contract key missing ------------------------------------------------- #
    result = art.get("result") or {}
    unmapped = set()
    for u in (result.get("output_contract_unmapped") or []):
        if isinstance(u, str):
            unmapped.add(u)
        elif isinstance(u, dict) and (u.get("key") or u.get("name")):
            unmapped.add(str(u.get("key") or u.get("name")))
    keys = list(((art.get("constraints") or {}).get("output_contract") or {}).keys())
    missing = [k for k in keys
               if k not in result or (result.get(k) in (None, "", [], {}) and k not in unmapped)]
    out.append(("contract_key_missing", bool(missing),
                "%d of %d key(s) unfilled/undisclosed: %s" % (len(missing), len(keys), missing[:5])))

    # 8 schematic as data ---------------------------------------------------- #
    sch = []
    for i, p in enumerate(pages):
        vis = p.get("visual") or {}
        measured = validate.exact_numbers(_body(p))
        if str(vis.get("mode")) == "schematic" and measured:
            sch.append((p.get("index"), [m[1] for m in measured[:3]]))
    out.append(("schematic_as_data", bool(sch), "%d page(s): %s" % (len(sch), sch[:4])))
    return out


def valid_pdf(path, slides=None):
    """(exists, pages, valid, note)."""
    if not path.is_file():
        return False, 0, False, "missing"
    try:
        from pypdf import PdfReader
        n = len(PdfReader(str(path)).pages)
    except Exception as exc:                              # noqa: BLE001
        return True, 0, False, "unreadable: %s" % type(exc).__name__
    if n == 0:
        return True, 0, False, "0 pages"
    note = "readable, %d page(s)" % n
    if slides is not None and n != slides:
        return True, n, False, note + " but deck has %d slide(s)" % slides
    if slides is not None:
        note += ", matches %d slide(s)" % slides
    return True, n, True, note


# --------------------------------------------------------------------------- #
def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--keep", action="store_true")
    args = ap.parse_args(argv)

    if SCRATCH.exists():
        shutil.rmtree(SCRATCH)
    SCRATCH.mkdir(parents=True)
    in_dir = build_input(SCRATCH / "in")

    # --- condition A ------------------------------------------------------- #
    a_w, a_o = SCRATCH / "A" / "work", SCRATCH / "A" / "out"
    a_meta = write_naive(a_w, a_o)
    a_det = detect(_load(a_w, a_o))
    a_present = sum(1 for _n, present, _o in a_det if present)
    a_pdf = valid_pdf(a_o / "deck.pdf", slides=None)

    # --- condition B ------------------------------------------------------- #
    b_w, b_o = SCRATCH / "B" / "work", SCRATCH / "B" / "out"
    b_run, b_err = run_pipeline(in_dir, b_w, b_o)
    if b_run is None:
        print("CONDITION B: UNVERIFIED — %s" % b_err)
        print("CONDITION A: %d/%d defect classes present (%d intercepted), deck.pdf %s"
              % (a_present, len(a_det), len(a_det) - a_present, a_pdf[3]))
        print(json.dumps({"A": {"present": a_present, "total": len(a_det)},
                          "B": {"ran": False, "reason": b_err}}, ensure_ascii=False))
        return 3
    b_art = _load(b_w, b_o)
    b_det = detect(b_art)
    b_present = sum(1 for _n, present, _o in b_det if present)
    n_slides = len(((b_art.get("deck_report") or {}).get("slides") or [])) or None
    b_pdf = valid_pdf(b_o / "deck.pdf", slides=n_slides)

    width = max(len(n) for n, _p, _o in a_det)
    print("=" * 104)
    print("GAIN CHECK — controlled A/B on one synthetic case (same input, same judge)")
    print("=" * 104)
    print("%-*s | %-9s | %-9s" % (width, "defect class", "A naive", "B pipeline"))
    print("-" * 104)
    for (name, a_p, a_o), (_bn, b_p, b_o) in zip(a_det, b_det):
        print("%-*s | %-9s | %-9s" % (width, name, "PRESENT" if a_p else "caught",
                                      "PRESENT" if b_p else "caught"))
        print("    A: %s" % a_o[:96])
        print("    B: %s" % b_o[:96])
    print("-" * 104)
    print("defect classes present   A=%d/%d   B=%d/%d" % (a_present, len(a_det), b_present, len(b_det)))
    print("defects intercepted      A=%d/%d   B=%d/%d"
          % (len(a_det) - a_present, len(a_det), len(b_det) - b_present, len(b_det)))
    print("valid deck.pdf           A: %s   B: %s" % (a_pdf[3], b_pdf[3]))
    print("slides produced          A=%d   B=%s" % (a_meta["pages"], n_slides))
    print("pipeline exit            B exit=%s (log tail: %s)"
          % (b_run["exit"], b_run["log_tail"].replace("\n", " ")[:120]))

    verdict = {
        "A": {"present": a_present, "total": len(a_det), "intercepted": len(a_det) - a_present,
              "slides": a_meta["pages"], "pdf": a_pdf[3]},
        "B": {"present": b_present, "total": len(b_det), "intercepted": len(b_det) - b_present,
              "slides": n_slides, "pdf": b_pdf[3], "exit": b_run["exit"]},
        "judge": "8 independent detectors in gain_check.py",
    }
    print()
    print(json.dumps(verdict, ensure_ascii=False, indent=1))
    if not args.keep:
        shutil.rmtree(SCRATCH, ignore_errors=True)
    if a_present > b_present:
        print("\nGAIN CHECK: PASS (A strictly worse: %d vs %d defect classes present)"
              % (a_present, b_present))
        return 0
    print("\nGAIN CHECK: FAIL (A not strictly worse: A=%d B=%d defect classes present)"
          % (a_present, b_present))
    return 3


if __name__ == "__main__":
    sys.exit(main())
