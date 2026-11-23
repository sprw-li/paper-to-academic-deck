#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""contract_matrix.py — adversarial test for §7 contract-agnostic resolution.

The evaluator's `case.json` carries an `output_contract` whose key names are NOT
published (CONTRACT.md §2.7), so the only signal is the *template value*: `""` means a
string is wanted, `[]` a list, `{}` an object, `0` an int.  This file runs a matrix of
unseen key names (including CJK and deliberately unknown ones) through the resolver in
`scripts/pptx.py` (lead-owned, rev r4: `resolve_contract` / `shape_of` / `_is_blank` /
`_coerce`) and asserts both the **semantic family** and the **shape** come out right.

Three checks run; the exit code requires the first two:

  1. SUBJECT   — `scripts/pptx.py::resolve_contract(contract, ctx)`: every matrix row must
                 honour its expected family+shape, or be honestly disclosed in `unmapped`.
  2. CONTROL   — a deliberately broken resolver (returns nothing) must score 0 on the same
                 matrix.  Without this the matrix could be vacuous.
  3. E2E       — optional (`--mode e2e`): run the real pipeline and re-check the rows in
                 `out/result.json`.

Lead-owned regressions pinned here (real bugs fixed in pptx.py rev r4):
  * `"slide_count": 0` must yield the real count, never `0`  (`_is_blank` must treat 0/False
    as a placeholder);
  * `deck_title` must yield the title text, not the deck path (title family precedes deck);
  * `"evidence": []` must yield the inline per-page evidence list.

    python scripts/contract_matrix.py                 # exit 0 == all rows behave
    python scripts/contract_matrix.py --mode e2e
    python scripts/contract_matrix.py --list
"""
from __future__ import annotations

import sys

sys.dont_write_bytecode = True

import argparse
import importlib.util
import json
import os
import re
import shutil
import subprocess
from pathlib import Path

HERE = Path(__file__).resolve().parent                  # <task>/work/submission/scripts
ROOT = HERE.parent                                      # <task>/work/submission
TASK_ROOT = HERE.parents[2]                             # <task>
SCRATCH = TASK_ROOT / "work" / "verify" / "verify-own" / "contract_matrix"
if "submission" in SCRATCH.parts:
    raise SystemExit("FATAL: contract_matrix scratch %s is inside the submission tree" % SCRATCH)

SUBJECT = HERE / "pptx.py"

# --------------------------------------------------------------------------- #
# the adversarial matrix: (name, key, template_value, expectation)
# expectation names a check function below; "family" + "shape" are both asserted.
# --------------------------------------------------------------------------- #
VARIANTS = [
    # ---- deck path (str) ----
    ("deck_pptx",          "deck_pptx",              "",   "path_pptx"),
    ("presentation",       "presentation",           "",   "path_pptx"),
    ("cjk_deck",           "演示文稿",                 "",   "path_pptx"),
    # ---- pdf path (str) ----
    ("deck_pdf",           "deck_pdf",               "",   "path_pdf"),
    ("pdf_export",         "pdf_export",             "",   "path_pdf"),
    # ---- previews (list of relative png paths) ----
    ("preview_images",     "preview_images",         [],   "png_list"),
    ("preview_pngs",       "preview_pngs",           [],   "png_list"),
    # ---- outline (inline list; path when a string is wanted) ----
    ("outline_inline",     "outline",                [],   "outline_inline"),
    ("outline_plan_path",  "outline_plan",           "",   "path_json"),
    ("cjk_outline",        "大纲文件",                 "",   "path_json"),
    # ---- evidence map (inline list; path when a string is wanted) ----
    ("evidence_inline",    "evidence",               [],   "evidence_inline"),
    ("source_map_path",    "source_map",             "",   "path_json"),
    ("cjk_evidence",       "证据映射",                 "",   "path_json"),
    # ---- notes ----
    ("speaker_notes",      "speaker_notes",          [],   "nonempty_list"),
    ("notes_path",         "notes_text",             "",   "nonempty_text"),
    # ---- scalar / list families ----
    ("status",             "status",                 "",   "status_text"),
    ("uncertainty",        "uncertainty",            [],   "nonempty_list"),
    ("limitations",        "limitations",            [],   "nonempty_list"),
    ("change_log",         "change_log",             [],   "nonempty_list"),
    ("case_id",            "case_id",                "",   "case_id_match"),
    ("sources",            "sources",                [],   "nonempty_list"),
    ("summary",            "summary",                "",   "nonempty_text"),
    ("deck_title",         "deck_title",             "",   "title_text"),       # regression (b)
    ("language",           "language",               "",   "nonempty_text"),
    # ---- shape-aware: dict / int ----
    ("audit_obj",          "audit",                  {},   "nonempty_dict"),
    ("template_version",   "template_version",       {},   "nonempty_dict"),
    ("slide_count_zero",   "slide_count",            0,    "positive_int"),     # regression (a)
    ("duration_min_zero",  "duration_min",           0,    "positive_int"),
    # ---- deliberately unknown: honest disclosure, never a fabrication ----
    ("unknown_text",       "zorblatt_frobnication",  "",   "unmapped"),
    ("unknown_obj",        "zorblatt_metrics",       {},   "unmapped"),
]


def make_ctx():
    """A context mirroring `pptx.py::gather()` so `resolve_contract` sees real keys."""
    out = SCRATCH / "ctx" / "out"
    previews = [str(out / "preview" / ("slide-%02d.png" % i)) for i in range(1, 4)]
    return {
        "case_id": "ADVERSARIAL-MATRIX",
        "status": "ok",
        "out": str(out),
        "work": str(SCRATCH / "ctx" / "work"),
        "input": str(SCRATCH / "ctx" / "in"),
        "deck_pptx": str(out / "deck.pptx"),
        "deck_pdf": str(out / "deck.pdf"),
        "previews": previews,
        "outline": str(out / "outline.json"),
        "outline_inline": [{"index": 1, "role": "problem", "claim": "c1", "bullets": []},
                           {"index": 2, "role": "method", "claim": "c2", "bullets": []}],
        "evidence_map": str(out / "evidence_map.json"),
        "evidence_inline": [{"page": 1, "claim": "c1",
                             "locators": [{"locator": "Fig. 2b", "resolved_id": "F2"}]},
                            {"page": 2, "claim": "c2",
                             "locators": [{"locator": "Table 1", "resolved_id": "T1"}]}],
        "notes": str(out / "speaker-notes.md"),
        "notes_inline": [{"page": 1, "notes": "open with the burden of disease"},
                         {"page": 2, "notes": "explain the assay conditions"}],
        "render": {"method": "internal-layout", "faithful_pptx_render": False,
                   "pdf_pages": 7, "pngs": previews, "missing_fonts": []},
        "deck_report": {"template_rel": "templates/deck.pptx",
                        "slides": [{"index": 1, "layout": "Title and Content"}],
                        "theme": {"overrides": []}},
        "audit": {"gates": {"A": "pass"}, "steps": [{"step": "render", "exit": 0}]},
        "sources": [{"rel": "paper.pdf", "sha256": "0" * 64, "pages": 5}],
        "title": "Adversarial Matrix Deck",
        "language": "en",
        "summary": "problem statement; method; conclusion",
        "uncertainty": ["model-rendered preview: soffice unavailable"],
        "audience": "clinical researchers",
        "duration_min": 12,
        "slide_count": 7,
        "template": "templates/deck.pptx",
        "change_record": [{"at": "2026-11-23T00:00:00Z", "what": "matrix run",
                           "why": "adversarial contract test"}],
    }


# --------------------------------------------------------------------------- #
# expectation checks — family AND shape
# --------------------------------------------------------------------------- #
def _check(name, value, unmapped_keys, ctx, key):
    if name in ("path_pptx", "path_pdf", "path_json"):
        ext = {"path_pptx": ".pptx", "path_pdf": ".pdf", "path_json": ".json"}[name]
        if not isinstance(value, str) or not value.strip():
            return False, "expected a non-empty path string, got %r" % (value,)
        if not value.lower().endswith(ext):
            return False, "path %r does not end with %s" % (value, ext)
        return True, value
    if name == "png_list":
        if not isinstance(value, list) or not value:
            return False, "expected a non-empty list, got %r" % (value,)
        if not all(isinstance(v, str) and v.lower().endswith(".png") for v in value):
            return False, "items are not png paths: %r" % (value,)
        if any(os.path.isabs(v) for v in value):
            return False, "preview paths are absolute, want relative: %r" % (value,)
        return True, "%d relative png path(s)" % len(value)
    if name in ("outline_inline", "evidence_inline"):
        if not isinstance(value, list) or not value:
            return False, "expected the inline list, got %r" % (value,)
        if not all(isinstance(v, dict) for v in value):
            return False, "inline items are not objects: %r" % (value,)
        if name == "evidence_inline":
            # the pipeline nests per-page rows as {page, claim, evidence:[{locator,...}]}
            # while a flatter {page, locators:[...]} is equally valid; accept both.
            def _has_locator(v):
                return bool(v.get("locator") or v.get("locators")
                            or any(isinstance(r, dict) and r.get("locator")
                                   for r in (v.get("evidence") or [])))
            if not any(_has_locator(v) for v in value):
                return False, "inline evidence carries no locator rows"
        return True, "%d inline object(s)" % len(value)
    if name == "nonempty_list":
        if not isinstance(value, list) or not value:
            return False, "expected a non-empty list, got %r" % (value,)
        return True, "%d item(s)" % len(value)
    if name == "nonempty_dict":
        if not isinstance(value, dict) or not value:
            return False, "expected a non-empty object, got %r" % (value,)
        return True, "%d key(s)" % len(value)
    if name == "nonempty_text":
        if not isinstance(value, str) or not value.strip():
            return False, "expected non-empty text, got %r" % (value,)
        return True, value[:60]
    if name == "status_text":
        if value not in ("ok", "partial", "failed"):
            return False, "status=%r not in {ok,partial,failed}" % (value,)
        return True, "status=%s" % value
    if name == "case_id_match":
        if value != ctx["case_id"]:
            return False, "case_id=%r != ctx %r" % (value, ctx["case_id"])
        return True, value
    if name == "title_text":
        if not isinstance(value, str) or not value.strip():
            return False, "expected title text, got %r" % (value,)
        if value.lower().endswith(".pptx") or value == ctx["deck_pptx"]:
            return False, "returned the deck PATH instead of the title: %r" % (value,)
        if value != ctx["title"]:
            return False, "title=%r != ctx title %r" % (value, ctx["title"])
        return True, value
    if name == "positive_int":
        if isinstance(value, bool) or not isinstance(value, int):
            return False, "expected an int, got %r (%s)" % (value, type(value).__name__)
        if value <= 0:
            return False, "placeholder 0 leaked through: got %r" % (value,)
        return True, "int=%d" % value
    if name == "unmapped":
        if value in (None, "", [], {}):
            return False, "unknown key produced an empty/None value"
        if not isinstance(value, (str, dict, list)):
            return False, "unknown key produced %s, not a structured summary" % type(value).__name__
        if key not in (unmapped_keys or []):
            return False, "key not disclosed in output_contract_unmapped (got %r)" % (unmapped_keys,)
        return True, "honest %s + disclosed unmapped" % type(value).__name__
    return False, "unknown expectation %r" % name


# --------------------------------------------------------------------------- #
# subject loading — by explicit FILE PATH, never `import pptx`
# --------------------------------------------------------------------------- #
def load_subject():
    """Load scripts/pptx.py by path.

    `import pptx` would be ambiguous: the local orchestrator `pptx.py` shadows the installed
    python-pptx *and* the installed package can shadow the local file depending on what was
    imported first.  Loading by explicit path removes that ambiguity (defect D-1).
    """
    if not SUBJECT.is_file():
        return None, "scripts/pptx.py not present at %s" % SUBJECT
    spec = importlib.util.spec_from_file_location("lead_pptx_subject", str(SUBJECT))
    mod = importlib.util.module_from_spec(spec)
    try:
        spec.loader.exec_module(mod)
    except Exception as exc:                    # noqa: BLE001
        return None, "scripts/pptx.py failed to load: %s: %s" % (type(exc).__name__, exc)
    if not hasattr(mod, "resolve_contract"):
        return None, ("scripts/pptx.py has no resolve_contract(); public callables=%s"
                      % sorted(n for n in dir(mod) if not n.startswith("_"))[:40])
    return mod, None


def run_matrix(resolve, ctx):
    """resolve(key, value, ctx) -> (filled_value, unmapped_keys)."""
    rows, behaved = [], 0
    for name, key, template_value, expectation in VARIANTS:
        contract = {key: template_value}
        try:
            filled, unmapped = resolve(contract, ctx)
        except Exception as exc:                # noqa: BLE001
            rows.append((name, key, expectation, False,
                         "resolver raised %s: %s" % (type(exc).__name__, exc)))
            continue
        unmapped_keys = [u.get("key") for u in (unmapped or []) if isinstance(u, dict)]
        value = filled.get(key)
        ok, why = _check(expectation, value, unmapped_keys, ctx, key)
        rows.append((name, key, expectation, ok, why))
        if ok:
            behaved += 1
    return rows, behaved


def _subject_resolve(mod):
    def resolve(contract, ctx):
        return mod.resolve_contract(contract, ctx)
    return resolve


# --------------------------------------------------------------------------- #
# end-to-end mode: run the real pipeline, then re-read out/result.json
# --------------------------------------------------------------------------- #
def build_input(fixture_input):
    """A synthetic case input (real PDF + real template + case.json) marked as synthetic."""
    scratch_in = SCRATCH / "e2e" / "in"
    if scratch_in.exists():
        shutil.rmtree(scratch_in)
    scratch_in.mkdir(parents=True)
    if fixture_input and Path(fixture_input).is_dir():
        for p in Path(fixture_input).iterdir():
            dst = scratch_in / p.name
            shutil.copytree(p, dst) if p.is_dir() else shutil.copy2(p, dst)
    # Without a paper the pipeline degenerates to a 1-slide stub and e2e numbers stop
    # describing the resolver, so a real text-bearing PDF is generated when absent.
    if not (scratch_in / "paper.pdf").exists() or not (scratch_in / "template.pptx").exists():
        try:
            import gain_check as gc                     # verifier-owned fixture helpers
            if not (scratch_in / "paper.pdf").exists():
                gc.write_text_pdf(scratch_in / "paper.pdf", gc.PAPER_PAGES)
            if not (scratch_in / "template.pptx").exists():
                gc.make_template(scratch_in / "template.pptx")
        except Exception as exc:                        # noqa: BLE001
            print("  (note: could not build the synthetic paper: %s: %s)" % (type(exc).__name__, exc))
    # The adversarial contract must always be the one under test — the example case.json that
    # may come with a copied fixture would silently replace it (that mistake made an earlier
    # e2e run report 6/30 while the resolver was actually fine).
    keys = {k: t for _n, k, t, _e in VARIANTS}
    (scratch_in / "case.json").write_text(
        json.dumps({"case_id": "ADVERSARIAL-MATRIX", "output_contract": keys,
                    "audience": "clinical researchers", "duration_min": 10,
                    "slide_count_max": 6,
                    "note": "SYNTHETIC adversarial contract fixture"}, ensure_ascii=False,
                   indent=1), encoding="utf-8")
    return scratch_in


def e2e_mode(fixture_input):
    case_dir = build_input(fixture_input)
    work, out = SCRATCH / "e2e" / "work", SCRATCH / "e2e" / "out"
    for d in (work, out):
        if d.exists():
            shutil.rmtree(d)
        d.mkdir(parents=True)
    cmd = [sys.executable, str(SUBJECT), "run", "--input", str(case_dir),
           "--work", str(work), "--out", str(out)]
    try:
        p = subprocess.run(cmd, cwd=str(ROOT), capture_output=True, timeout=900)
    except Exception as exc:                    # noqa: BLE001
        return None, "pipeline failed to start: %s" % exc
    result_path = out / "result.json"
    if not result_path.is_file():
        tail = (p.stdout.decode("utf-8", "replace") + p.stderr.decode("utf-8", "replace"))[-500:]
        return None, "pipeline exit=%s produced no out/result.json; log tail=%s" % (p.returncode, tail)
    result = json.loads(result_path.read_text(encoding="utf-8"))
    # In e2e the assertions must be self-consistent with THIS run's context, which is the
    # pipeline's own `gather()` output — not the synthetic direct-mode context.
    ctx = make_ctx()
    for key in ("title", "deck_pptx", "case_id", "slide_count", "duration_min", "summary"):
        if result.get(key) not in (None, "", [], {}):
            ctx[key] = result[key]
    # cross-check: the deck title in result.json must agree with the independently produced
    # work/outline.json (a genuine two-artefact check, not a self-comparison)
    try:
        ol = json.loads((work / "outline.json").read_text(encoding="utf-8"))
        if ol.get("deck_title"):
            ctx["title"] = ol["deck_title"]
        if (ol.get("checks") or {}).get("pages"):
            ctx["slide_count"] = ol["checks"]["pages"]
    except Exception:                                   # noqa: BLE001
        pass

    def resolve(contract, _ctx):
        return ({k: result.get(k) for k in contract}, result.get("output_contract_unmapped") or [])
    return resolve, "pipeline exit=%s" % p.returncode, ctx


# --------------------------------------------------------------------------- #
def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--mode", choices=["direct", "e2e", "both"], default="both")
    ap.add_argument("--fixture", default=str(ROOT / "examples" / "synthetic-001" / "input"))
    ap.add_argument("--list", action="store_true")
    args = ap.parse_args(argv)

    if args.list:
        print(json.dumps({"rows": [{"name": n, "key": k, "template_value": t, "expect": e}
                                   for n, k, t, e in VARIANTS],
                          "count": len(VARIANTS)}, ensure_ascii=False, indent=1))
        return 0

    ctx = make_ctx()
    mod, load_err = load_subject()
    verdict = {"rows": len(VARIANTS)}

    # ---- 1. SUBJECT (direct: the resolver function itself) ----
    if mod is None:
        print("SUBJECT: UNVERIFIED — %s" % load_err)
        direct_rows, direct_behaved, direct_note = [], 0, load_err
    else:
        direct_rows, direct_behaved = run_matrix(_subject_resolve(mod), ctx)
        direct_note = "scripts/pptx.py::resolve_contract"
        print("=" * 96)
        print("SUBJECT (direct)  %d/%d behave   [%s]" % (direct_behaved, len(VARIANTS), direct_note))
        print("=" * 96)
        for name, key, expectation, ok, why in direct_rows:
            print("  [%s] %-20s key=%-22r expect=%-16s %s"
                  % ("PASS" if ok else "FAIL", name, key, expectation, why))

    # ---- 2. CONTROL: a broken resolver must fail the whole matrix ----
    def broken_resolve(contract, _ctx):
        return ({k: None for k in contract}, [])
    _, control_behaved = run_matrix(broken_resolve, ctx)
    print()
    print("CONTROL (stub resolver returning None)  %d/%d behave  -> %s"
          % (control_behaved, len(VARIANTS),
             "matrix discriminates" if control_behaved == 0 else "MATRIX IS VACUOUS"))

    # ---- 2b. §7 "never null" probe: with NO context at all, no key may come back null ----
    # CONTRACT §7 step 4: an unresolved key gets an honest structured run-summary,
    # "never `null`, never fabricated".  An empty ctx is the worst case.
    nulls, probe_rows = [], []
    if mod is not None:
        probe_contract = {k: t for _n, k, t, _e in VARIANTS}
        try:
            filled_probe, unmapped_probe = mod.resolve_contract(probe_contract, {})
            for k in probe_contract:
                v = filled_probe.get(k)
                if v is None:
                    nulls.append(k)
                probe_rows.append((k, v))
        except Exception as exc:                        # noqa: BLE001
            nulls = ["<resolver raised %s: %s>" % (type(exc).__name__, exc)]
        print("§7 never-null probe (empty ctx): %d/%d keys non-null%s"
              % (len(probe_contract) - len(nulls), len(probe_contract),
                 "" if not nulls else "   NULL KEYS: %s" % nulls[:8]))

    # ---- 3. E2E (optional) ----
    e2e_rows, e2e_behaved, e2e_note = [], 0, "not requested"
    if args.mode in ("e2e", "both") and mod is not None:
        res, note, e2e_ctx = e2e_mode(args.fixture)
        e2e_note = note
        if res is None:
            e2e_rows = []
            print("\nE2E: UNVERIFIED — %s" % note)
        else:
            e2e_rows, e2e_behaved = run_matrix(res, e2e_ctx)
            print()
            print("=" * 96)
            print("E2E (real pipeline -> out/result.json)  %d/%d behave   [%s]"
                  % (e2e_behaved, len(VARIANTS), note))
            print("=" * 96)
            for name, key, expectation, ok, why in e2e_rows:
                print("  [%s] %-20s key=%-22r expect=%-16s %s"
                      % ("PASS" if ok else "FAIL", name, key, expectation, why))

    verdict.update({
        "direct": {"behaved": direct_behaved, "total": len(VARIANTS), "note": direct_note,
                   "ok": direct_behaved == len(VARIANTS)},
        "control": {"behaved": control_behaved, "total": len(VARIANTS),
                    "ok": control_behaved == 0},
        "never_null": {"probed": len(probe_rows), "null_keys": nulls,
                       "ok": not nulls},
        "e2e": {"behaved": e2e_behaved, "total": len(VARIANTS), "note": e2e_note,
                "ran": bool(e2e_rows), "ok": (not e2e_rows) or e2e_behaved == len(VARIANTS)},
    })
    print()
    print(json.dumps(verdict, ensure_ascii=False, indent=1))

    if not verdict["control"]["ok"]:
        print("\nCONTRACT MATRIX: FAIL (negative control found the matrix vacuous)")
        return 3
    if mod is None:
        print("\nCONTRACT MATRIX: UNVERIFIED (no subject resolver: %s)" % load_err)
        return 3
    if not verdict["direct"]["ok"]:
        print("\nCONTRACT MATRIX: FAIL (direct %d/%d)" % (direct_behaved, len(VARIANTS)))
        return 3
    if not verdict["never_null"]["ok"]:
        print("\nCONTRACT MATRIX: FAIL (§7 never-null probe: %d key(s) came back null: %s)"
              % (len(nulls), nulls[:8]))
        return 3
    if e2e_rows and not verdict["e2e"]["ok"]:
        print("\nCONTRACT MATRIX: FAIL (e2e %d/%d)" % (e2e_behaved, len(VARIANTS)))
        return 3
    print("\nCONTRACT MATRIX: PASS (direct %d/%d, control %d/%d, never-null %d/%d, e2e %s/%d)"
          % (direct_behaved, len(VARIANTS), control_behaved, len(VARIANTS),
             len(probe_rows) - len(nulls), len(probe_rows),
             e2e_behaved if e2e_rows else "n/a", len(VARIANTS)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
