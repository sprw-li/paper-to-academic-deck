#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pptx.py -- pipeline orchestrator and output-contract resolver.

Part of the `paper-to-academic-deck` skill (ARMI2611000071v2 / challenge ppt-c7b80f0d).

Two jobs:
  1. `run`  -- drive ingest -> outline -> deck -> notes -> render -> validate -> result,
               isolating every step so one broken step degrades to `partial` instead of
               destroying the deliverables that already exist.
  2. `resolve_contract` -- fill an UNKNOWN `output_contract` template by semantic family.
               The official interface example is not available to us, so key names are
               unknowable; every key is either filled, or reported as unmapped with a
               reason. Nothing is ever invented and nothing is left as null silently.

CLI
    python pptx.py run   --input DIR --work W --out O [--dpi 200] [--only a,b,c]
    python pptx.py resolve --work W --out O        # rebuild result.json only
    python pptx.py selftest
Exit codes: 0 ok, 1 partial, 2 usage, 3 failed.
"""

from __future__ import annotations

import argparse
import datetime as _dt
import json
import os
import re
import subprocess
import sys
from pathlib import Path

sys.dont_write_bytecode = True

EXIT_OK, EXIT_PARTIAL, EXIT_USAGE, EXIT_FAILED = 0, 1, 2, 3
# Per-step bound. Measured worst case on this machine is ~27 s (render), so 240 s is ~9x
# headroom; the previous 600 s could let one stalled step consume most of the platform's 900 s
# per-case budget before anything else ran. Overridable for slow hosts.
STEP_TIMEOUT_S = int(os.environ.get("PAPER2DECK_STEP_TIMEOUT", "240"))
HERE = Path(__file__).resolve().parent


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------


def now_iso() -> str:
    return _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0).isoformat()


def load_json(path: Path, default=None):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return default


def dump_json(path: Path, obj) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


def rel_or_none(p, base: Path | None = None):
    if not p:
        return None
    p = Path(p)
    if base:
        try:
            return str(p.resolve().relative_to(Path(base).resolve())).replace("\\", "/")
        except Exception:  # noqa: BLE001
            pass
    return str(p).replace("\\", "/")


# --------------------------------------------------------------------------
# contract resolver
# --------------------------------------------------------------------------

# ordered (regex on the lowercased key, ctx field, kind)
# kind: path | list | text | obj | int
FAMILIES: list[tuple[str, str, str]] = [
    # --- most specific first -------------------------------------------------
    (r"case(_|)?id|^\s*id\s*$|案例", "case_id", "text"),
    (r"slide(_|)?count|num(ber)?(_|)?of(_|)?slides|page(_|)?count|页数|张数", "slide_count", "int"),
    (r"notes|speaker|script|讲稿|备注", "notes", "path"),
    (r"^title$|deck(_|)?title|标题", "title", "text"),
    (r"pdf", "deck_pdf", "path"),
    (r"png|preview|thumb|image|预览|截图", "previews", "list"),
    (r"pptx|deck|slide|presentation|演示|幻灯片", "deck_pptx", "path"),
    (r"evidence|mapping|source(_|)?map|provenance|citation|locator|映射|证据", "evidence_map", "path"),
    (r"outline|agenda|narrative|storyline|structure|plan|大纲|页级", "outline", "path"),
    (r"uncertain|limitation|risk|unknown|不确定|限制", "uncertainty", "list"),
    (r"change|revision|history|log|修改记录|变更", "change_record", "list"),
    (r"status|state|状态", "status", "text"),
    (r"summary|abstract|overview|answer|mainline|tldr|摘要|主线", "summary", "text"),
    (r"language|lang|语言", "language", "text"),
    (r"template|font|version|build|environment|模板|字体|版本", "render", "obj"),
    (r"source|input|material|reference|来源|输入", "sources", "list"),
    (r"audience|听众|面向", "audience", "text"),
    (r"duration|minutes|时长", "duration_min", "int"),
    (r"audit|check|gate|valid|闸门|校验", "audit", "obj"),
    (r"deck(_|)?report|slides(_|)?detail|页级结构", "deck_report", "obj"),
]

EXACT = {
    "case_id": ("case_id", "text"),
    "id": ("case_id", "text"),
    "deck": ("deck_pptx", "path"),
    "deck_pptx": ("deck_pptx", "path"),
    "pptx": ("deck_pptx", "path"),
    "presentation": ("deck_pptx", "path"),
    "slides": ("deck_pptx", "path"),
    "deck_pdf": ("deck_pdf", "path"),
    "pdf": ("deck_pdf", "path"),
    "preview": ("previews", "list"),
    "previews": ("previews", "list"),
    "png": ("previews", "list"),
    "outline": ("outline", "path"),
    "evidence": ("evidence_map", "path"),
    "evidence_map": ("evidence_map", "path"),
    "notes": ("notes", "path"),
    "speaker_notes": ("notes", "path"),
    "status": ("status", "text"),
    "state": ("status", "text"),
    "uncertainty": ("uncertainty", "list"),
    "sources": ("sources", "list"),
    "source": ("sources", "list"),
    "change_record": ("change_record", "list"),
    "title": ("title", "text"),
    "language": ("language", "text"),
    "summary": ("summary", "text"),
    "audit": ("audit", "obj"),
}


def _looks_like_path(v: str) -> bool:
    return bool(re.search(r"\.(pptx|pdf|png|json|md|csv)$", v, re.I))


def _is_blank(tv) -> bool:
    """An `output_contract` value is a PLACEHOLDER when it is empty. `0` and `False`
    count as empty: a template that says `"slide_count": 0` means 'fill this in',
    and treating it as an explicit value would silently publish a wrong number."""
    if tv is None or tv is False:
        return True
    if isinstance(tv, (str, list, dict, tuple)) and len(tv) == 0:
        return True
    if isinstance(tv, (int, float)) and not isinstance(tv, bool) and tv == 0:
        return True
    return False


def shape_of(template_value) -> str:
    """The empty value in the contract template encodes the expected SHAPE.
    `[]` means a list is wanted, `{}` an object, `""` a string, `0` an int.
    This is the only signal the platform gives us, so we honour it."""
    if isinstance(template_value, bool):
        return "bool"
    if isinstance(template_value, list):
        return "list"
    if isinstance(template_value, dict):
        return "dict"
    if isinstance(template_value, int):
        return "int"
    if isinstance(template_value, float):
        return "float"
    if template_value is None:
        return "any"
    return "str"


# canonical content per family:  (ctx key holding a PATH, ctx key holding INLINE data, natural kind)
CONTENT = {
    "deck_pptx": ("deck_pptx", "deck_pptx", "path"),
    "deck_pdf": ("deck_pdf", "deck_pdf", "path"),
    "previews": ("previews", "previews", "pathlist"),
    "outline": ("outline", "outline_inline", "path"),
    "evidence_map": ("evidence_map", "evidence_inline", "path"),
    "notes": ("notes", "notes_inline", "path"),
    "sources": ("sources", "sources", "list"),
    "uncertainty": ("uncertainty", "uncertainty", "list"),
    "change_record": ("change_record", "change_record", "list"),
    "status": ("status", "status", "text"),
    "case_id": ("case_id", "case_id", "text"),
    "title": ("title", "title", "text"),
    "language": ("language", "language", "text"),
    "summary": ("summary", "summary", "text"),
    "audience": ("audience", "audience", "text"),
    "slide_count": ("slide_count", "slide_count", "int"),
    "duration_min": ("duration_min", "duration_min", "int"),
    "render": ("render", "render", "obj"),
    "deck_report": ("deck_report", "deck_report", "obj"),
    "audit": ("audit", "audit", "obj"),
}

_INLINE_PREFERRED = {"evidence_map", "outline", "notes"}


def _content_for(field: str, shape: str, ctx: dict):
    """Pick path or inline data according to the requested shape; None if unavailable.

    A file-family field asked for a list/dict gets its inline data; asked for a string it
    gets its path. Non-file families simply have path_key == inline_key.
    """
    path_key, inline_key, _natural = CONTENT.get(field, (field, field, "text"))
    want_inline = shape in ("list", "dict") and field in _INLINE_PREFERRED
    primary = ctx.get(inline_key) if want_inline else ctx.get(path_key)
    if primary in (None, "", [], {}):
        alt = ctx.get(path_key) if want_inline else ctx.get(inline_key)
        if alt not in (None, "", [], {}):
            primary = alt
    return None if primary in (None, "", [], {}) else primary


def _coerce(val, shape: str, field: str, ctx: dict):
    if val is None:
        return None
    if shape == "list":
        items = val if isinstance(val, list) else [val]
        out = []
        for it in items:
            if isinstance(it, str) and _looks_like_path(it):
                out.append(rel_or_none(it, ctx.get("out")))
            else:
                out.append(it)
        return out
    if shape == "dict":
        if isinstance(val, dict):
            return val
        return {"items": val} if isinstance(val, list) else {"value": val}
    if shape == "int":
        if isinstance(val, bool):
            return None
        if isinstance(val, (int, float)):
            return int(val)
        m = re.search(r"\d+", str(val))
        return int(m.group(0)) if m else None
    if shape == "float":
        try:
            return float(val)
        except Exception:  # noqa: BLE001
            return None
    if shape == "bool":
        return bool(val)
    # str / any
    if isinstance(val, str):
        return rel_or_none(val, ctx.get("out")) if _looks_like_path(val) else val
    if isinstance(val, list):
        if val and all(isinstance(v, str) for v in val):
            return "; ".join(rel_or_none(v, ctx.get("out")) if _looks_like_path(v) else v for v in val)
        return json.dumps(val, ensure_ascii=False)
    if isinstance(val, dict):
        return json.dumps(val, ensure_ascii=False)
    return str(val)


def resolve_contract(contract: dict, ctx: dict) -> tuple[dict, list[dict]]:
    """Fill an arbitrary output_contract template from `ctx`.

    Returns (filled, unmapped). `filled` has exactly the template's keys, in template order.
    A key is resolved by exact name, else by semantic family, and the *shape* of the
    template's empty value decides whether we answer with a path, a list or an object.
    Anything unresolvable gets a structured honest run-summary plus an `unmapped` entry —
    never a silent null and never a fabrication.
    """
    contract = contract if isinstance(contract, dict) else {}
    filled: dict = {}
    unmapped: list[dict] = []

    for key, template_value in contract.items():
        k = str(key)
        kl = k.strip().lower()

        # an explicit non-empty value already in the template is honoured verbatim
        if not _is_blank(template_value):
            filled[k] = template_value
            continue

        shape = shape_of(template_value)

        field, kind = (None, None)
        if kl in EXACT:
            field, kind = EXACT[kl]
        else:
            for pat, f, kd in FAMILIES:
                if re.search(pat, kl):
                    field, kind = f, kd
                    break
        if field is None and re.search(r"[a-z]", kl) and _looks_like_path(kl):
            field, kind = "deck_pptx", "path"

        if field is None:
            unmapped.append({"key": k, "reason": "no semantic family matched this key name",
                             "filled_with": "run-summary"})
            summary_obj = {
                "note": "unrecognised output_contract key; honest run summary instead of a guess",
                "case_id": ctx.get("case_id"), "status": ctx.get("status"),
                "deliverables": ctx.get("deliverables"),
            }
            if shape in ("str", "any", "float", "bool"):
                filled[k] = (
                    f"unrecognised output_contract key '{k}' (no semantic family matched); "
                    f"case_id={ctx.get('case_id')} status={ctx.get('status')} "
                    f"deck={((ctx.get('deliverables') or {}).get('deck_pptx'))}"
                    f" — a full run summary is available in result.json.audit"
                )
            else:
                filled[k] = _coerce(summary_obj, shape, "summary", ctx)
            continue

        val = _content_for(field, shape, ctx)
        if val is None:
            unmapped.append({"key": k, "reason": f"family={field}; that artefact was not produced",
                             "filled_with": "unavailable-marker"})
            if shape == "list":
                filled[k] = []
            elif shape == "dict":
                filled[k] = {"available": False, "why": f"{field} not produced"}
            elif shape in ("int", "float"):
                # NEVER fabricate a number and NEVER emit null (CONTRACT §7). A numeric
                # placeholder whose artefact is missing gets an explicit non-null marker.
                filled[k] = f"unavailable: {field} was not produced"
            else:
                filled[k] = f"unavailable: {field} was not produced"
            continue

        filled[k] = _coerce(val, shape, field, ctx)

    return filled, unmapped


# --------------------------------------------------------------------------
# pipeline
# --------------------------------------------------------------------------

STEPS = [
    # ORDER MATTERS, three independent reasons:
    #  1. notes.py validates/repairs `work/outline.json` (its note fields are gate H's input),
    #     so it runs AFTER outline.py and BEFORE deck.py embeds the notes.
    #  2. gate A checks that `result.json.status` agrees with what the gates imply, so `result`
    #     must run BEFORE `validate`; `finalize` then rewrites result.json from the fresh gates.
    #  3. `finalize` changes result.json, which is exactly what gate A reads -- so the report
    #     produced by the first `validate` is stale for gate A and `revalidate` re-runs the
    #     gates on the finalised artefacts. The LAST validation_report.json is authoritative.
    "ingest", "outline", "notes", "deck", "render",
    "result", "validate", "finalize", "revalidate",
]

STEP_CMD = {
    "ingest": ["ingest.py", "run", "--input", "{input}", "--work", "{work}", "--out", "{out}", "--dpi", "{dpi}"],
    "outline": ["outline.py", "build", "--work", "{work}", "--out", "{out}"],
    "deck": ["deck.py", "build", "--work", "{work}", "--out", "{out}"],
    "notes": ["notes.py", "check", "--work", "{work}"],
    "render": ["render.py", "run", "--work", "{work}", "--out", "{out}", "--dpi", "{dpi}"],
    "validate": ["validate.py", "run", "--work", "{work}", "--out", "{out}"],
    "revalidate": ["validate.py", "run", "--work", "{work}", "--out", "{out}"],
}


def _template_args(name: str, ctx: dict) -> list:
    """Resolve the case's template explicitly and pass it to the deck step.

    Defect D-8 (found by verify): the deck step used to be invoked with no template path,
    so `deck.py` fell back to scanning `work/` and `out/`. When the case template lives in
    the INPUT directory it was not found, and the deck was silently built from the
    built-in default -- wrong canvas size, wrong theme -- while still reporting 100 %
    template-layout compliance, because a name-only check cannot tell the Office-derived
    default apart from an Office-derived organizer template. Passing the resolved absolute
    path removes the guesswork.
    """
    if name != "deck":
        return []
    cons = load_json(Path(ctx["work"]) / "constraints.json", {}) or {}
    args: list = []
    for key, flag in (("template_rel", "--template"), ("starting_deck_rel", "--starting-deck")):
        rel = cons.get(key)
        if not rel:
            continue
        candidates = []
        if ctx.get("input"):
            candidates.append(Path(ctx["input"]) / rel)
        candidates.append(Path(ctx["work"]) / rel)
        candidates.append(Path(rel))
        for c in candidates:
            try:
                if c.exists():
                    args += [flag, str(c.resolve())]
                    break
            except OSError:
                continue
    return args


def _heartbeat(ctx: dict, step: str, event: str, extra: dict | None = None) -> None:
    """Append a timestamped line so a stalled run can be localised after the fact.

    Defect A-5: the orchestrator intermittently never exits while every artefact is complete on
    disk. A hang that leaves no trace costs the whole platform budget and cannot be diagnosed
    from a competing terminal, so every step now announces itself before and after.
    """
    try:
        d = Path(ctx["work"]) / "_step_logs"
        d.mkdir(parents=True, exist_ok=True)
        rec = {"step": step, "event": event, "at": now_iso()}
        if extra:
            rec.update(extra)
        with open(d / "_heartbeat.jsonl", "a", encoding="utf-8") as fh:
            fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except OSError:
        pass


def _arm_watchdog(ctx: dict, step: str, seconds: int | None = None):
    """Hard-stop a step that stops making progress, dumping every thread's stack first.

    This does not hide a hang: a hang leaves NO evidence and burns the entire 900 s case budget,
    whereas a bounded abort leaves `_heartbeat.jsonl`, a stack dump and a named failed step.
    That is both more honest and more useful.
    """
    import faulthandler
    import threading

    seconds = seconds or STEP_TIMEOUT_S

    def _fire():
        try:
            d = Path(ctx["work"]) / "_step_logs"
            d.mkdir(parents=True, exist_ok=True)
            with open(d / f"{step}.hang.txt", "w", encoding="utf-8") as fh:
                fh.write("step %s exceeded %ss -- thread stacks follow\n" % (step, seconds))
                faulthandler.dump_traceback(file=fh, all_threads=True)
            _heartbeat(ctx, step, "hang", {"seconds": seconds})
        except Exception:  # noqa: BLE001
            pass
        os._exit(124)

    t = threading.Timer(seconds, _fire)
    t.daemon = True
    t.start()
    return t


def run_step(name: str, ctx: dict) -> dict:
    if name in ("result", "finalize"):
        _heartbeat(ctx, name, "start")
        wd = _arm_watchdog(ctx, name)
        try:
            out = build_result(ctx, append_change=(name == "result"))
        finally:
            wd.cancel()
        _heartbeat(ctx, name, "end", {"exit": (out or {}).get("exit")})
        return out
    script = HERE / STEP_CMD[name][0]
    rec = {"step": name, "script": STEP_CMD[name][0], "exit": None, "stdout": "", "stderr": ""}
    if not script.exists():
        rec["exit"] = None
        rec["skipped"] = f"module absent ({STEP_CMD[name][0]} not written yet)"
        return rec
    # `-B` is belt-and-braces against `__pycache__` entering the submission tree: a module's
    # `sys.dont_write_bytecode = True` only runs AFTER CPython has already compiled and
    # cached it, so an ad-hoc `python -c "import ingest"` still leaves a .pyc behind
    # (observed by verify 2026-11-23). `-B` plus an explicit env var makes it impossible.
    child_env = dict(os.environ)
    child_env["PYTHONDONTWRITEBYTECODE"] = "1"
    cmd = [sys.executable, "-B", str(script)]
    argv = STEP_CMD[name][1:]
    for i, a in enumerate(argv):
        argv[i] = a.format(**ctx) if "{" in a else a
    cmd.extend(argv)
    extras = _template_args(name, ctx)
    if extras:
        cmd.extend(extras)
        rec["template_args"] = extras
    # Child output goes to FILES, not pipes. `capture_output=True` makes `subprocess.run` wait
    # for EOF on the stdout pipe, so a grandchild that inherits the write end keeps the parent
    # blocked long after the child has exited -- the intermittent non-termination reported as
    # A-5 (2 of 5 attempts, every stage's artefacts complete on disk while the process never
    # exits). File redirection removes the pipe-EOF dependency entirely, and leaves a readable
    # log so a stall can actually be diagnosed instead of only observed. `stdin=DEVNULL` stops
    # a child from waiting on our input.
    logdir = Path(ctx["work"]) / "_step_logs"
    _heartbeat(ctx, name, "start")
    try:
        logdir.mkdir(parents=True, exist_ok=True)
    except OSError:
        logdir = Path(ctx["work"])
    out_log, err_log = logdir / f"{name}.out", logdir / f"{name}.err"
    rec["stdout_log"] = str(out_log)
    rec["stderr_log"] = str(err_log)
    try:
        with open(out_log, "w", encoding="utf-8", errors="replace") as fo, \
                open(err_log, "w", encoding="utf-8", errors="replace") as fe:
            r = subprocess.run(cmd, stdin=subprocess.DEVNULL, stdout=fo, stderr=fe,
                               timeout=STEP_TIMEOUT_S, cwd=str(HERE), env=child_env)
        rec["exit"] = r.returncode
    except subprocess.TimeoutExpired:
        rec["exit"] = 124
        rec["timeout_step"] = name
    except Exception as exc:  # noqa: BLE001
        rec["exit"] = 125
        rec["stderr"] = f"{type(exc).__name__}: {exc}"
    for key, path, limit in (("stdout", out_log, 4000), ("stderr", err_log, 2000)):
        try:
            txt = path.read_text(encoding="utf-8", errors="replace")
            rec[key] = (rec.get(key) or "") + txt[-limit:]
        except OSError:
            pass
    _heartbeat(ctx, name, "end", {"exit": rec.get("exit")})
    return rec


def _pptx_slide_texts(path: Path):
    """Extract the real text of every slide (and its notes) from a .pptx.

    Deliberately reads the OOXML zip directly instead of using python-pptx: this module is
    itself named `pptx.py`, so `import pptx` here would import *this file* (defect D-1). The
    zip is the source of truth anyway — it is what PowerPoint will open.
    """
    import html
    import re
    import zipfile

    slides, notes = {}, {}
    try:
        with zipfile.ZipFile(path) as z:
            names = [n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]
            names.sort(key=lambda n: int(re.search(r"(\d+)", n.rsplit("/", 1)[-1]).group(1)))
            for i, n in enumerate(names, 1):
                xml = z.read(n).decode("utf-8", "replace")
                runs = re.findall(r"<a:t>(.*?)</a:t>", xml, re.S)
                slides[i] = html.unescape(" ".join(runs))
            # notesSlide numbering need not match slide numbering -> follow the relationship
            for i, n in enumerate(names, 1):
                rel = "ppt/slides/_rels/" + n.rsplit("/", 1)[-1] + ".rels"
                if rel not in z.namelist():
                    continue
                rx = z.read(rel).decode("utf-8", "replace")
                m = re.search(r'Target="\.\./notesSlides/(notesSlide\d+\.xml)"', rx)
                if not m:
                    continue
                nx = z.read("ppt/notesSlides/" + m.group(1)).decode("utf-8", "replace")
                notes[i] = html.unescape(" ".join(re.findall(r"<a:t>(.*?)</a:t>", nx, re.S)))
    except Exception as exc:  # noqa: BLE001
        return None, None, f"{type(exc).__name__}: {exc}"
    return slides, notes, None


def audit_delivered_deck(ctx: dict) -> dict:
    """Gate K — the deck the user actually receives, not the plan that produced it.

    Red-team finding D1/RT-04: gates A-J evaluate `outline.json`; the only thing gate G read
    from the deck was `slide_layout.name`. A deck whose slides are empty, truncated, or carry
    numbers the paper never contained therefore scored 9 pass / 0 fail. This audit reads the
    delivered artefact and applies the same rules to it.
    """
    work, out = Path(ctx["work"]), Path(ctx["out"])
    deck = next(iter(sorted(out.glob("*.pptx"))), None)
    outline = load_json(work / "outline.json", {}) or {}
    paper = load_json(work / "paper.json", {}) or {}
    pages = outline.get("pages") or []
    result = {"status": "fail", "checks": 0, "problems": [], "notes_pages": 0, "deck": rel_or_none(deck, out)}

    if deck is None:
        result["problems"].append("no .pptx was produced")
        return result
    slides, notes, err = _pptx_slide_texts(deck)
    if err:
        result["problems"].append(f"deck unreadable: {err}")
        return result

    def nw(s):
        return re.sub(r"\s+", " ", s or "").strip()

    if len(slides) < len(pages):
        result["problems"].append(f"deck has {len(slides)} slide(s) but the plan has {len(pages)} page(s)")

    evidence_mod = None
    try:
        sys.path.insert(0, str(HERE))
        import evidence as evidence_mod  # noqa: F401
    except Exception:  # noqa: BLE001
        evidence_mod = None

    for i, p in enumerate(pages):
        idx = p.get("index") or (i + 1)
        body = nw(slides.get(idx, ""))
        claim = nw(p.get("claim") or "")
        result["checks"] += 1
        if not body:
            result["problems"].append({"page": idx, "what": "delivered slide has no text"})
            continue
        # the claim must actually be on the slide (allow the "(cont.)" continuation spelling),
        # for the list of the page's own slides as well as the exact index
        cand = [nw(slides[k]) for k in slides if k >= idx]
        hay = nw(" ".join(cand[:2])) if cand else body
        if claim and claim not in body and claim.replace(" (cont.)", "") not in hay:
            result["problems"].append(
                {"page": idx, "what": "claim missing from the delivered slide", "claim": claim[:80]}
            )
        for b in (p.get("bullets") or []):
            bt = nw(b.get("text") if isinstance(b, dict) else str(b))
            if bt and bt not in hay:
                result["problems"].append(
                    {"page": idx, "what": "bullet missing from the delivered slide", "bullet": bt[:60]}
                )
        if notes is not None:
            result["notes_pages"] += 1 if nw(notes.get(idx, "")) else 0
            if not nw(notes.get(idx, "")) and p.get("notes"):
                result["problems"].append({"page": idx, "what": "planned note absent from the deck's notes part"})
        # and the fidelity rule, applied to what the reader will actually see
        if evidence_mod is not None and paper:
            try:
                chk = evidence_mod.check_fidelity(body, p.get("evidence") or [], paper)
                for v in (chk.get("violations") or [])[:5]:
                    result["problems"].append(
                        {"page": idx, "what": "delivered slide number not traceable to its cited span",
                         "token": v.get("token"), "why": v.get("why")}
                    )
            except Exception as exc:  # noqa: BLE001
                result["problems"].append({"page": idx, "what": f"fidelity engine error: {exc}"})

    result["slides"] = len(slides)
    result["status"] = "pass" if not result["problems"] else "fail"
    return result


def gather(ctx: dict) -> dict:
    """Collect everything known after the steps, without inventing anything."""
    work, out = Path(ctx["work"]), Path(ctx["out"])
    inv = load_json(work / "source_inventory.json", {}) or {}
    paper = load_json(work / "paper.json", {}) or {}
    cons = load_json(work / "constraints.json", {}) or {}
    outline = load_json(work / "outline.json", {}) or {}
    render = load_json(work / "render_report.json", {}) or {}
    deckr = load_json(work / "deck_report.json", {}) or {}
    valid = load_json(work / "validation_report.json", {}) or {}
    notesr = load_json(work / "notes_report.json", {}) or {}

    deck_pptx = next(iter(sorted(out.glob("*.pptx"))), None)
    deck_pdf = next(iter(sorted(out.glob("*.pdf"))), None)
    previews = sorted(str(p) for p in (out / "preview").glob("*.png")) if (out / "preview").exists() else []
    outline_path = work / "outline.json" if (work / "outline.json").exists() else None
    evidence_map = out / "evidence_map.json" if (out / "evidence_map.json").exists() else None
    notes_path = out / "speaker-notes.md" if (out / "speaker-notes.md").exists() else None

    pages = outline.get("pages") or []
    slides = len(pages)

    evidence_inline: list = []
    outline_inline: list = []
    notes_inline: list = []
    for p in pages:
        idx = p.get("index")
        ev = [
            {
                "page": idx,
                "locator": e.get("locator"),
                "kind": e.get("kind"),
                "quote": e.get("quote"),
                "verified": e.get("verified"),
                "resolved": e.get("resolved"),
            }
            for e in (p.get("evidence") or [])
        ]
        evidence_inline.append({"page": idx, "claim": p.get("claim"), "evidence": ev})
        outline_inline.append(
            {
                "index": idx,
                "role": p.get("role"),
                "claim": p.get("claim"),
                "bullets": p.get("bullets"),
                "evidence": ev,
                "visual": p.get("visual"),
                "layout": p.get("layout"),
            }
        )
        notes_inline.append({"page": idx, "claim": p.get("claim"), "notes": p.get("notes")})

    uncertainty: list[str] = []
    uncertainty.extend(load_json(work / "ingest_notes.json", {}).get("uncertainty", []) or [])
    for s in (ctx.get("steps") or []):
        if s.get("skipped"):
            uncertainty.append(f"step '{s['step']}' skipped: {s['skipped']}")
        elif s.get("exit") not in (0, None):
            uncertainty.append(f"step '{s['step']}' exited {s['exit']}: {(s.get('stderr') or '')[:200]}")
    if not render.get("faithful_pptx_render"):
        uncertainty.append(
            "preview PDF/PNG were produced by the internal layout renderer "
            f"(method={render.get('method')!r}), not by a PowerPoint/LibreOffice render; "
            "layout fidelity is model-level, not byte-level"
        )
    for u in (outline.get("checks", {}) or {}).get("uncertainty", []) or []:
        uncertainty.append(str(u))
    if cons.get("unknowns"):
        uncertainty.append("constraints not stated by the case: " + ", ".join(cons["unknowns"]))

    sources = []
    for f in inv.get("files", []):
        src = {"rel": f.get("rel"), "sha256": f.get("sha256"), "bytes": f.get("bytes"),
               "class": f.get("class")}
        if f.get("class") in {"paper_pdf", "pdf_unreadable"}:
            src["pages"] = (f.get("probe") or {}).get("pages")
        sources.append(src)

    gates = valid.get("gates") or []
    # Gate K: read the DELIVERED deck, not the plan (red-team D1/RT-04).
    delivered = audit_delivered_deck(ctx)
    if delivered.get("status") == "fail":
        uncertainty.append(
            "gate K (delivered deck) failed: "
            + "; ".join(str(p) for p in (delivered.get("problems") or [])[:5])
        )
    status = "ok"
    if delivered.get("status") == "fail" or any(g.get("status") == "fail" for g in gates):
        status = "failed"
    elif any(g.get("status") == "warn" for g in gates):
        status = "partial"
    if not gates:
        status = "partial"
    # IMPORTANT: `uncertainty` deliberately does NOT downgrade the status. Uncertainty is
    # disclosure ("what a reader should know"), not a failure of the artefact. The previous
    # behaviour forced `partial` whenever any uncertainty string existed -- and the figure
    # "page-crop" disclosure is always present -- so the status could never be `ok` even for a
    # perfect deck. Status now follows the gates (CONTRACT r7 §11.1); the disclosures stay in
    # `uncertainty`, which is where a strict reading of the requirement puts them.

    mainline = outline.get("mainline") or {}
    summary_bits = [mainline.get("problem"), mainline.get("method"), mainline.get("conclusion")]
    summary = " ".join(str(b) for b in summary_bits if b).strip()
    if not summary:
        summary = f"{outline.get('deck_title') or 'academic deck'}: {slides} page(s); " \
                  f"{len(gates)} gate(s) reported; no mainline text was produced."

    ctx.update(
        {
            "case_id": cons.get("case_id") or (load_json(work / "case.json", {}) or {}).get("case_id")
            or (load_json(work / "case.json", {}) or {}).get("id") or "UNKNOWN-CASE",
            "status": status,
            "outline": str(outline_path) if outline_path else None,
            "outline_inline": outline_inline,
            "evidence_inline": evidence_inline,
            "notes_inline": notes_inline,
            "deck_pptx": str(deck_pptx) if deck_pptx else None,
            "deck_pdf": str(deck_pdf) if deck_pdf else None,
            "previews": previews,
            "evidence_map": str(evidence_map) if evidence_map else None,
            "notes": str(notes_path) if notes_path else None,
            "render": render or None,
            "deck_report": deckr or None,
            "audit": {
                "gates": {g.get("id"): g.get("status") for g in gates},
                "gate_detail": gates,
                "gate_K_delivered_deck": delivered,
                "steps": [{k: s.get(k) for k in ("step", "exit", "skipped")} for s in (ctx.get("steps") or [])],
                "render": {"method": render.get("method"), "faithful_pptx_render": render.get("faithful_pptx_render")},
                "notes": notesr or None,
            },
            "sources": sources,
            "title": outline.get("deck_title") or cons.get("audience") or "Academic presentation",
            "language": cons.get("language") or paper.get("language") or "unknown",
            "summary": summary,
            "uncertainty": uncertainty,
            "audience": cons.get("audience"),
            "duration_min": cons.get("duration_min"),
            "slide_count": slides,
            "template": cons.get("template_rel"),
        }
    )
    return ctx


def write_notes_md(outline: dict, out: Path) -> Path | None:
    pages = (outline or {}).get("pages") or []
    if not pages:
        return None
    lines = [f"# Speaker notes — {outline.get('deck_title') or 'presentation'}", ""]
    for p in pages:
        lines.append(f"## Page {p.get('index')} — {p.get('claim') or ''}")
        ev = p.get("evidence") or []
        if ev:
            lines.append("Sources: " + "; ".join(str(e.get("locator")) for e in ev))
        lines.append("")
        lines.append((p.get("notes") or "(no note produced for this page)").strip())
        lines.append("")
    path = out / "speaker-notes.md"
    path.write_text("\n".join(lines), encoding="utf-8")
    return path


def build_result(ctx: dict, append_change: bool = True) -> dict:
    work, out = Path(ctx["work"]), Path(ctx["out"])
    out.mkdir(parents=True, exist_ok=True)
    outline = load_json(work / "outline.json", {}) or {}
    cons = load_json(work / "constraints.json", {}) or {}

    notes_path = write_notes_md(outline, out)
    if notes_path:
        ctx["notes"] = str(notes_path)

    change_path = out / "change_record.json"
    prev = load_json(change_path, []) or []
    if append_change:
        prev.append(
            {
                "at": now_iso(),
                "what": f"pipeline run over {ctx.get('input')}",
                "why": "produce editable deck, page-level evidence map and rendered previews",
                "steps": [{k: s.get(k) for k in ("step", "exit", "skipped")} for s in (ctx.get("steps") or [])],
            }
        )
    else:
        # `finalize` re-runs result AFTER the gates, so audit/status are truthful. It must not
        # invent an extra change-record entry for the same run.
        if prev:
            prev[-1] = {
                "at": prev[-1].get("at") or now_iso(),
                "finalized_at": now_iso(),
                "what": prev[-1].get("what") or f"pipeline run over {ctx.get('input')}",
                "why": prev[-1].get("why") or "produce editable deck, page-level evidence map and previews",
                "steps": [{k: s.get(k) for k in ("step", "exit", "skipped")} for s in (ctx.get("steps") or [])],
            }
        else:
            prev.append(
                {
                    "at": now_iso(),
                    "what": f"pipeline run over {ctx.get('input')}",
                    "why": "produce editable deck, page-level evidence map and rendered previews",
                    "steps": [{k: s.get(k) for k in ("step", "exit", "skipped")} for s in (ctx.get("steps") or [])],
                }
            )
    dump_json(change_path, prev)
    ctx["change_record"] = prev

    ctx = gather(ctx)

    contract = cons.get("output_contract") or {}
    ctx["out"] = str(out)
    filled, unmapped = resolve_contract(contract, ctx)

    result = {
        "case_id": ctx["case_id"],
        "status": ctx["status"],
        **filled,
        "output_contract_unmapped": unmapped,
        "deliverables": {
            "deck_pptx": rel_or_none(ctx.get("deck_pptx"), out),
            "deck_pdf": rel_or_none(ctx.get("deck_pdf"), out),
            "previews": [rel_or_none(p, out) for p in (ctx.get("previews") or [])],
            "outline": rel_or_none(ctx.get("outline"), out),
            "evidence_map": rel_or_none(ctx.get("evidence_map"), out),
            "notes": rel_or_none(ctx.get("notes"), out),
            "change_record": "change_record.json",
        },
        "mainline_summary": ctx.get("summary"),
        "sources": ctx.get("sources") or [],
        "uncertainty": ctx.get("uncertainty") or [],
        "change_record": ctx.get("change_record") or [],
        "audit": ctx.get("audit") or {},
        "run": {
            "at": now_iso(),
            "input": ctx.get("input"),
            "work": str(work).replace("\\", "/"),
            "out": str(out).replace("\\", "/"),
            "steps": [{k: s.get(k) for k in ("step", "exit", "skipped")} for s in (ctx.get("steps") or [])],
        },
    }
    dump_json(out / "result.json", result)
    ctx["result"] = result
    return {"step": "result", "exit": 0, "wrote": str(out / "result.json"),
            "status": result["status"], "keys": len(contract), "unmapped": len(unmapped)}


def cmd_run(a) -> int:
    ctx = {
        "input": str(Path(a.input).resolve()) if a.input else "",
        "work": str(Path(a.work).resolve()),
        "out": str(Path(a.out).resolve()),
        "dpi": str(a.dpi),
        "steps": [],
    }
    Path(ctx["work"]).mkdir(parents=True, exist_ok=True)
    Path(ctx["out"]).mkdir(parents=True, exist_ok=True)

    only = [s.strip() for s in a.only.split(",")] if a.only else STEPS
    for name in only:
        rec = run_step(name, ctx)
        ctx["steps"].append(rec)
        flag = "SKIP" if rec.get("skipped") else f"exit={rec.get('exit')}"
        print(f"[{name}] {flag}", file=sys.stderr)

    result = ctx.get("result") or (load_json(Path(ctx["out"]) / "result.json", {}) or {})
    report = {
        "status": result.get("status") or (ctx.get("status") or "partial"),
        "steps": [{k: s.get(k) for k in ("step", "exit", "skipped")} for s in ctx["steps"]],
        "result": str(Path(ctx["out"]) / "result.json"),
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return {"ok": EXIT_OK, "partial": EXIT_PARTIAL, "failed": EXIT_FAILED}.get(report["status"], EXIT_PARTIAL)


def cmd_resolve(a) -> int:
    out = Path(a.out).resolve()
    ctx = {"work": str(Path(a.work).resolve()), "out": str(out), "input": a.input, "steps": []}
    rec = build_result(ctx)
    print(json.dumps(rec, ensure_ascii=False, indent=2))
    return EXIT_OK if rec["status"] != "failed" else EXIT_FAILED


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="pptx.py", description="paper-to-academic-deck orchestrator")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("run", help="run the whole pipeline")
    p.add_argument("--input", default=None)
    p.add_argument("--work", default=os.environ.get("CASE_WORK", "/app/work"))
    p.add_argument("--out", default=os.environ.get("CASE_OUT", "/app/output"))
    p.add_argument("--dpi", type=int, default=200)
    p.add_argument("--only", default=None, help="comma separated step subset")

    p = sub.add_parser("resolve", help="rebuild result.json from existing artefacts")
    p.add_argument("--work", default=os.environ.get("CASE_WORK", "/app/work"))
    p.add_argument("--out", default=os.environ.get("CASE_OUT", "/app/output"))
    p.add_argument("--input", default=None)

    p = sub.add_parser("selftest", help="delegate to scripts/selftest.py")
    p.add_argument("--work", default=None)

    a = ap.parse_args(argv)
    if a.cmd == "run":
        return cmd_run(a)
    if a.cmd == "resolve":
        return cmd_resolve(a)
    script = HERE / "selftest.py"
    if not script.exists():
        print(json.dumps({"status": "failed", "why": "scripts/selftest.py is absent"}))
        return EXIT_FAILED
    r = subprocess.run([sys.executable, "-B", str(script)], cwd=str(HERE),
                       env={**os.environ, "PYTHONDONTWRITEBYTECODE": "1"})
    return r.returncode


if __name__ == "__main__":
    raise SystemExit(main())
