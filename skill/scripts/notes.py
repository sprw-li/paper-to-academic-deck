#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""notes.py -- speaker-note authoring + gate-H validation (CONTRACT §4.4/§6 H/§8).

What this module is for
-----------------------
The deck must have speaker notes on every content page that **add** to the page
(transition, emphasis, anticipated question with the evidence to point at) rather
than restating the bullet text.  The hard metric is gate H:

    notes 40..800 chars on every content page, and
    |tokens(notes) ∩ tokens(page body)| / |tokens(notes)|  <=  0.55
    where page body = claim + all bullet texts.

``token_overlap`` below is a byte-for-byte re-implementation of the metric that
the verifier's ``validate.py`` uses (``validate.py:488``), so the numbers this
module reports and the numbers gate H reports cannot diverge.

Who reads the artefacts
-----------------------
* ``work/notes.json``        -- page index -> authored note (deck.py embeds these)
* ``work/notes_report.json`` -- per-page presence / length / overlap + verdict
* ``work/outline.json``      -- notes field *repaired in place* when a note fails
  gate H, because gate H (``validate.py:normalise_pages``) reads the notes from
  ``outline.json``, not from this module.  The repair is minimal (only failing
  ``notes`` fields are touched), idempotent (a second run finds nothing to fix
  and does not rewrite the file) and leaves a backup at
  ``work/outline.before-notes.json``.  Nothing under ``work/submission/`` is ever
  written: every path comes from ``--work``/``--out``.

CLI (CONTRACT §8): one JSON object on stdout.
    python notes.py check  --work W [--out O] [--no-repair]
    python notes.py author --work W [--out O]      # regenerate every note
exit 0 ok / 1 partial (some page still violates gate H) / 2 usage / 3 failed.
"""

from __future__ import annotations

import json
import os
import re
import sys

sys.dont_write_bytecode = True

NOTES_MIN = 40
NOTES_MAX = 800
OVERLAP_MAX = 0.55
DEEHCO_TARGET = 0.45        # generator aims well under the gate so noise cannot flip it

CJK_RE = re.compile(r"[\u3400-\u9fff\u3040-\u30ff]")
SENT_RE = re.compile(r"(?<=[.!?;])\s+|(?<=[。！？；])")


# --------------------------------------------------------------------------
# json helpers
# --------------------------------------------------------------------------
def read_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return default


def write_json(path, obj, backup_of=None):
    """Write JSON (UTF-8, LF). If backup_of is given, keep one backup copy."""
    d = os.path.dirname(os.path.abspath(path))
    if d:
        os.makedirs(d, exist_ok=True)
    if backup_of and os.path.isfile(path) and not os.path.isfile(backup_of):
        try:
            with open(path, "rb") as src, open(backup_of, "wb") as dst:
                dst.write(src.read())
        except Exception:
            pass
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    return path


# --------------------------------------------------------------------------
# the gate-H metric -- identical to validate.py:488
# --------------------------------------------------------------------------
def _toks(s):
    """Tokeniser copied from validate.py:490-491 (keep the two in lock-step)."""
    return [t for t in re.split(r"[^\w\u4e00-\u9fff]+", str(s or "").lower()) if t]


def token_overlap(notes, body):
    """§6 H overlap metric: |tokens(notes) ∩ tokens(body)| / |tokens(notes)|."""
    n, b = _toks(notes), _toks(body)
    if not n:
        return 0.0
    bset = set(b)
    return len([t for t in n if t in bset]) / float(len(n))


def page_body(page):
    """claim + every bullet text -- validate.py:_page_body (line 539)."""
    texts = [str(page.get("claim") or "")]
    for b in page.get("bullets") or []:
        texts.append(str(b.get("text") if isinstance(b, dict) else b))
    return " ".join(texts)


def note_ok(text, body):
    """(ok, measurements) for one note against gate H."""
    text = str(text or "")
    ov = token_overlap(text, body)
    m = {"chars": len(text), "overlap": round(ov, 4),
         "notes_tokens": len(_toks(text)), "body_tokens": len(_toks(body)),
         "empty": not text.strip(), "in_range": NOTES_MIN <= len(text) <= NOTES_MAX,
         "overlap_ok": ov <= OVERLAP_MAX}
    ok = (not m["empty"]) and m["in_range"] and m["overlap_ok"]
    m["ok"] = ok
    return ok, m


# --------------------------------------------------------------------------
# note generation -- must ADD, never restate
# --------------------------------------------------------------------------
_ROLE_EMPHASIS = {
    "title": "set the frame: who this is for and what the talk will establish",
    "problem": "why the gap matters and what breaks if it stays open",
    "method": "the single design decision that makes the approach work",
    "evidence": "the comparison on the exhibit, not every number in it",
    "conclusion": "the one sentence the audience should still remember tomorrow",
    "limitation": "the boundary of the claim and what you did not test",
    "summary": "the order in which the takeaway should be re-told",
}
_ROLE_EMPHASIS_ZH = {
    "title": "先立框架：这场汇报为谁讲、最终要立住什么结论",
    "problem": "为什么这个缺口重要、不解决会卡在哪里",
    "method": "让方法成立的那个关键设计选择",
    "evidence": "讲图上的对比关系，而不是逐个念数字",
    "conclusion": "明天还应该被记住的那一句话",
    "limitation": "结论的边界，以及没有验证的部分",
    "summary": "复述结论时应遵循的顺序",
}
_QUESTION = {
    "problem": "how the gap was established",
    "method": "why this design was chosen over the obvious alternative",
    "evidence": "how many replicates and what the error bars represent",
    "conclusion": "whether the effect survives the controls",
    "limitation": "what would falsify the claim",
    "summary": "what to read first",
}


def _anchor(page):
    """A non-restating anchor: the exhibit's label + where it came from."""
    ev = page.get("evidence") or []
    loc = ""
    for e in ev:
        if isinstance(e, dict) and e.get("locator"):
            loc = str(e["locator"])
            break
    vis = page.get("visual") or {}
    kind = (vis.get("mode") or "").lower() if isinstance(vis, dict) else ""
    if kind == "figure":
        noun = "exhibit"
    elif kind == "table":
        noun = "tabulated panel"
    elif kind == "schematic":
        noun = "schematic"
    else:
        noun = "source passage"
    if loc:
        return "the %s labelled %s" % (noun, loc), loc
    return noun, ""


def _is_cjk(page):
    text = page_body(page)
    if not text:
        return False
    return len(CJK_RE.findall(text)) / float(max(1, len(text))) > 0.20


def make_notes(page, deck_title="", prev_claim="", next_claim="",
               continuation=None):
    """Compose a note that adds transition / emphasis / anticipated Q&A.

    Returns a string of 40..800 chars whose overlap with the page body is at or
    below DEEHCO_TARGET (checked below); an optional ``continuation=(chunk_i,
    n_chunks)`` marker is used by deck.py for split pages.
    """
    page = page or {}
    role = str(page.get("role") or "evidence").lower()
    body = page_body(page)
    anchor, loc = _anchor(page)
    cjk = _is_cjk(page)
    cont_txt = ""
    if continuation:
        ci, n = (continuation[0], continuation[1]) if isinstance(continuation, (list, tuple)) \
            else (0, 1)
        if ci:
            cont_txt = ("这一页是上一页的续页；先重新锚定同一个主张，再讲剩下的要点。"
                        if cjk else
                        "This is a continuation slide: re-anchor the same claim first, "
                        "then take the remaining points.")

    if cjk:
        em = _ROLE_EMPHASIS_ZH.get(role, _ROLE_EMPHASIS_ZH["evidence"])
        parts = []
        if cont_txt:
            parts.append(cont_txt)
        parts.append("过渡：把上一页刚说过的东西收住，用一句话说明为什么接下来要换话题。")
        parts.append("强调：只讲一件事——%s；不要照读页面文字，细节让听众自己看。" % em)
        if anchor != "source passage":
            parts.append("引导视线：请大家看向%s。" % anchor)
        parts.append("预设提问：如果被追问依据，就指出出处%s，并说明样本量与误差棒的含义。"
                     % (loc or "（见材料）"))
        parts.append("收尾：把话头交给下一页。" if next_claim else "收尾：在这里停一下，确认听众跟上了。")
        text = "".join(parts)
    else:
        em = _ROLE_EMPHASIS.get(role, _ROLE_EMPHASIS["evidence"])
        q = _QUESTION.get(role, "how the evidence was obtained")
        parts = []
        if cont_txt:
            parts.append(cont_txt + " ")
        if prev_claim:
            parts.append("Transition: land the previous point in one breath, then name "
                         "why the topic changes here. ")
        else:
            parts.append("Transition: open the section by naming the question you are "
                         "about to answer. ")
        parts.append("Emphasis: say one thing only -- %s. Do not read the bullets; let "
                     "the panel carry the detail. " % em)
        if anchor != "source passage":
            parts.append("Point the audience at %s. " % anchor)
        parts.append("Anticipate the obvious challenge -- %s -- and answer it by citing "
                     "%s plus the sample size and what the error bars mean. "
                     % (q, loc or "the cited passage"))
        parts.append("Hand over to the next slide." if next_claim
                     else "Stop here and check the room is with you.")
        text = "".join(parts)

    text = re.sub(r"\s+", " ", text).strip()
    text, changed = _deecho(text, body)
    if len(text) < NOTES_MIN:
        # a page whose body is almost empty can still need a real note
        filler = ("说什么：先复述这一页要解决的问题，再说明它对后面的推理起什么作用。"
                  if cjk else
                  "Say what question this page settles and why the rest of the argument "
                  "depends on it; keep it conversational and do not repeat the slide.")
        text = (text + " " + filler).strip()
    if len(text) > NOTES_MAX:
        text = text[:NOTES_MAX - 1].rsplit(" ", 1)[0] + "."
    return text


def _deecho(text, body, target=DEEHCO_TARGET):
    """Drop the sentence that echoes the page body most, until overlap <= target."""
    sentences = [s.strip() for s in SENT_RE.split(text) if s.strip()]
    if not sentences:
        return text, False
    changed = False
    while len(sentences) > 1 and token_overlap(" ".join(sentences), body) > target:
        worst, worst_i = None, None
        for i, s in enumerate(sentences):
            shared = len([t for t in _toks(s) if t in set(_toks(body))])
            if worst is None or shared >= worst:
                worst, worst_i = shared, i
        if not worst:
            break
        sentences.pop(worst_i)
        changed = True
    return " ".join(sentences), changed


# --------------------------------------------------------------------------
# page loading (outline.json preferred, content.json fallback)
# --------------------------------------------------------------------------
def load_pages(work, out=None):
    """(pages, source_path, doc) -- doc is the parsed outline/content dict."""
    for name in ("outline.json", "content.json"):
        for root in (work, out):
            if not root:
                continue
            path = os.path.join(root, name)
            doc = read_json(path)
            if isinstance(doc, dict) and isinstance(doc.get("pages"), list) and doc["pages"]:
                pages = []
                for i, p in enumerate(doc["pages"]):
                    if not isinstance(p, dict):
                        continue
                    pages.append({
                        "index": p.get("index", i + 1),
                        "role": str(p.get("role") or ("title" if i == 0 else "evidence")),
                        "claim": p.get("claim") or "",
                        "bullets": p.get("bullets") or [],
                        "evidence": p.get("evidence") or [],
                        "visual": p.get("visual") or {},
                        "notes": p.get("notes") or "",
                    })
                return pages, path, doc
    return [], None, None


# --------------------------------------------------------------------------
# the two operations
# --------------------------------------------------------------------------
def _plan(pages, regenerate=False):
    """Decide the final note for every page + the gate-H measurements."""
    out = []
    prev_claim, next_claim = "", ""
    for i, p in enumerate(pages):
        prev_claim = str(pages[i - 1].get("claim") or "") if i > 0 else ""
        next_claim = str(pages[i + 1].get("claim") or "") if i + 1 < len(pages) else ""
        body = page_body(p)
        original = str(p.get("notes") or "")
        source = "original"
        text = original
        ok, m = note_ok(text, body)
        if regenerate or not ok:
            gen = make_notes(p, prev_claim=prev_claim, next_claim=next_claim)
            gok, gm = note_ok(gen, body)
            if gok:
                text, source = gen, "generated"
                ok, m = gok, gm
            elif not ok:
                # generated note is still better than a missing/over-long one
                text, source = gen, "generated (best effort)"
                ok, m = gok, gm
        out.append({"index": p.get("index"), "role": p.get("role"),
                    "note": text, "source": source, "ok": ok, "measure": m,
                    "original": original})
    return out


def run(work, out=None, regenerate=False, repair=True):
    """Validate (+ by default repair) notes; write work/notes.json + report."""
    res = {"ok": False, "exit": 3, "work": os.path.abspath(work),
           "out": None, "uncertainty": [], "fallbacks": [], "stats": {}}
    pages, src, doc = load_pages(work, out)
    if not pages:
        res["reason"] = ("no outline.json/content.json with pages under %s or %s"
                         % (work, out))
        res["uncertainty"].append(res["reason"])
        return res
    res["outline_source"] = src
    plan = _plan(pages, regenerate=regenerate)

    # ---- notes.json ------------------------------------------------------
    notes_map = {str(r["index"]): r["note"] for r in plan}
    notes_path = write_json(os.path.join(work, "notes.json"), notes_map)

    # ---- repair outline.json (gate H reads ITS notes) --------------------
    repaired, backup = [], None
    if repair and doc is not None and isinstance(doc.get("pages"), list):
        changed = False
        for p, r in zip([q for q in doc["pages"] if isinstance(q, dict)], plan):
            if str(p.get("notes") or "") != r["note"]:
                p["notes"] = r["note"]
                changed = True
                repaired.append(r["index"])
        target = os.path.join(work, "outline.json")
        if changed and os.path.isfile(target):
            backup = os.path.join(work, "outline.before-notes.json")
            write_json(target, doc, backup_of=backup)
            res["stats"]["outline_repaired"] = repaired
        elif changed:
            # no outline.json on disk: persist the repaired doc as a side-car so
            # nothing is lost, and say so instead of pretending outline was fixed
            side = os.path.join(work, "outline.notes.json")
            write_json(side, doc)
            res["fallbacks"].append(
                "outline.json absent: repaired notes written to %s; gate H reads "
                "outline.json, so it will still see the LLM notes" % os.path.basename(side))

    # ---- report ----------------------------------------------------------
    content = [r for r in plan if str(r["role"]) != "title"]
    overlaps = [r["measure"]["overlap"] for r in content]
    pres_content = [r for r in content if r["measure"]["empty"]]
    short = [{"page": r["index"], "chars": r["measure"]["chars"]}
             for r in content if not r["measure"]["empty"] and r["measure"]["chars"] < NOTES_MIN]
    long_ = [{"page": r["index"], "chars": r["measure"]["chars"]}
             for r in content if r["measure"]["chars"] > NOTES_MAX]
    viol = [{"page": r["index"], "overlap": r["measure"]["overlap"]}
            for r in content if not r["measure"]["overlap_ok"]]
    report = {
        "ok": not (pres_content or short or long_ or viol),
        "limits": {"min": NOTES_MIN, "max": NOTES_MAX, "overlap_max": OVERLAP_MAX},
        "overlap_metric": "|tokens(notes) & tokens(claim+bullets)| / |tokens(notes)| "
                          "(same function as validate.py token_overlap)",
        "pages_total": len(plan),
        "content_pages": len(content),
        "pages_missing": len(pres_content),
        "pages_missing_before": sum(1 for r in plan
                                    if str(r["role"]) != "title" and not r["original"].strip()),
        "pages_short": short,
        "pages_long": long_,
        "overlap_violations": viol,
        "overlap_max": round(max(overlaps), 4) if overlaps else 0.0,
        "overlap_mean": round(sum(overlaps) / len(overlaps), 4) if overlaps else 0.0,
        "worst_offenders": sorted(
            [{"page": r["index"], "overlap": r["measure"]["overlap"],
              "chars": r["measure"]["chars"], "source": r["source"]} for r in content],
            key=lambda d: -d["overlap"])[:5],
        "pages": [{"index": r["index"], "role": r["role"], "present": not r["measure"]["empty"],
                   "chars": r["measure"]["chars"], "in_range": r["measure"]["in_range"],
                   "overlap": r["measure"]["overlap"],
                   "notes_tokens": r["measure"]["notes_tokens"],
                   "body_tokens": r["measure"]["body_tokens"],
                   "source": r["source"], "ok": r["ok"]} for r in plan],
        "notes_file": notes_path,
        "outline": src,
        "repaired": repaired,
        "backup": backup,
        "mode": "author" if regenerate else "check",
    }
    report_path = write_json(os.path.join(work, "notes_report.json"), report)
    res.update({"ok": report["ok"], "exit": 0 if report["ok"] else 1,
                "report": report, "report_path": report_path,
                "notes_path": notes_path, "backup": backup,
                "stats": {"pages": len(plan), "content_pages": len(content),
                          "generated": sum(1 for r in plan if r["source"] == "generated"),
                          "repaired": len(repaired),
                          "overlap_max": report["overlap_max"]}})
    if pres_content:
        res["uncertainty"].append(
            "notes_missing_on_content_pages: %s" % [r["index"] for r in pres_content])
    if viol:
        res["uncertainty"].append(
            "notes_overlap_violations: %s (gate H threshold %.2f)"
            % (viol, OVERLAP_MAX))
    if repaired and not backup:
        res["uncertainty"].append("notes_repaired_but_no_outline.json_backup_written")
    return res


def probe():
    return {"python": sys.version.split()[0], "stdlib_only": True,
            "limits": {"min": NOTES_MIN, "max": NOTES_MAX, "overlap_max": OVERLAP_MAX}}


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
USAGE = """notes.py -- speaker-note authoring / gate-H validation (CONTRACT §6 H, §8)

usage:
  notes.py check  --work W [--out O] [--no-repair]
  notes.py author --work W [--out O]

check validates every page's note (presence, 40..800 chars, notes-vs-body token
overlap <= 0.55), writes work/notes.json + work/notes_report.json, and repairs
failing `notes` fields in work/outline.json (backup: outline.before-notes.json)
because gate H reads outline.json.
exit 0 ok / 1 partial / 2 usage / 3 failed ; stdout is ONE json object.
"""


def _parse(argv):
    if not argv:
        return None, {}
    cmd, opts, i = argv[0], {"_cmd": argv[0]}, 1
    while i < len(argv):
        a = argv[i]
        if a in ("-h", "--help"):
            opts["_help"] = True
            i += 1
        elif a == "--no-repair":
            opts["no_repair"] = True
            i += 1
        elif a.startswith("--"):
            key = a[2:].replace("-", "_")
            if i + 1 < len(argv) and not argv[i + 1].startswith("--"):
                opts[key] = argv[i + 1]
                i += 2
            else:
                opts[key] = True
                i += 1
        else:
            i += 1
    return cmd, opts


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    cmd, o = _parse(argv)
    if cmd in (None, "help") or o.get("_help"):
        sys.stdout.write(json.dumps({"ok": True, "usage": USAGE.strip()},
                                    ensure_ascii=False) + "\n")
        return 0
    if cmd not in ("check", "author", "probe"):
        sys.stdout.write(json.dumps({"ok": False, "error": "unknown command %r" % cmd,
                                     "usage": USAGE.strip()}, ensure_ascii=False) + "\n")
        return 2
    if cmd == "probe":
        sys.stdout.write(json.dumps({"ok": True, "probe": probe()}, ensure_ascii=False) + "\n")
        return 0
    work = o.get("work") or "/app/work"
    out = o.get("out")
    if not os.path.isdir(work):
        sys.stdout.write(json.dumps({"ok": False, "exit": 3,
                                     "error": "work dir does not exist: %s" % work},
                                    ensure_ascii=False) + "\n")
        return 3
    res = run(work, out, regenerate=(cmd == "author"), repair=not o.get("no_repair"))
    rep = res.get("report") or {}
    payload = {
        "ok": res["ok"], "exit": res["exit"], "status": "ok" if res["ok"] else "partial",
        "overlap_max": rep.get("overlap_max", 0.0),
        "pages_missing": rep.get("pages_missing", 0),
        "pages_missing_before": rep.get("pages_missing_before", 0),
        "pages_total": rep.get("pages_total", 0),
        "content_pages": rep.get("content_pages", 0),
        "overlap_violations": rep.get("overlap_violations", []),
        "pages_short": rep.get("pages_short", []),
        "pages_long": rep.get("pages_long", []),
        "worst_offenders": rep.get("worst_offenders", []),
        "repaired": rep.get("repaired", []),
        "notes_file": res.get("notes_path"),
        "report_path": res.get("report_path"),
        "outline_source": res.get("outline_source"),
        "reason": res.get("reason"),
        "uncertainty": res["uncertainty"], "fallbacks": res["fallbacks"],
        "stats": res["stats"], "probe": probe(),
    }
    sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
    return res["exit"]


if __name__ == "__main__":
    sys.exit(main())
