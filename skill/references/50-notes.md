# 50 — Speaker notes (gate H)

Notes are what makes the deck *speakable*. The two failure modes the brief names are "备注缺失" and
"把页面文字重复一遍". Gate H turns both into numbers.

## 1. The gate (CONTRACT §6 H)

| Requirement | Threshold |
|---|---|
| notes on every content page | **40–800 characters** |
| notes ↔ page-body token overlap | **≤ 0.55** |
| notes empty on any slide | forbidden (any slide, including title) |

A **content page** is every page whose role is not `title`. "Characters" is `len(text)` on the note
string.

## 2. The metric, exactly as implemented

`scripts/notes.py` and `scripts/validate.py` compute the **same** number — `notes.py` is a
byte-for-byte re-implementation of the verifier's metric so the two cannot diverge:

```
overlap = |tokens(notes) ∩ tokens(page_body)| / |tokens(notes)|        (0.0 if notes has no tokens)
```

* `tokens(s)` = `re.split(r"[^\w\u4e00-\u9fff]+", s.lower())`, empty pieces dropped. So tokens are
  word-ish runs; CJK characters are kept individually, punctuation is the separator.
* `page_body = claim + " " + every bullet text` (bodies only — the page's `notes` field is excluded).
* The metric is **asymmetric**: it is the fraction of *note* tokens that also occur in the page
  body. A long slide with a short note can still be under 0.55; a note that is mostly a paraphrase
  of the bullets cannot.

`notes.py` also defines `DEEHCO_TARGET = 0.45`: when it *generates* a note it aims well below the
0.55 gate so ordinary wording noise cannot flip the verdict.

## 3. What an additive note contains

A good note is something the audience cannot read off the slide. The generator's role templates
(`_ROLE_EMPHASIS`) name the intended emphasis per role:

| role | what the note should add |
|---|---|
| `title` | set the frame: who this is for, what the talk will establish |
| `problem` | why the gap matters, what breaks if it stays open |
| `method` | the single design decision that makes the approach work |
| `evidence` | the comparison on the exhibit — not every number in it |
| `conclusion` | the one sentence the audience should still remember tomorrow |
| `limitation` | the boundary of the claim and what was not tested |
| `summary` | the order in which the takeaway should be re-told |

A second set of prompts (`_QUESTION`) supplies the anticipated question the note should be ready to
answer, with a pointer to the evidence: *how the gap was established* (problem), *why this design
over alternatives* (method), *how many replicates and what the error bars represent* (evidence),
*whether the effect survives the controls* (conclusion), *what would falsify the claim*
(limitation), *what to read first* (summary).

**Do**

* write the transition ("this is where the screening argument starts"), the emphasis ("the 2.0 wt%
  point is the one to read"), or the anticipated question and where the answer lives;
* point at the exhibit by its label and say what to look at on it;
* keep it 40–800 characters — one spoken paragraph.

**Don't**

* restate the claim or the bullets (that is exactly what the 0.55 overlap measures);
* paste the paper's abstract; notes are speech, not a second abstract;
* leave the note for the title page empty (gate H: no slide may have empty notes);
* pad to reach 800 characters — padding raises overlap with the body and reads badly.

## 4. What `notes.py` actually does

| CLI | Behaviour |
|---|---|
| `python scripts/notes.py check --work W [--out O]` | validate every note against gate H; the orchestrator's step 4 |
| `python scripts/notes.py check --work W --no-repair` | validate without repairing |
| `python scripts/notes.py author --work W [--out O]` | regenerate every note |

Artefacts and side effects:

* `work/notes.json` — page index → authored note; `deck.py` embeds these into the deck.
* `work/notes_report.json` — per-page presence, `chars`, `overlap`, token counts and verdict.
* **`work/outline.json` is repaired in place** when a note fails gate H, because gate H reads notes
  from `outline.json`, not from `notes.py`. The repair is *minimal* (only failing `notes` fields are
  touched) and *idempotent* (a second run finds nothing to fix and does not rewrite the file). It
  leaves a backup at **`work/outline.before-notes.json`**.
* Nothing under the submission tree is ever written: every path comes from `--work`/`--out`.

Gate H applies to pages produced by the **autoplan** fallback too: when `work/content.json` is
absent the pipeline discloses `content_json_absent` (CONTRACT §4.4), but the generated pages still
have to carry compliant notes — which is what the in-place repair above is for. The disclosure does
not excuse a page that violates gate H.

Exit codes follow CONTRACT §8: `0` ok, `1` partial (some page still violates gate H), `2` usage,
`3` failed.

## 5. Illustrative example (not pipeline output)

Page body: `claim = "Ag/TiO2 (2.0 wt%) removes 92.4 % of dye in 60 min"`, bullets naming
`41.7 %`, `92.4 %`, `63.5 %`.

| Note | Verdict |
|---|---|
| "The bare catalyst removes 41.7 % and the 2.0 wt% sample removes 92.4 % in 60 min." | **restates** — nearly every token is in the body ⇒ overlaps well above 0.55 |
| "Set up the comparison here: blue line versus grey line — the vertical gap at 60 min is the whole argument. If asked about the error bars, they are the standard deviation of three batches." | **adds** — transition, what to look at, and the anticipated question's answer; few body tokens |

## 6. Limits of this gate

The overlap metric detects *repetition*, not *quality*: a note can be under 0.55 and still be
useless, and a genuinely helpful note can approach the threshold if the slide's vocabulary
inevitably overlaps. Treat 0.55 as a floor on distinctness and judge helpfulness yourself; say so
in `uncertainty` if a case's material makes distinct phrasing impossible.
