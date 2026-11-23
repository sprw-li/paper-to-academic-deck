# 20 — Page structure, density and capacity

A page is the unit that will be defended at the talk. This file fixes what a page may contain, the
exact thresholds gate C enforces, and the capacity/splitting rule from CONTRACT §5.

## 1. The page object

```json
{"role": "evidence",
 "claim": "Ag/TiO2 (2.0 wt%) removes 92.4 % of methylene blue within 60 min",
 "bullets": [
   {"text": "Bare TiO2: 41.7 % removal, k_app 0.0091 min-1", "level": 0},
   {"text": "2.0 wt% Ag: 92.4 % removal, k_app 0.0432 min-1", "level": 0},
   {"text": "5.0 wt% Ag falls back to 63.5 % (surface screening)", "level": 1}
 ],
 "evidence": [{"locator": "Figure 1", "kind": "figure",
               "quote": "<verbatim substring of the Figure 1 span>"}],
 "visual": {"asset": "F1", "mode": "figure"},
 "notes": "…40–800 chars, not a copy of the bullets…"}
```

`work/content.json` is **optional** (CONTRACT §4.4): when it is absent the pipeline falls back to the
deterministic autoplan and **must disclose `content_json_absent`**. Authoring it is the primary path;
the autoplan is a floor, not the target — it cannot make the science judgements §3 describes.

## 2. Exact thresholds (gate C, frozen)

| Rule | Threshold | Enforced by |
|---|---|---|
| claims per page | **exactly 1** | gate C |
| `claim` length | **≤ 120 characters** | gate C |
| bullets per content page | **≤ 6** | gate C |
| bullets per content page | **≥ 1** | gate C |
| bullet text length | **≤ 90 characters** | gate C |
| bullet nesting | `level` 0 or 1 (two visual levels max) | layout capacity |

A **content page** is every page whose role is not `title`. The title page is the one page allowed
to carry no bullets and no locator (gate D's quantification is "every non-title page") — but gate E
still applies to it (see §4), so any number on the title page must be cited.

"Characters" means characters, not words: count them before you ship a claim. A claim of 121
characters is a `warn`/`fail` on gate C even if it is a perfect sentence — split it into a claim
plus a bullet.

## 3. Writing claims and bullets

| Do | Don't |
|---|---|
| one sentence, subject + measured predicate | a topic label ("Results", "Method overview") |
| put the number and unit in the claim when the number *is* the claim | bury the number in a bullet and leave the claim qualitative |
| ≤ 90-char bullets that are units of speech | paragraphs pasted into a bullet |
| keep the paper's vocabulary (method names, specimen names, units) | paraphrase a method name, translate a unit, rename a specimen |
| two levels maximum: assertion → support | four-level indented outlines |

Level-0 bullets are the spoken structure; level-1 bullets are the supporting detail a listener
reads, not the speaker's script. If a bullet chain needs a third level, the page is over-full —
split it (see §5).

## 4. Claim ↔ evidence ↔ visual

* Gate D: **every non-title page cites ≥ 1 locator that resolves in `paper.json`; zero dangling
  refs.** A page with no citation is a structural defect, not a style choice.
* Gate F: every cited figure/table label must exist in `paper.json`; a `schematic` visual must
  never be presented as data; no page may cite a label absent from the paper.
* Gate E applies to **every page, including the title page**: every numeric token *and its unit*
  must be a verbatim substring of the cited quote/span. A page carrying a numeric token with no
  resolvable span is a **`fail`** — so a page must either cite its numbers or not display them.
* Gate G: a content page must **not** be placed on a body-less layout such as `Title Slide` — the
  chosen layout has to actually carry the placeholders the page needs.
* `visual.asset` names an asset id (`F2`, `T1`, …) or `none`. `visual.mode` ∈
  `figure|table|schematic`. A schematic is legitimate — it just has to be labelled a schematic,
  and it must not be the only support for a numeric claim.
* One dominant visual per page. A second figure may be *cited* on the page (in `evidence`) without
  being placed; do not place two large assets on one page and hope the layout absorbs them.

## 5. Capacity and page splitting (CONTRACT §5)

Layouts differ in how many bullet lines they hold; `outline.py` records the resolved capacity per
page as `capacity{bullets_used, bullets_max, claim_chars, claim_max}`.

When a page exceeds the placeholder capacity, fitting is a **measured, ordered policy** (CONTRACT
§5, rev r5/r6) — not a guess, and not an excuse to shrink text until it disappears:

1. **Use the template's own font size** for that placeholder. Never invent a size.
2. If the measured text extent still exceeds the placeholder rectangle, **reduce the font
   stepwise** down to a floor of **`max(0.6 × base, 14 pt)`**, **re-measuring after every step**.
3. If it still does not fit, **split into continuation pages** — `role` unchanged, the first page
   keeps the claim, each continuation's claim is suffixed `(cont.)`, bullets are distributed
   without reordering — while respecting `slide_count_max`.
4. **Only if the cap forbids the split** may the page be trimmed (least load-bearing bullets
   dropped). The dropped text is recorded, and gate C returns `warn`. Nothing is silently discarded.

`overflow: true` is allowed **only after step 3 or 4 was attempted and re-measured**; declaring
overflow from an unmeasured guess is a defect, and gate G requires all `overflow` flags to be false.
Every slide records the final font size actually used in
`deck_report.slides[].shapes[].font_pt`, so the policy's result is auditable rather than asserted.
The 14 pt floor is exactly why the brief's "被自动缩放成看不清的字号" failure is not available to us:
below it, the answer is a split or an honest trim, never a smaller font.

## 6. Page sequence checklist (before you run the pipeline)

Walk the page list once and answer each item; any "no" is a defect to fix in `content.json`:

| # | Check |
|---|---|
| 1 | Every page has exactly one `claim`, ≤ 120 chars, and it is a sentence. |
| 2 | Every non-title page has ≥ 1 bullet and ≤ 6 bullets, each ≤ 90 chars. |
| 3 | Every non-title page cites ≥ 1 locator that exists in `work/paper.json`. |
| 4 | Every number and unit on the page appears verbatim in that page's cited quote. |
| 5 | Every cited figure/table label exists in the paper with the same number. |
| 6 | Page count ≤ `slide_count_max` when the case states one. |
| 7 | Roles cover `problem`, `method`, `evidence`, `conclusion` (gate B). |
| 8 | Notes are written (40–800 chars) and do not repeat the bullets (see `50-notes.md`). |
| 9 | No page depends on a visual that could not be extracted (see `70-failure-modes.md`). |

## 7. Worked micro-example (illustrative, not pipeline output)

Paper sentence: *"The apparent first-order rate constant rose from 0.0091 min-1 to 0.0432 min-1, an
increase by a factor of 4.7."*

| Field | Value | Why it survives the gates |
|---|---|---|
| `claim` | `Rate constant rises 4.7x with 2.0 wt% Ag` (40 chars) | one sentence, ≤ 120 |
| `bullets` | `k_app: 0.0091 min-1 -> 0.0432 min-1` | 36 chars, ≤ 90, numbers copied verbatim |
| `visual` | `{"asset": "F1", "mode": "figure"}` | places the real Figure 1 |
| `evidence` | `{"locator": "Figure 1", "kind": "figure", "quote": "…0.0091 min-1…0.0432 min-1…"}` | quote is a verbatim substring → gate E |

If the paper wrote `4.7-fold` instead, the claim must say `4.7-fold` too — the fidelity gate
compares tokens, not meanings.
