# 70 — Failure modes: detection → action → what goes in `uncertainty`

Every row below is a **case condition or an observed defect**, not a hypothetical. Detection signals
name the field/report a run actually writes; "uncertainty" means the string that must appear in
`result.json.uncertainty` (which, remember, forces `status` to `partial` — see `00-contract.md` §6).

## 1. The nine case conditions

### 1.1 No extractable figures

| | |
|---|---|
| **Detection** | `paper.json.figures` is empty (or every entry has `asset_source: "none"`) while the text clearly references figures; `source_inventory.json` records `extractable` / `reason` per file. Extractor notes live in `ingest.py`'s per-file probe |
| **Action** | Do **not** invent a figure. Cite the textual span instead (`locator` of kind `section` or `page`) and write claims that the text alone supports. If the case demands a visual, set `visual.mode: "schematic"` only for a diagram you can justify, never for data |
| **Uncertainty** | `"no figure asset could be extracted from <file>; figure pages cite textual spans instead (asset_source=none)"` |
| **Gate effect** | D can still pass (locators resolve); a page with a numeric claim and no resolvable span is an E `fail` |

### 1.2 Formula present only as an image

| | |
|---|---|
| **Detection** | `paper.json.equations` has no entry for a formula the text references, or an equation's `text` is empty while `figures[]` carries a caption like `Eq. (1)` with `asset_source: "page-crop"` |
| **Action** | Reference the equation by its **label** using a `page`/`section` locator (never claim to have transcribed it), and quote only text that really exists. State that the formula is an image, so it cannot become editable text in the deck |
| **Uncertainty** | `"equation <label> is available only as an image (page-crop); it was cited, not transcribed, and it cannot be edited as text in the deck"` |
| **Gate effect** | E requires the quote to be verbatim — a transcribed formula that does not match the span is a `fail`, so citing beats retyping |

### 1.3 Encrypted / password-protected PDF

| | |
|---|---|
| **Detection** | the PDF engine raises (bad password / encryption) and the file's `reason` records it; `extractable: false`. A file whose text yields `< 400` characters over all pages is **not** classified `paper_pdf` |
| **Action** | Never guess the password and never invent content. Record the file as unreadable, use whatever other materials exist, and if the paper is the only source, the run is honestly limited: build what the other materials support, or produce no deck claim from that paper |
| **Uncertainty** | `"encrypted PDF <file> could not be read (<engine>); no text, figures or locators were extracted from it"` |
| **Gate effect** | with no `paper.json` text there are no resolvable spans ⇒ D/E cannot pass; `status` is `partial`/`failed`, and that is the correct outcome |

### 1.4 Too few template placeholders

| | |
|---|---|
| **Detection** | `deck.py layouts --template <file>` shows few/odd tokens — e.g. only `title`, or a body placeholder far too small; `deck_report.slides[].shapes` shows text placed outside placeholders, or `theme.overrides` grows |
| **Action** | Pick the closest layout by signature (`40-template.md` §2), narrow rather than delete a placeholder, place assets in the picture/table placeholder or free space. If the template truly cannot express the content, each exception goes into `theme.overrides` with a `why`, and a content page must **not** be forced onto a body-less layout such as `Title Slide` (CONTRACT §6 G) |
| **Uncertainty** | `"template <file> has no usable body placeholder for pages <n>; N recorded theme override(s): <why>"` |
| **Gate effect** | overrides > 3, or any unlisted override, or a content page on a body-less layout ⇒ G non-pass |

### 1.5 Missing fonts

| | |
|---|---|
| **Detection** | `render_report.fonts.missing` / `.fallback_used` non-empty, plus a matching `render_report.fallbacks` entry; `needs_cjk(model)` is true while no CJK face resolves |
| **Action** | substitute explicitly and record it. Never silently let the renderer pick a face, and never reflow the text to hide the substitution. On a host without the theme font, the preview will differ from PowerPoint — say so |
| **Uncertainty** | `"theme font(s) <names> unavailable; substituted with <faces> (render_report.fonts.fallback_used)"` |
| **Gate effect** | gate I requires **missing fonts listed**; an unlisted substitution is a defect |

### 1.6 Slide-count overflow

| | |
|---|---|
| **Detection** | page count > `constraints.slide_count_max`; or `outline.checks.pages` vs `pages_max`; or deck-core's `capacity_trim` note |
| **Action** | apply the §5 ordered policy: keep the template's own font size → stepwise reduction to the measured floor `max(0.6 × base, 14 pt)` with re-measurement → **split** into continuation pages (`claim` suffixed `(cont.)`) respecting the cap → only then trim. `overflow: true` may be recorded **only** after that policy was applied and re-measured |
| **Uncertainty** | `"capacity_trim: N bullet(s) were dropped to respect the placeholder capacity / slide_count_max; dropped text listed in work/deck_report.json (gate C must warn)"` |
| **Gate effect** | B: page count ≤ `slide_count_max`; C: density; G: `overflow` flags all false |

### 1.7 No template at all

| | |
|---|---|
| **Detection** | `constraints.template_rel` is `null` and no file was classified `template_pptx` |
| **Action** | build from the built-in layout module; set `theme_overridden=false`; do **not** treat it as success — there was no house style to comply with. (A `starting_deck` is used only when a template also exists) |
| **Uncertainty** | `"template_absent"` (the literal token the contract names) |
| **Gate effect** | G ⇒ **`warn`**, never a silent `pass`, and never `fail` on that ground alone |

### 1.8 Notes overlapping the page body

| | |
|---|---|
| **Detection** | `notes_report.json` per-page `overlap > 0.55` (metric in `50-notes.md` §2), or `notes` outside 40–800 chars, or empty notes on some slide |
| **Action** | rewrite the note to **add**: the transition, the emphasis, or the anticipated question and where its answer lives. `notes.py` repairs failing `notes` fields in `outline.json` in place (minimal + idempotent, backup `work/outline.before-notes.json`) — but a repaired note still has to be worth saying |
| **Uncertainty** | only if the material makes distinct phrasing genuinely impossible: `"page <n> notes overlap 0.56 with the page body; the exhibit's vocabulary is the only precise wording available"` |
| **Gate effect** | H `fail` while any page violates the thresholds |

### 1.9 Scanned / image-only PDF (no text layer)

| | |
|---|---|
| **Detection** | `.pdf` yields `< 400` extractable characters over all pages (so it is **not** `paper_pdf`), with images present; `source_inventory.json` records `extractable: false` and a reason |
| **Action** | do not OCR by guesswork and do not synthesise text from a figure. Record the limitation; use `page`-locator citations only for material you can actually read, and if nothing can be read, ship an honest partial rather than a fabricated deck |
| **Uncertainty** | `"scanned PDF <file> has no text layer (<N> extractable chars over <P> pages); no verbatim quotes are available, so gates D/E cannot be satisfied from it"` |
| **Gate effect** | D/E non-pass ⇒ `status` `partial`/`failed` |

## 2. Two defects we actually hit and fixed (worked examples)

### 2.1 Sibling-script shadowing — our `scripts/pptx.py` shadowed the `python-pptx` package

| | |
|---|---|
| **What happened** | This Skill ships `scripts/pptx.py`, and the dependency `python-pptx` is imported as `pptx`. Because `sys.path[0]` is the entry script's directory in script mode, a plain `import pptx` silently returned **our orchestrator**. `Presentation()` then raised `AttributeError`, and the organizer's template was **silently ignored** — the deck was rebuilt from scratch. `ingest.py` was the victim |
| **Detection signal** | the orchestrator itself looks fine; the smell is that no `template_pptx` was ever detected, `constraints.template_rel` stays `null`, `theme_overridden` is `false` for no good reason, and the deck's slide size equals the built-in default rather than the template's. Any `AttributeError` on `Presentation()` from a module that imports `pptx` is the direct symptom |
| **Action (now mandatory, CONTRACT §9 / r6)** | every module that needs the real package must use a **shadow-safe import**: drop the script directory from `sys.path` and re-import (or load by `importlib.util.spec_from_file_location`), then verify `hasattr(mod, "Presentation")` before use. Implemented as `validate.import_python_pptx()` and the `sys.path` filtering in `ingest.py` / `deck.py` |
| **Why it is a *silent* failure** | it degrades to "build from scratch", which gates can otherwise pass — the deck exists, opens, and looks plausible. It is exactly the failure the brief describes as 模板被覆盖 / 无法套用统一版式 |
| **Uncertainty if ever unavoidable** | `"python-pptx could not be resolved unambiguously (scripts/pptx.py shadows the package); template compliance unverifiable"` |

### 2.2 Template passed `by name only` — 10.000 in vs 13.333 in with a 100 % "compliant" check

| | |
|---|---|
| **What happened** | an earlier gate G compared the deck's layout **names** against the template's layout names. Because a template derived from the Office default shares those names with the built-in default, a deck built **from scratch** scored `pct = 1.000` (100 %) — while the deck's slide size was **10.000 in** and the template's was **13.333 in** (16:9). The compliance number was true and meaningless |
| **Detection signal** | `pct_template_layout = 1.000` together with `template_identity.slide_size_match = false`; gate G's evidence now prints `slide_size_match` alongside `pct`. The failure is that a *name* match cannot prove a *master* match |
| **Action (implemented in `validate.py:gate_G`)** | compare **measurable master identity**, not names: `deck_slide_size_emu` vs `template_slide_size_emu` (⇒ `slide_size_match`) and `deck_theme_fonts` vs `template_theme_fonts`. A size mismatch is reported as `template IGNORED: deck slide size <a> (<x> in) != template <b> (<y> in)` and makes gate G return **`fail`**; a theme-font mismatch is a `warn` |
| **Generalisable rule** | any "did we use the case's template?" check must be based on a property that a from-scratch build cannot accidentally satisfy |
| **Uncertainty** | not applicable — this is a hard `fail`, not a partial |

## 3. Reporting rule

Whatever the failure, `result.json` must carry: the `status` derived from the gates, the failing
gate ids in `audit.gates`, a named artefact for every `warn`/`fail`, and an `uncertainty` entry that
says what is unresolved and why. A partial result that names its limits is a valid outcome; a run
that hides a limitation to keep `status: "ok"` is not.
