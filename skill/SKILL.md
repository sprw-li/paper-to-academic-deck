---
name: paper-to-academic-deck
description: Turn a research paper (PDF, DOCX, LaTeX, Markdown or TXT) plus any supplied .pptx master/layout template into an editable academic slide deck with a page-level outline, verbatim evidence locators for every page, speaker notes that do not repeat the slide text, and real rendered PDF/PNG previews. Use when the user asks to make a presentation / slides / 汇报 PPT / 学术 PPT / conference talk from a paper, to "论文转 PPT", to adapt a paper into a fixed template, or wants a talk deck whose every claim traces back to a figure, table, section or page of the source; also use when a case supplies /input/case.json with an output_contract and a template file. Do NOT use to polish or translate the paper text, to write the paper, to draw new scientific figures, or to analyse raw data.
---

# paper-to-academic-deck — paper to an editable, evidence-mapped academic deck

Turn one paper (or equivalent research material) into a deck that is **speakable page by page**
and **traceable page by page**, laid out inside the template that the case supplies, exported as
both an editable `.pptx` and a rendered PDF/PNG preview.

The conversion is a **structural rewrite**, not paragraph slicing: one page = one claim, and the
claim carries a locator into the source.

## 1. Purpose and scope

| In scope | Out of scope |
|---|---|
|提取主线 (problem → method → evidence → conclusion → limitations) and order the pages | Writing, translating or polishing the paper text |
| Page-level claims, bullet layering, density control | Generating the paper's scientific conclusions |
| Figure/table/formula **location and citation** with verbatim quotes | Redrawing or beautifying scientific figures |
| Fitting content into the supplied template's placeholders and theme | Statistical analysis of raw data |
| Speaker notes derived from, but not equal to, the page body | Deciding the science of the paper |
| Editable `.pptx` + rendered `deck.pdf` + one PNG per slide | Inventing missing data, numbers, units or figure labels |

## 2. When to trigger

Load this Skill when **any** of these hold:

1. The user hands over a paper (`/input/case.json`, `task.md`, a PDF/DOCX/TeX/MD file) and asks
   for slides, a talk, 汇报材料, 学术 PPT, or 论文转 PPT.
2. A case provides a `.pptx`/`.potx` master or layout template and asks for content that fits it.
3. The deliverable must keep **evidence mapping**: each page citing a real figure, table, section
   or page of the source.
4. A rendered preview is required next to the editable source ("editable output should also have a
   real rendered PDF/PNG").

Do **not** load it for paper writing/polishing, figure drawing, or data analysis; adjacent skills
own those. Inputs produced by adjacent skills (a summary, a figure, a cleaned draft) are usable
source material for this Skill, but this Skill only owns *how paper content becomes a speakable,
checkable, editable deck*.

## 3. Inputs and discovery

The evaluator provides, per case:

| Path | What it is |
|---|---|
| `/input/case.json` | `case_id`, `output_contract` (a **template dict of empty values** — the JSON keys this run must return), explicit relative paths, free-text constraint hints |
| `/input/task.md` | what this case asks for (audience, duration, slide cap, language, template, …) |
| `/input/**` (materials) | the real evidence: paper PDF, DOCX/TeX/MD/TXT, `.csv/.tsv/.xlsx/.json`, images, `.pptx` template |

**Never infer content from a file name or a domain label.** Read the real bytes.

Input root resolution order: explicit `--input` → `$CASE_INPUT` → `/input` → `input/` under cwd.
Files are classified by content, not by extension label: `paper_pdf` (a `.pdf` with ≥ 400
extractable chars over all pages), `paper_other`, `template_pptx`, `starting_deck` (a `.pptx` with
more than one non-empty slide — used only when a template also exists), `data`, `image`,
`unknown` (recorded, never silently dropped). `case.json` is copied verbatim to
`work/case.json`. Missing values become `null` **and are listed in `constraints.unknowns`** —
never guessed.

## 4. Command sequence

One-shot (what the evaluator's Harness will effectively do):

```
python scripts/pptx.py run --input /input --work /app/work --out /app/output --dpi 200
```

`--only ingest,outline` (comma-separated subset) reruns part of the chain; `--dpi` drives the
preview raster (default 200). `pptx.py run` returns **0 ok / 1 partial / 2 usage / 3 failed**, and
isolates every step, so one broken step degrades the run to `partial` instead of destroying
artefacts that already exist.

Per-step CLIs — these are exactly the commands the orchestrator issues, in the order it runs them
(`scripts/pptx.py` `STEPS` / `STEP_CMD`):

| # | Step | Command | Writes |
|---|---|---|---|
| 1 | ingest | `python scripts/ingest.py run --input /input --work /app/work --out /app/output --dpi 200` | `work/source_inventory.json`, `work/case.json`, `work/paper.json`, `work/constraints.json`, `work/ingest_notes.json`, figure assets; **stages an input `content.json` to `work/content.json`** and reports it in `staged_into_work` |
| 2 | outline | `python scripts/outline.py build --work /app/work --out /app/output` | `work/outline.json` |
| 3 | notes | `python scripts/notes.py check --work /app/work` | `work/notes_report.json` (notes live in `outline.json`, and failing ones are repaired there) |
| 4 | deck | `python scripts/deck.py build --work /app/work --out /app/output --template <abs> [--starting-deck <abs>]` — **the orchestrator always appends the resolved template path**; if you invoke `deck.py` by hand, pass `--template` yourself or the case's template may not be found | `out/deck.pptx`, `work/deck_report.json` |
| 5 | render | `python scripts/render.py run --work /app/work --out /app/output --dpi 200` | `out/deck.pdf`, `out/preview/slide-NN.png`, `work/render_report.json` |
| 6 | result | (orchestrator) `python scripts/pptx.py resolve --work /app/work --out /app/output` | `out/result.json`, `out/change_record.json`, `out/speaker-notes.md` |
| 7 | validate | `python scripts/validate.py run --work /app/work --out /app/output` | `work/validation_report.json`, `out/evidence_map.json` |
| 8 | finalize | (orchestrator; same work as 6) | rewrites `out/result.json` from the fresh gate verdicts, so `status`/`audit` are truthful |
| 9 | revalidate | `python scripts/validate.py run --work /app/work --out /app/output` | **the authoritative `work/validation_report.json`** |

The order is not cosmetic. `notes` must run after `outline` (it repairs the note fields gate H
reads) and before `deck` (which embeds them). `result` must run before `validate`, because gate A
checks that `result.json.status` agrees with the gate verdicts. `finalize` then rewrites
`result.json` — which is exactly what gate A inspects — so the first `validate` report is already
stale and `revalidate` re-runs the gates on the finalised artefacts. **Report the last**
`validation_report.json`, never the first.

**Acceptance is "no gate fails", not "exit 0".** A run passes when no gate reports `fail`; every
non-pass gate must be enumerated and attributable. `status` is `ok` when nothing warns, otherwise
`partial`. The single warn caused by LibreOffice being absent (gate I,
`method="internal-layout"`, `faithful_pptx_render=false`) is an **accepted, disclosed outcome** — a
`partial` result whose only reason is that absence must not be read as a failure.

`ingest.py run` also accepts `--no-assets` (skip figure/table asset extraction);
`validate.py run` accepts `--no-write` and `--reset-baseline`. Run `--help` before inventing a
flag.

### 4.1 The one file you author

`work/content.json` is the **only LLM-authored artefact**. Everything else is produced
deterministically by the scripts. Your job is the science and the narrative; the scripts do
measurement, layout, export and checking. Hand-edit nothing else — in particular never edit
`deck.pptx`, `deck.pdf` or the preview PNGs; fix `content.json` and re-run.

**Where it goes.** `outline.py` reads **`work/content.json`**. You do not have to copy it by hand:
`ingest.py` **stages a `content.json` found in the case input into `work/content.json`** and reports
that in its `staged_into_work` field. A `work/content.json` that is already present is
**authoritative and is never overwritten**, so you can also write it directly. `content.json` is
**optional** (CONTRACT §4.4): with no `content.json` in either place the pipeline falls back to the
deterministic autoplan and must disclose `content_json_absent`. The autoplan cannot make the
scientific judgements below, so authoring this file is the primary path, not an optimisation.

```json
{ "deck_title": "...", "subtitle": "...", "audience": "...",
  "mainline": {"problem": "...", "method": "...", "evidence": ["..."],
               "conclusion": "...", "limitations": ["..."]},
  "pages": [{"role": "title|problem|method|evidence|conclusion|limitation|summary",
             "claim": "ONE sentence <= 120 chars",
             "bullets": [{"text": "...", "level": 0}],
             "evidence": [{"locator": "Figure 2", "kind": "figure|table|section|page",
                           "quote": "verbatim substring of the source span"}],
             "visual": {"asset": "F2|T1|none", "mode": "figure|table|schematic"},
             "notes": "40-800 chars"}]}
```

Hard rules for that file: exactly one `claim` per page; a page never cites a label that does not
exist in `work/paper.json`; `quote` must be a verbatim substring of the span it cites; a
`schematic` visual is never presented as data.

## 5. Intermediate artefacts (names only)

| Path | Role |
|---|---|
| `work/source_inventory.json` | every input file: rel/abs path, bytes, sha256, class, page count, extractability, reason |
| `work/paper.json` | normalised source: `text` (+ offset base), `pages[]`, sections, paragraphs, figures, tables, equations |
| `work/constraints.json` | case_id, audience, duration, slide caps, language, template_rel, output_contract, unknowns |
| `work/content.json` | **the only LLM-authored file** — mainline + page claims/bullets/evidence/notes |
| `work/outline.json` | `content.json` ⊕ `paper.json` ⊕ template capacities: resolved evidence, layout, capacity, uncertainty |
| `work/deck_report.json` | per-slide layout, placeholders used, shapes, overflow flags, theme and overrides |
| `work/render_report.json` | render method, pdf pages, PNG list/dpi, fonts embedded/missing, fallbacks |
| `work/validation_report.json` | gates A–J with status + measured evidence numbers |
| `out/result.json` | the case result: `case_id`, `status`, every `output_contract` key, deliverables, sources, uncertainty, change record, audit |

## 6. Gates A–J (frozen; `scripts/validate.py`)

Status mapping: **any `fail` → `status:"failed"`; any `warn` → `partial`; all `pass` → `ok`.**
A gate may never report `pass` without a measured number in its `evidence`; `warn`/`fail` must
name the artefact.

| id | name | pass condition |
|---|---|---|
| A | contract | `result.json` exists, parses, has `case_id`; every `output_contract` key filled or listed in `output_contract_unmapped`; `status` ∈ {ok,partial,failed} |
| B | mainline | `mainline` has problem/method/conclusion non-empty; ≥1 page for each of problem/method/evidence/conclusion roles; page count ≤ `slide_count_max` when known |
| C | density | every page exactly 1 claim ≤ 120 chars; bullets ≤ 6; bullet ≤ 90 chars; ≥ 1 bullet per content page |
| D | evidence | every non-title page cites ≥ 1 locator that **resolves** in `paper.json`; zero dangling refs |
| E | fidelity | every numeric token **and** its unit appearing on a page is a verbatim substring of the cited quote/span; `quote` is verbatim in the resolved span |
| F | no-fabrication | every cited figure/table label exists in `paper.json`; no `schematic` visual presented as data; no page cites a label absent from the paper |
| G | template | deck opens in `python-pptx`; ≥90 % of slides use a template layout; theme overrides ≤ 3 and all listed; overflow flags all false |
| H | notes | every content page has notes 40–800 chars; notes↔page-body token overlap ≤ 0.55; notes not empty on any slide |
| I | render | `deck.pdf` exists and `pdf_pages == slides`; one PNG per slide; `render.method` truthful; missing fonts listed |
| J | reproducibility | `change_record` non-empty; second run gives byte-identical `outline.json` **and identical `source_inventory.json`**, an identical gate summary, and an identical `.pptx` by canonical content (member names + per-part sha256, timestamps stripped — ZIP raw bytes always differ) |
| K | **delivered deck** | Run by `pptx.py::audit_delivered_deck` on the **`.pptx` the user receives**, not on the plan: every page's claim and every bullet must be present in its slide's real text, every planned note in that slide's notes part, and `check_fidelity` is re-run on the **delivered slide text** so a visible-but-untraceable number fails. Added because gates A–J evaluate `outline.json` and read only `slide_layout.name` from the deck, so a deck with empty slides or a mutated number still scored 9 pass / 0 fail. A gate K `fail` forces `status: failed`. Reported under `result.json.audit.gate_K_delivered_deck`. |

Note that the orchestrator also sets `status` to `partial` whenever `result.json.uncertainty` is
non-empty (`scripts/pptx.py` `gather`), so an honest disclosure costs the `ok` label on purpose —
make uncertainty entries real, not decorative.

## 7. Unknown `output_contract` keys

The official case interface is not published: `output_contract` is a template of empty values
whose key names we cannot know. `scripts/pptx.py resolve_contract` therefore fills each key by
**semantic family**, most specific first — e.g. `case_id|id`; slide/page counts; `notes|speaker|
script`; `pdf`; `png|preview|thumb|image`; `pptx|deck|slide|presentation`; `evidence|mapping|
source_map|provenance|citation`; `outline|agenda|structure|plan`; `uncertain|limitation|risk`;
`change|revision|history|log`; `status|state`; `summary|abstract|overview|answer`; `title`;
`language|lang`; `template|font|version`; `source|input|material|reference`; `audience`;
`duration|minutes`; `audit|check|gate|valid`.

Anything unmatched receives an **honest structured run-summary** (never `null`, never a
fabricated value) and its key is written into `result.json.output_contract_unmapped` with the
reason. A key whose family matched but whose artefact was never produced is filled with an
explicit `unavailable: …` marker and disclosed too. Never hand-edit those fields.

## 8. Failure handling

| Situation | What to do |
|---|---|
| Any gate `fail` | `status` becomes `failed`. Read `work/validation_report.json` → the failing gate's `evidence`/`details`, fix the **cause** in `content.json` (or the input), re-run from `outline`; never patch the export. |
| Any gate `warn` | `status` becomes `partial`. Record the warning in `uncertainty`; a warn normally means the case itself constrained us (e.g. no template supplied, cap forbids a split). |
| A step fails | The orchestrator keeps going and reports that step's exit in `run.steps`; the run stays `partial`. Repair and re-run that step with `--only` or the per-step CLI. |
| No template in the case | Build from the built-in layout module, keep `theme_overridden=false`, add `template_absent` to `uncertainty`; gate G is then `warn`, never a silent `pass`. |
| No LibreOffice/`soffice` on the host | `render.py` falls back to the internal layout renderer; `render.method` must say so and `faithful_pptx_render` must be **false**. That is a model render, not a PowerPoint render — the previews are honest previews, not proof of PowerPoint fidelity. |
| Budget nearly exhausted | Ship the honest partial: run `pptx.py resolve` so `result.json` exists and names its limits in `uncertainty`. A partial result that names its limits is a valid outcome; a silent fabrication is not. |

**Do not fabricate (hard rule).** Every number, unit, figure/table label and condition that
reaches a page must exist in the source and survive gate E verbatim. If the source does not
contain a value you want, omit it or state the gap in `uncertainty` — never "repair" a value to
match a quote, and never invent a quote, a label, an n, a unit or a p-value. Missing, ambiguous
or contradictory material belongs in `uncertainty` with `status:"partial"`.

## 9. Self-check

```
python scripts/pptx.py selftest              # delegates to scripts/selftest.py
python scripts/contract_matrix.py            # adversarial output_contract key names
python scripts/validate.py run --work /app/work --out /app/output
```

`selftest.py` runs injected-defect negative tests and must exit 0; `contract_matrix.py` exercises
the §7 resolver on unknown (including CJK) key names. Then confirm `out/result.json`:
`case_id` present, `status` consistent with the gate summary, every `output_contract` key present,
`deliverables` pointing at files that exist, `uncertainty` and `change_record` non-empty.

## 10. Reference files

| File | Read it for |
|---|---|
| [`references/00-contract.md`](references/00-contract.md) | the frozen shapes and limits, in one place |
| [`references/10-mainline.md`](references/10-mainline.md) | extracting problem/method/evidence/conclusion/limitations |
| [`references/20-page-structure.md`](references/20-page-structure.md) | claim/bullet/capacity rules and page splitting |
| [`references/30-evidence-mapping.md`](references/30-evidence-mapping.md) | locator grammar, resolution, verbatim fidelity |
| [`references/40-template.md`](references/40-template.md) | choosing layouts, theme preservation, overrides |
| [`references/50-notes.md`](references/50-notes.md) | writing notes that survive gate H |
| [`references/60-render-export.md`](references/60-render-export.md) | soffice vs internal-layout, dpi, fonts, previews |
| [`references/70-failure-modes.md`](references/70-failure-modes.md) | each failure class: detection → action → uncertainty |
| [`references/80-rubric-and-gain.md`](references/80-rubric-and-gain.md) | scoring point → artefact → proving command |
| [`README.md`](README.md) | dependencies, install, quickstart, scope, maintenance |
| [`examples/README.md`](examples/README.md) | the **synthetic** worked example and its frozen artefacts |
