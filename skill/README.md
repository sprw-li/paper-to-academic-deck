# paper-to-academic-deck — from a paper to an editable, evidence-mapped academic deck

`paper-to-academic-deck` turns one research paper (plus any `.pptx` master/layout template the
case supplies) into a slide deck that is **speakable page by page** and **traceable page by
page**: every page carries one claim, that claim carries real bullets in the template's own
placeholders, and every citation resolves to a figure, table, section or page of the source with
a verbatim quote behind it. The run ends with an editable `.pptx`, a rendered `deck.pdf`, one PNG
per slide, a page-level evidence map, and a `result.json` that fills whatever
`output_contract` the case declares.

* [`SKILL.md`](SKILL.md) — the Agent-facing procedure (load this to run the pipeline).
* `scripts/` — the pipeline (`pptx.py` orchestrator + `ingest/outline/deck/notes/render/validate`).
* [`references/`](references/) — the deep documentation (contract, mainline, page structure,
  evidence mapping, template, notes, render/export, failure modes, rubric mapping).
* `schemas/` — JSON Schemas for the case, outline and result shapes.
* `examples/` — a worked **synthetic** example (clearly not an official case).

## 1. The problem this Skill addresses

A paper is a continuous narrative; an academic talk is a discrete, page-level argument. The
common failure is not "no slides produced" but a deck that *looks* like slides and yet cannot
enter a real research workflow: paragraphs pasted in reading order with the mainline lost; figure
numbers drifting out of sync with the text, so page 3 cites a figure that does not exist;
schematic diagrams presented as measured data; numbers and units rewritten in transit; long
sentences overflowing narrow frames or auto-shrunk until unreadable; the template's
title/footer/palette overwritten so the unit's house style no longer applies; speaker notes that
merely repeat the slide; and a PDF that breaks apart when another machine substitutes fonts.

This Skill's answer is a **structural rewrite with a mechanical evidence contract**:

| Guarantee | How it is enforced |
|---|---|
| One claim per page, not paragraphs per page | page model (`role`/`claim`/`bullets`/`evidence`); gate C |
| Evidence is real, not decorative | every non-title page resolves ≥ 1 locator into `paper.json`; gate D |
| Numbers, units and quotes are not rewritten | tokens + units must be verbatim substrings of the cited span; gate E |
| No invented figures or fake schematics | cited labels must exist in the source; schematics are never data; gate F |
| The case's template is used, not bypassed | layouts picked from the template's own `slide_layouts` by placeholder signature; gate G |
| Notes help the speaker instead of echoing the slide | notes 40–800 chars, token overlap ≤ 0.55 with the page body; gate H |
| The export is inspectable | `deck.pdf` with `pdf_pages == slides`, one PNG per slide; gate I |
| The run can be replayed | `change_record` + byte-identical `outline.json` on a second run; gate J |

## 2. Requirements and dependencies

The pipeline is plain Python and **stdlib-first**. Third-party packages unlock PDF/DOCX/XLSX
extraction and raster/asset handling; every import is guarded (`ingest.py` resolves optional
modules through an `_opt()` helper), so a missing optional package degrades to a *named* fallback
rather than crashing.

Versions **probed on the development machine** (bundled Python **3.12.14**, Windows x86-64; via
`importlib.metadata.version`, 2026-11-23):

| Package | Probed | Used for |
|---|---|---|
| `python-pptx` | **1.0.2** | open the template, choose layouts, build/read back `deck.pptx` |
| `pypdf` | **7.1.1** | PDF text extraction (first engine) |
| `pdfplumber` | **0.11.11** | PDF text + table extraction, page crops |
| `pypdfium2` | **5.15.2** | rasterise a page region into a figure asset; previews |
| `Pillow` | **13.0.0** | image objects, PNG writing, size probes |
| `matplotlib` | **3.11.2** | building the synthetic example fixture |
| `lxml` | **6.1.3** | OOXML/XML surgery where the `python-pptx` API stops |
| `python-docx` | **1.2.0** | `.docx` materials |
| `numpy` | **2.3.5** | numeric handling |
| `pandas` | **3.0.1** | tabular materials |
| `openpyxl` | **3.1.5** | `.xlsx` materials |
| `fontTools` | **4.68.0** | font/glyph inspection for the render report |
| `pdfminer.six` | present | extra PDF engine behind `pdfplumber` |

### 2.1 Documented absences (all probed, 2026-11-23)

Probe: `Get-Command soffice, libreoffice, pandoc, typst` → not found; `import reportlab` /
`import fitz` → `ModuleNotFoundError`; `C:\Program Files\LibreOffice\program\soffice.exe` →
absent.

| Absent | Consequence |
|---|---|
| **LibreOffice / `soffice`** | `render.py` cannot convert the built `.pptx` through an Office engine, so it falls back to the **internal layout renderer** (`render.method = "internal-layout"`) and must set `faithful_pptx_render = false`. **The rendered `deck.pdf` and the per-slide PNGs are therefore a model render of the same layout data, not a byte-faithful PowerPoint/LibreOffice render.** They are honest, inspectable previews — page structure, text placement, bullets, images — but they are *not* proof of how PowerPoint will paginate, substitute fonts or wrap lines. `result.json.uncertainty` must say this explicitly, and it is said here. |
| `reportlab`, `PyMuPDF` (`fitz`), `PyPDF2` | not needed; the PDF extraction cascade and the render fallback are written without them. |
| `pandoc`, `typst` | no document-conversion shortcuts; every conversion here is done in Python. |

**No dependency may be assumed present on the evaluation host** beyond the declared resources
contract. If the host *does* have LibreOffice, `render.py` uses it and may then report a faithful
render; the run records which path was taken rather than assuming either way.

## 3. Install

There is **no build step, no packaging step, no network call and no credential**. Copy the whole
Skill directory (`SKILL.md`, `scripts/`, `references/`, `schemas/`, `examples/`) to the location
the runtime uses, e.g. `/skills/weekly-skill/`, then from any shell:

```
python scripts/pptx.py --help
```

To prepare a machine that lacks the optional wheels:

```
python -m pip install python-pptx pypdf pdfplumber pypdfium2 Pillow lxml python-docx openpyxl fontTools
```

On Windows use the `py`/`python` launcher instead of `python3`. No absolute path is baked into
any script: every path comes from CLI arguments or from the input/output directories
(`--input`, `--work` default `/app/work`, `--out` default `/app/output`).

## 4. Quickstart

The evaluator's case provides `/input/case.json`, `/input/task.md` and the materials. The whole
pipeline is one command:

```
python scripts/pptx.py run --input /input --work /app/work --out /app/output --dpi 200
```

`run` executes, in order:
`ingest → outline → notes → deck → render → result → validate → finalize → revalidate`
(`scripts/pptx.py` `STEPS`). The order matters: `notes` repairs the note fields gate H reads before
`deck` embeds them; `result` must exist before `validate` because gate A checks that
`result.json.status` agrees with the gate verdicts; and `finalize` then rewrites `result.json`, so
`revalidate` re-runs the gates on the finalised artefacts — **the last `validation_report.json` is
the authoritative one.** Each step runs in isolation, so a failing step degrades the run to
`partial` while preserving the artefacts already produced. `--only ingest,outline` runs a subset;
`--dpi` (default 200) sets the preview raster resolution.

Between `ingest` and `outline` there is exactly one thing an LLM authors:
**`work/content.json`** — the mainline plus one entry per page (claim, bullets, evidence locator +
verbatim quote, visual, notes). You do not have to copy it there by hand: **`ingest.py` stages a
`content.json` found in the case input into `work/content.json`** and reports it in
`staged_into_work`; an already-present `work/content.json` is authoritative and is never
overwritten. Everything else is deterministic. `content.json` is optional (CONTRACT §4.4): if
neither place has one, `outline.py` falls back to the deterministic autoplan and must disclose
`content_json_absent` — a floor, not the target, because the autoplan cannot make the scientific
judgements that earn the quality points.

`pptx.py` also offers `resolve` (rebuild `out/result.json` from the artefacts already on disk —
the cheapest honest partial deliverable) and `selftest`.

Per-step CLI (identical to what the orchestrator invokes, in run order):

```
python scripts/ingest.py run   --input /input --work /app/work --out /app/output --dpi 200
python scripts/outline.py build --work /app/work --out /app/output
python scripts/notes.py check  --work /app/work
python scripts/deck.py build   --work /app/work --out /app/output
python scripts/render.py run   --work /app/work --out /app/output --dpi 200
python scripts/pptx.py resolve --work /app/work --out /app/output      # the `result` step
python scripts/validate.py run --work /app/work --out /app/output
python scripts/validate.py run --work /app/work --out /app/output      # revalidate (authoritative)
```

**Exit codes** (`0` ok, `1` partial, `2` usage, `3` failed) are frozen in `work/CONTRACT.md` §8 and
implemented in `scripts/pptx.py`; per-step `--help` calls were observed to exit `0`.

**Acceptance is "no gate reports `fail`", not "exit `0`".** Every non-pass gate must be enumerated
and attributable, and `status` is `ok` only when nothing warns — otherwise `partial`. The warn that
the absent LibreOffice necessarily causes (gate I, `method="internal-layout"`,
`faithful_pptx_render=false`) is an **accepted, disclosed outcome**: a `partial` whose only reason is
that absence is not a failure. The bundled example documents exactly this case
(`examples/synthetic-001/expected/README.md`: 9 pass, 1 warn, 0 fail, `status: "partial"`).

## 5. Outputs

| Path | What it is |
|---|---|
| `out/deck.pptx` | the editable deck, built **from the case template** when one exists |
| `out/deck.pdf` | rendered preview (Office render when `soffice` exists, else `internal-layout`) |
| `out/preview/slide-NN.png` | one PNG per slide, at `--dpi` |
| `out/result.json` | the case result: `case_id`, `status`, every `output_contract` key, deliverables, sources, uncertainty, change record, audit |
| `out/evidence_map.json` | page → locator → resolved source object → quote, with verification verdicts |
| `out/change_record.json` | what the run did and why, one entry per run |
| `out/speaker-notes.md` | the notes, one section per page |
| `work/*.json` | the intermediates: `source_inventory`, `case`, `paper`, `constraints`, `content`, `outline`, `deck_report`, `render_report`, `validation_report` |

`result.json` always carries `case_id`, `status` (`ok` / `partial` / `failed`),
`deliverables`, `sources`, `uncertainty`, `change_record` and `audit` (gate statuses, per-step
exit codes, render method). `status` is derived from the gates: any `fail` → `failed`; any `warn`,
or **any non-empty `uncertainty`**, → `partial`; all pass with a clean uncertainty list → `ok`.

## 6. Template expectations

* If the case supplies a `.pptx`/`.potx` classified `template_pptx`, the deck is **built from
  that file** with `python-pptx` — never rebuilt from scratch.
* Layouts are chosen from the template's **own** `slide_layouts` by placeholder-shape signature
  (title + content > title-only > section > blank), never by a hardcoded layout index, so a
  re-themed or re-ordered template still works.
* The theme is preserved: the pipeline does not set `font.name`, sizes beyond the theme scale, or
  `fill.fore_color` unless a layout genuinely cannot express the content. Every such exception is
  recorded in the deck report's `theme.overrides` and downgrades gate G to `warn`.
* Bullets go only into placeholder frames. When a page exceeds the placeholder capacity it is
  **split into continuation pages** (`claim` suffixed `(cont.)`) while respecting
  `slide_count_max`; if the cap forbids the split, the page is trimmed and gate C warns with the
  dropped text listed.
* If there is **no** template, the deck is built from a built-in layout module, the deck report
  records `template_absent` in `uncertainty`, and gate G returns `warn` — never a silent `pass`.
* A case may also supply a `starting_deck` (a `.pptx` with more than one non-empty slide). It is
  classified as such and used only when a template also exists.

## 7. How the output contract is filled when key names are unknown

The official case interface is not published: `output_contract` is a **template dict of empty
values**, and we cannot know what the three fixed cases will call their outputs. The resolver
(`scripts/pptx.py` `resolve_contract`) therefore fills each key by **semantic family**, most
specific first — exact aliases, then substring families such as `case_id|id`, page/slide counts,
`notes|speaker|script`, `pdf`, `png|preview|thumb|image`, `pptx|deck|slide|presentation`,
`evidence|mapping|source_map|provenance|citation`, `outline|agenda|structure|plan`,
`uncertain|limitation|risk`, `change|revision|history|log`, `status|state`,
`summary|abstract|overview|answer`, `title`, `language|lang`, `template|font|version`,
`source|input|material|reference`, `audience`, `duration|minutes`, `audit|check|gate|valid`.

Rules that make this safe:

1. A key with no matching family gets an **honest structured run-summary** (case id, status,
   deliverables, audit) — never `null` and never a fabricated value — and its name is written into
   `result.json.output_contract_unmapped` with the reason.
2. A key whose family matched but whose artefact was never produced gets an explicit
   `unavailable: <field> was not produced` marker and is disclosed the same way.
3. An explicit non-empty value already present in the case's template is honoured verbatim.
4. Nothing is silently invented, and nothing is silently emptied.

`scripts/contract_matrix.py` is the adversarial test for this resolver: it drives ≥ 12 key-name
variants, including CJK keys, and asserts every declared key comes back non-empty with the
`case_id` from the case.

## 8. Worked example

`examples/synthetic-001/` is a **synthetic** case, labelled as such in its `case.json`,
`task.md`, README and in the generated PDF/template themselves. It is not an official case and
must never be cited as one of the three fixed cases.

Because the bundle must ship **UTF-8 text only** (platform rule: ≤ 50 text files, ≤ 500 KB each,
≤ 2 MB total, no symlinks; enforced locally by `_shared/tools/validate_skill_submission.py`, which
rejects any file that is not UTF-8 decodable), the two binary fixtures a real case needs — a
multi-page paper PDF and a `.pptx` template — are **generated deterministically** instead of being
stored:

```
python examples/synthetic-001/make_fixture.py --out <scratch>/input
cp examples/synthetic-001/input/{case.json,content.json,task.md} <scratch>/input/
python scripts/pptx.py run --input <scratch>/input --work <scratch>/w --out <scratch>/o --dpi 200
```

`make_fixture.py` writes `paper.pdf` (4 pages, 95,722 B, sha256 `E9C2C11039A75DEE…`) and
`template.pptx` (27,584 B) into the input directory; `ingest.py` then stages the shipped
`content.json` into `work/content.json` by itself (see §4). Both generated binaries are
byte-identical on repeat runs (fixed PDF `/CreationDate`, fixed OOXML core properties and fixed ZIP
epoch timestamps). Keep `<scratch>` **outside** the submission tree: the generated binaries must
not end up in the bundle. [`examples/README.md`](examples/README.md) and
[`examples/synthetic-001/expected/README.md`](examples/synthetic-001/expected/README.md) carry the
frozen artefacts, the observed gate table (9 pass / 1 warn / 0 fail, `status: "partial"`) and the
exact reproduction commands.

## 9. Scope and limitations

**In scope:** mainline extraction, page structure and density, figure/table/formula location and
citation, page-level evidence mapping with verbatim quotes, template fit, speaker notes, editable
`.pptx` + rendered preview, gates A–J, `result.json` with honest status.

**Out of scope:** writing/translating/polishing paper text; generating the paper's scientific
conclusions; drawing or beautifying figures; statistical analysis of raw data; deciding the
science.

**Limitations you should expect to see reported honestly:**

* **Preview fidelity** — without LibreOffice the previews come from the internal layout renderer
  (`faithful_pptx_render = false`); font substitution and PowerPoint's own line-breaking are not
  reproduced by a model render.
* **Figure extraction is best-effort** — an asset lifted from the PDF is `embedded`, a rasterised
  page region is `page-crop` (not the original vector), anything unavailable is `none`; a formula
  that exists only as an image cannot become editable text.
* **Scan-only or encrypted PDFs** — no extractable text means no verbatim quotes, so pages cannot
  satisfy gate E; report `partial` with the reason instead of papering over it.
* **Notes↔body overlap** is only a proxy for "the notes do not echo the slide"; it cannot judge
  whether a note is *good*.
* **No benchmark claim** — this bundle claims no score, no runtime and no comparison against a
  baseline agent.

## 10. Maintenance

* **Frozen interfaces.** The `output_contract` resolution rules, the CLI surface of `pptx.py`, the
  intermediate JSON shapes and the artefact file names are the contract (`work/CONTRACT.md`).
  Changing one means a contract revision and a documentation update in the same change.
* **Gate ids are frozen** (A–J). Adding a gate means adding a row to `SKILL.md`,
  `references/70-failure-modes.md` and `references/80-rubric-and-gain.md`, plus a negative test.
* **Negative-test first.** `python scripts/pptx.py selftest` runs injected-defect cases; a change
  that only makes the happy path pass is caught there.
* **Determinism is a regression target.** A second run must give a byte-identical
  `work/outline.json` and an identical gate summary, or the difference must be listed in
  `uncertainty`.
* **Documentation discipline used in this bundle:** every command documented here was invoked
  with `--help` (or run) before being written down; every version number was probed on this
  machine; numbers taken from `CONTRACT.md` or `task.md` rather than from a run are labelled as
  such. Keep that rule when editing.

## 11. Provenance and attribution

* **Original work.** Scripts, references, schemas and the example fixture were written for this
  submission; no third-party source code is vendored.
* **Third-party use is by import only** (the packages in §2), under their own licences — optional
  dependencies, not redistributed here.
* **The example is synthetic** (see §8), is labelled `SYNTHETIC EXAMPLE - NOT AN OFFICIAL CASE`
  inside the generated PDF and PPTX as well as in the text files, and must never be presented as
  an official case result. **No font is redistributed**: faces come from the host system or the
  rendering library, and missing fonts are listed in the render report rather than silently
  substituted.

## 12. Documentation map

* [`SKILL.md`](SKILL.md) — the Agent-facing procedure and the gate table.
* [`references/00-contract.md`](references/00-contract.md) — frozen shapes, names and limits;
  then `10-mainline` (mainline extraction), `20-page-structure` (claims/bullets/capacity),
  `30-evidence-mapping` (locators, fidelity), `40-template` (template/theme),
  `50-notes` (notes + overlap), `60-render-export` (render paths, dpi, fonts),
  `70-failure-modes` (class → detection → action → uncertainty),
  `80-rubric-and-gain` (scoring point → artefact → proving command).
* `schemas/` — case/output-contract, outline and result JSON Schemas.
* [`examples/README.md`](examples/README.md) — the synthetic worked example.
