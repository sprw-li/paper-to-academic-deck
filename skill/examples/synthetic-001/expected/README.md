# `expected/` — frozen artefacts of the **SYNTHETIC** example

> **SYNTHETIC EXAMPLE - NOT AN OFFICIAL CASE.** These files are the output of *this* pipeline on the
> generated fixture in `../input/`. They are not an organizer result and must never be cited as one.

Text artefacts only — see §3 for why the `.pptx`/`.pdf`/PNG previews are **not** here.

| File | Bytes | What it is |
|---|---|---|
| `outline.json` | 15,308 | the resolved page plan (`work/outline.json`): role, claim, bullets, resolved evidence, capacity |
| `result.json` | 47,602 | the case result (`out/result.json`): `case_id`, `status`, all 18 `output_contract` keys, `output_contract_unmapped`, sources, uncertainty, change record, audit |
| `evidence_map.json` | 5,861 | the page-level evidence table (`out/evidence_map.json`): 8 pages, 9 locators, 0 dangling |

## 1. The exact command that produced them

```
$PY = <bundled python 3.12.14>
$scratch = <a scratch directory outside the submission tree>

python -B examples/synthetic-001/make_fixture.py --out $scratch/input
copy  examples/synthetic-001/input/case.json    $scratch/input/
copy  examples/synthetic-001/input/content.json $scratch/input/
copy  examples/synthetic-001/input/task.md      $scratch/input/
python -B scripts/pptx.py run --input $scratch/input --work $scratch/w --out $scratch/o --dpi 150
```

The shipped `input/content.json` was left **in the input directory**: `ingest.py` stages a
`content.json` found there into `work/content.json` (reported as `staged_into_work`), and an
already-present `work/content.json` is authoritative and never overwritten. No hand-copy is needed.

Step exits observed in that run: `ingest 1 → outline 1 → notes 0 → deck 0 → render 0 → result 0 →
validate 1 → finalize 0 → revalidate 1`; pipeline exit **1** (`partial`).

## 2. Observed gate table (verbatim from `work/validation_report.json`)

| id | name | status | evidence (abridged) |
|---|---|---|---|
| A | contract | pass | keys=18 filled=18 filled_or_declared=18 unmapped_declared=1 missing=0 case_id=True |
| B | mainline | pass | pages=8 roles(problem/method/evidence/conclusion)=1/1/3/1 mainline=3/3 cap=8 |
| C | density | pass | claim_empty=0 claim_over_120=0 bullets_over_6=0 bullet_over_90=0 no_bullets=0 multi_claim=0 |
| D | evidence | pass | locators=9 resolved=9 dangling=0 pages_without_evidence=0 **resolver=evidence.py** |
| E | fidelity | pass | numeric_tokens=33 number_violations=0 quote_violations=0 **resolver=evidence.py** |
| F | no-fabrication | pass | cited_labels=9 absent_labels=0 schematic_as_data=0 engine_violations=0 **resolver=evidence.py** |
| G | template | pass | slides=8 deck_opened=True used_template=8/8 pct=1.000 overrides=0 overflow=0 slide_size_match=True |
| H | notes | pass | content_pages=7 notes_empty=0 notes_short_40=0 notes_long_800=0 overlap_gt_0.55=0 max_overlap=0.3968 |
| I | render | **warn** | pdf_pages=8 vs slides=8; pngs 8/8; `method="internal-layout"`, `faithful_pptx_render=false` |
| J | reproducibility | pass | byte-identical `outline.json` + `source_inventory.json`, identical canonical archive content |

**Summary: 9 pass, 1 warn, 0 fail → `status: "partial"`.** Under the current acceptance semantics
that is a *passing* example: no gate reports `fail`, and the only non-pass gate is the disclosed
absence of LibreOffice. Gate I warns because `soffice` is not installed on this machine, so
`render.py` uses its internal-layout renderer and reports `faithful_pptx_render=false`. The preview
PDF and PNGs are therefore a **model render of the same layout data, not a PowerPoint/LibreOffice
render**; that sentence is also written into `result.json.uncertainty`. A `partial` that names this
one reason is not a failure.

Other observed values from the same run: `case_id: synthetic-001`; 8 pages / 8 slides / 8 PDF pages
(`pdf_pages == slides`, re-read with `pypdf`); 8 previews at 1500 × 1125 px (`--dpi 150`);
`extra_field` answered by the honest run-summary and listed in `output_contract_unmapped`;
`outline.checks = {mainline_complete: true, pages: 8, pages_max: 8, uncertainty: []}`.

## 3. Not shipped: `deck.pptx`, `deck.pdf`, `preview/*.png`

The submission may contain only UTF-8 **text** (≤ 50 files, ≤ 500 KB each, ≤ 2 MB total), and those
artefacts are binary. They stay in the scratch directory and are described instead — measured on the
same run:

| Artefact | Measured |
|---|---|
| `deck.pptx` | 8 slides, 66,125 B, sha256 `7a3e0c07628a8705…` |
| `deck.pdf` | 8 pages, 52,860 B, sha256 `403a7cb991fb59c0…` |
| `preview/slide-01.png … slide-08.png` | 8 files, 1500 × 1125 px each |

Re-run §1 to regenerate them.

## 4. Sanitisation (disclosed)

The three frozen JSON files are the run's own files with **one** change: the author machine's
scratch directory prefix, in every slash/escape form, is replaced by `<scratch>`, so the shipped
example does not embed a path that exists on only one computer. Each file was re-parsed as JSON after
the rewrite. Everything else is verbatim from the run, including `C:\Program Files\LibreOffice\…`,
which is `render.py`'s documented `soffice` **search list** rather than a user path.
