# paper-to-academic-deck

A Skill for **Bohrium Playground challenge `ppt-c7b80f0d`** — *论文转学术 PPT* (turn a research paper into an
editable academic slide deck).

**The deliverable is under [`skill/`](skill/).** Start at [`skill/SKILL.md`](skill/SKILL.md).

## What it does

Academic slides are a *discrete, page-level* form of expression: one claim per page, each claim backed by a
specific figure, table, section or number in the paper, laid out inside the organizer's own template.
This Skill performs that structural rewrite rather than slicing paragraphs into slides:

```
ingest → outline → notes → deck → render → result → validate → finalize → revalidate
```

- **ingest** — discovers the case input by *content* (never by file name), extracts paper text, sections,
  figure/table captions and figure assets, and stages a case-supplied `content.json`.
- **outline** — turns the paper into a page-level plan: exactly one claim per page, ≤6 bullets, each page
  carrying locators that **resolve** into the paper.
- **notes** — speaker notes that add transitions and anticipated questions instead of restating the slide;
  measured notes↔body token overlap must stay ≤0.55.
- **deck** — builds an *editable* PPTX **on the case's own template**: layouts are chosen by placeholder
  signature (never a hardcoded index), the theme is preserved, and text is fitted by a measured autofit
  policy before anything is allowed to be called "overflow".
- **render** — exports PDF + one PNG per slide, using LibreOffice when present and an honest
  `internal-layout` fallback (with `faithful_pptx_render=false`) when it is not.
- **result / validate** — fills an **unknown** `output_contract` (the official interface example is not
  available to us) by semantic family and by the *shape* of each empty placeholder, then runs gates A–J.

## Why it is different from "paste the paper into PowerPoint"

Ten verifiable gates, each reporting a measured number: contract, main-line completeness, page density,
**locator resolution**, **verbatim number/unit fidelity**, no-fabrication, template compliance, note
separation, render integrity, and reproducibility. A number on a slide that cannot be found verbatim in the
paper span it cites is a **failure**, not a warning.

## Honest status

- 9 gates pass, 1 warn, 0 fail on the bundled synthetic example. The warn is gate I: **LibreOffice is not
  installed** in the authoring environment, so previews come from the internal layout renderer and
  `result.json` says so explicitly. On a host with LibreOffice the primary path is used and gate I passes.
- The official `interface-example` resource could not be retrieved (the API is unreachable from the
  authoring environment and the challenge page is a client-rendered SPA). The output-contract resolver was
  therefore built to be **contract-agnostic** and is tested against adversarial key names, including CJK.
- The bundled example is **SYNTHETIC** and labelled as such everywhere. It is not an official case.

## Verify it yourself

```bash
cd skill
python scripts/pptx.py run --input examples/synthetic-001/input --work /tmp/w --out /tmp/o --dpi 200
python scripts/selftest.py        # injected-defect negatives: each must be CAUGHT
python scripts/contract_matrix.py # adversarial output_contract key names
python scripts/gain_check.py      # controlled naive-baseline vs skill comparison
```

`scripts/selftest.py` is the real contract: it injects defects (fabricated number, dangling figure
reference, two claims on a page, missing evidence, notes copying the body, slide-count overflow, missing
contract key, schematic presented as data, a template that is ignored) and fails unless every one is caught.

## Layout

| path | what |
|---|---|
| `skill/SKILL.md` | the operational procedure an agent follows |
| `skill/scripts/` | the pipeline (`ingest`, `outline`, `evidence`, `deck`, `notes`, `render`, `validate`, `pptx`) |
| `skill/references/` | the rules behind each stage, with the exact thresholds |
| `skill/schemas/` | JSON Schemas for the case, outline and result artefacts |
| `skill/templates/` | human page-outline and evidence-map templates |
| `skill/examples/` | a synthetic end-to-end case and its frozen expected output |
