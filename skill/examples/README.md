# examples/ — a worked **SYNTHETIC** example (not an official case)

> **`synthetic-001` is invented for this Skill's own example.** It is not one of the organizer's
> three fixed cases, and nothing here is an organizer measurement. The paper is a generated
> fixture, the template is a generated fixture, and the frozen outputs under `expected/` are the
> output of *this* pipeline on *that* fixture. Treat every number below as "what this example does",
> never as a benchmark.

## 1. Why the inputs are generated instead of shipped

The platform limit is **≤ 50 UTF-8 text files, ≤ 500 KB each, ≤ 2 MB total, no symlinks**, and
`_shared/tools/validate_skill_submission.py` rejects any file that is not UTF-8 decodable. A real
case needs a real paper PDF and a real `.pptx` template — both **binary**. So the example ships:

| Shipped (text) | Generated at run time (binary) |
|---|---|
| `synthetic-001/make_fixture.py` | `synthetic-001/input/paper.pdf` — 4-page paper, 95,722 B |
| `synthetic-001/input/case.json` | `synthetic-001/input/template.pptx` — 11-layout template, 27,584 B |
| `synthetic-001/input/task.md` | |
| `synthetic-001/input/content.json` | (the authored page plan, see §3) |
| `synthetic-001/expected/**` | frozen run artefacts (text only, see §5) |

Generate the two binaries into a **scratch directory outside the submission tree**:

```
python examples/synthetic-001/make_fixture.py --out <scratch>/input
```

`paper.pdf` and `template.pptx` are byte-identical on repeat runs: the PDF pins `/CreationDate`, and
the generator rewrites the `.pptx` ZIP with fixed epoch timestamps (python-pptx otherwise stamps the
current wall-clock time into every ZIP local header, which makes the archive bytes differ between
runs — see CONTRACT §6 J). Both facts were observed on this machine on 2026-11-23 by running the
generator three times and comparing SHA-256 per file.

## 2. The synthetic case

`input/case.json` is labelled `SYNTHETIC` and declares `case_id: "synthetic-001"`. Its
`output_contract` is a template dict of **empty values with mixed shapes** — `""`, `[]`, `{}` and
`0` — on purpose: it exercises the shape-aware side of the contract-agnostic resolver (CONTRACT §7),
not just the string case. It contains one key (`extra_field`) that matches no semantic family, so
the honest **unmapped** path is demonstrated too: that key comes back as a structured run-summary and
is disclosed in `result.json.output_contract_unmapped`.

`input/task.md` states the case's own constraints (audience, 10 minutes, 6–8 slides, one claim per
page, ≤ 6 bullets, ≤ 90 characters per bullet, numbers copied verbatim, no schematic-as-data).

## 3. `input/content.json` — the authored page plan (primary path)

`content.json` is **optional** (CONTRACT §4.4): without it the pipeline falls back to the
deterministic autoplan and discloses `content_json_absent`. This example ships an **authored**
`content.json` because that is the primary path, and because the autoplan cannot make the scientific
judgements that carry the rubric points. The file is hand-authored against the regularities listed in
`references/10-mainline.md` and `references/20-page-structure.md`:

* the mainline covers problem / method / evidence / conclusion / limitations;
* every content page has exactly one claim ≤ 120 characters, ≥ 1 bullet, ≤ 6 bullets, each ≤ 90
  characters;
* every page cites a locator that exists in the paper (Figure 1, Table 1, Eq. 1, or a section);
* every number on a page is copied from the paper character for character.

## 4. Run the whole thing

**Where `content.json` goes matters.** `outline.py` reads **`work/content.json`** (CONTRACT §4.4:
it is a work artefact, not a case input), so copying it into the *input* directory has no effect —
the pipeline will silently fall back to the autoplan instead. The shipped
`input/content.json` exists so the example is self-contained; copy it into the **work** directory:

```
$scratch = <a directory outside work/submission>
python examples/synthetic-001/make_fixture.py --out $scratch/input
cp examples/synthetic-001/input/case.json  $scratch/input/
cp examples/synthetic-001/input/task.md    $scratch/input/
mkdir -p $scratch/work
cp examples/synthetic-001/input/content.json $scratch/work/content.json      # <-- the work dir
python scripts/pptx.py run --input $scratch/input --work $scratch/work --out $scratch/out --dpi 150
```

`--dpi 150` is the value the frozen artefacts in §5 were produced with; using another DPI is
allowed but the preview pixel dimensions will differ from the table below. The commands are a
POSIX shell sketch — on PowerShell use `New-Item -ItemType Directory` and `Copy-Item`, and note
that `make_fixture.py` needs **matplotlib** (see §7).

**The pipeline exits `1`, not `0`, and that is the documented pass.** Acceptance is "no gate
reports `fail`" (CONTRACT r7): exit `1` means `status: partial` with every non-pass gate named,
and on this host the only one is gate I, because LibreOffice is absent. Do **not** wrap these
commands in `set -e` or a stop-on-error harness — `ingest`, `outline`, `validate` and `revalidate`
each legitimately return `1` while producing correct output.

`run` walks `ingest → outline → notes → deck → render → result → validate → result → revalidate`
and returns the pipeline status. The final `validate`/`revalidate` pair is authoritative, because
the `finalize` (`result`) step in between rewrites the `result.json` that gate A inspects. To check
the gates on their own afterwards:

```
python scripts/validate.py run --work $scratch/work --out $scratch/out
```

If you want to run the pipeline *without* any authored plan — and see the fallback path — simply
omit the `work/content.json` copy. The autoplan then derives pages from `paper.json` and the run
must disclose `content_json_absent`.

## 5. `expected/` — frozen artefacts

`expected/` holds what the frozen pipeline actually produced for this fixture, so a reader can see a
complete, honest end-to-end result without re-running anything:

| File | Bytes | What it is |
|---|---|---|
| `expected/outline.json` | 15,308 | the resolved page plan: per-page role, claim, bullets, resolved evidence, capacity |
| `expected/result.json` | 47,673 | the case result: `case_id`, `status`, all 18 `output_contract` keys, `output_contract_unmapped` |
| `expected/evidence_map.json` | 5,861 | the page-level evidence table: 8 pages, 9 locators, 0 dangling |
| `expected/README.md` | — | the exact command, the verbatim gate table and the render disclosure |
| `expected/deck.pptx` | *(not shipped)* | 8 slides, 66,125 B, sha256 `7a3e0c07628a8705…` |
| `expected/deck.pdf` | *(not shipped)* | 8 pages, 52,860 B, sha256 `403a7cb991fb59c0…` |

Measured on the frozen run (2026-11-23, bundled Python 3.12.14, `--dpi 150`):

| Measurement | Value |
|---|---|
| gate summary | **9 pass, 1 warn, 0 fail** |
| warning | gate **I**, `method="internal-layout"`, `faithful_pptx_render=false` — caused by the documented absence of LibreOffice, not by a defect |
| `result.status` | **`partial`** (the only non-pass gate is that disclosed warn) |
| `case_id` | `synthetic-001` |
| `output_contract` | 18 keys declared, 18 filled/declared, 1 disclosed as unmapped (`extra_field`) |
| pages / slides / PDF pages | 8 / 8 / 8 (`pdf_pages == slides`, re-read from the PDF with `pypdf`) |
| previews | 8 × `slide-NN.png` at **1500 × 1125 px** (`--dpi 150`; `render.py`'s own default is 144) |
| evidence | gate D: 9 locators, 9 resolved, 0 dangling; gate E: 33 numeric tokens, 0 violations, 0 quote violations; D/E/F all report `resolver=evidence.py` |
| notes | gate H: 7 content pages, `max_overlap = 0.3968` (limit 0.55) |
| template | gate G: 8/8 slides on the case's own layouts, `pct=1.000`, `theme_overrides=0`, `slide_size_match=true` |
| step exits | `ingest 1 → outline 1 → notes 0 → deck 0 → render 0 → result 0 → validate 1 → finalize 0 → revalidate 1`, pipeline exit **1** |

**Acceptance semantics:** a run passes when **no gate reports `fail`**, with every non-pass gate
enumerated and attributable; `status` is `ok` when nothing warns, otherwise `partial`. So this is a
*passing* example: the single non-pass gate is the disclosed absence of LibreOffice, and a `partial`
that names that one reason is not a failure — it is the honest outcome on a host without an Office
renderer.

### 5.1 Sanitisation of the frozen JSON (disclosed)

All three frozen JSON files are the run's own files with **one** change: the author machine's scratch
directory prefix, in every slash/escape form, is replaced by `<scratch>`, so the shipped example does
not embed a path that exists only on one computer. Each file was re-parsed as JSON after the rewrite.
Everything else — including `C:\Program Files\LibreOffice\…`, which is `render.py`'s documented
soffice **search list**, not a user path — is verbatim from the run.

### 5.2 Why `deck.pptx` / `deck.pdf` are described and not stored

Every file in the submission must be UTF-8 text, and both artefacts are binary archives/PDFs.
Storing them would fail `validate_skill_submission.py` and break the 2 MB budget. Their identity is
therefore recorded as measured properties and SHA-256 (§5) and they are regenerated by §4 in a
scratch directory. This mirrors the sibling submission's approach and keeps the bundle honest:
nothing here claims to ship a binary it does not.

## 6. Scope of this example

* It demonstrates the **interface** (`case.json` + `task.md` + materials → `result.json` + deck +
  preview) and the **gate behaviour**; it does not stand in for the organizer's cases.
* It is English-only and single-figure; it does not exercise CJK layout, multi-deck comparison or
  any of the nine failure conditions in `references/70-failure-modes.md` beyond what the fixture
  naturally contains.
* Anything you change in `make_fixture.py` changes the fixture, so re-freeze `expected/` after such a
  change — never edit `expected/` by hand.
