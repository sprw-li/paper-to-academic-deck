# SYNTHETIC EXAMPLE - NOT AN OFFICIAL CASE

> This task file belongs to `examples/synthetic-001/`, a case **invented for this Skill's own
> example**. It is not one of the organizer's three fixed cases, it carries no organizer grading,
> and no number in it is a measurement of anything. The paper it describes is generated
> deterministically by `../make_fixture.py` and is equally synthetic.

## What this case asks for

Turn `paper.pdf` (4 pages on the visible-light photocatalytic degradation of methylene blue over
Ag-modified TiO2) into a **6–8 page academic presentation** that can be given to an undergraduate
chemistry seminar in **10 minutes**, using `template.pptx` as supplied.

## Deliverables

| Deliverable | Requirement |
|---|---|
| Editable deck | built from `template.pptx`, one claim per page, speakable page order |
| Rendered preview | `deck.pdf` plus one PNG per slide |
| Page-level evidence map | every page pointing at a figure, table, section or page of `paper.pdf` |
| Speaker notes | 40–800 characters per content page, adding to the slide rather than repeating it |
| Structured result | `result.json` carrying `case_id`, `status`, all `output_contract` keys, sources and uncertainty |

## Constraints

1. **One claim per page**, ≤ 120 characters. At least one bullet per content page, **≤ 6 bullets**,
   **≤ 90 characters** per bullet.
2. **Every page cites a real locator** into the paper. A citation that does not resolve is a defect.
3. **Numbers and units must be copied exactly as the paper writes them** (for example
   `92.4 %`, `0.0432 min-1`, `2.0 wt%`). Do not round, convert or retranslate a unit.
4. **Never present a schematic as measured data.**
5. Fitting must respect the template's placeholders and the 8-slide cap.
6. Use the paper's own argument: problem → method → evidence → conclusion → limitations. Do not
   paste paragraphs in reading order.

## What is deliberately *not* provided

* No pre-extracted text layer: read `paper.pdf` itself.
* No answer key, and no expected page list — this example exists to demonstrate the interface and
  the pipeline, not to grade anything.
* Only **one** `.pptx` is supplied (the template). No starting deck is provided, so the
  template-selection rule applies in its simple form.

## How to run this case

```bash
python ../make_fixture.py --out <scratch>/input     # writes paper.pdf + template.pptx
cp case.json task.md <scratch>/input/
mkdir -p <scratch>/work
cp content.json <scratch>/work/content.json         # content.json belongs in the WORK dir
python ../../scripts/pptx.py run --input <scratch>/input --work <scratch>/work --out <scratch>/out --dpi 200
```

`content.json` is a **work** artefact, not a case input (`outline.py` reads `work/content.json`).
Copying it next to `case.json` instead has no effect: the pipeline silently falls back to the
autoplan and the run has to disclose `content_json_absent`. The two generated binaries must also
stay **outside** the submission tree, which ships UTF-8 text only (see `../README.md`).
