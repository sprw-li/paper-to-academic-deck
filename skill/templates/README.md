# templates/ — reusable blanks for the page plan and the evidence map

Two human-facing templates. Neither is a finished answer; both are labelled with the synthetic
example that fills them in.

| File | Use it to | Machine-readable counterpart |
|---|---|---|
| `page-outline-template.md` | plan the deck page by page on paper: one row per page with claim, bullets, locator, quote, visual and notes, plus the five mainline slots and the frozen thresholds | `work/content.json` (CONTRACT §4.4) — JSON Schema in `schemas/outline.schema.json` |
| `evidence-map.csv` | review or hand over the page-level provenance in a spreadsheet: one row per (page, locator) with the resolved object, the quote and whether it was verbatim | `out/evidence_map.json`, written by `validate.py` |

**How the CSV was made.** Every value in `evidence-map.csv` was copied from the frozen run's
`out/evidence_map.json` for `examples/synthetic-001` — the same fixture as
`examples/synthetic-001/expected/`. It is therefore a *filled example of the template*, not invented
sample data: 8 pages, 9 locators, 0 dangling. The `page` column is the slide index; a page with two
citations appears twice (pages 4 and 5). Row 1 is a title page, which has no locator, so its
locator columns are empty.

**Using them on your own case.**

1. Fill the sheet in `page-outline-template.md` and check it against its own pre-flight list.
2. Transcribe it into `work/content.json` (or let `ingest.py` stage a `content.json` placed in the
   case input — an existing `work/content.json` is authoritative and is never overwritten).
3. Run the pipeline. `out/evidence_map.json` is produced by the `validate` step; compare it with
   what the sheet promised — any row where `quote_verbatim_in_span` is `false`, or where
   `reason_if_dangling` is non-empty, is a defect in the page, not in the tool.

Do not edit `out/evidence_map.json` by hand: gate D/E/F recompute it from `work/outline.json` and
`work/paper.json` on every run, so a hand-edited copy is discarded and only the discrepancy remains.
