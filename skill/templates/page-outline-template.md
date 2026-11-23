# Page-outline template (fill this in, then transcribe it to `work/content.json`)

> **Template, not an answer.** The single example row below is taken from the **synthetic** example
> (`examples/synthetic-001/`, `SYNTHETIC EXAMPLE - NOT AN OFFICIAL CASE`). Replace every row with
> your own case's content. This sheet is for a human or an agent to plan pages; the machine-readable
> artefact the pipeline consumes is `work/content.json` (CONTRACT §4.4), whose schema is also in
> `schemas/outline.schema.json`.

## Before you start (frozen thresholds — a row that breaks one is a defect, not a style choice)

| Rule | Threshold | Gate |
|---|---|---|
| claims per page | exactly 1 | C |
| `claim` length | ≤ 120 characters | C |
| bullets per content page | ≥ 1 and ≤ 6 | C |
| bullet length | ≤ 90 characters | C |
| notes per content page | 40–800 characters | H |
| notes ↔ page-body token overlap | ≤ 0.55 | H |
| locators per non-title page | ≥ 1, and it must resolve in `paper.json` | D |
| numbers and units | copied verbatim from the cited span; the same for every `quote` | E |
| cited figure/table labels | must exist in `paper.json` | F |
| pages | ≤ `constraints.slide_count_max` when the case states one | B |

Roles: `title`, `problem`, `method`, `evidence`, `conclusion`, `limitation`, `summary`.
Gate B requires at least one page each for `problem`, `method`, `evidence` and `conclusion`.

## The sheet

Fill one block per page. Keep the bullets in spoken order; keep the quote exactly as the source
writes it (copy-paste, do not retype).

| # | role | claim (≤120 chars) | bullets (≤6, each ≤90 chars, `>` marks level 1) | locator | kind | quote (verbatim) | visual asset | visual mode | notes (40–800 chars) |
|---|---|---|---|---|---|---|---|---|---|
| 1 | title | Visible-light photocatalysis with Ag-modified TiO2 | Problem, method, evidence and limitations from a four-page synthetic paper / Ten minutes, undergraduate chemistry seminar | — | — | — | none | figure | *SYNTHETIC row: frame the talk in one sentence and say the numbers come from a single probe molecule …* |
| 2 | | | | | | | | | |
| 3 | | | | | | | | | |
| 4 | | | | | | | | | |
| 5 | | | | | | | | | |
| 6 | | | | | | | | | |
| 7 | | | | | | | | | |
| 8 | | | | | | | | | |

`kind` ∈ `figure|table|section|page`. `visual mode` ∈ `figure|table|schematic`; `asset` is an id
such as `F1`/`T1` or `none`. A `schematic` must never carry a numeric claim (gate F).

## Mainline (all five slots; `problem`, `method` and `conclusion` must be non-empty)

| slot | content |
|---|---|
| problem | |
| method | |
| evidence | |
| conclusion | |
| limitations | |

## Pre-flight checklist

1. Every row's claim ≤ 120 characters and is one sentence.
2. Every content row has 1–6 bullets, each ≤ 90 characters.
3. Every content row's locator resolves — check `work/paper.json`, do not guess a label.
4. Every number and unit written in the claim or a bullet appears in that row's quote/span.
5. Every quote is a copy of the source text, not a paraphrase.
6. Roles cover `problem`, `method`, `evidence`, `conclusion`; page count ≤ the case's cap.
7. Notes written for every content page, 40–800 characters, and not a restatement of the bullets.
8. Then transcribe into `work/content.json` and run the pipeline (see `README.md` §4).
