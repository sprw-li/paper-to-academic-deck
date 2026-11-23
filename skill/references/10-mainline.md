# 10 — Mainline extraction and the page roles

The mainline is the paper's own argument, not its table of contents. Getting it wrong is the
failure the brief names first: "把论文摘要和正文段落按顺序贴进页面，主线丢失". This file gives the
rules that gate B mechanically enforces, plus the judgement rules that no gate can enforce.

## 1. The five slots

`content.json.mainline` has exactly five slots. Gate B requires `problem`, `method` and
`conclusion` to be **non-empty strings**; `evidence` and `limitations` are lists.

| Slot | Must answer | Source in the paper | Typical length |
|---|---|---|---|
| `problem` | What gap/question does this work address, and why does it matter? | Introduction, last paragraph | 1–2 sentences |
| `method` | What was actually done (approach, materials, key parameters)? | Methods / Materials | 1–2 sentences |
| `evidence` | Which results support the claim? (locators, not prose) | Results figures/tables | 2–5 items, each a locator + number |
| `conclusion` | What does the paper conclude? | Conclusion / Discussion | 1 sentence |
| `limitations` | What does the paper *not* establish? | Limitations / Discussion caveats | 0–3 items |

Rule: every slot is a **compression of the paper's own words**, not a summary of the topic. If the
paper does not state a limitation, leave the list honest (empty or an explicit
`"not stated by the paper"` entry) — do not invent one, and do not silently drop it either
(record it in `uncertainty` if the case asked for limitations).

The mainline lives in `work/content.json`, which is **optional** (CONTRACT §4.4): with no
`content.json` the pipeline falls back to the deterministic autoplan and must disclose
**`content_json_absent`**. The autoplan cannot extract a mainline argument, so this file — and the
judgement in §1 — is the primary path, not an optimisation.

## 2. Roles → pages (gate B)

`role` ∈ `title|problem|method|evidence|conclusion|limitation|summary` (frozen enum).

Gate B requires **at least one page for each of `problem`, `method`, `evidence`, `conclusion`**.
`title` is the opening page. `limitation` and `summary` are optional but recommended (they map
directly onto rubric language about "主线必需页" and on the paper's honest limits).

| Page order (default narrative) | role |
|---|---|
| 1 | `title` |
| 2 | `problem` |
| 3..n | `method` then `evidence` × k |
| n+1 | `conclusion` |
| n+2 (optional) | `limitation` |
| n+3 (optional) | `summary` |

Order is a default, not a law: a case may ask for an unusual flow. What is *not* optional is that
`problem` precedes the evidence and `conclusion` closes it — that is what makes the deck
"页序可讲".

Gate B also enforces the cap: **total pages ≤ `constraints.slide_count_max` when it is known**.
When the cap is unknown (`null`, listed in `constraints.unknowns`), no cap is applied but the
deck's own length must still be defensible.

## 3. How to choose the evidence pages

`evidence` is a **list of locators**, which is what later becomes the page-level citation. Choose
by contribution, not by order of appearance:

1. Take the conclusion first. Ask: which single figure or table, if removed, would weaken it?
   Those are the evidence pages.
2. For each candidate, read the caption and the sentence that references it. The claim you write
   on that page is the sentence the figure exists to prove — not the figure's topic.
3. Keep the paper's own numbering. `Figure 2` stays `Figure 2`; never renumber, never
   "Figure 2 (adapted)". Gate F fails a page that cites a label absent from `paper.json`.
4. Prefer one strong piece of evidence per page over several weak ones; a second asset can be
   listed as a supporting locator without becoming the page's visual.
5. If a needed result has **no figure or table** (e.g. it lives only in the abstract), cite the
   section or page locator instead (`kind: "section"` / `"page"`); gate D accepts any locator
   that resolves.

## 4. Claim quality rules (enforced at gates C and E)

These are the mechanical checks your prose has to survive; see `20-page-structure.md` for the exact
numbers.

* **One claim per page.** If you need "and" to join two independent findings, that is two pages.
* **The claim is a sentence, not a label.** "Rate constant rises 4.7× with 2.0 wt% Ag" beats
  "Results".
* **Numbers and units travel together and must be copied verbatim.** If you write `92.4 %`, the
  exact token `92.4` and the unit `%` must occur in the cited quote (gate E). If the paper writes
  `92.4%`, copy `92.4%`. Never round, never convert units, never translate a unit.
* **No claim that the paper does not make.** A "schematic" visual is never presented as data
  (gate F); a mechanism diagram is drawn as a schematic and named as one.
* **Gate E applies to every page, including the title page.** A page carrying a numeric token with
  no resolvable span is a **`fail`** — either cite the number or do not display it. This is why the
  deck title should stay textual unless the case genuinely supplies a citable number.

## 5. Mainline anti-patterns (each maps to a real rubric loss)

| Anti-pattern | Why it fails | Fix |
|---|---|---|
| Reusing the abstract's sentence order as the page order | produces a deck with no argument; the reader cannot tell what was done from what was found | rebuild from slots (§1), not from paragraph order |
| One page per paper section | density and role collapse; usually one page per section is far too little for Results and too much for Related Work | roles, not sections |
| "Introduction" page listing background facts | not a `problem` claim; no locator resolves to a gap statement | state the gap, cite the introduction span |
| Copying the abstract verbatim | the abstract is a different genre; verbatim reuse breaks notes-vs-body separation (gate H) and reads as reading aloud | compress; keep only the numbers that carry the argument |
| Evidence listed without a locator | gate D fails (dangling/missing locator) | always attach `locator` + `kind` |
| Limitations omitted entirely when the paper states them | loses the rubric's "限制" element and misrepresents the paper | one `limitation` page or list |

## 6. Where the numbers come from

* The three fixed cases are **not** available to us locally; this Skill is written against
  `task.md` and the frozen `CONTRACT.md`, not against the cases. Never hard-code anything about a
  specific paper.
* `work/paper.json` is the only source of truth for locators and quotes. If a locator does not
  resolve there, the page is wrong — fix the locator, never the source.
* Numeric budget: the entire run has 64 model requests, 900 s and 16384 tokens per response
  (`task.md`). Mainline extraction should be **one** pass over `paper.json`, not a re-read of the
  PDF.
