# 30 — Evidence mapping: locators, resolution and fidelity

Three gates are enforced by this machinery: **D** (every non-title page cites ≥ 1 locator that
resolves in `paper.json`; zero dangling refs), **E** (every numeric token and its unit on a page is
a verbatim substring of the cited quote/span; the `quote` is verbatim in the resolved span; **E
applies to every page, including the title page**, and a page carrying a numeric token with no
resolvable span is a **`fail`**) and **F** (no cited label absent from the paper; no `schematic`
presented as data).

Everything below is the behaviour of `scripts/evidence.py` (`VERSION = "r1"`, pure, stdlib-only, no
I/O) and of the `build_evidence_map` writer in `scripts/validate.py`.

## 1. Locator grammar (as implemented)

`parse_locator(text) -> {"kind","label","sub"}`. Kind aliases (case-insensitive):

| kind | accepted spellings | example |
|---|---|---|
| `figure` | `figures`, `figure`, `figs`, `fig` | `Fig. 2`, `Fig 2b`, `Figure 2`, `Figures 2a-b`, `fig. S3` |
| `table` | `tables`, `table`, `tbls`, `tbl`, `tab` | `Table 1`, `Tab. 1`, `Tbl. S1`, `Tables 2` |
| `equation` | `equations`, `equation`, `eqns`, `eqn`, `eqs`, `eq` | `Eq. 1`, `Eqn. (1)`, `Equation 2`, `Eqs. 1-2` |
| `section` | `sections`, `section`, `secs`, `sec` | `Sec. 3.2`, `Section 3.2`, `§3.2`, `Section Methods` |
| `page` | `pages`, `page`, `pp`, `p` | `p. 5`, `pp. 5-6`, `Page 5` |

Bare ids are also accepted with an id-prefix letter:
`f`→figure, `t`→table, `e`→equation, `s`→section, `p`→page — e.g. `F2`, `T1`, `Eq1`/`E1`, `S1`.

* **Sub-letters / panels** are parsed: a letter, or a letter range, optionally in parentheses —
  `Fig 2b`, `Fig 2a-b`, `Figure 2 (b)`.
* **Supplement numbers** are supported: `S3` (the `s\d+` form) in any kind.
* **Bracket stripping**: a leading `[`/`(` and trailing `]`/`)` are removed before parsing, so
  `[Fig. 2]` works.
* **Sections** additionally accept a title: `Section Methods` matches a section whose title matches
  (case-insensitive, either containing the other), and a bare `Section 3` against an unnumbered
  paper falls back to the 3rd section in page order.
* Unparsable text returns `{"kind": null, ...}`; resolution then reports
  `unparsable_locator` / `unknown_locator_kind` as the reason.

**CJK spelling — a known limitation, not a feature.** As of `evidence.py` r1 the grammar above is
Latin-only: `图 1` / `表 2` / `第 3 节` are **not** parsed as locators. This is partly harmless
because `ingest.py` *does* recognise CJK captions (`图\s*N`, `表\s*N` in `CAP_FIG`/`CAP_TAB`) and
figure/table resolution keys on the **number**, taken from the item's `label` first and its `id`
second (`F2` → `2`). So a Chinese-labelled figure that carries an id like `F1` still resolves when
cited as `Figure 1`. Cite the numeric Latin form; do not expect `图 1` to resolve.

## 2. Resolution: locator → `span_text`

`resolve(locator, paper) -> {"ok","id","page","label","span_text","reason"}` — never raises.

`paper.text` is the single normalised concatenation of the source (**rev r2**); every
`text_span=[start,end]` is an offset pair into it; `paper.page_texts[N-1]` is the text of page N.

| kind | span_text is taken from (first available) |
|---|---|
| `figure` | `figures[].span_text`; else label + caption + referencing paragraphs |
| `table` | `tables[].span_text`; else label + caption + flattened cells |
| `equation` | label + the equation text + referencing paragraphs |
| `section` | `paper.text[s:e]` from `sections[].text_span`; else its paragraphs |
| `page` | `paper.page_texts[N-1]`; else `pages[].text_span`; else page paragraphs |

Ambiguity is resolved deterministically: candidate items are sorted by `(page, id, label)` and the
first is taken. A page locator out of range reports `page_out_of_range`; a missing item reports
`label_not_in_paper: no figure 9 (paper has 1, 2, 3, 4)`. That message is machine-parsable and
names what the paper *does* have — use it when fixing a locator.

## 3. The verbatim quote rule (gate E, first half)

```python
verbatim_in(quote, span_text)   # True iff quote is a substring of span_text modulo whitespace
```

Only **whitespace** is normalised (every whitespace run collapses to one space, ends stripped).
Nothing else is relaxed: no case folding, no punctuation folding, no number rounding, no LaTeX/Unicode
substitution. Consequences:

* A quote must be **copied from the source**, not retyped. `0.0432 min-1` ≠ `0.0432 min⁻¹`.
* A quote may span a line break (whitespace normalisation handles that).
* An empty or missing quote is a violation (`quote_missing`), and a non-matching one is
  `quote_not_verbatim_in_span`. Both name the locator they came from.

## 4. The number + unit fidelity rule (gate E, second half)

`check_fidelity(page_text, evidence_list, paper)` scans the page's own text (claim + bullets) and
requires every **numeric token** to occur in the cited spans/quotes.

Token classes the scanner recognises (`_SCAN_RE` / `_EXP_SRC` / `_UNIT_SRC`):

| class | examples |
|---|---|
| plain numbers | `5`, `0.5`, `.5` |
| thousands separators | `1,234` |
| decimals | `92.4` |
| scientific / exponent forms | `10^-3`, `1.5x10^-3`, `2.0×10^3`, `1.5e-3`, `10⁻³`, `cm²`-style superscripts |
| comparators / prefixes | `p <`, `p =`, `n =`, `<=`, `>=`, `≤`, `≥`, `±`, `+`, `-`, `−`, `~`, `≈`, `<`, `>` |
| units | SI prefixed/based (`mM`, `µL`, `kHz`, `mg/mL`, `m2/g`), `%`, `‰`, `°`, `fold`, `x`, `×`, `min-1`, `s-1`, `wt%`, `rpm`, `cells`, `bp`, `a.u.` … |
| compound units | anything `A/B` where both sides are recognised units |

So `92.4 %`, `p < 0.05`, `2-fold`, `n = 3`, `0.0091 min-1` and `420 ± 5 nm` are all one token each,
and each must appear in the cited span **with the same formatting and the same unit**.

Identifier protection: a digit sequence directly preceded by an alphanumeric character is **not** a
quantity (`p53`, `IL-6`, `H2O2`, `OD600`). The page's own locator strings and bracketed citation
markers are stripped before scanning, so the `2` of `Fig. 2` is never reported as invented. Bare
four-digit years 1900–2099 in a citation context (`et al.`, `(`, `,`) are skipped and counted in
`stats.skipped` with reason `citation_year`.

Violation `why` strings are named and machine-parsable:

| `why` | meaning |
|---|---|
| `numeric_token_absent_from_cited_spans` | the value appears nowhere in the cited spans |
| `numeric_formatting_differs_from_source` | the same value occurs but written differently (e.g. source has `1,234`) |
| `unit_missing_in_page_text` | the value occurs but the page dropped the unit |
| `unit_differs_from_source` | the unit on the page differs from the source's |
| `quote_missing` / `quote_not_verbatim_in_span` | quote problems (§3) |
| `locator_does_not_resolve: …` | the citation itself is broken |
| `no_cited_span_available` | the page has tokens but nothing resolved to compare against — a **`fail`**, because a number with no resolvable span must not be displayed at all |

The same-value-different-formatting case is *still a violation* — the diagnostic exists so you can
see whether the source wrote `1,234` or `1234`, not to excuse the difference.

## 5. `out/evidence_map.json` (built by `validate.py`)

```json
{"generated_from": {"work": "...", "out": "..."},
 "pages": [{"index": 2, "role": "evidence", "claim": "...", "bullet_count": 4,
            "locators": [{"locator": "Figure 1", "kind": "figure",
                          "resolved": "figure", "resolved_id": "F1", "resolved_label": "Figure 1",
                          "resolved_page": 3, "quote": "...",
                          "quote_verbatim_in_span": true, "span_chars": 812,
                          "reason_if_dangling": null}],
            "visual": {"asset": "F1", "mode": "figure"}, "notes_chars": 320}],
 "summary": {"pages": 8, "locators": 9, "dangling": 0}}
```

This is the page-level evidence table the rubric asks for: one record per page, every locator with
its resolved object, its quote and whether the quote was verbatim, plus a dangling count.

## 6. Working checklist

| # | Check | Gate |
|---|---|---|
| 1 | Every non-title page has ≥ 1 locator | D |
| 2 | Every locator resolves — read `reason_if_dangling` when it does not | D |
| 3 | Every locator's `quote` is copied from the source, not retyped | E |
| 4 | Every number *and* its unit on the page appears verbatim in a cited span | E |
| 5 | Figure/table numbers on the page exist in `paper.json` with the same value | F |
| 6 | A schematic is declared `mode: "schematic"` and never carries a numeric claim | F |

When check 4 fails, fix the **page**, not the quote: either find the value in the source (and cite
the span that holds it), or remove the number and record the gap in `uncertainty`. Never edit a
quote to match a number, and never edit a number to match a quote.

The same discipline applies to the run's own reporting (CONTRACT §7 / §4.9): when an artefact a
contract key asks for was never produced, the key is filled with an **explicit non-null marker**
string — never `null`, never a fabricated number — and the key is listed in
`output_contract_unmapped` as an object `{"key", "reason", "filled_with"}`. A missing-value
placeholder that silently reads `null` is indistinguishable from a value of zero or a crash.
