# 40 — Template handling (CONTRACT §5, gate G)

The case may supply a `.pptx`/`.potx` master or layout deck. When it does, that file **is** the
design: the deck is opened with `python-pptx` and built from it. Building from scratch while a
template exists is the failure the brief names ("模板的标题、页脚、配色被覆盖，交付时无法套用单位或
会议的统一版式").

Gate G requires, in one line: **deck opens in `python-pptx`; ≥ 90 % of slides use a template layout;
theme overrides ≤ 3 and all listed; overflow flags all false.**

## 1. The rule, operationally

| # | Step | Implementation |
|---|---|---|
| 1 | Find the template | `ingest.py` classifies `.pptx/.potx/.pptm` as `template_pptx`; the chosen path lands in `constraints.template_rel` |
| 2 | Open it | `deck.py` opens the file with the **shadow-safe `python-pptx` import** (below); the template's own slide master, theme and layouts survive |
| 3 | Choose a layout **per page** | `choose_layout()` scores every layout in the template (§2) — never `slide_layouts[N]` |
| 4 | Fill placeholders | title → title placeholder, bullets → body placeholder, asset → picture/table placeholder or free space beside a narrowed body frame |
| 5 | Record what was done | `work/deck_report.json`: per-slide `layout`, `placeholder_used`, `shapes[]`, `overflow`, `theme_overridden`; plus `theme{name, fonts, overrides[]}` and `assets_placed[]` |

A `starting_deck` (a `.pptx` with more than one non-empty slide) is classified separately and used
only when a template also exists — it is an adaptation source, not a substitute for the template.

**Shadow-safe import (CONTRACT §9, rev r6 — defect D-1).** This Skill ships `scripts/pptx.py`, and
the dependency `python-pptx` is imported as `pptx`. In script mode `sys.path[0]` is the script's own
directory, so a plain `import pptx` silently returns **our orchestrator**; `Presentation()` then
raises `AttributeError` and the organizer's template is **silently ignored** (the deck gets rebuilt
from scratch while still looking plausible). Every module that needs the real package must therefore
drop the script directory from `sys.path` and re-import (or load by
`importlib.util.spec_from_file_location`) and must verify `hasattr(mod, "Presentation")` before use.
The symptom to watch for — no `template_pptx` ever detected, `constraints.template_rel` stuck at
`null` — is written up in `70-failure-modes.md` §2.1.

## 2. Layout selection by placeholder signature

Every layout is reduced to a set of placeholder **tokens** (`title`, `body`, `picture`, `table`,
`subtitle`, …), and the page's needs are expressed as the same tokens. `choose_layout()` scores each
layout (weights as implemented in `deck.py`):

| Need | weight if present | weight if absent |
|---|---|---|
| title wanted | **+120** | −80 (and −30 per unwanted title) |
| body wanted | **+70** | −35 (and −25 per unwanted body) |
| picture wanted | **+55** | −35 per unwanted picture |
| table wanted | **+55** | −35 per unwanted table |
| subtitle preferred (title page) | **+60** | −25 / −20 per unwanted subtitle |
| layout is title-only | +5 (beats blank for a spacer page) | — |
| layout has no placeholders (blank) | — | −120 |
| layout carries an `other` placeholder | — | −15 |

Ties break deterministically toward the **lower layout index**, so the same input always picks the
same layout. This yields the preference order the contract states — **title+content > title-only >
section > blank** — without naming a single layout index, so a re-themed or re-ordered template
still works.

Inspect the template's signature table before you rely on it (real command, exit 0 on the bundled
synthetic template, which reports 11 layouts):

```
python scripts/deck.py layouts --template <case>/template.pptx
```

It prints each layout's `index`, `name`, `tokens`, `class` and placeholder rectangles
(`type`/`idx`/`rect`/`area`), e.g. `Title and Content` → `tokens: ["body","title"]`,
`class: "title+body"`. Use this output — not an assumption — when a case's layout choice looks
wrong.

## 3. Theme preservation and recorded overrides

The theme is left untouched by default:

* **do not** set `font.name`;
* **do not** set `font.size` beyond the theme's own scale;
* **do not** set `fill.fore_color`.

An exception is allowed only when the template's layout genuinely cannot express the content.
Every exception is appended to `theme.overrides` with a `why` (observed reasons include
`layout %r has no title placeholder; a textbox was added …` and `layout %r has no body placeholder`).
Rules that follow from gate G:

| Condition | Result |
|---|---|
| overrides ≤ 3, all listed | gate G can pass |
| overrides > 3, or any override not listed | gate G ⇒ `warn`/`fail` |
| overflow flags not all false | gate G ⇒ (non-pass) |

Stepped **font reduction is not an override** when it follows the measured policy in §5 (template
size → stepwise reduction down to `max(0.6 × base, 14 pt)`, re-measuring at each step). Shrinking a
font *below that floor*, or setting a size without re-measuring, is a different thing entirely: the
first is a trim/split decision, the second is a defect — and both are exactly the brief's
"被自动缩放成看不清的字号" failure if done to hide an overflow.

## 4. When there is no template

* Build from the built-in layout module; set `theme_overridden = false`.
* Record **`template_absent`** in `uncertainty` (which makes `result.status` `partial` — see
  `00-contract.md` §6).
* Gate G returns **`warn`**. It must never report a silent `pass`: there was no template to comply
  with, and pretending otherwise would overstate conformance.

## 5. Capacity, splitting and trimming

Layouts differ in how much text their body placeholder holds. `deck.py` measures the body frame
(`body_geometry`, `measure_bullets`) and `outline.py` records the resolved capacity per page:

```json
"capacity": {"bullets_used": 4, "bullets_max": 6, "claim_chars": 78, "claim_max": 120}
```

When a page exceeds the placeholder capacity, CONTRACT §5 applies as a **measured, ordered policy**:

1. use the template's own font size for that placeholder (never invent one);
2. if the measured text extent exceeds the placeholder rect, reduce the font **stepwise** down to a
   floor of **`max(0.6 × base, 14 pt)`**, **re-measuring after each step**;
3. if it still does not fit, **split into continuation pages** — `role` unchanged, the claim
   suffixed `(cont.)`, bullets distributed in order — while respecting `slide_count_max`;
4. only if the cap forbids the split may the page be **trimmed** (least load-bearing bullets
   dropped). The run records `capacity_trim: N bullet(s) were dropped …` in `uncertainty`, the
   dropped text is listed, and gate C must `warn`.

`overflow: true` may be set **only after step 3/4 was attempted and re-measured**; every slide
records the font size actually used in `deck_report.slides[].shapes[].font_pt`. Nothing is silently
discarded, and gate G requires every `overflow` flag to be false.

## 6. Gate G checklist

| # | Check | Where to look |
|---|---|---|
| 1 | `out/deck.pptx` opens with `python-pptx` | gate G; re-open it yourself if in doubt |
| 2 | ≥ 90 % of slides use a layout **of the case's own template** — and for a desktop build, `slide_size_match` / theme fonts agree with the template | `deck_report.slides[].layout` vs `deck.py layouts` output; `gate_G.details.template_identity` |
| 3 | every slide has `placeholder_used: true` (no orphan textboxes on all slides) | `deck_report.slides[]` |
| 4 | no **content** page sits on a body-less layout (e.g. `Title Slide`) | gate G details |
| 5 | `theme.overrides` has ≤ 3 entries, each with a `why` | `deck_report.theme.overrides` |
| 6 | every `overflow` flag is false, and any `true` was set only after the §5 policy was re-measured | `deck_report.slides[]`, `shapes[].font_pt` |
| 7 | if there was no template: `template_absent` is in `uncertainty` and gate G returns **`warn`** (never a silent `pass`, never `fail` on that ground alone) | `result.json.uncertainty` |

## 7. Hostile templates

A template with too few usable placeholders (for example only a title placeholder, or only a
picture layout) is a *case condition*, not an error: follow the capacity rules above, place assets
into the closest matching placeholder or free space, and if the template still cannot express the
content, record each exception in `theme.overrides` and accept the `warn`. The full playbook is in
`70-failure-modes.md` ("too few template placeholders").
