# 60 — Render, export and what "editable" means

Gate I requires: `deck.pdf` exists and `pdf_pages == slides`; **one PNG per slide**;
`render.method` truthful; **missing fonts listed**. CONTRACT §4.7 fixes the report's key set.

Everything here is the behaviour of `scripts/render.py` (plus the last step of `scripts/deck.py`
and the uncertainty string assembled in `scripts/pptx.py`).

## 1. Two render paths — and which one runs here

| | Primary | Fallback (the one that actually runs on this machine) |
|---|---|---|
| Trigger | a `soffice` binary is found | no `soffice` (`$SOFFICE`, `PATH` and the usual install dirs all miss) |
| What it does | `soffice` headless converts `deck.pptx` → `deck.pdf`, then `pypdfium2` rasterises every PDF page | re-draws `work/layout_model.json` — **the same geometry model `deck.py` authored the `.pptx` from**, including the same text metrics — with `matplotlib.backends.backend_pdf.PdfPages` (vector text, TrueType subsets), then rasterises it |
| `render.method` | `"soffice"` | `"internal-layout"` |
| `faithful_pptx_render` | `true` | **`false`** |
| Honesty requirement | must not overstate | must never be described as a PowerPoint render |

Probed on this machine (2026-11-23): `soffice`, `libreoffice`, `pandoc`, `typst` are **not** on
`PATH`, and neither `C:\Program Files\LibreOffice\program\soffice.exe` nor the `(x86)` path exists.
So the fallback is the live path here, and every preview produced on this machine is
`method="internal-layout"`, `faithful_pptx_render=false`.

### 1.1 The soffice search list (in order)

1. **`$SOFFICE`** — a file path, or a directory (then `soffice.exe` inside it). Recorded as
   `soffice_found_by = "$SOFFICE"` or `"$SOFFICE(dir)"`.
2. **`PATH`** — `soffice`, `soffice.exe`, `soffice.bin`, `libreoffice`.
3. **Install directories** — `C:\Program Files\LibreOffice\program\soffice.exe`,
   `C:\Program Files (x86)\LibreOffice\program\soffice.exe`,
   `C:\Program Files\LibreOffice 7\program\soffice.exe`,
   `C:\Program Files\LibreOffice 24.2\program\soffice.exe`,
   `/usr/bin/soffice`, `/usr/local/bin/soffice`, `/opt/libreoffice/program/soffice`,
   `/Applications/LibreOffice.app/Contents/MacOS/soffice`.

When found, the conversion is invoked headless (`--headless --norestore --nolockcheck
--nodefault`) into `work/_soffice_out` with an isolated profile `work/_soffice_profile`, with a
**240 s** timeout. If it runs but produces no PDF, or the invocation fails, the reason is appended
to `render_report.fallbacks` and the fallback path is used — a failed soffice never yields a
`faithful_pptx_render: true`.

### 1.2 The fallback must announce itself

`render.py` refuses to emit `internal-layout` together with `faithful=true` (it raises that as an
internal problem), and `pptx.py` adds the corresponding line to `result.json.uncertainty`:

> preview PDF/PNG were produced by the internal layout renderer (`method="internal-layout"`), not by
> a PowerPoint/LibreOffice render; layout fidelity is model-level, not byte-level

Because `status` becomes `partial` whenever `uncertainty` is non-empty, **a fallback render costs
the `ok` status by design.** That is the correct trade: the preview is honest, and the run says so.

## 2. Rasterisation and naming

`rasterise_pdf()` tries **`pypdfium2` first**, then `matplotlib` Agg. Which one ran is recorded in
`fallbacks` when it was not the first choice, and if neither is available the step fails with a
named reason rather than producing an empty preview directory.

* One PNG per PDF page/slide, in `out/preview/`, named `slide-NN.png` (two digits, three once the
  deck exceeds 99 pages).
* `png_dpi` records the resolution actually used.
* **DPI defaults differ by entry point:** `python scripts/render.py run` defaults to **144**
  (`DEFAULT_DPI`), while the orchestrator passes `--dpi` with its own default of **200**
  (`pptx.py run --dpi`). The value that ends up in the report is whatever was really used — check
  `render_report.png_dpi` rather than assuming.

## 3. Fonts

`font_chain(theme_minor, theme_major, needs_cjk)` builds the face chain from the template's own
theme fonts, and `needs_cjk(model)` decides whether a CJK-capable face is required by the text that
is actually drawn. The report separates three cases — never one "ok" boolean:

| Field | Meaning |
|---|---|
| `fonts.embedded` | faces embedded in the produced PDF |
| `fonts.missing` | faces the layout asked for that could not be resolved |
| `fonts.fallback_used` | substituted faces (each substitution is also a `fallbacks` entry) |
| `fallbacks` | every degraded step: soffice absent/failed, rasteriser fallback, font substitution |

Gate I requires **missing fonts listed**; a silent substitution is a defect. On the evaluation host
the same rule applies: a font that is absent there must appear in `fonts.missing`/`fallback_used`
instead of quietly changing the layout.

## 4. `work/render_report.json` (§4.7 key set exactly)

```json
{"method": "internal-layout", "faithful_pptx_render": false,
 "pdf": "out/deck.pdf", "pdf_pages": 6,
 "pngs": ["out/preview/slide-01.png", "..."], "png_dpi": 200,
 "fonts": {"embedded": ["..."], "missing": [], "fallback_used": []},
 "fallbacks": ["soffice/LibreOffice not found -> internal-layout renderer used ..."]}
```

The three claims a reviewer must be able to falsify are `method`, `faithful_pptx_render` and
`fonts`. Everything else is a measurement of the produced file (`pdf_pages` counts real PDF pages;
`pngs` names files that exist).

## 5. What "editable" means for the `.pptx`

The deck is the editable deliverable; the PDF and PNGs are previews for inspection.

| Property | Guarantee |
|---|---|
| Text | stays **real text** — never a flattened image; each title/bullet is a text run you can click and edit |
| Bullets | placed into **real placeholders**; `deck_report.slides[].placeholder_used` records it. `deck.py` may *narrow* a body frame to make room for a figure, but it never removes the placeholder |
| Layout | slides are built on the template's own layouts, so the template's master, theme and footer rules still apply |
| Theme | fonts/sizes/colours untouched unless a recorded exception (≤ 3) exists |
| Font sizes | the size actually used per shape is recorded in `deck_report.slides[].shapes[].font_pt` (§5 autofit policy) |
| Assets | figures/tables are placed as pictures or native tables, with `assets_placed[]` naming the slide, asset and its honest `asset_source` (`embedded` / `page-crop` / `none`) |

What "editable" does **not** claim: that a formula extracted as an image becomes editable text, or
that the internal-layout preview reproduces PowerPoint's own line breaking. Both are stated in
`70-failure-modes.md` and in `result.json.uncertainty` when they occur.

## 6. Gate I checklist

| # | Check | Where |
|---|---|---|
| 1 | `out/deck.pdf` exists | gate I (`pdf_files`) |
| 2 | `pdf_pages == slides` (counted from the real PDF, not from the report) | gate I; a lying report is a `fail` |
| 3 | one PNG per slide, all present | gate I (`pngs_claimed` vs `pngs_present`) |
| 4 | `render.method` matches what really ran (`soffice` ⇒ faithful; `internal-layout` ⇒ not) | gate I |
| 5 | missing/substituted fonts listed | `render_report.fonts` |
| 6 | if the fallback ran: the uncertainty line is present in `result.json.uncertainty` | `pptx.py gather` |

## 7. Report honesty and shadow-safe imports (CONTRACT rev r6)

Three rules that apply to everything this file describes:

* **`output_contract_unmapped` entries are objects, not strings** — `{"key", "reason",
  "filled_with"}` (CONTRACT §4.9). A reviewer must be able to see *why* a key was answered
  indirectly, not just that it was.
* **A missing artefact yields an explicit non-null marker** (CONTRACT §7): a numeric placeholder
  whose artefact was never produced is filled with a marker string such as
  `unavailable: deck_pdf was not produced` — **never `null`, never a fabricated number**. `null` is
  indistinguishable from "zero" or "not computed", so it is not an acceptable answer.
* **Shadow-safe imports are mandatory** (CONTRACT §9, defect D-1). This Skill ships
  `scripts/pptx.py`, and the dependency `python-pptx` is imported as `pptx`; because `sys.path[0]` is
  the entry script's directory, a plain `import pptx` silently returns **our orchestrator** and
  `Presentation()` raises `AttributeError`. A module that needs the real package must drop the script
  directory from `sys.path` and re-import (or use `importlib.util.spec_from_file_location`), then
  assert `hasattr(mod, "Presentation")`. Here the consequence was that the organizer's template was
  silently ignored and the deck rebuilt from scratch — see `40-template.md` §1 and
  `70-failure-modes.md` §2.1.
