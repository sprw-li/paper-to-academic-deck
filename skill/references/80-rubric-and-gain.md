# 80 — Rubric mapping and the measured gain evidence

Two parts: (1) which artefact + which command substantiates each scoring point in `task/task.md`
§2; (2) the A/B numbers that were **measured on this machine**, with the file that produced each
one. No score, runtime or platform result is claimed anywhere — the three fixed cases are not
available to us.

## 1. Scoring points → artefact → proving command

| 维度 (分值) | 评分点 | What proves it | Artefact | Command |
|---|---|---|---|---|
| **实际效果 40** | 任务完成度 15 | the case runs end to end and produces a deck that opens | `out/deck.pptx` (built on the case's template), `out/result.json` | `python scripts/pptx.py run --input /input --work /app/work --out /app/output` |
| | 结果正确性 15 | numbers/units/method names match the paper; figure numbers align | `out/evidence_map.json` (`quote_verbatim_in_span`), gates E/F evidence | `python scripts/validate.py run --work /app/work --out /app/output` |
| | 结果完整性 5 | mainline necessary pages all present (problem/method/evidence/conclusion) | `work/outline.json` (`mainline`, per-page `role`), gate B evidence | same |
| | 结果可核验性 5 | every page traces to a figure/table/section/page; source + export both delivered | `out/evidence_map.json`, `out/deck.pdf`, `work/paper.json` (`sha256` per source) | `python scripts/validate.py run …`; read `evidence_map.summary.dangling == 0` |
| **使用增益 25** | 质量增益 15 | the pipeline intercepts defects a naive baseline does not | `gain_check.py` measured A/B (§2.3) | `python scripts/gain_check.py` |
| | 效率增益 5 | **not claimed** — no baseline runtime comparison was measured (see §3) | — | — |
| | 增益可验证性 5 | the comparison is reproducible and its inputs are generated | `gain_check.py` (8 independent detectors, synthetic input it builds itself) | `python scripts/gain_check.py --keep` |
| **创新增益 15** | 新增能力 5 | page-level figure/table **location** + citation resolution | `scripts/evidence.py` locator grammar; `out/evidence_map.json` | `python scripts/validate.py resolve --help`; `validate.py run` |
| | 方法改进 5 | template-placeholder-constrained layout chosen by signature, not by index | `scripts/deck.py` `choose_layout()`; `deck_report.slides[].layout` | `python scripts/deck.py layouts --template <case>/template.pptx` |
| | 创新证据 5 | notes generated separately from page text, with a measured overlap metric | `work/notes_report.json`, `scripts/notes.py` `token_overlap` | `python scripts/notes.py check --work /app/work` |
| **可靠体验 10** | 调用与易用性 3 | valid frontmatter + a runbook an Agent can follow | `SKILL.md`, `README.md`, `references/` | `_shared/tools/validate_skill_submission.py work/submission` |
| | 运行稳定性 4 | gates + injected-defect negatives + resolver tests all pass; fatal-environment dependencies are handled, not assumed (shadow-safe `pptx` import, CONTRACT §9) | `scripts/selftest.py` (§2.1), `scripts/contract_matrix.py` (§2.2) | `python scripts/pptx.py selftest`; `python scripts/contract_matrix.py` |
| | 异常处理 3 | the nine case conditions each have a detection signal, an action and an uncertainty entry, plus **two real defects found and fixed** (sibling-script shadowing; template passed "by name only") | `references/70-failure-modes.md` §1–§2; `render_report.fallbacks`; `result.json.uncertainty` | read the reports; `selftest.py` case `template_ignored_by_deck` |
| | 报告诚实（贯穿 A/I/J） | a missing artefact yields an explicit **non-null marker**, never `null` and never a fabricated number; `output_contract_unmapped` entries are objects; gate J compares `outline.json` **and** `source_inventory.json` and excludes `.pptx`/`.zip` from byte comparison (canonical content instead) | `out/result.json`; `work/validation_report.json` (gate A/J evidence) | `python scripts/validate.py run …`; read `output_contract_unmapped` |
| **生态贡献 10** | 文档完整性 3 | usage, dependencies, template expectations, examples, scope, limits, maintenance | `README.md` §1–§12, `SKILL.md` §1–§10 | read; validator frontmatter/token checks |
| | 资源可复用性 4 | schemas, page-level outline template, evidence map, runnable synthetic case | `schemas/`, `examples/synthetic-001/` (+ `expected/`), `work/outline.json` shape | `python examples/synthetic-001/make_fixture.py …` then `pptx.py run` |
| | 分享推广价值 3 | a complete worked example, reproducible from a single command, clearly labelled synthetic | `examples/README.md` (frozen artefacts + measured properties) | the reproduction block in `examples/README.md` |
| **GitHub 附加分 5** | public link opens without login | `GITHUB_URL.txt` (line 1 = URL) at the submission root | open in a logged-out browser | — |

Reminder from `task.md`: the six breakthrough directions (mainline, page structure, figure
citation, notes logic, template fit, render/editability) are exactly the six capability families this
bundle implements; the mapping above is organised by rubric dimension, not by capability.

## 2. Measured evidence (this machine, 2026-11-23)

All three commands were run from `work/submission/scripts` with
`PYTHONIOENCODING=utf-8` / `PYTHONDONTWRITEBYTECODE=1` and the bundled Python 3.12.14.
**Every number below was observed in that run; nothing here is extrapolated.**

### 2.1 `python scripts/selftest.py` → **36/36 PASS**, exit `0**

"Negative tests are the product: each injected defect must be CAUGHT." Observed cases include
`mainline_no_conclusion` (gate B → `fail`, exit 3), `contract_key_missing` (A fails, undeclared
missing key named), `contract_key_unmapped` (A `warn`, disclosure instead of a silent fill),
`schematic_visual_as_data` / `schematic_kind_as_data` (F fails), `notes_copy_body` (H fails,
`max_overlap=1.0000`), `notes_too_short`, `notes_empty`, `render_pages_lie` (I fails: report claims 9
pages, PDF has 6), `pdf_page_mismatch`, `png_missing`, `pdf_missing`, `internal_layout_lie`
(`internal-layout` with `faithful=True`), `theme_overrides` (5 > 3), `slide_overflow`,
`deck_pptx_missing`, `template_ignored_by_deck` (`slide_size_match=False`), `change_record_empty`,
`reproducibility_diff` (outline not byte-identical to baseline). Its own summary line:
`RESULT: 36/36 PASS`.

### 2.2 `python scripts/contract_matrix.py --mode both` → **PASS**, exit `0`

| Sub-test | Observed |
|---|---|
| `direct` (resolver on unknown key names) | **30/30** behaved, `note: scripts/pptx.py::resolve_contract` |
| `control` (negative control) | **0/30** behaved — i.e. the control is *expected* to misbehave 30 times, and it does |
| `never_null` | 30 probed, `null_keys: []` — no key ever came back `null` |
| `e2e` | 30/30 behaved, `ran: true` |

Summary line: `CONTRACT MATRIX: PASS (direct 30/30, control 0/30, never-null 30/30, e2e 30/30)`.
The **0/30 control** matters: it shows the 30/30 is not a test that passes on anything.

### 2.3 `python scripts/gain_check.py` → **PASS**, exit `0`

Controlled A/B on the same synthetic input, judged by **8 independent detectors** inside
`gain_check.py`:

| | A — naive baseline | B — this pipeline |
|---|---|---|
| defect classes present | **8/8** | **1/8** |
| defects intercepted | **0/8** | **7/8** |
| slides produced | 10 | 6 |
| `deck.pdf` | readable, 10 pages | readable, 6 pages, **matches 6 slides** |

Summary line: `GAIN CHECK: PASS (A strictly worse: 8 vs 1 defect classes present)`. Worked
examples from the log: `over_slide_cap` (A pages=10 cap=6 → B pages=6 cap=6), `contract_key_missing`
(A: 9 of 14 keys unfilled/undisclosed → B: 0 of 14), `schematic_as_data` (A: 1 page → B: 0 pages).

### 2.4 The bundled example, end to end (frozen run)

`examples/synthetic-001/expected/` is a real run of the whole pipeline on the synthetic fixture
(`pptx.py run --input <scratch>/input --work <scratch>/w --out <scratch>/o --dpi 150`). Observed:
**9 pass, 1 warn, 0 fail**, `status: "partial"`, `case_id: "synthetic-001"`, 8 pages / 8 slides /
8 PDF pages, 18 `output_contract` keys filled (one — `extra_field` — by honest run-summary and
disclosed in `output_contract_unmapped`), gates D/E/F all reporting `resolver=evidence.py`,
`max_overlap = 0.3968`, `pct_template_layout = 1.000`, `theme_overrides = 0`. The single warn is
gate I: `method="internal-layout"`, `faithful_pptx_render=false`, because LibreOffice is absent.

**Acceptance semantics (current):** a run passes when **no gate reports `fail`**; every non-pass gate
must be enumerated and attributable; `status` is `ok` when nothing warns, otherwise `partial`. So the
bundled example *passes*, and the warn caused solely by the documented absence of LibreOffice is an
accepted, disclosed outcome rather than a failure. The per-gate table and the reproduction commands
are in `examples/synthetic-001/expected/README.md`.

### 2.5 What these numbers do and do not mean

* **They were measured on synthetic inputs** generated by the test scripts themselves
  (`gain_check.py`, `contract_matrix.py` build their own fixtures), **not on the platform's three
  fixed cases**. They measure *defect interception and gate behaviour*, which is exactly what
  使用增益's 增益可验证性 asks for — they are not a score, a quality ranking, or a claim about the
  hidden cases.
* Both `gain_check`'s B run and `contract_matrix`'s e2e sub-run report `pipeline exit=3` internally.
  That is expected for inputs that deliberately contain injected defects: the pipeline detects them
  and reports `failed`. Those two A/B numbers must therefore not be read as a happy-path run.
* **Protocol-level evidence** (contract rules that are checkable without the hidden cases): gate J
  compares `outline.json` **and** `source_inventory.json` byte-for-byte and deliberately excludes
  `.pptx`/`.zip` (python-pptx stamps wall-clock time into ZIP local headers — observed here
  2026-11-23 — so archives are compared by canonical content with a stated method); a missing
  artefact is reported as an explicit non-null marker rather than `null`; `content.json` is optional
  and its absence is disclosed as `content_json_absent`; and every module that needs `python-pptx`
  uses a shadow-safe import (CONTRACT §9).
* 效率增益 (5 分) is **not claimed**: no baseline runtime comparison was measured, and the workspace
  rule is that a difference smaller than the noise floor is not an improvement. The one timing fact
  we do have is the platform budget (64 model requests, 900 s, 16384 tokens/response), which is a
  limit, not a measurement.

## 3. Reproducing the evidence

```
cd <submission>/scripts
python selftest.py                      # 36/36, exit 0
python contract_matrix.py --mode both   # direct 30/30, control 0/30, e2e 30/30, exit 0
python gain_check.py                    # A 0/8 vs B 7/8 intercepted, exit 0
```

Scratch directories are `work/verify/verify-own/<name>` and each script refuses to write inside the
submission tree (they raise if their scratch path contains `submission`). All three are
case-independent, so they can be re-run at any time as the regression suite for this Skill.
