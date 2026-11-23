#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ingest.py -- case discovery and research-paper extraction.

Part of the `paper-to-academic-deck` skill (ARMI2611000071v2 / challenge ppt-c7b80f0d).

This module answers exactly one question: *what is actually in the case input?*
It never assumes a file name, never trusts a label, and never invents content.

Design rules (see work/CONTRACT.md):
  * classification is by CONTENT (a PDF with no extractable text is not a readable paper);
  * every unreadable/unavailable thing becomes an explicit entry in `uncertainty`;
  * a page-crop figure is labelled `page-crop`, never `embedded`;
  * all `text_span` offsets index `paper.text` (one normalised concatenation).

CLI
    python ingest.py run --input DIR --work W --out O [--dpi 200]
Exit codes: 0 ok, 1 partial (something real could not be read), 2 usage, 3 failed.
"""

from __future__ import annotations

import argparse
import datetime as _dt
import hashlib
import json
import os
import re
import shutil
import sys
from pathlib import Path

sys.dont_write_bytecode = True

# --------------------------------------------------------------------------
# optional dependencies -- every one guarded, absence yields a named fallback
# --------------------------------------------------------------------------


def _opt(name: str, shadow_safe: bool = False):
    """Import an optional third-party module; return None when it is absent.

    `shadow_safe=True` defends against a real, silent collision this skill hit (verified
    reproduction, defect D-1): this directory ships `scripts/pptx.py` (the orchestrator)
    while the *dependency* is the `python-pptx` PACKAGE, imported as `pptx`. Because
    `sys.path[0]` is the entry script's directory, a naive `import pptx` returns our own
    orchestrator, `pptx_mod.Presentation` raises AttributeError, and the template silently
    fails to be detected -- the deck is then rebuilt from scratch, violating the
    organizer's frozen-template requirement without any visible error.

    So: import once, check whether the resolved module is a sibling script in this
    directory, and if so re-import with this directory removed from `sys.path`.
    """
    try:
        mod = __import__(name)
    except Exception:  # noqa: BLE001 - absent dependency is a normal condition
        return None
    if not shadow_safe:
        return mod

    here = Path(__file__).resolve().parent
    try:
        resolved = Path(getattr(mod, "__file__", "") or "").resolve()
    except Exception:  # noqa: BLE001
        return mod
    if resolved.parent != here:
        return mod

    import importlib

    sys.modules.pop(name, None)
    saved = list(sys.path)
    try:
        sys.path[:] = [
            p for p in sys.path
            if Path(p or os.getcwd()).resolve() != here
        ]
        return importlib.import_module(name)
    except Exception:  # noqa: BLE001
        return None
    finally:
        sys.path[:] = saved


pdfplumber = _opt("pdfplumber")
pypdf = _opt("pypdf")
pdfium = _opt("pypdfium2")
pptx_mod = _opt("pptx", shadow_safe=True)
PILImage = None
if _opt("PIL") is not None:
    from PIL import Image as PILImage  # type: ignore

DOCX = _opt("docx")

TEXT_EXT = {".md", ".txt", ".rst", ".tex", ".csv", ".tsv", ".json", ".yaml", ".yml"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".svg", ".emf", ".bmp", ".gif"}
DECK_EXT = {".pptx", ".potx", ".pptm", ".ppt"}
DOC_EXT = {".docx", ".doc", ".odt", ".rtf"}
DATA_EXT = {".csv", ".tsv", ".xlsx", ".xls", ".json"}

EXIT_OK, EXIT_PARTIAL, EXIT_USAGE, EXIT_FAILED = 0, 1, 2, 3


# --------------------------------------------------------------------------
# small helpers
# --------------------------------------------------------------------------


def sha256_file(path: Path, limit: int | None = None) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        read = 0
        while True:
            chunk = fh.read(1 << 20)
            if not chunk:
                break
            h.update(chunk)
            read += len(chunk)
            if limit is not None and read >= limit:
                break
    return h.hexdigest()


def norm_ws(s: str) -> str:
    """Collapse every whitespace run to one space, strip ends. The ONLY text
    normalisation used by the pipeline, so verbatim comparison is well defined."""
    return re.sub(r"\s+", " ", s or "").strip()


def cjk_ratio(s: str) -> float:
    if not s:
        return 0.0
    n = sum(1 for ch in s if "\u4e00" <= ch <= "\u9fff" or "\u3040" <= ch <= "\u30ff")
    return n / max(1, len(s))


def detect_language(sample: str) -> str:
    r = cjk_ratio(sample)
    if r > 0.15:
        return "zh"
    if r > 0.03:
        return "mixed"
    return "en"


def now_iso() -> str:
    return _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0).isoformat()


def read_text_any(path: Path, max_bytes: int = 4_000_000) -> str:
    try:
        raw = path.read_bytes()[:max_bytes]
    except OSError:
        return ""
    for enc in ("utf-8", "utf-8-sig", "utf-16", "gb18030", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def json_dump(path: Path, obj) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


# --------------------------------------------------------------------------
# discovery
# --------------------------------------------------------------------------


def walk_files(root: Path) -> list[Path]:
    out: list[Path] = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in {"__pycache__", ".git", ".ipynb_checkpoints"}]
        for fn in sorted(filenames):
            p = Path(dirpath) / fn
            try:
                if p.is_symlink():
                    continue
                out.append(p)
            except OSError:
                continue
    return sorted(out, key=lambda p: str(p).lower())


def probe_pdf(path: Path) -> dict:
    """Return {pages, text_chars, encrypted, extractable, engine, page_texts}."""
    info = {
        "pages": 0,
        "text_chars": 0,
        "encrypted": False,
        "extractable": False,
        "engine": None,
        "page_texts": [],
    }
    page_texts: list[str] = []

    if pdfium is not None:
        try:
            doc = pdfium.PdfDocument(str(path))
            info["pages"] = len(doc)
        except Exception:  # noqa: BLE001
            doc = None
    if pypdf is not None:
        try:
            r = pypdf.PdfReader(str(path))
            if getattr(r, "is_encrypted", False):
                info["encrypted"] = True
                try:
                    r.decrypt("")
                    info["encrypted"] = "decrypted-empty-password"
                except Exception:  # noqa: BLE001
                    info["encrypted"] = "locked"
            info["pages"] = info["pages"] or len(r.pages)
        except Exception:  # noqa: BLE001
            pass

    if pdfplumber is not None:
        try:
            with pdfplumber.open(str(path)) as pdf:
                info["pages"] = info["pages"] or len(pdf.pages)
                for pg in pdf.pages:
                    try:
                        page_texts.append(pg.extract_text() or "")
                    except Exception:  # noqa: BLE001
                        page_texts.append("")
            info["engine"] = "pdfplumber"
        except Exception:  # noqa: BLE001
            page_texts = []

    if not any(t.strip() for t in page_texts) and pypdf is not None:
        try:
            r = pypdf.PdfReader(str(path))
            if getattr(r, "is_encrypted", False):
                try:
                    r.decrypt("")
                except Exception:  # noqa: BLE001
                    pass
            page_texts = []
            for pg in r.pages:
                try:
                    page_texts.append(pg.extract_text() or "")
                except Exception:  # noqa: BLE001
                    page_texts.append("")
            info["engine"] = "pypdf"
        except Exception:  # noqa: BLE001
            pass

    info["page_texts"] = page_texts
    info["text_chars"] = sum(len(t) for t in page_texts)
    info["extractable"] = info["text_chars"] >= 400
    if info["pages"] and not page_texts:
        page_texts = [""] * info["pages"]
        info["page_texts"] = page_texts
    return info


def probe_pptx(path: Path) -> dict:
    out = {"slides": 0, "layouts": 0, "has_text": 0, "ok": False}
    if pptx_mod is None:
        return out
    try:
        prs = pptx_mod.Presentation(str(path))
        out["slides"] = len(prs.slides)
        out["layouts"] = len(prs.slide_layouts)
        out["ok"] = True
        for s in prs.slides:
            for sh in s.shapes:
                if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
                    out["has_text"] += 1
    except Exception:  # noqa: BLE001
        out["ok"] = False
    return out


def classify(path: Path) -> dict:
    ext = path.suffix.lower()
    rec = {"ext": ext, "class": "unknown", "reason": None, "probe": {}}
    if ext == ".pdf":
        pr = probe_pdf(path)
        rec["probe"] = pr
        rec["class"] = "paper_pdf" if pr["extractable"] else "pdf_unreadable"
        if not pr["extractable"]:
            rec["reason"] = (
                "no extractable text (scanned/image-only or locked); pages treated as visual input"
            )
    elif ext in DECK_EXT:
        pr = probe_pptx(path)
        rec["probe"] = pr
        rec["class"] = "deck_candidate"
        if not pr["ok"]:
            rec["reason"] = "python-pptx could not open it"
    elif ext in DOC_EXT:
        rec["class"] = "paper_other"
        if ext == ".docx" and DOCX is not None:
            try:
                d = DOCX.Document(str(path))
                rec["probe"] = {"paragraphs": len(d.paragraphs)}
            except Exception:  # noqa: BLE001
                rec["reason"] = "python-docx could not open it"
    elif ext in TEXT_EXT:
        rec["class"] = "data" if ext in DATA_EXT and ext != ".json" else "text"
        if ext == ".json":
            try:
                json.loads(read_text_any(path, 1_000_000))
                rec["class"] = "json"
            except Exception:  # noqa: BLE001
                rec["class"] = "text"
    elif ext in IMAGE_EXT:
        rec["class"] = "image"
    return rec


def discover(root: Path) -> dict:
    files = walk_files(root)
    # NOTE: deliberately NO wall-clock field here. Gate J compares `source_inventory.json`
    # byte-for-byte across runs; an embedded `scanned_at` made that impossible and produced a
    # permanent gate-J warn. The run timestamp lives in `out/change_record.json`, which is the
    # artefact whose purpose is provenance.
    inv = {"root": str(root.resolve()), "files": []}
    for p in files:
        rel = str(p.relative_to(root)).replace("\\", "/")
        try:
            size = p.stat().st_size
        except OSError:
            size = -1
        rec = {
            "rel": rel,
            "abs": str(p.resolve()),
            "bytes": size,
            "sha256": sha256_file(p) if size >= 0 else None,
        }
        rec.update(classify(p))
        inv["files"].append(rec)
    return inv


def choose_decks(inv: dict, case: dict) -> tuple[str | None, str | None]:
    """Decide (template_rel, starting_deck_rel). Never guesses a silent default."""
    cands = [f for f in inv["files"] if f["class"] == "deck_candidate" and f["probe"].get("ok")]
    if not cands:
        return None, None

    # an explicit path named by case.json wins
    declared = json.dumps(case, ensure_ascii=False).lower()
    declared_hits = [c for c in cands if Path(c["rel"]).name.lower() in declared]
    if len(declared_hits) == 1:
        tpl = declared_hits[0]
        rest = [c for c in cands if c is not tpl]
        deck = max(rest, key=lambda c: c["probe"]["slides"]) if rest else None
        return tpl["rel"], (deck["rel"] if deck else None)

    if len(cands) == 1:
        return cands[0]["rel"], None

    def tpl_score(c: dict) -> tuple:
        name = Path(c["rel"]).name.lower()
        name_hit = any(k in name for k in ("template", "master", "模板", "theme", "layout"))
        # a template is: named like one, or has many layouts and almost no slides
        few_slides = c["probe"]["slides"] <= 2
        many_layouts = c["probe"]["layouts"] >= 5
        return (name_hit, few_slides and many_layouts, -c["probe"]["slides"])

    ranked = sorted(cands, key=tpl_score, reverse=True)
    tpl = ranked[0]
    rest = [c for c in cands if c is not tpl]
    deck = max(rest, key=lambda c: c["probe"]["slides"]) if rest else None
    return tpl["rel"], (deck["rel"] if deck else None)


# --------------------------------------------------------------------------
# paper extraction
# --------------------------------------------------------------------------

CAP_FIG = re.compile(r"^\s*(fig(?:ure)?\.?\s*|图\s*)(\d{1,2})\s*([a-z])?\b[:.\u3001]?", re.I)
CAP_TAB = re.compile(r"^\s*(tab(?:le)?\.?\s*|表\s*)(\d{1,2})\s*([a-z])?\b[:.\u3001]?", re.I)
HEAD_NUM = re.compile(r"^\s*(\d{1,2}(?:\.\d{1,2}){0,3})\.?\s+([A-Z\u4e00-\u9fff][^\n]{2,80})$")
HEAD_WORD = re.compile(
    r"^\s*(abstract|introduction|background|related work|methods?|materials and methods|"
    r"results?|discussion|conclusions?|limitations?|acknowledg\w*|references|摘要|引言|方法|结果|讨论|结论|参考文献)\s*:?\s*$",
    re.I,
)


def page_lines(text: str) -> list[str]:
    return [ln.rstrip() for ln in (text or "").split("\n")]


def collect_captions(page_texts: list[str], pattern: re.Pattern) -> list[dict]:
    """Find caption blocks. A caption starts at a line beginning with the label and
    absorbs following lines until a blank line, a new caption, or 400 chars."""
    found: list[dict] = []
    for pi, text in enumerate(page_texts, start=1):
        lines = page_lines(text)
        i = 0
        while i < len(lines):
            m = pattern.match(lines[i])
            if not m:
                i += 1
                continue
            label = norm_ws(lines[i][: m.end()].rstrip(":.,、"))
            num = m.group(2)
            sub = (m.group(3) or "").lower()
            buf = [lines[i]]
            j = i + 1
            while j < len(lines) and len(" ".join(buf)) < 400:
                nxt = lines[j]
                if not nxt.strip():
                    break
                if pattern.match(nxt):
                    break
                if HEAD_NUM.match(nxt) or HEAD_WORD.match(nxt):
                    break
                buf.append(nxt)
                j += 1
            cap = norm_ws(" ".join(buf))
            found.append(
                {"page": pi, "number": num, "sub": sub, "label": label, "caption": cap, "line_index": i}
            )
            i = j
    # dedupe by (number, sub) keeping the longest caption
    best: dict[tuple, dict] = {}
    for f in found:
        key = (f["number"], f["sub"])
        if key not in best or len(f["caption"]) > len(best[key]["caption"]):
            best[key] = f
    return sorted(best.values(), key=lambda f: (int(f["number"]), f["sub"]))


def detect_sections(page_texts: list[str]) -> list[dict]:
    out: list[dict] = []
    seen: set[str] = set()
    for pi, text in enumerate(page_texts, start=1):
        for ln in page_lines(text):
            s = ln.strip()
            if not s or len(s) > 90:
                continue
            m = HEAD_NUM.match(s) or HEAD_WORD.match(s)
            if not m:
                continue
            title = norm_ws(s)
            key = title.lower()
            if key in seen:
                continue
            seen.add(key)
            out.append(
                {
                    "id": f"S{len(out) + 1}",
                    "title": title,
                    "page": pi,
                    "level": title.count(".") + 1 if HEAD_NUM.match(s) else 1,
                    "text_span": None,
                }
            )
    return out


def figure_bbox(pg, caption_top: float, caption_x0: float, caption_x1: float):
    """Best-effort bbox of the artwork that belongs to a caption. Returns
    (bbox_or_None, confidence, how)."""
    W, H = float(pg.width), float(pg.height)
    left = max(0.0, min(caption_x0, 56.0))
    right = min(W, max(caption_x1, W - 56.0))

    # 1) embedded image objects above the caption
    try:
        imgs = [
            im
            for im in (pg.images or [])
            if float(im.get("top", 0)) < caption_top - 1 and float(im.get("bottom", 0)) < caption_top + 40
        ]
    except Exception:  # noqa: BLE001
        imgs = []
    if imgs:
        x0 = min(float(i["x0"]) for i in imgs)
        x1 = max(float(i["x1"]) for i in imgs)
        top = min(float(i["top"]) for i in imgs)
        bot = max(float(i["bottom"]) for i in imgs)
        if (x1 - x0) > 40 and (bot - top) > 40:
            return [x0, top, x1, bot], 0.9, "embedded-image-bbox"

    # 2) the vertical band between the last text line above and the caption
    try:
        words = pg.extract_words() or []
    except Exception:  # noqa: BLE001
        words = []
    band_words = [
        w
        for w in words
        if float(w["x1"]) > left - 2 and float(w["x0"]) < right + 2 and float(w["bottom"]) < caption_top - 1
    ]
    if band_words:
        band_bottom = max(float(w["bottom"]) for w in band_words)
        gap_top = min(float(w["top"]) for w in band_words if float(w["bottom"]) >= band_bottom - 3)
    else:
        band_bottom, gap_top = 0.0, 0.0

    regions = []
    try:
        regions = [r for r in (pg.rects or []) if (float(r["x1"]) - float(r["x0"])) > 40]
    except Exception:  # noqa: BLE001
        regions = []
    if regions:
        above = [r for r in regions if float(r["bottom"]) <= caption_top + 2]
        if above:
            x0 = min(float(r["x0"]) for r in above)
            x1 = max(float(r["x1"]) for r in above)
            top = min(float(r["top"]) for r in above)
            bot = max(float(r["bottom"]) for r in above)
            if (bot - top) > 40:
                return [x0, top, x1, bot], 0.8, "vector-region-bbox"

    top = max(0.0, band_bottom if band_bottom else 0.0)
    bot = max(top + 20.0, caption_top - 4.0)
    if bot - top < 30:
        top = max(0.0, caption_top - max(120.0, 0.28 * H))
    if bot - top < 30:
        return None, 0.0, "no-region"
    return [left, top, right, bot], 0.45, "caption-anchored-band"


def render_page_crop(path: Path, page_no: int, bbox, dpi: int, out_png: Path):
    """Rasterise one page region to PNG. Returns (ok, px_size, how)."""
    if pdfium is None or PILImage is None:
        return False, None, "pypdfium2/Pillow unavailable"
    try:
        doc = pdfium.PdfDocument(str(path))
        page = doc[page_no - 1]
        scale = dpi / 72.0
        bitmap = page.render(scale=scale)
        img = bitmap.to_pil().convert("RGB")
    except Exception as exc:  # noqa: BLE001
        return False, None, f"render failed: {exc}"
    if bbox:
        try:
            x0, y0, x1, y1 = [float(v) for v in bbox]
        except Exception:  # noqa: BLE001
            x0 = y0 = 0.0
            x1, y1 = img.size[0] / scale, img.size[1] / scale
    else:
        x0 = y0 = 0.0
        x1, y1 = img.size[0] / scale, img.size[1] / scale
    pad = 6
    cx0 = max(0, int((x0 - pad) * scale))
    cy0 = max(0, int((y0 - pad) * scale))
    cx1 = min(img.size[0], int((x1 + pad) * scale))
    cy1 = min(img.size[1], int((y1 + pad) * scale))
    if cx1 - cx0 < 20 or cy1 - cy0 < 20:
        return False, None, "degenerate crop"
    out_png.parent.mkdir(parents=True, exist_ok=True)
    crop = img.crop((cx0, cy0, cx1, cy1))
    crop.save(out_png)
    return True, list(crop.size), "pypdfium2-page-crop"


def extract_tables(path: Path, page_texts: list[str]) -> tuple[list[dict], list[str]]:
    captions = collect_captions(page_texts, CAP_TAB)
    tables: list[dict] = []
    notes: list[str] = []
    raw_tables: dict[int, list] = {}
    if pdfplumber is not None:
        try:
            with pdfplumber.open(str(path)) as pdf:
                for pi, pg in enumerate(pdf.pages, start=1):
                    try:
                        raw_tables[pi] = pg.find_tables() or []
                    except Exception:  # noqa: BLE001
                        raw_tables[pi] = []
        except Exception as exc:  # noqa: BLE001
            notes.append(f"table extraction failed: {exc}")

    for cap in captions:
        cells, got = [], False
        for t in raw_tables.get(cap["page"], []):
            try:
                data = t.extract() or []
            except Exception:  # noqa: BLE001
                data = []
            if data and len(data) >= 1:
                cells = [[("" if c is None else str(c)) for c in row] for row in data]
                got = True
                break
        tables.append(
            {
                "id": f"T{cap['number']}{cap['sub']}",
                "label": cap["label"],
                "page": cap["page"],
                "caption": cap["caption"],
                "span_text": norm_ws(
                    cap["caption"] + " " + " ".join(" | ".join(r) for r in cells)
                ),
                "cells": cells,
                "n_rows": len(cells),
                "n_cols": max((len(r) for r in cells), default=0),
                "cells_extracted": got,
            }
        )
    if captions and not any(t["cells_extracted"] for t in tables):
        notes.append(
            f"{len(tables)} table caption(s) found but no cell grid could be extracted; "
            "table content stays in span_text only"
        )
    return tables, notes


def extract_equations(page_texts: list[str]) -> list[dict]:
    eqs: list[dict] = []
    pat = re.compile(r"(?:^|\n)\s*\((\d{1,2})\)\s*$", re.M)
    for pi, text in enumerate(page_texts, start=1):
        for m in pat.finditer(text or ""):
            eqs.append({"id": f"E{m.group(1)}", "label": f"Eq. {m.group(1)}", "page": pi, "text": norm_ws(m.group(0))})
    return eqs


def build_paper(rel: str, path: Path, page_texts: list[str], assets_dir: Path, dpi: int,
                want_assets: bool) -> tuple[dict, list[str], list[str]]:
    """Returns (paper, uncertainty, notes)."""
    uncertainty: list[str] = []
    notes: list[str] = []

    parts: list[str] = []
    page_spans: list[list[int]] = []
    offset = 0
    for t in page_texts:
        nt = norm_ws(t)
        start = offset
        parts.append(nt)
        offset += len(nt)
        page_spans.append([start, offset])
        parts.append(" ")
        offset += 1
    full_text = "".join(parts)

    sections = detect_sections(page_texts)
    for idx, sec in enumerate(sections):
        pos = full_text.find(norm_ws(sec["title"]))
        if pos < 0:
            sec["text_span"] = None
            continue
        end = len(full_text)
        for later in sections[idx + 1:]:
            lp = full_text.find(norm_ws(later["title"]), pos + len(sec["title"]))
            if lp > pos:
                end = lp
                break
        sec["text_span"] = [pos, end]
    if not sections:
        uncertainty.append("no section headings detected; section locators are unavailable")

    paragraphs: list[dict] = []
    for pi, t in enumerate(page_texts, start=1):
        for chunk in re.split(r"\n\s*\n", t or ""):
            c = norm_ws(chunk)
            if len(c) >= 40:
                paragraphs.append({"id": f"P{len(paragraphs) + 1}", "page": pi, "text": c})
    if not paragraphs:
        uncertainty.append("no paragraphs >= 40 chars were extracted")

    # ---- figures
    figs: list[dict] = []
    fig_notes: list[str] = []
    fig_caps = collect_captions(page_texts, CAP_FIG)
    if want_assets and fig_caps and pdfplumber is not None and pdfium is not None:
        try:
            with pdfplumber.open(str(path)) as pdf:
                for cap in fig_caps:
                    pg = pdf.pages[cap["page"] - 1]
                    cap_top, cap_x0, cap_x1 = None, 56.0, float(pg.width) - 56.0
                    try:
                        for w in pg.extract_words() or []:
                            if CAP_FIG.match(str(w.get("text", ""))) or (
                                cap_top is None and norm_ws(str(w.get("text", ""))) in {"Figure", "Fig.", "Fig"}
                            ):
                                cap_top = float(w["top"])
                                cap_x0 = float(w["x0"])
                                cap_x1 = float(pg.width) - cap_x0
                                break
                    except Exception:  # noqa: BLE001
                        cap_top = None
                    bbox, conf, how = (None, 0.0, "ambiguous-caption-anchor")
                    if cap_top is not None:
                        bbox, conf, how = figure_bbox(pg, cap_top, cap_x0, cap_x1)
                    png = assets_dir / f"fig-F{cap['number']}{cap['sub']}.png"
                    ok, px, why = (False, None, "not attempted")
                    if bbox:
                        ok, px, why = render_page_crop(path, cap["page"], bbox, dpi, png)
                    figs.append(
                        {
                            "id": f"F{cap['number']}{cap['sub']}",
                            "label": cap["label"],
                            "page": cap["page"],
                            "caption": cap["caption"],
                            "span_text": cap["caption"],
                            "kind": "unknown",
                            "asset_path": str(png.resolve()).replace("\\", "/") if ok else None,
                            "asset_source": "page-crop" if ok else "none",
                            "asset_px": px,
                            "bbox": bbox,
                            "bbox_method": how,
                            "confidence": conf if ok else 0.0,
                            "rasterised": bool(ok),
                        }
                    )
                    if not ok:
                        fig_notes.append(f"F{cap['number']}{cap['sub']}: no artwork crop ({why})")
        except Exception as exc:  # noqa: BLE001
            fig_notes.append(f"figure asset pass failed: {exc}")
    else:
        for cap in fig_caps:
            figs.append(
                {
                    "id": f"F{cap['number']}{cap['sub']}",
                    "label": cap["label"],
                    "page": cap["page"],
                    "caption": cap["caption"],
                    "span_text": cap["caption"],
                    "kind": "unknown",
                    "asset_path": None,
                    "asset_source": "none",
                    "asset_px": None,
                    "bbox": None,
                    "bbox_method": "assets-not-requested",
                    "confidence": 0.0,
                    "rasterised": False,
                }
            )

    if fig_caps and not any(f["asset_path"] for f in figs):
        uncertainty.append(
            "figure captions were found but no artwork asset could be produced; "
            "pages will cite captions only (never invented imagery)"
        )
    for n in fig_notes:
        notes.append(n)

    if any(f["asset_source"] == "page-crop" for f in figs):
        uncertainty.append(
            "figure assets are rasterised page crops (source fidelity: page-crop), not the original "
            "embedded vector/raster objects; this is disclosed per figure in `asset_source`"
        )

    tables, tab_notes = extract_tables(path, page_texts) if want_assets else (
        [{"id": f"T{c['number']}{c['sub']}", "label": c["label"], "page": c["page"],
          "caption": c["caption"], "span_text": c["caption"], "cells": [], "n_rows": 0,
          "n_cols": 0, "cells_extracted": False} for c in collect_captions(page_texts, CAP_TAB)],
        [],
    )
    notes.extend(tab_notes)

    full_sample = full_text[:20000]
    paper = {
        "source_rel": rel,
        "source_sha256": sha256_file(path),
        "page_count": len(page_texts),
        "language": detect_language(full_sample),
        "text": full_text,
        "page_texts": [norm_ws(t) for t in page_texts],
        "pages": [{"page": i + 1, "text_span": sp} for i, sp in enumerate(page_spans)],
        "sections": sections,
        "paragraphs": paragraphs,
        "figures": figs,
        "tables": tables,
        "equations": extract_equations(page_texts),
        "text_chars": sum(len(t) for t in page_texts),
    }
    return paper, uncertainty, notes


# --------------------------------------------------------------------------
# constraints
# --------------------------------------------------------------------------

NUM_UNIT = re.compile(
    r"(\d{1,3})\s*(?:[-–~到至]\s*(\d{1,3}))?\s*(?:slides?|pages?|页|张)"
    r"|(?:slides?|pages?|页数|张数)\s*[:：]?\s*(?:≤|<=|at most|最多|不超过|no more than)?\s*(\d{1,3})",
    re.I,
)


def build_constraints(case: dict, task_md: str, template_rel, deck_rel, inv: dict) -> dict:
    unknown: list[str] = []
    hints: list[str] = []

    def pick(*keys):
        for k in keys:
            if k in case and case[k] not in (None, "", [], {}):
                return case[k]
        # case-insensitive + nested
        for parent in (case, case.get("constraints") or {}, case.get("inputs") or {}):
            if not isinstance(parent, dict):
                continue
            for k, v in parent.items():
                if any(str(k).lower() == kk.lower() for kk in keys) and v not in (None, "", [], {}):
                    return v
        return None

    audience = pick("audience", "听众", "target_audience")
    duration = pick("duration_min", "duration", "minutes", "时长", "time_limit_min")
    slide_max = pick("slide_count_max", "slides", "slide_count", "max_slides", "页数", "num_slides")
    language = pick("language", "lang", "语言")
    oc = pick("output_contract") or {}

    if isinstance(slide_max, str):
        m = re.search(r"\d{1,3}", slide_max)
        slide_max = int(m.group(0)) if m else None
    if isinstance(duration, str):
        m = re.search(r"\d{1,4}", duration)
        duration = int(m.group(0)) if m else None

    for label, val in (("audience", audience), ("duration_min", duration), ("slide_count_max", slide_max),
                       ("language", language)):
        if val in (None, ""):
            unknown.append(label)

    if not isinstance(oc, dict) or not oc:
        hints.append("case.json declares no output_contract template; result.json will use the documented default key set")
    if not template_rel:
        unknown.append("template_rel")
        hints.append("no editable template found in the case input")

    # free-text hints from task.md
    for m in NUM_UNIT.finditer(task_md or ""):
        hits = [g for g in m.groups() if g]
        if hits:
            hints.append("task.md slide-count hint: " + " ".join(hits))
    for kw, label in (("audience", "audience"), ("听众", "audience"), ("时长", "duration_min"),
                      ("模板", "template"), ("font", "fonts"), ("字体", "fonts")):
        if kw.lower() in (task_md or "").lower():
            hints.append(f"task.md mentions {label}")

    return {
        "case_id": case.get("case_id") or case.get("id") or "UNKNOWN-CASE",
        "audience": audience,
        "duration_min": duration,
        "slide_count_max": slide_max,
        "slide_count_min": pick("slide_count_min", "min_slides"),
        "language": language or (inv.get("language") if isinstance(inv, dict) else None),
        "template_rel": template_rel,
        "starting_deck_rel": deck_rel,
        "output_contract": oc if isinstance(oc, dict) else {},
        "raw_hints": hints,
        "unknowns": sorted(set(unknown)),
    }


# --------------------------------------------------------------------------
# driver
# --------------------------------------------------------------------------


def resolve_input(explicit: str | None) -> Path:
    if explicit:
        return Path(explicit).resolve()
    env = os.environ.get("CASE_INPUT")
    if env and Path(env).exists():
        return Path(env).resolve()
    for cand in ("/input", "input"):
        p = Path(cand)
        if p.exists():
            return p.resolve()
    return Path.cwd().resolve()


def run(input_dir: Path, work: Path, out: Path, dpi: int, want_assets: bool = True) -> dict:
    work.mkdir(parents=True, exist_ok=True)
    out.mkdir(parents=True, exist_ok=True)
    assets = work / "assets"

    inv = discover(input_dir)
    json_dump(work / "source_inventory.json", inv)

    case_path = input_dir / "case.json"
    case: dict = {}
    if case_path.exists():
        try:
            case = json.loads(case_path.read_text(encoding="utf-8"))
        except Exception as exc:  # noqa: BLE001
            case = {"_parse_error": str(exc)}
        json_dump(work / "case.json", case)

    task_md = ""
    for cand in (input_dir / "task.md", input_dir / "instruction.md"):
        if cand.exists():
            task_md = read_text_any(cand)
            break

    # Stage an authored page plan that shipped WITH the case, so `outline.py` finds it at
    # the documented location `work/content.json` (CONTRACT §4.4). An already-present
    # `work/content.json` is authoritative and is NEVER overwritten: that file is the
    # agent-authored artefact, whereas a case-supplied one is merely an input. Without this
    # step the pipeline silently fell back to autoplan and ignored the authored plan
    # (found while running the project's own example end to end).
    staged: list[str] = []
    for name in ("content.json",):
        src = input_dir / name
        dst = work / name
        if src.exists() and not dst.exists():
            try:
                shutil.copyfile(src, dst)
                staged.append(name)
            except OSError as exc:  # noqa: BLE001
                json_dump(work / "ingest_notes.json", {"staging_error": f"{name}: {exc}"})

    template_rel, deck_rel = choose_decks(inv, case)
    constraints = build_constraints(case, task_md, template_rel, deck_rel, inv)

    uncertainty: list[str] = []
    notes: list[str] = []
    papers: list[dict] = []

    pdfs = [f for f in inv["files"] if f["class"] == "paper_pdf"]
    unreadable = [f for f in inv["files"] if f["class"] == "pdf_unreadable"]
    for f in unreadable:
        uncertainty.append(
            f"{f['rel']}: no extractable text (encrypted={f['probe'].get('encrypted')}); "
            "treated as visual input, content must be read from rendered pages"
        )

    if not pdfs and not unreadable:
        # fall back to other research material
        others = [f for f in inv["files"] if f["class"] in {"paper_other", "text"}]
        for f in others[:3]:
            p = Path(f["abs"])
            if f["ext"] == ".docx" and DOCX is not None:
                try:
                    d = DOCX.Document(str(p))
                    txt = "\n\n".join(par.text for par in d.paragraphs)
                except Exception:  # noqa: BLE001
                    txt = ""
            else:
                txt = read_text_any(p)
            if len(norm_ws(txt)) < 200:
                continue
            page_texts = [txt]
            paper, unc, nt = build_paper(f["rel"], p, page_texts, assets, dpi, want_assets=False)
            paper["source_kind"] = "text-material"
            uncertainty.extend(unc)
            notes.extend(nt)
            papers.append(paper)
        if not papers:
            uncertainty.append("no readable research material was found in the case input")

    for f in pdfs:
        p = Path(f["abs"])
        page_texts = f["probe"].get("page_texts") or []
        if not page_texts:
            pr = probe_pdf(p)
            page_texts = pr["page_texts"]
        paper, unc, nt = build_paper(f["rel"], p, page_texts, assets, dpi, want_assets)
        paper["source_kind"] = "pdf"
        uncertainty.extend(unc)
        notes.extend(nt)
        papers.append(paper)

    for f in unreadable:
        p = Path(f["abs"])
        n = f["probe"].get("pages") or 0
        if want_assets and n:
            page_texts = [""] * n
            paper, unc, nt = build_paper(f["rel"], p, page_texts, assets, dpi, want_assets=False)
            # no caption-based figures can exist; every page becomes its own visual
            paper["figures"] = []
            for i in range(1, n + 1):
                png = assets / f"page-{i:02d}.png"
                ok, px, why = render_page_crop(p, i, None, dpi, png)
                if ok:
                    paper["figures"].append(
                        {
                            "id": f"PAGE{i}", "label": f"Page {i}", "page": i,
                            "caption": f"rendered page {i} (no extractable text)",
                            "span_text": "", "kind": "page-image",
                            "asset_path": str(png.resolve()).replace("\\", "/"), "asset_source": "page-crop",
                            "asset_px": px, "bbox": None, "bbox_method": "full-page",
                            "confidence": 0.5, "rasterised": True,
                        }
                    )
            paper["source_kind"] = "pdf-visual-only"
            uncertainty.extend(unc)
            notes.extend(nt)
            papers.append(paper)

    if papers:
        merge = papers[0]
        if len(papers) > 1:
            merge = {
                "source_rel": papers[0]["source_rel"],
                "source_sha256": papers[0]["source_sha256"],
                "page_count": sum(p["page_count"] for p in papers),
                "language": papers[0]["language"],
                "text": papers[0]["text"],
                "page_texts": papers[0]["page_texts"],
                "pages": papers[0]["pages"],
                "sections": papers[0]["sections"],
                "paragraphs": papers[0]["paragraphs"],
                "figures": [x for p in papers for x in p["figures"]],
                "tables": [x for p in papers for x in p["tables"]],
                "equations": [x for p in papers for x in p["equations"]],
                "text_chars": sum(p["text_chars"] for p in papers),
                "additional_sources": [p["source_rel"] for p in papers[1:]],
                "source_kind": "mixed",
            }
        json_dump(work / "paper.json", merge)
    else:
        json_dump(work / "paper.json", {"source_rel": None, "page_count": 0, "text": "",
                                        "page_texts": [], "pages": [], "sections": [],
                                        "paragraphs": [], "figures": [], "tables": [],
                                        "equations": [], "text_chars": 0})

    json_dump(work / "constraints.json", constraints)
    json_dump(work / "ingest_notes.json", {"uncertainty": uncertainty, "notes": notes})

    status = "ok"
    if uncertainty:
        status = "partial"
    return {
        "status": status,
        "input": str(input_dir),
        "files": len(inv["files"]),
        "paper_pdfs": len(pdfs),
        "unreadable_pdfs": len(unreadable),
        "pages": papers[0]["page_count"] if papers else 0,
        "figures": len(papers[0]["figures"]) if papers else 0,
        "tables": len(papers[0]["tables"]) if papers else 0,
        "sections": len(papers[0]["sections"]) if papers else 0,
        "template": template_rel,
        "starting_deck": deck_rel,
        "staged_into_work": staged,
        "uncertainty": uncertainty,
        "notes": notes,
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="ingest.py", description="case discovery + paper extraction")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("run", help="discover the case input and extract the paper")
    p.add_argument("--input", default=None)
    p.add_argument("--work", default=os.environ.get("CASE_WORK", "/app/work"))
    p.add_argument("--out", default=os.environ.get("CASE_OUT", "/app/output"))
    p.add_argument("--dpi", type=int, default=200)
    p.add_argument("--no-assets", action="store_true", help="skip figure/table asset extraction")
    p = sub.add_parser("probe", help="only list what the input contains")
    p.add_argument("--input", default=None)
    a = ap.parse_args(argv)

    if a.cmd == "probe":
        root = resolve_input(a.input)
        inv = discover(root)
        print(json.dumps({"root": str(root), "files": [
            {"rel": f["rel"], "class": f["class"], "reason": f["reason"]} for f in inv["files"]]},
            ensure_ascii=False, indent=2))
        return EXIT_OK

    try:
        res = run(resolve_input(a.input), Path(a.work), Path(a.out), a.dpi,
                  want_assets=not a.no_assets)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "failed", "error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False))
        return EXIT_FAILED
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return EXIT_OK if res["status"] == "ok" else EXIT_PARTIAL


if __name__ == "__main__":
    raise SystemExit(main())
