#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""render.py -- real PDF + one PNG per slide (CONTRACT §4.7, §6 I, §8, §9).

Primary path
------------
Locate LibreOffice/``soffice`` (``$SOFFICE`` -> ``PATH`` -> the usual install
directories), convert ``deck.pptx`` to ``deck.pdf`` headless, then rasterise
every PDF page with ``pypdfium2``.  ``method="soffice"``,
``faithful_pptx_render=true``.

Fallback path (the one that actually runs on this machine -- soffice is absent)
------------------------------------------------------------------------------
Rasterise ``work/layout_model.json`` -- the *same* geometry model that deck.py
authored the .pptx from, including the same text metrics -- with
``matplotlib.backends.backend_pdf.PdfPages`` (vector text, TrueType subsets) and
write the PNGs.  ``method="internal-layout"``, ``faithful_pptx_render=false``,
plus an explicit uncertainty string.  A fallback render is never described as a
PowerPoint render, and the report always describes the artefact that was really
produced.

Outputs
-------
``out/deck.pdf``, ``out/preview/slide-NN.png``, ``work/render_report.json``
(§4.7 key set exactly: method, faithful_pptx_render, pdf, pdf_pages, pngs,
png_dpi, fonts{embedded,missing,fallback_used}, fallbacks).

CLI (CONTRACT §8): one JSON object on stdout.
    python render.py run --work W --out O [--dpi N]
    python render.py probe
exit 0 ok / 1 partial (page-count mismatch or missing artefacts) / 2 usage / 3 failed.
"""

from __future__ import annotations

import glob
import json
import math
import os
import platform
import shutil
import subprocess
import sys

sys.dont_write_bytecode = True

# --------------------------------------------------------------------------
# guarded imports -- CONTRACT §9
# --------------------------------------------------------------------------
MATPLOTLIB_OK = False
MATPLOTLIB_ERR = None
plt = None
PdfPages = None
try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as _plt
    from matplotlib.backends.backend_pdf import PdfPages as _PdfPages

    plt = _plt
    PdfPages = _PdfPages
    MATPLOTLIB_OK = True
except Exception as _e:
    MATPLOTLIB_ERR = repr(_e)

PDFIUM_OK = False
PDFIUM_ERR = None
try:
    import pypdfium2 as pdfium

    PDFIUM_OK = True
except Exception as _e:
    pdfium = None
    PDFIUM_ERR = repr(_e)

PYPDF_OK = False
PYPDF_ERR = None
try:
    from pypdf import PdfReader

    PYPDF_OK = True
except Exception as _e:
    PdfReader = None
    PYPDF_ERR = repr(_e)

PIL_OK = False
PIL_ERR = None
try:
    from PIL import Image

    PIL_OK = True
except Exception as _e:
    Image = None
    PIL_ERR = repr(_e)

NUMPY_OK = False
try:
    import numpy as _np

    NUMPY_OK = True
except Exception:
    _np = None

# same text metrics as deck.py so the preview cannot drift from the deck
_METRICS_FROM_DECK = False
try:
    _here = os.path.dirname(os.path.abspath(__file__))
    if _here not in sys.path:
        sys.path.insert(0, _here)
    import deck as deck_mod  # type: ignore

    wrap_text_lines = deck_mod.wrap_text_lines
    text_width_pt = deck_mod.text_width_pt
    MARGIN_INSET_PT = deck_mod.MARGIN_INSET_PT
    TOP_BOTTOM_INSET_PT = deck_mod.TOP_BOTTOM_INSET_PT
    LINE_SPACING = deck_mod.LINE_SPACING
    _METRICS_FROM_DECK = True
except Exception:  # pragma: no cover - keeps render.py standalone
    def _adv(ch):
        o = ord(ch)
        if ch == " ":
            return 0.28
        if o < 128:
            if ch in "iljItf.,:;'|!()[]{}/\\":
                return 0.30
            if ch in "mwMW@%":
                return 0.90
            if ch.isupper():
                return 0.68
            return 0.53
        if 0x2E80 <= o <= 0x9FFF or 0xFF00 <= o <= 0xFF60 or 0x3000 <= o <= 0x303F:
            return 1.00
        if 0x2000 <= o <= 0x206F:
            return 0.45
        return 0.62

    def text_width_pt(text, font_pt):
        return sum(_adv(c) for c in str(text or "")) * float(font_pt)

    def wrap_text_lines(text, avail_w_pt, font_pt):
        lines = []
        for seg in str(text or "").split("\n"):
            cur = ""
            for w in seg.split(" "):
                trial = w if not cur else cur + " " + w
                if cur and text_width_pt(trial, font_pt) > avail_w_pt:
                    lines.append(cur)
                    cur = w
                else:
                    cur = trial
            lines.append(cur)
        return lines or [""]

    MARGIN_INSET_PT = 7.2
    TOP_BOTTOM_INSET_PT = 3.6
    LINE_SPACING = 1.22

DEFAULT_DPI = 144
SOFFICE_TIMEOUT_S = 240

_CJK = "".join(chr(c) for c in range(0x3400, 0x9FFF)) + \
       "".join(chr(c) for c in range(0x3040, 0x30FF))


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def read_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return default


def write_json(path, obj):
    d = os.path.dirname(os.path.abspath(path))
    if d:
        os.makedirs(d, exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    return path


def find_soffice():
    """[$SOFFICE, PATH, common install dirs] -> (path, how) or (None, searched)."""
    searched = []
    env = os.environ.get("SOFFICE")
    if env:
        searched.append("$SOFFICE=%s" % env)
        if os.path.isfile(env):
            return env, "$SOFFICE"
        cand = os.path.join(env, "soffice.exe") if os.path.isdir(env) else None
        if cand and os.path.isfile(cand):
            return cand, "$SOFFICE(dir)"
    for name in ("soffice", "soffice.exe", "soffice.bin", "libreoffice"):
        p = shutil.which(name)
        searched.append("PATH:%s" % name)
        if p:
            return p, "PATH"
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        r"C:\Program Files\LibreOffice 7\program\soffice.exe",
        r"C:\Program Files\LibreOffice 24.2\program\soffice.exe",
        "/usr/bin/soffice", "/usr/local/bin/soffice", "/opt/libreoffice/program/soffice",
        "/snap/bin/libreoffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]
    for c in candidates:
        searched.append(c)
        if os.path.isfile(c):
            return c, "common-install-path"
    return None, ", ".join(searched)


def find_deck(work, out):
    for root in (out, work):
        if root and os.path.isdir(root):
            hits = sorted(glob.glob(os.path.join(root, "*.pptx")))
            if hits:
                return hits[0]
    return None


def find_model(work, out):
    for root in (work, out):
        if root:
            p = os.path.join(root, "layout_model.json")
            if os.path.isfile(p):
                return p
    return None


# --------------------------------------------------------------------------
# fonts
# --------------------------------------------------------------------------
def font_available(name):
    if not MATPLOTLIB_OK or not name:
        return False
    try:
        from matplotlib import font_manager as fm
        fm.findfont(fm.FontProperties(family=name), fallback_to_default=False)
        return True
    except Exception:
        return False


def font_chain(theme_minor, theme_major, needs_cjk):
    """Return (chain, missing, fallback_used) for matplotlib's family list."""
    candidates = []
    for c in (theme_minor, theme_major):
        if c and c not in candidates:
            candidates.append(c)
    if needs_cjk:
        for c in ("Noto Sans SC", "Microsoft YaHei", "Noto Sans CJK SC",
                  "Source Han Sans SC", "SimHei", "SimSun"):
            if c not in candidates:
                candidates.append(c)
    for c in ("DejaVu Sans", "Arial", "Liberation Sans"):
        if c not in candidates:
            candidates.append(c)
    chain, missing = [], []
    for c in candidates:
        if font_available(c):
            chain.append(c)
        else:
            missing.append(c)
    if not chain:
        chain = ["DejaVu Sans"]          # always bundled with matplotlib
    themed = {theme_minor, theme_major} - {None, ""}
    # only report a font as missing when it is one the template actually asks for,
    # or a CJK face we needed; generic fallback candidates are noise
    generic = {"DejaVu Sans", "Arial", "Liberation Sans"}
    missing = [m for m in missing if m in themed or (needs_cjk and m not in generic)]
    fallback_used = [c for c in chain if c not in themed]
    return chain, missing, fallback_used


def needs_cjk(model):
    for page in (model.get("pages") or []):
        for box in page.get("boxes") or []:
            texts = [box.get("text")] if box.get("kind") == "title" else []
            for it in box.get("items") or []:
                texts.append(it.get("text"))
            for row in (box.get("rows") or []):
                texts.extend(row)
            for t in texts:
                if t and any(ch in _CJK for ch in str(t)):
                    return True
    return False


# --------------------------------------------------------------------------
# PDF introspection
# --------------------------------------------------------------------------
def pdf_page_count(path):
    """(pages|None, reason) -- read back with pypdf; never guesses."""
    if not PYPDF_OK:
        return None, "pypdf unavailable: %s" % PYPDF_ERR
    try:
        return len(PdfReader(path).pages), None
    except Exception as e:
        return None, "pypdf failed: %r" % (e,)


def pdf_fonts(path):
    """(embedded[], all[], reason) -- which fonts are actually embedded."""
    embedded, allf, reason = [], [], None
    if not PYPDF_OK:
        return embedded, allf, "pypdf unavailable: %s" % PYPDF_ERR
    try:
        reader = PdfReader(path)
        seen = {}
        for page in reader.pages:
            try:
                res = page.get("/Resources")
                if res is None:
                    continue
                res = res.get_object() if hasattr(res, "get_object") else res
                fonts = res.get("/Font")
                if fonts is None:
                    continue
                fonts = fonts.get_object() if hasattr(fonts, "get_object") else fonts
                for key in list(fonts.keys()):
                    try:
                        f = fonts[key]
                        f = f.get_object() if hasattr(f, "get_object") else f
                        base = str(f.get("/BaseFont") or key)
                        desc = f.get("/FontDescriptor")
                        if desc is None:
                            # Type0 fonts keep the descriptor on the CIDFont
                            df = f.get("/DescendantFonts")
                            if df is not None:
                                df = df.get_object() if hasattr(df, "get_object") else df
                                cid = df[0]
                                cid = cid.get_object() if hasattr(cid, "get_object") else cid
                                desc = cid.get("/FontDescriptor")
                        emb = False
                        if desc is not None:
                            desc = desc.get_object() if hasattr(desc, "get_object") else desc
                            emb = any(k in desc for k in
                                      ("/FontFile", "/FontFile2", "/FontFile3"))
                        seen[base] = emb
                    except Exception:
                        continue
            except Exception:
                continue
        allf = sorted(seen.keys())
        embedded = sorted([k for k, v in seen.items() if v])
        reason = "no /Font dictionary found" if not seen else None
    except Exception as e:
        reason = "font scan failed: %r" % (e,)
    return embedded, allf, reason


def png_size(path):
    if not PIL_OK:
        return None
    try:
        with Image.open(path) as im:
            return [im.width, im.height]
    except Exception:
        return None


# --------------------------------------------------------------------------
# drawing: the internal-layout model renderer
# --------------------------------------------------------------------------
def _draw_title(ax, box, chain):
    rect = box.get("rect") or [0, 0, 900, 60]
    l, t, w, h = rect
    fpt = float(box.get("font_pt") or 28.0)
    align = box.get("align") or "l"
    lines = wrap_text_lines(box.get("text") or "", max(1.0, w - 2 * MARGIN_INSET_PT), fpt)
    y = t + TOP_BOTTOM_INSET_PT
    for ln in lines:
        if ln.strip():
            if align == "ctr":
                ax.text(l + w / 2.0, y, ln, fontsize=fpt, ha="center", va="top",
                        family=chain, color="black")
            else:
                ax.text(l + MARGIN_INSET_PT, y, ln, fontsize=fpt, ha="left", va="top",
                        family=chain, color="black")
        y += fpt * LINE_SPACING


def _draw_body(ax, box, chain):
    rect = box.get("rect") or [0, 0, 900, 400]
    l, t, w, h = rect
    y = t + TOP_BOTTOM_INSET_PT
    for it in box.get("items") or []:
        fpt = float(it.get("font_pt") or 18.0)
        marl = float(it.get("marL_pt") or 0.0)
        avail = max(1.0, w - 2 * MARGIN_INSET_PT - marl)
        lines = wrap_text_lines(it.get("text") or "", avail, fpt)
        for j, ln in enumerate(lines):
            prefix = ""
            if box.get("bullet"):
                if j == 0 and it.get("bu"):
                    prefix = str(it["bu"]) + "  "
                elif j > 0:
                    prefix = "   "
            if prefix or ln.strip():
                ax.text(l + MARGIN_INSET_PT + marl, y, prefix + ln, fontsize=fpt,
                        ha="left", va="top", family=chain, color="black")
            y += fpt * LINE_SPACING
        y += fpt * 0.2


def _draw_picture(fig, ax, box, page_h):
    rect = box.get("rect") or None
    asset = box.get("asset")
    if not rect:
        return False
    l, t, w, h = rect
    axp = fig.add_axes([l / max(1.0, fig.get_size_inches()[0] * 72.0),
                        1.0 - (t + h) / max(1.0, page_h),
                        w / max(1.0, fig.get_size_inches()[0] * 72.0),
                        h / max(1.0, page_h)])
    ok = False
    try:
        if asset and os.path.isfile(asset):
            img = None
            if not NUMPY_OK and MATPLOTLIB_OK:
                try:
                    img = plt.imread(asset)
                except Exception:
                    img = None
            if img is None and PIL_OK:
                import numpy as _n
                with Image.open(asset) as im:
                    img = _n.array(im.convert("RGB"))
            if img is not None:
                axp.imshow(img)
                ok = True
    except Exception:
        ok = False
    if not ok:
        axp.text(0.5, 0.5, "[image not renderable: %s]" % os.path.basename(str(asset)),
                 ha="center", va="center", fontsize=10, transform=axp.transAxes)
    axp.set_xticks([])
    axp.set_yticks([])
    for sp in axp.spines.values():
        sp.set_visible(False)
    return ok


def _draw_table(ax, box, chain):
    rect = box.get("rect") or None
    rows = box.get("rows") or []
    if not rect or not rows:
        return
    from matplotlib.patches import Rectangle
    l, t, w, h = rect
    nr, nc = len(rows), max(len(r) for r in rows)
    fpt = float(box.get("font_pt") or 14.0)
    cw, rh = w / nc, h / nr
    for i, row in enumerate(rows):
        for j in range(nc):
            x, y = l + j * cw, t + i * rh
            ax.add_patch(Rectangle((x, y), cw, rh, fill=False,
                                   edgecolor="#555555", linewidth=0.6))
            val = str(row[j]) if j < len(row) else ""
            lines = wrap_text_lines(val, max(1.0, cw - 2 * MARGIN_INSET_PT), fpt)
            for k, ln in enumerate(lines[:3]):
                ax.text(x + MARGIN_INSET_PT, y + TOP_BOTTOM_INSET_PT + k * fpt * 1.1,
                        ln, fontsize=fpt, ha="left", va="top", family=chain,
                        color="black")


def draw_page(fig, page, model, chain):
    sw = float(model.get("slide_w_pt") or 960.0)
    sh = float(model.get("slide_h_pt") or 720.0)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, sw)
    ax.set_ylim(sh, 0)          # y grows downwards, like the slide
    ax.axis("off")
    ax.add_patch(__import__("matplotlib.patches", fromlist=["Rectangle"])
                 .Rectangle((0, 0), sw, sh, facecolor="white", edgecolor="none", zorder=-10))
    for box in page.get("boxes") or []:
        kind = box.get("kind")
        try:
            if kind == "title":
                _draw_title(ax, box, chain)
            elif kind == "body":
                _draw_body(ax, box, chain)
            elif kind == "picture":
                _draw_picture(fig, ax, box, sh)
            elif kind == "table":
                _draw_table(ax, box, chain)
            # "notes" are speaker notes: intentionally not drawn on the slide
        except Exception:
            continue


# --------------------------------------------------------------------------
# PNG rasterisation
# --------------------------------------------------------------------------
def rasterise_pdf(pdf_path, preview_dir, dpi):
    """(pngs[], method, fallbacks[]) -- pypdfium2 first, matplotlib Agg second."""
    pngs, fallbacks = [], []
    names = _png_names(pdf_path, preview_dir)
    if PDFIUM_OK:
        try:
            doc = pdfium.PdfDocument(pdf_path)
            scale = float(dpi) / 72.0
            n = 0
            for i in range(len(doc)):
                pg = doc[i]
                bmp = pg.render(scale=scale)
                image = None
                if hasattr(bmp, "to_pil"):
                    image = bmp.to_pil()
                elif hasattr(bmp, "to_numpy"):
                    arr = bmp.to_numpy()
                    if PIL_OK:
                        image = Image.fromarray(arr)
                if image is None:
                    raise RuntimeError("pypdfium2 produced no PIL image")
                image.save(names[i])
                pngs.append(names[i])
                n += 1
            return pngs, "pypdfium2", fallbacks
        except Exception as e:
            fallbacks.append("pypdfium2 rasterisation failed (%r); using matplotlib Agg "
                             "for the previews instead" % (e,))
    else:
        fallbacks.append("pypdfium2 unavailable (%s); using matplotlib Agg for the "
                         "previews instead" % PDFIUM_ERR)
    return [], "matplotlib-agg-needs-model", fallbacks


def _png_names(pdf_path, preview_dir):
    """Stable slide-NN.png names based on the page count (2 digits, 3 if > 99)."""
    n = pdf_page_count(pdf_path)[0] or 0
    width = 2 if n <= 99 else 3
    return [os.path.join(preview_dir, "slide-%0*d.png" % (width, i + 1))
            for i in range(max(1, n))]


# --------------------------------------------------------------------------
# the renderer
# --------------------------------------------------------------------------
def run(work, out, dpi=DEFAULT_DPI, soffice_override=None):
    res = {"ok": False, "exit": 3, "work": os.path.abspath(work),
           "out": os.path.abspath(out), "uncertainty": [], "fallbacks": [],
           "stats": {}, "report": None, "png_sizes": {}}
    os.makedirs(out, exist_ok=True)
    preview_dir = os.path.join(out, "preview")
    os.makedirs(preview_dir, exist_ok=True)
    pdf_path = os.path.join(out, "deck.pdf")

    model_path = find_model(work, out)
    model = read_json(model_path) if model_path else None
    if not isinstance(model, dict) or not model.get("pages"):
        # try to build the model on the fly with deck.py (same code path)
        try:
            import deck as deck_mod  # type: ignore
            dres = deck_mod.build(work, out, template=soffice_override)
            model = dres.get("layout_model")
            if model:
                res["fallbacks"].append("layout_model.json missing: rebuilt it with "
                                        "deck.build() (same geometry code)")
        except Exception as e:
            res["fallbacks"].append("could not rebuild layout model: %r" % (e,))
    if not isinstance(model, dict) or not model.get("pages"):
        res["reason"] = ("no usable layout model (work/layout_model.json missing and "
                         "deck.py could not build one)")
        res["uncertainty"].append(res["reason"])
        return res

    slides = len(model["pages"])
    deck_report = read_json(os.path.join(work, "deck_report.json")) or {}
    slides_in_report = len(deck_report.get("slides") or [])
    res["stats"] = {"slides": slides, "slides_in_deck_report": slides_in_report,
                    "layout_model": model_path, "metrics_from_deck": _METRICS_FROM_DECK}
    if slides_in_report and slides_in_report != slides:
        res["uncertainty"].append(
            "slide_count_mismatch: deck_report.json lists %d slides but the layout "
            "model has %d" % (slides_in_report, slides))

    theme = model.get("theme") or {}
    fonts = theme.get("fonts") or {}
    needs = needs_cjk(model)

    # ---- 1) try the faithful path --------------------------------------
    soffice, how = (soffice_override, "override") if soffice_override else find_soffice()
    deck_path = find_deck(work, out)
    method, faithful = None, False
    if soffice and deck_path:
        res["stats"]["soffice"] = soffice
        res["stats"]["soffice_found_by"] = how
        tmpdir = os.path.join(work, "_soffice_out")
        os.makedirs(tmpdir, exist_ok=True)
        prof = os.path.join(work, "_soffice_profile")
        cmd = [soffice, "--headless", "--norestore", "--nolockcheck", "--nodefault",
               "-env:UserInstallation=file:///" + os.path.abspath(prof).replace("\\", "/"),
               "--convert-to", "pdf", "--outdir", tmpdir, deck_path]
        res["stats"]["soffice_cmd"] = cmd
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True,
                                  timeout=SOFFICE_TIMEOUT_S)
            res["stats"]["soffice_exit"] = proc.returncode
            made = sorted(glob.glob(os.path.join(tmpdir, "*.pdf")))
            if proc.returncode == 0 and made:
                shutil.copyfile(made[0], pdf_path)
                method, faithful = "soffice", True
            else:
                res["fallbacks"].append(
                    "soffice ran but produced no pdf (exit=%s, stderr=%s)"
                    % (proc.returncode, (proc.stderr or "")[:200]))
        except Exception as e:
            res["fallbacks"].append("soffice invocation failed: %r" % (e,))
    elif soffice and not deck_path:
        res["fallbacks"].append("soffice found at %s but no .pptx in out/ or work/"
                                % soffice)
    else:
        res["fallbacks"].append(
            "soffice/LibreOffice not found -> internal-layout renderer used "
            "(searched: %s)" % (how if isinstance(how, str) else "env/PATH/common-paths"))

    # ---- 2) fallback: model -> PDF -------------------------------------
    if method is None:
        if not MATPLOTLIB_OK:
            res["reason"] = ("no renderer available: soffice absent and matplotlib "
                             "missing (%s)" % MATPLOTLIB_ERR)
            res["uncertainty"].append(res["reason"])
            return res
        chain, missing, fallback_used = font_chain(fonts.get("minor"), fonts.get("major"),
                                                   needs)
        res["stats"]["font_chain"] = chain
        matplotlib.rcParams["pdf.fonttype"] = 42
        matplotlib.rcParams["ps.fonttype"] = 42
        matplotlib.rcParams["font.sans-serif"] = chain
        matplotlib.rcParams["font.family"] = "sans-serif"
        matplotlib.rcParams["axes.unicode_minus"] = False
        sw = float(model.get("slide_w_pt") or 960.0)
        sh = float(model.get("slide_h_pt") or 720.0)
        try:
            with PdfPages(pdf_path) as pp:
                for page in model["pages"]:
                    fig = plt.figure(figsize=(sw / 72.0, sh / 72.0),
                                     dpi=72, facecolor="white")
                    draw_page(fig, page, model, chain)
                    pp.savefig(fig, dpi=72)
                    plt.close(fig)
        except Exception as e:
            res["reason"] = "internal-layout PDF render failed: %r" % (e,)
            res["uncertainty"].append(res["reason"])
            return res
        method, faithful = "internal-layout", False
        res["stats"]["font_missing"] = missing
        res["stats"]["font_fallback_used"] = fallback_used
        res["stats"]["needs_cjk"] = needs
        unc = ("internal-layout preview: soffice/LibreOffice was not found "
               "(searched $SOFFICE, PATH and the usual install directories), so "
               "deck.pdf and the preview PNGs are a MODEL render of "
               "work/layout_model.json -- the same geometry and text metrics the "
               ".pptx was authored from -- and NOT a PowerPoint/LibreOffice render. "
               "Glyph shaping, autofit and bullet glyphs can differ from what "
               "PowerPoint shows; faithful_pptx_render=false.")
        res["uncertainty"].append(unc)

    # ---- 3) PDF -> PNG -------------------------------------------------
    pngs, how_png, fb = rasterise_pdf(pdf_path, preview_dir, dpi)
    res["fallbacks"].extend(fb)
    if not pngs:
        # matplotlib Agg per page (still one PNG per slide, still the same model)
        if MATPLOTLIB_OK:
            chain, _m, _f = font_chain(fonts.get("minor"), fonts.get("major"), needs)
            sw = float(model.get("slide_w_pt") or 960.0)
            sh = float(model.get("slide_h_pt") or 720.0)
            names = _png_names(pdf_path, preview_dir) if pdf_page_count(pdf_path)[0] \
                else [os.path.join(preview_dir, "slide-%02d.png" % (i + 1))
                      for i in range(len(model["pages"]))]
            for i, page in enumerate(model["pages"]):
                fig = plt.figure(figsize=(sw / 72.0, sh / 72.0), dpi=72, facecolor="white")
                draw_page(fig, page, model, chain)
                fig.savefig(names[i], dpi=float(dpi), facecolor="white")
                plt.close(fig)
                pngs.append(names[i])
            how_png = "matplotlib-agg"
            res["fallbacks"].append("previews rasterised directly with matplotlib Agg "
                                    "(pypdfium2 path unavailable)")
        else:
            res["reason"] = "no PNG rasteriser available (pypdfium2 and matplotlib missing)"
            res["uncertainty"].append(res["reason"])
            return res

    # ---- 4) measure what we produced ----------------------------------
    pages_read, pdf_reason = pdf_page_count(pdf_path)
    embedded, all_fonts, font_reason = pdf_fonts(pdf_path)
    chain, missing, fallback_used = font_chain(fonts.get("minor"), fonts.get("major"), needs)
    if method == "soffice":
        # fonts really used by LibreOffice: report from the PDF, plus theme fonts
        # that are not installed locally (they were substituted by soffice)
        missing = [f for f in missing]
        if not embedded:
            missing = sorted(set(missing) | set(all_fonts))
    res["png_sizes"] = {os.path.relpath(p, out): png_size(p) for p in pngs}

    report = {
        "method": method,
        "faithful_pptx_render": bool(faithful),
        "pdf": os.path.relpath(pdf_path, out).replace("\\", "/"),
        "pdf_pages": pages_read if pages_read is not None else len(model["pages"]),
        "pngs": [os.path.relpath(p, out).replace("\\", "/") for p in pngs],
        "png_dpi": int(dpi),
        "fonts": {"embedded": embedded, "missing": missing,
                  "fallback_used": fallback_used},
        "fallbacks": res["fallbacks"],
    }
    report_path = write_json(os.path.join(work, "render_report.json"), report)

    problems = []
    if pages_read is None:
        problems.append("could not read the pdf page count: %s" % pdf_reason)
    elif pages_read != slides:
        problems.append("pdf_pages=%d != slide_count=%d" % (pages_read, slides))
    if len(pngs) < slides:
        problems.append("%d png(s) for %d slide(s)" % (len(pngs), slides))
    missing_files = [p for p in pngs if not os.path.isfile(p)]
    if missing_files:
        problems.append("png(s) not on disk: %s" % missing_files[:4])
    if method == "internal-layout" and faithful:
        problems.append("internal-layout with faithful=true is not truthful")
    if font_reason and not embedded:
        res["uncertainty"].append("font_embedding: %s" % font_reason)

    res.update({
        "ok": not problems,
        "status": "ok" if not problems else "partial",
        "exit": 0 if not problems else 1,
        "report": report, "report_path": report_path, "pdf": pdf_path,
        "previews_dir": preview_dir, "pngs": pngs,
    })
    if problems:
        res["uncertainty"].extend(problems)
    res["stats"].update({
        "method": method, "faithful_pptx_render": faithful,
        "pdf_pages_read_back": pages_read, "png_count": len(pngs),
        "png_rasteriser": how_png, "fonts_embedded": len(embedded),
        "fonts_missing": len(missing), "fonts_all": len(all_fonts),
        "uncertainties": len(res["uncertainty"]),
    })
    return res


def probe():
    return {
        "matplotlib": (getattr(matplotlib, "__version__", "?") if MATPLOTLIB_OK
                       else "MISSING -> no internal renderer -> " + str(MATPLOTLIB_ERR)),
        "pypdfium2": ("ok" if PDFIUM_OK else "MISSING -> matplotlib-agg previews -> "
                      + str(PDFIUM_ERR)),
        "pypdf": ("ok" if PYPDF_OK else "MISSING -> page count not independently "
                  "verifiable -> " + str(PYPDF_ERR)),
        "Pillow": ("ok" if PIL_OK else "MISSING -> " + str(PIL_ERR)),
        "numpy": "ok" if NUMPY_OK else "MISSING (Pillow fallback used)",
        "soffice": (lambda f: f[0] or "NOT FOUND")(find_soffice()),
        "soffice_search": (lambda f: f[1] if not f[0] else f[1])(find_soffice()),
        "platform": platform.platform(),
    }


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
USAGE = """render.py -- real PDF + one PNG per slide (CONTRACT §4.7 / §6 I / §8)

usage:
  render.py run --work W --out O [--dpi N]
  render.py probe

PRIMARY: soffice headless pptx->pdf, then pypdfium2 rasterisation.
FALLBACK: the same layout model deck.py authored from, rendered with
matplotlib PdfPages; method="internal-layout", faithful_pptx_render=false.
exit 0 ok / 1 partial / 2 usage / 3 failed ; stdout is ONE json object.
"""


def _parse(argv):
    if not argv:
        return None, {}
    cmd, opts, i = argv[0], {"_cmd": argv[0]}, 1
    while i < len(argv):
        a = argv[i]
        if a in ("-h", "--help"):
            opts["_help"] = True
            i += 1
        elif a.startswith("--"):
            key = a[2:].replace("-", "_")
            if i + 1 < len(argv) and not argv[i + 1].startswith("--"):
                opts[key] = argv[i + 1]
                i += 2
            else:
                opts[key] = True
                i += 1
        else:
            i += 1
    return cmd, opts


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    cmd, o = _parse(argv)
    if cmd in (None, "help") or o.get("_help"):
        sys.stdout.write(json.dumps({"ok": True, "usage": USAGE.strip()},
                                    ensure_ascii=False) + "\n")
        return 0
    if cmd not in ("run", "probe"):
        sys.stdout.write(json.dumps({"ok": False, "error": "unknown command %r" % cmd,
                                     "usage": USAGE.strip()}, ensure_ascii=False) + "\n")
        return 2
    if cmd == "probe":
        sys.stdout.write(json.dumps({"ok": True, "probe": probe()},
                                    ensure_ascii=False) + "\n")
        return 0
    work = o.get("work") or "/app/work"
    out = o.get("out") or "/app/output"
    if not os.path.isdir(work):
        sys.stdout.write(json.dumps({"ok": False, "exit": 3,
                                     "error": "work dir does not exist: %s" % work},
                                    ensure_ascii=False) + "\n")
        return 3
    try:
        dpi = int(o.get("dpi") or DEFAULT_DPI)
        if dpi < 36 or dpi > 1200:
            raise ValueError("dpi out of range")
    except Exception:
        sys.stdout.write(json.dumps({"ok": False, "exit": 2,
                                     "error": "--dpi must be an integer 36..1200"},
                                    ensure_ascii=False) + "\n")
        return 2
    res = run(work, out, dpi=dpi)
    rep = res.get("report") or {}
    payload = {
        "ok": res["ok"], "exit": res["exit"],
        "status": "ok" if res["ok"] else "partial",
        "method": rep.get("method"), "faithful_pptx_render": rep.get("faithful_pptx_render"),
        "pdf": res.get("pdf"), "pdf_pages": rep.get("pdf_pages"),
        "pngs": rep.get("pngs") or [], "png_count": len(rep.get("pngs") or []),
        "png_dpi": rep.get("png_dpi"),
        "png_sizes": res.get("png_sizes"),
        "fonts": rep.get("fonts"),
        "fallbacks": rep.get("fallbacks") or [],
        "report_path": res.get("report_path"), "reason": res.get("reason"),
        "uncertainty": res["uncertainty"], "stats": res["stats"], "probe": probe(),
    }
    sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
    return res["exit"]


if __name__ == "__main__":
    sys.exit(main())
