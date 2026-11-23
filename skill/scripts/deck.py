#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""deck.py -- template-driven, EDITABLE academic slide-deck builder.

Challenge: ppt-c7b80f0d ("论文转学术 PPT").  Contract: work/CONTRACT.md rev r1.

Implements
  * CONTRACT §4.5  -- consumes ``work/outline.json`` (falls back to
    ``work/content.json`` and says so, never pretends).
  * CONTRACT §4.6  -- writes ``work/deck_report.json`` (this exact key set).
  * CONTRACT §4.7  -- companion side-car: ``work/layout_model.json``, the one
    geometry model that render.py rasterises (so the preview is the *same*
    layout, not a second guess).
  * CONTRACT §5    -- template rule: when a template exists we OPEN IT and build
    from it; slide layouts are picked **by placeholder signature**, never by a
    hardcoded index; the theme (fonts / sizes / colours) is left untouched and
    every exception is recorded in ``theme.overrides``; pages that exceed the
    placeholder capacity are split into continuation pages while respecting
    ``slide_count_max``, else trimmed with the dropped text listed.
  * CONTRACT §8    -- import-safe, CLI prints ONE json object on stdout,
    exit 0 ok / 1 partial / 2 usage / 3 failed.
  * CONTRACT §9    -- every third-party import is guarded; a missing library
    yields a NAMED fallback (see ``probe()``), never a crash.

CLI
    python deck.py build --work W --out O [--template PATH] [--starting-deck PATH]
    python deck.py model --work W [--out O] [--template PATH]   # layout model only
    python deck.py layouts --template PATH                      # signature table (docs)
"""

from __future__ import annotations

import json
import math
import os
import re
import shutil
import sys
import zipfile

sys.dont_write_bytecode = True

# --------------------------------------------------------------------------
# guarded third-party imports -- CONTRACT §9
# --------------------------------------------------------------------------
PPTX_OK = False
PPTX_ERR = None


def _import_real_pptx():
    """Import the INSTALLED python-pptx, dodging the sibling ``scripts/pptx.py``.

    Defect D-1 (reported by verify): CONTRACT §8 names the lead's orchestrator
    ``pptx.py``, and because every entry point lives in that directory,
    ``sys.path[0]`` makes ``import pptx`` resolve to the local orchestrator, so
    ``from pptx import Presentation`` fails for every sibling module.  This
    helper resolves the real distribution instead.
    """
    here = os.path.dirname(os.path.abspath(__file__))
    mod = sys.modules.get("pptx")
    if mod is not None and hasattr(mod, "Presentation"):
        f = os.path.abspath(getattr(mod, "__file__", "") or "")
        if f != os.path.join(here, "pptx.py"):
            return mod
    saved = list(sys.path)
    try:
        sys.path[:] = [p for p in sys.path
                       if os.path.abspath(p or os.getcwd()) != here]
        sys.modules.pop("pptx", None)
        for k in [k for k in list(sys.modules) if k.startswith("pptx.")]:
            del sys.modules[k]
        import pptx as _real
        if not hasattr(_real, "Presentation"):
            raise ImportError("imported %r, which is not python-pptx"
                              % getattr(_real, "__file__", "?"))
        return _real
    finally:
        sys.path[:] = saved


try:  # python-pptx is the only writer for a real .pptx
    _pptx_real = _import_real_pptx()
    Presentation = _pptx_real.Presentation
    from pptx.util import Emu, Pt          # noqa: F401  (resolved via real pptx)

    PPTX_OK = True
except Exception as _e:  # pragma: no cover - exercised via DECK_FORCE_NO_PPTX
    PPTX_ERR = repr(_e)

PIL_OK = False
PIL_ERR = None
try:
    from PIL import Image

    PIL_OK = True
except Exception as _e:
    PIL_ERR = repr(_e)

LXML_OK = False
LXML_ERR = None
try:
    from lxml import etree as _etree

    LXML_OK = True
except Exception as _e:
    LXML_ERR = repr(_e)

NOTES_OK = False
NOTES_ERR = None
try:  # sibling module, same directory
    _here = os.path.dirname(os.path.abspath(__file__))
    if _here not in sys.path:
        sys.path.insert(0, _here)
    import notes as notes_mod  # type: ignore

    NOTES_OK = True
except Exception as _e:
    notes_mod = None
    NOTES_ERR = repr(_e)

if os.environ.get("DECK_FORCE_NO_PPTX") == "1":  # test hook for the §9 fallback
    PPTX_OK, PPTX_ERR = False, "forced by DECK_FORCE_NO_PPTX=1"

# --------------------------------------------------------------------------
# constants
# --------------------------------------------------------------------------
EMU_PER_PT = 12700.0
MARGIN_INSET_PT = 7.2       # PowerPoint default text-frame left/right inset 0.1"
TOP_BOTTOM_INSET_PT = 3.6   # 0.05"
LINE_SPACING = 1.22
SLIDE_MARGIN_PT = 14.4      # 0.2"

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

# placeholder type names that are chrome, never content
META_PH = {"DATE", "FOOTER", "HEADER", "SLIDE_NUMBER"}
TITLE_PH = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
SUBTITLE_PH = {"SUBTITLE"}
PICTURE_PH = {"PICTURE", "SLIDE_IMAGE", "MEDIA", "CLIP_ART", "BITMAP"}
TABLE_PH = {"TABLE"}
BODY_PH = {
    "BODY", "OBJECT", "VERTICAL_BODY", "VERTICAL_OBJECT", "CONTENT",
    "CHART", "ORG_CHART", "DGM", "TEXT", "SLIDE_IMAGE",
}

DEFAULT_STYLES = {
    "title": {"sz_pt": 32.0, "algn": "l", "b": None, "marL_pt": 0.0},
    "subtitle": {"sz_pt": 20.0, "algn": "l", "b": None, "marL_pt": 0.0},
    "body": [
        {"sz_pt": 20.0, "marL_pt": 27.0, "bu": "•"},
        {"sz_pt": 18.0, "marL_pt": 58.5, "bu": "–"},
        {"sz_pt": 16.0, "marL_pt": 90.0, "bu": "•"},
        {"sz_pt": 14.0, "marL_pt": 121.5, "bu": "–"},
        {"sz_pt": 13.0, "marL_pt": 153.0, "bu": "•"},
    ],
    "other": [
        {"sz_pt": 18.0, "marL_pt": 0.0, "bu": ""},
        {"sz_pt": 16.0, "marL_pt": 0.0, "bu": ""},
        {"sz_pt": 14.0, "marL_pt": 0.0, "bu": ""},
    ],
    "source": "builtin-defaults",
}

LAYOUT_CLASS_ORDER = [
    "blank", "title", "title+subtitle", "title+picture", "title+table",
    "title+body", "title+body+picture", "title+body+table", "other",
]


# --------------------------------------------------------------------------
# small helpers
# --------------------------------------------------------------------------
def _pt(emu):
    """EMU -> points (rounded), None-safe."""
    if emu is None:
        return None
    try:
        return round(float(emu) / EMU_PER_PT, 2)
    except Exception:
        return None


def _rect_pt(shape):
    try:
        l, t, w, h = shape.left, shape.top, shape.width, shape.height
    except Exception:
        return None
    r = (_pt(l), _pt(t), _pt(w), _pt(h))
    if any(v is None for v in r):
        return None
    return r


def _enum_name(v):
    name = getattr(v, "name", None)
    if name:
        return str(name)
    s = str(v or "")
    m = re.match(r"^([A-Z_]+)", s)
    return m.group(1) if m else "OTHER"


def write_json(path, obj):
    d = os.path.dirname(os.path.abspath(path))
    if d:
        os.makedirs(d, exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    return path


def read_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return default


# --------------------------------------------------------------------------
# text metrics -- shared with render.py so the preview uses the SAME model
# --------------------------------------------------------------------------
def char_advance_units(ch):
    """Rough advance width of one character in units of the font size."""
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
        return 1.00          # CJK ideographs / full-width forms
    if 0x2000 <= o <= 0x206F:
        return 0.45
    return 0.62


def text_width_pt(text, font_pt):
    if not text:
        return 0.0
    return sum(char_advance_units(c) for c in text) * float(font_pt)


def wrap_lines(text, avail_w_pt, font_pt):
    """Number of visual lines this text needs inside avail_w_pt."""
    if avail_w_pt <= 1.0:
        return 1
    if not text:
        return 1
    # hard-break on explicit newlines first
    total = 0
    for seg in str(text).split("\n"):
        w = text_width_pt(seg, font_pt)
        total += max(1, int(math.ceil(w / avail_w_pt - 1e-9)))
    return max(1, total)


def wrap_text_lines(text, avail_w_pt, font_pt):
    """Greedy word wrap returning the actual lines (render.py uses this)."""
    lines = []
    for seg in str(text).split("\n"):
        words = seg.split(" ")
        cur = ""
        for w in words:
            trial = w if not cur else cur + " " + w
            if cur and text_width_pt(trial, font_pt) > avail_w_pt:
                lines.append(cur)
                cur = w
            else:
                cur = trial
        lines.append(cur)
    return lines or [""]


# --------------------------------------------------------------------------
# theme / txStyles reading (python-pptx primary, zip+lxml fallback)
# --------------------------------------------------------------------------
def _styles_from_master_xml(xml_text, source):
    st = json.loads(json.dumps(DEFAULT_STYLES))
    st["source"] = source
    try:
        if LXML_OK:
            root = _etree.fromstring(xml_text.encode("utf-8"))
            ns = {"a": NS_A, "p": NS_P}
            tx = root.find(".//p:txStyles", ns)
            if tx is None:
                return st
            for tag, key in (("titleStyle", "title"), ("bodyStyle", "body"),
                             ("otherStyle", "other")):
                node = tx.find("p:" + tag, ns)
                if node is None:
                    continue
                lvls = []
                for i in range(1, 10):
                    lvl = node.find("a:lvl%dpPr" % i, ns)
                    if lvl is None:
                        continue
                    defr = lvl.find("a:defRPr", ns)
                    sz = None
                    algn = lvl.get("algn")
                    bold = None
                    if defr is not None:
                        if defr.get("sz"):
                            sz = float(defr.get("sz")) / 100.0
                        if defr.get("b") is not None:
                            bold = defr.get("b") == "1"
                    marl = lvl.get("marL")
                    marl_pt = (float(marl) / EMU_PER_PT) if marl else 0.0
                    buchar = lvl.find("a:buChar", ns)
                    bu = buchar.get("char") if buchar is not None else ""
                    if lvl.find("a:buNone", ns) is not None:
                        bu = ""
                    lvls.append({"sz_pt": sz, "marL_pt": round(marl_pt, 2),
                                 "bu": bu, "algn": algn, "b": bold})
                if not lvls:
                    continue
                if key == "title":
                    first = lvls[0]
                    merged = dict(st["title"])
                    for k, v in first.items():
                        if v is not None:
                            merged[k] = v
                    merged["sz_pt"] = merged["sz_pt"] or 32.0
                    st["title"] = merged
                    if merged.get("algn") is None:
                        st["title"]["algn"] = "l"
                else:
                    out = []
                    for i, lv in enumerate(lvls[:5]):
                        base = dict(st[key][min(i, len(st[key]) - 1)])
                        for k, v in lv.items():
                            if v is not None:
                                base[k] = v
                        base["sz_pt"] = base["sz_pt"] or 18.0
                        out.append(base)
                    st[key] = out
            # subtitle: prefer otherStyle lvl1, else body lvl2
            if st.get("other"):
                st["subtitle"] = dict(st["other"][0])
            else:
                st["subtitle"] = dict(st["body"][1])
            return st
    except Exception as e:
        st["source"] = source + " (lxml-failed: %r)" % (e,)
    # regex fallback (no lxml)
    try:
        for tag, key in (("titleStyle", "title"), ("bodyStyle", "body")):
            m = re.search(r"<%s>(.*?)</%s>" % (tag, tag), xml_text, re.S)
            if not m:
                continue
            body = m.group(1)
            sizes = [float(x) / 100.0 for x in re.findall(r'defRPr sz="(\d+)"', body)]
            marls = [float(x) / EMU_PER_PT for x in re.findall(r'marL="(\d+)"', body)]
            if key == "title" and sizes:
                st["title"]["sz_pt"] = sizes[0]
            elif key == "body" and sizes:
                st["body"] = [
                    {"sz_pt": s, "marL_pt": (marls[i] if i < len(marls) else 27.0),
                     "bu": "•"}
                    for i, s in enumerate(sizes[:5])
                ]
        if st["body"]:
            st["subtitle"] = dict(st["body"][min(1, len(st["body"]) - 1)])
    except Exception:
        pass
    return st


def theme_styles(prs):
    """Effective type scale taken from the template's slide master."""
    try:
        master = prs.slide_masters[0]
        xml_text = master.part.blob.decode("utf-8", "replace")
        return _styles_from_master_xml(xml_text, "slideMaster/txStyles")
    except Exception as e:
        st = json.loads(json.dumps(DEFAULT_STYLES))
        st["source"] = "builtin-defaults (master read failed: %r)" % (e,)
        return st


def theme_fonts(prs):
    """(name, major, minor) read straight out of ppt/theme/themeN.xml."""
    name, major, minor, path = "", "", "", ""
    try:
        for part in prs.part.package.iter_parts():
            pn = str(getattr(part, "partname", ""))
            if pn.startswith("/ppt/theme/"):
                t = part.blob.decode("utf-8", "replace")
                path = pn
                m = re.search(r'<a:theme[^>]*name="([^"]*)"', t)
                if m:
                    name = m.group(1)
                mj = re.search(r"<a:majorFont>(.*?)</a:majorFont>", t, re.S)
                if mj:
                    mm = re.search(r'<a:latin[^>]*typeface="([^"]*)"', mj.group(1))
                    if mm:
                        major = mm.group(1)
                mn = re.search(r"<a:minorFont>(.*?)</a:minorFont>", t, re.S)
                if mn:
                    mm = re.search(r'<a:latin[^>]*typeface="([^"]*)"', mn.group(1))
                    if mm:
                        minor = mm.group(1)
                break
    except Exception:
        pass
    if not (name or major or minor):
        try:  # lxml-free last resort: read the zip entry directly
            return name, major, minor, path
        except Exception:
            pass
    return name, major, minor, path


def theme_fonts_from_zip(path):
    try:
        with zipfile.ZipFile(path) as z:
            names = [n for n in z.namelist()
                     if re.match(r"ppt/theme/theme\d+\.xml$", n)]
            if not names:
                return "", "", "", ""
            t = z.read(sorted(names)[0]).decode("utf-8", "replace")
            m = re.search(r'<a:theme[^>]*name="([^"]*)"', t)
            name = m.group(1) if m else ""
            major = minor = ""
            mj = re.search(r"<a:majorFont>(.*?)</a:majorFont>", t, re.S)
            if mj:
                mm = re.search(r'<a:latin[^>]*typeface="([^"]*)"', mj.group(1))
                major = mm.group(1) if mm else ""
            mn = re.search(r"<a:minorFont>(.*?)</a:minorFont>", t, re.S)
            if mn:
                mm = re.search(r'<a:latin[^>]*typeface="([^"]*)"', mn.group(1))
                minor = mm.group(1) if mm else ""
            return name, major, minor, sorted(names)[0]
    except Exception:
        return "", "", "", ""


# --------------------------------------------------------------------------
# layout signatures -- CONTRACT §5 ("never by hardcoded layout index")
# --------------------------------------------------------------------------
def ph_type_name(ph):
    try:
        return _enum_name(ph.placeholder_format.type)
    except Exception:
        return "OTHER"


def layout_signature(layout):
    """Frozenset of semantic roles present in a layout's placeholders."""
    tok = set()
    try:
        for ph in layout.placeholders:
            n = ph_type_name(ph)
            if n in META_PH:
                continue
            if n in TITLE_PH:
                tok.add("title")
            elif n in SUBTITLE_PH:
                tok.add("subtitle")
            elif n in PICTURE_PH:
                tok.add("picture")
            elif n in TABLE_PH:
                tok.add("table")
            elif n in BODY_PH:
                tok.add("body")
            else:
                tok.add("other")
    except Exception:
        pass
    return frozenset(tok)


def layout_class(sig):
    s = set(sig)
    if not s:
        return "blank"
    if "title" not in s and "subtitle" not in s:
        return "other"
    if "title" in s and "subtitle" in s:
        return "title+subtitle"
    if "title" in s and "body" in s and "picture" in s:
        return "title+body+picture"
    if "title" in s and "body" in s and "table" in s:
        return "title+body+table"
    if "title" in s and "picture" in s:
        return "title+picture"
    if "title" in s and "table" in s:
        return "title+table"
    if "title" in s and "body" in s:
        return "title+body"
    if "title" in s:
        return "title"
    return "other"


def _ph_is_vertical(ph):
    """True when a placeholder's text runs vertically (vert!=horz or rot!=0).

    Office default templates ship two 'Vertical Title and Text' layouts whose
    frames are large; scoring by area alone would pick them for horizontal
    bullet content and every line would come out rotated 90 degrees.
    """
    try:
        xml = ph._element.xml
    except Exception:
        return False
    m = re.search(r'\bvert="([^"]+)"', xml)
    if m and m.group(1).lower() != "horz":
        return True
    m = re.search(r'\brot="(-?\d+)"', xml)
    if m and int(m.group(1)) % 21600000 != 0:
        return True
    return False


def layout_inventory(prs):
    """Deterministic list of {index,name,tokens,class,vertical,phs}."""
    inv = []
    for i, L in enumerate(prs.slide_layouts):
        sig = layout_signature(L)
        phs = []
        vertical = False
        try:
            for ph in L.placeholders:
                n = ph_type_name(ph)
                if n in META_PH:
                    continue
                v = _ph_is_vertical(ph)
                if v and (n in BODY_PH or n in TITLE_PH):
                    vertical = True
                phs.append({"type": n, "idx": ph.placeholder_format.idx,
                            "rect": _rect_pt(ph), "vertical": v,
                            "area": (ph.width or 0) * (ph.height or 0)})
        except Exception:
            pass
        inv.append({"index": i, "name": L.name,
                    "tokens": sorted(sig), "class": layout_class(sig),
                    "vertical": vertical, "phs": phs})
    return inv


def _pick(phs, wanted):
    """Return the placeholder of the wanted type with the largest area."""
    cands = [p for p in phs if p["type"] in wanted]
    if not cands:
        return None
    cands.sort(key=lambda p: (-(p.get("area") or 0), p.get("idx") or 0))
    return cands[0]


def choose_layout(inv, want_title, want_body, want_picture, want_table,
                  role="content", prefer_subtitle=False, bullets=None,
                  claim=None, styles=None):
    """Score every template layout against the page's needs; return its entry.

    CONTRACT §5 / §6 G:
      * layouts are chosen by PLACEHOLDER SIGNATURE + measured geometry, never by
        a hardcoded index;
      * a content page must NOT be placed on a body-less layout (``Title Slide``
        and friends) -- such layouts are filtered out entirely whenever the
        template offers any body-bearing layout at all;
      * among the candidates, prefer a frame that fits the text at the theme size,
        accept one that fits after the §5 stepwise shrink, and only then fall back.

    Returns the layout entry, or None when ``inv`` is empty.
    """
    st = styles or DEFAULT_STYLES
    claim_txt = claim if want_title else None

    pool = list(inv)
    relaxed = []
    if want_body and any(_pick(e["phs"], (BODY_PH | TABLE_PH)) for e in pool):
        pool = [e for e in pool if _pick(e["phs"], (BODY_PH | TABLE_PH))]
    elif want_body:
        relaxed.append("no layout in the template has a body placeholder")
    if want_title and any(_pick(e["phs"], TITLE_PH) for e in pool):
        pool = [e for e in pool if _pick(e["phs"], TITLE_PH)]
    elif want_title:
        relaxed.append("no layout in the template has a title placeholder")
    if not pool:
        pool, relaxed = list(inv), ["pool emptied by the placeholder filter"]

    # --- per-candidate measurements (normalised against the template itself) ---
    cand = []
    for e in pool:
        tph = _pick(e["phs"], TITLE_PH)
        bph = _pick(e["phs"], (BODY_PH | TABLE_PH))
        t = None
        if tph and tph.get("rect") and claim_txt is not None:
            need, avail, _ = measure_title(claim_txt, tph["rect"], st)
            t = {"need": need, "avail": avail}
        b = None
        if bph and bph.get("rect"):
            bw, bh = bph["rect"][2], bph["rect"][3]
            fit = fit_bullets(bullets, bph["rect"], st) if bullets else None
            b = {"need": (fit or {}).get("need", 0.0),
                 "avail": max(0.0, bh - 2 * TOP_BOTTOM_INSET_PT),
                 "usable": (max(0.0, bw - 2 * MARGIN_INSET_PT) *
                            max(0.0, bh - 2 * TOP_BOTTOM_INSET_PT)),
                 "fit": fit}
        cand.append({"e": e, "t": t, "b": b})
    max_usable = max([c["b"]["usable"] for c in cand if c["b"]] or [1.0]) or 1.0

    best, best_score = None, None
    for c in cand:
        e, s = c["e"], set(c["e"]["tokens"])
        sc = 0.0
        if want_title:
            sc += 120.0 if "title" in s else -80.0
        else:
            sc -= 30.0 * ("title" in s)
        if want_body:
            sc += 70.0 if "body" in s else -35.0
        else:
            sc -= 25.0 * ("body" in s)
        if want_picture:
            sc += 45.0 if "picture" in s else 0.0
        else:
            sc -= 35.0 * ("picture" in s)
        if want_table:
            sc += 45.0 if "table" in s else 0.0
        else:
            sc -= 35.0 * ("table" in s)
        if prefer_subtitle:
            sc += 60.0 if "subtitle" in s else -25.0
        else:
            sc -= 20.0 * ("subtitle" in s)
        if e.get("vertical"):
            sc -= 500.0            # never rotate horizontal content into a vert frame
        if s == {"title"}:
            sc += 5.0
        if not s:
            sc -= 120.0
        if "other" in s:
            sc -= 15.0
        # title frame geometry
        if claim_txt is not None:
            if c["t"] is None:
                sc -= 150.0
            else:
                need, avail = c["t"]["need"], c["t"]["avail"]
                if avail > 0 and need <= avail * 1.02:
                    sc += 80.0
                else:
                    scale = (avail / need) if need else 1.0
                    sc += 10.0 if scale >= FLOOR_SCALE_DEFAULT else -300.0
        # body frame geometry: §5 fit-then-shrink, measured
        if bullets:
            if c["b"] is None:
                sc -= 200.0
            else:
                fit = c["b"]["fit"] or {}
                if not fit.get("fits"):
                    sc -= 300.0
                elif fit.get("scale", 1.0) >= 0.999:
                    sc += 80.0
                elif fit.get("scale", 1.0) >= 0.85:
                    sc += 25.0
                else:
                    sc -= 20.0
                sc += 120.0 * (c["b"]["usable"] / max_usable)
        if best_score is None or sc > best_score + 1e-9:
            best, best_score = e, sc
    if relaxed and best is not None:
        best = dict(best)
        best["_relaxed"] = relaxed
    return best


# --------------------------------------------------------------------------
# capacity / overflow model
# --------------------------------------------------------------------------
def body_geometry(body_rect, styles):
    """(avail_w_pt, avail_h_pt) for a body text frame inside body_rect."""
    if not body_rect:
        return 0.0, 0.0
    _, _, w, h = body_rect
    return (max(1.0, w - 2 * MARGIN_INSET_PT),
            max(1.0, h - 2 * TOP_BOTTOM_INSET_PT))


def measure_bullets(bullets, body_rect, styles):
    """Estimate the height (pt) a bullet list needs inside body_rect."""
    avail_w, avail_h = body_geometry(body_rect, styles)
    total, detail = 0.0, []
    body = styles.get("body") or DEFAULT_STYLES["body"]
    for b in bullets:
        lvl = int(b.get("level") or 0)
        lvl = max(0, min(lvl, len(body) - 1))
        st = body[lvl]
        fpt = float(st.get("sz_pt") or 18.0)
        indent = float(st.get("marL_pt") or 0.0)
        w = max(1.0, avail_w - indent)
        lines = wrap_lines(b.get("text", ""), w, fpt)
        h = lines * fpt * LINE_SPACING
        h += fpt * 0.2            # spcBef
        total += h
        detail.append({"level": lvl, "font_pt": round(fpt, 2), "lines": lines,
                       "needed_pt": round(h, 2)})
    return round(total, 2), round(avail_h, 2), detail


def scaled_styles(styles, scale):
    """Copy of the type scale with body sizes multiplied by ``scale``."""
    st = dict(styles or DEFAULT_STYLES)
    st["body"] = [dict(b, sz_pt=round(float(b.get("sz_pt") or 18.0) * scale, 2))
                  for b in (st.get("body") or DEFAULT_STYLES["body"])]
    st["scale"] = scale
    return st


# CONTRACT §5 step 2: reduce stepwise, re-measure after each step, floor at
# max(0.6 x base, 14 pt).
AUTOFIT_STEPS = (1.0, 0.92, 0.85, 0.78, 0.72, 0.66, 0.60)
FLOOR_SCALE_DEFAULT = 0.60
MIN_FONT_PT = 14.0
TITLE_FLOOR_PT = 14.0       # a title has no split/trim path: absolute floor only


def floor_scale(styles, levels):
    """The smallest scale §5 allows for the levels this page actually uses."""
    body = (styles or DEFAULT_STYLES).get("body") or DEFAULT_STYLES["body"]
    fl = 1.0
    for lvl in (levels or [0]):
        base = float(body[min(lvl, len(body) - 1)].get("sz_pt") or 18.0)
        if base > 0:
            fl = min(fl, max(FLOOR_SCALE_DEFAULT * base, MIN_FONT_PT) / base)
    return round(min(1.0, fl), 4)


def fit_bullets(bullets, body_rect, styles):
    """§5 ordered fitting: measure at the theme size, then shrink stepwise.

    Returns a dict with fits / scale / need_pt / avail_pt / font_pt (level-wise
    effective sizes) / steps tried.  Nothing is written to the deck here: this is
    the *measurement* the policy is defined in terms of, so a reported
    ``overflow: true`` is always backed by numbers.
    """
    levels = [int(b.get("level") or 0) for b in (bullets or [])] or [0]
    fl = floor_scale(styles, levels)
    tried = []
    last = None
    for s in AUTOFIT_STEPS:
        if s < fl - 1e-9:
            continue
        need, avail, detail = measure_bullets(bullets, body_rect,
                                              scaled_styles(styles, s))
        tried.append({"scale": s, "need_pt": need, "avail_pt": avail,
                      "fits": need <= avail * 1.02})
        last = {"scale": s, "need": need, "avail": avail, "detail": detail}
        if need <= avail * 1.02:
            break
    body = (styles or DEFAULT_STYLES).get("body") or DEFAULT_STYLES["body"]
    max_lvl = max(levels)
    eff = [round(float(body[min(l, len(body) - 1)].get("sz_pt") or 18.0)
                 * last["scale"], 2) for l in range(0, max_lvl + 1)]
    return {"fits": bool(tried and tried[-1]["fits"]),
            "scale": last["scale"] if last else 1.0,
            "need_pt": last["need"] if last else 0.0,
            "avail_pt": last["avail"] if last else 0.0,
            "floor_scale": fl,
            "font_pt": eff, "font_pt_level0": eff[0] if eff else None,
            "steps": tried, "detail": last["detail"] if last else []}


def body_overflows(bullets, body_rect, styles, slack=1.02):
    """True when the list cannot fit even after the §5 stepwise shrink."""
    if not bullets:
        return False
    return not fit_bullets(bullets, body_rect, styles)["fits"]


def measure_title(text, title_rect, styles, level=0):
    if not title_rect:
        return 0.0, 0.0, 0
    _, _, w, h = title_rect
    fpt = float((styles.get("title") or {}).get("sz_pt") or 32.0)
    avail_w = max(1.0, w - 2 * MARGIN_INSET_PT)
    avail_h = max(1.0, h - 2 * TOP_BOTTOM_INSET_PT)
    lines = wrap_lines(text or "", avail_w, fpt)
    return round(lines * fpt * LINE_SPACING, 2), round(avail_h, 2), lines


# PowerPoint shrinks text to fit when a frame carries normAutofit (the default
# for Office placeholders).  CONTRACT §5 caps that shrink at
# max(0.6 x base, 14 pt); below the floor we must split, trim, or flag overflow.
AUTOFIT_MIN_SCALE = 0.60


def autofit_allows(ph):
    """(allowed, mode) for a placeholder -- normAutofit / spAutoFit / noAutofit.

    Default is True ("assumed(normAutofit)") because Office placeholders inherit
    normAutofit from the theme; asserting the opposite would flag overflow on
    every long title of every ordinary template.
    """
    if ph is None:
        return True, "assumed(normAutofit)"
    try:
        xml = ph._element.xml
    except Exception:
        return True, "assumed(normAutofit)"
    if "<a:noAutofit" in xml:
        return False, "noAutofit"
    if "<a:spAutoFit" in xml:
        return True, "spAutoFit"
    if "<a:normAutofit" in xml:
        return True, "normAutofit"
    return True, "assumed(normAutofit)"


def effective_overflow(need, avail, autofit, floor=AUTOFIT_MIN_SCALE):
    """(overflow_bool, required_scale) -- autofit-aware, so 'true' means real.

    need/avail are points.  A frame that only fits after a shrink down to the
    §5 floor is treated as *not* overflowing (PowerPoint really does shrink it
    and the text stays legible); anything below the floor is flagged, and the
    scale is reported so the caller can show the arithmetic.
    """
    if avail is None or avail <= 0 or need <= avail * 1.02:
        return False, 1.0
    scale = avail / need
    if autofit and scale >= floor:
        return False, round(scale, 3)
    return True, round(scale, 3)


# --------------------------------------------------------------------------
# asset helpers
# --------------------------------------------------------------------------
def image_size(path):
    """(w_px, h_px) or None -- never raises."""
    if not PIL_OK:
        return None
    try:
        with Image.open(path) as im:
            return im.width, im.height
    except Exception:
        return None


def load_table_rows(path):
    """Rows for a native PPTX table from .json/.csv/.tsv, else None."""
    try:
        ext = os.path.splitext(path)[1].lower()
        if ext == ".json":
            obj = read_json(path)
            if isinstance(obj, dict):
                for k in ("rows", "cells", "data", "table"):
                    if isinstance(obj.get(k), list):
                        obj = obj[k]
                        break
            if isinstance(obj, list) and obj and all(isinstance(r, list) for r in obj):
                return [[("" if c is None else str(c)) for c in r] for r in obj]
            return None
        if ext in (".csv", ".tsv"):
            import csv as _csv
            delim = "\t" if ext == ".tsv" else ","
            with open(path, "r", encoding="utf-8-sig", newline="") as fh:
                rows = [[c for c in row] for row in _csv.reader(fh, delimiter=delim)]
            return rows or None
    except Exception:
        return None
    return None


def fit_into(box, aspect_w_over_h):
    """Centre a w/h-aspect box inside box, preserving aspect. box=(l,t,w,h)pt."""
    if not box:
        return None
    l, t, w, h = box
    if w <= 1 or h <= 1:
        return None
    if aspect_w_over_h is None or aspect_w_over_h <= 0:
        return (l, t, w, h)
    bw, bh = w, w / aspect_w_over_h
    if bh > h:
        bh, bw = h, h * aspect_w_over_h
    return (round(l + (w - bw) / 2.0, 2), round(t + (h - bh) / 2.0, 2),
            round(bw, 2), round(bh, 2))


def visual_regions(slide_w, slide_h, body_rect, mode):
    """Where the figure/table goes and what the body rect becomes.

    The body placeholder is *narrowed*, never removed: placeholders stay alive
    and editable, which is what CONTRACT §5 asks for.
    """
    if body_rect:
        l, t, w, h = body_rect
        if mode == "table":
            gap = 8.0
            keep_h = max(24.0, h * 0.42)
            vis = (l, round(t + keep_h + gap, 2), w, round(max(20.0, h - keep_h - gap), 2))
            new_body = (l, t, w, round(keep_h, 2))
        else:
            gap = 10.0
            keep_w = max(60.0, w * 0.50)
            vis = (round(l + keep_w + gap, 2), t, round(max(40.0, w - keep_w - gap), 2), h)
            new_body = (l, t, round(keep_w, 2), h)
        return new_body, vis
    vis = (SLIDE_MARGIN_PT, round(slide_h * 0.22, 2),
           round(slide_w - 2 * SLIDE_MARGIN_PT, 2), round(slide_h * 0.70, 2))
    return None, vis


def adaptive_visual_split(slide_w, slide_h, body_rect, mode, bullets, styles):
    """Split body rect into (body, visual) keeping the LARGEST visual that still
    leaves the bullets a frame they fit in.  Measured with the same text metrics
    used everywhere else, so 'fits' here means the same thing it means later."""
    if not body_rect or not bullets:
        if body_rect:
            return body_rect, visual_regions(slide_w, slide_h, body_rect, mode)[1]
        return visual_regions(slide_w, slide_h, body_rect, mode)
    l, t, w, h = body_rect
    if mode == "table":
        for keep_h in (0.55, 0.48, 0.42, 0.36, 0.30):
            nb = (l, t, w, round(h * keep_h, 2))
            if fit_bullets(bullets, nb, styles)["scale"] >= 0.999:
                gap = 8.0
                return nb, (l, round(t + nb[3] + gap, 2), w,
                            round(max(20.0, h - nb[3] - gap), 2))
        for keep_h in (0.55, 0.48, 0.42, 0.36, 0.30):
            nb = (l, t, w, round(h * keep_h, 2))
            if not body_overflows(bullets, nb, styles):
                gap = 8.0
                return nb, (l, round(t + nb[3] + gap, 2), w,
                            round(max(20.0, h - nb[3] - gap), 2))
    else:
        for keep_w in (0.70, 0.64, 0.58, 0.52, 0.46, 0.40, 0.34):
            nb = (l, t, round(w * keep_w, 2), h)
            if fit_bullets(bullets, nb, styles)["scale"] >= 0.999:
                gap = 10.0
                return nb, (round(l + nb[2] + gap, 2), t,
                            round(max(40.0, w - nb[2] - gap), 2), h)
        for keep_w in (0.70, 0.64, 0.58, 0.52, 0.46, 0.40, 0.34):
            nb = (l, t, round(w * keep_w, 2), h)
            if not body_overflows(bullets, nb, styles):
                gap = 10.0
                return nb, (round(l + nb[2] + gap, 2), t,
                            round(max(40.0, w - nb[2] - gap), 2), h)
    return visual_regions(slide_w, slide_h, body_rect, mode)


def _page_body_for_need(page, slide_w):
    """(bullets, reference_need_pt) used to score layouts by geometry."""
    bullets = list(page.get("bullets") or [])
    need = 0.0
    if bullets:
        need = measure_bullets(bullets, (0.0, 0.0, round(slide_w * 0.62, 2), 10 ** 5),
                               DEFAULT_STYLES)[0]
    return bullets, need


# --------------------------------------------------------------------------
# page planning: capacity -> split (or trim), respecting slide_count_max
# --------------------------------------------------------------------------
def _claim_max(page):
    cap = page.get("capacity") or {}
    return cap.get("claim_max"), cap.get("bullets_max")


def plan_page(page, body_rect, title_rect, styles, slide_count_max, emitted_so_far,
              total_pages, title_autofit=True):
    """Decide how many slides this outline page becomes + what may be dropped.

    Returns (chunks, dropped, overflow_title, title_scale) where chunks is a list
    of bullet lists (first chunk keeps the visual asset).
    """
    bullets = list(page.get("bullets") or [])
    claim = page.get("claim") or page.get("title") or ""
    claim_max, bullets_max = _claim_max(page)

    claim_need, claim_avail, _ = measure_title(claim, title_rect, styles)
    t_base = float((styles.get("title") or {}).get("sz_pt") or 32.0)
    # §5's 0.6x floor is defined for bullet frames; a title cannot be split or
    # trimmed, so it shrinks to the absolute legibility floor instead (14 pt).
    t_floor = min(1.0, TITLE_FLOOR_PT / t_base) if t_base else 0.6
    overflow_title, title_scale = effective_overflow(claim_need, claim_avail,
                                                     title_autofit, floor=t_floor)
    if (not claim_avail) and claim_max is not None and len(claim) > int(claim_max):
        # no measurable title frame: the declared capacity is the only signal
        overflow_title = True

    if not bullets:
        return [[]], [], overflow_title, title_scale

    # how many chunks would geometry alone want?
    chunks = []
    cur = []
    for b in bullets:
        trial = cur + [b]
        over_count = bullets_max is not None and len(trial) > int(bullets_max)
        over_geom = body_overflows(trial, body_rect, styles)
        if cur and (over_count or over_geom):
            chunks.append(cur)
            cur = [b]
        else:
            cur = trial
    if cur:
        chunks.append(cur)

    # budget: how many extra slides may we still spend on this page?
    others_min = max(0, total_pages - 1)
    room = (slide_count_max or 10 ** 9) - emitted_so_far - 1 - others_min
    max_chunks = 1 + max(0, room)
    dropped = []
    if len(chunks) > max_chunks:
        keep = chunks[:max_chunks]
        dropped = [{"claim": claim, "text": b.get("text", ""),
                    "reason": "slide_count_max=%s forbids the split" % slide_count_max}
                   for ch in chunks[max_chunks:] for b in ch]
        # the last kept chunk may itself be too full -> trim it
        last = keep[-1]
        while last and (body_overflows(last, body_rect, styles) or
                        (bullets_max is not None and len(last) > int(bullets_max))):
            dropped.insert(0, {"claim": claim, "text": last[-1].get("text", ""),
                               "reason": "slide_count_max=%s forbids the split"
                                         % slide_count_max})
            last = last[:-1]
        chunks = keep
        if not chunks:
            chunks = [[]]
    return chunks, dropped, overflow_title, title_scale


def trim_to_fit(chunk, body_rect, styles, bullets_max, dropped, claim):
    """Drop trailing bullets until the chunk fits. Returns (chunk, overflow)."""
    while chunk and (body_overflows(chunk, body_rect, styles) or
                     (bullets_max is not None and len(chunk) > int(bullets_max))):
        dropped.append({"claim": claim, "text": chunk[-1].get("text", ""),
                        "reason": "cannot fit placeholder and slide_count_max forbids a split"})
        chunk = chunk[:-1]
    if chunk and body_overflows(chunk, body_rect, styles):
        return chunk, True     # a single bullet is longer than the frame: keep + flag
    return chunk, False


# --------------------------------------------------------------------------
# the OOXML fallback reader (used only when python-pptx is absent)
# --------------------------------------------------------------------------
def _zip_layout_inventory(path):
    """Minimal .pptx reader with stdlib zipfile (+lxml/regex) -- §9 fallback."""
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            pres = z.read("ppt/presentation.xml").decode("utf-8", "replace")
            m = re.search(r'sldSz[^/]*cx="(\d+)"[^/]*cy="(\d+)"', pres)
            if not m:
                m = re.search(r'sldSz[^/]*cy="(\d+)"[^/]*cx="(\d+)"', pres)
            if m:
                a, b = float(m.group(1)), float(m.group(2))
                # whichever is larger is width
                w_emu, h_emu = (a, b) if a >= b else (b, a)
            else:
                w_emu, h_emu = 9144000.0, 6858000.0
            layouts = []
            for n in sorted(names):
                if not re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n):
                    continue
                xml = z.read(n).decode("utf-8", "replace")
                toks, phs = set(), []
                for pm in re.finditer(r"<p:sp>.*?</p:sp>", xml, re.S):
                    blk = pm.group(0)
                    if "<p:ph" not in blk:
                        continue
                    tm = re.search(r'<p:ph([^/>]*)/?>', blk)
                    attrs = tm.group(1) if tm else ""
                    ty = re.search(r'type="([^"]+)"', attrs)
                    ty = ty.group(1) if ty else "body"
                    idx = re.search(r'idx="(\d+)"', attrs)
                    idx = int(idx.group(1)) if idx else 0
                    off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/><a:ext cx="(\d+)" cy="(\d+)"', blk)
                    rect = None
                    if off:
                        rect = tuple(_pt(float(x)) for x in off.groups())
                    up = {"title": "title", "ctrTitle": "title", "subTitle": "subtitle",
                          "body": "body", "obj": "body", "pic": "picture", "tbl": "table",
                          "chart": "body", "media": "picture", "dt": None, "ftr": None,
                          "sldNum": None}.get(ty, "other")
                    if up is None:
                        continue
                    if up == "title":
                        toks.add("title")
                    else:
                        toks.add(up)
                    phs.append({"type": up.upper() if up else "OTHER", "idx": idx,
                                "rect": rect,
                                "area": (rect[2] * rect[3]) if rect else 0})
                layouts.append({"index": len(layouts),
                                "name": os.path.basename(n),
                                "tokens": sorted(toks), "class": layout_class(frozenset(toks)),
                                "phs": phs})
            return {"slide_w_pt": _pt(w_emu), "slide_h_pt": _pt(h_emu),
                    "layouts": layouts, "source": "lxml-ooxml-fallback"}
    except Exception as e:
        return {"slide_w_pt": None, "slide_h_pt": None, "layouts": [],
                "source": "lxml-ooxml-fallback failed: %r" % (e,)}


# --------------------------------------------------------------------------
# outline / input loading
# --------------------------------------------------------------------------
def _resolve_path(work, out, rel, extra_roots=()):
    if not rel:
        return None
    if os.path.isabs(rel) and os.path.exists(rel):
        return rel
    roots = [work, out] + [r for r in extra_roots if r]
    roots += [os.path.dirname(os.path.abspath(work)), os.path.abspath(".")]
    for r in roots:
        if not r:
            continue
        p = os.path.join(r, rel)
        if os.path.exists(p):
            return os.path.abspath(p)
    return None


def find_template(work, out, explicit=None, extra_roots=()):
    """Template resolution order: --template, constraints.template_rel, scan."""
    if explicit:
        p = _resolve_path(work, out, explicit, extra_roots)
        if p:
            return p, "cli:--template"
        if os.path.exists(explicit):
            return os.path.abspath(explicit), "cli:--template"
        return None, "cli:--template (NOT FOUND: %s)" % explicit
    cons = read_json(os.path.join(work, "constraints.json")) or {}
    rel = cons.get("template_rel")
    if rel:
        p = _resolve_path(work, out, rel, extra_roots)
        if p:
            return p, "constraints.template_rel"
    exts = (".pptx", ".potx", ".pptm")
    out_abs = os.path.abspath(out) if out else None
    skip_dirs = {"__pycache__", ".git", "preview", "_soffice_out",
                 "_soffice_profile", "node_modules"}
    for root in [work] + [r for r in extra_roots if r] + [out]:
        if not root or not os.path.isdir(root):
            continue
        hits = []
        for dirpath, dirnames, filenames in os.walk(root):
            here_abs = os.path.abspath(dirpath)
            # never descend into (or read from) our own output directory, and
            # never mistake a previously produced deck for the case template
            if out_abs and (here_abs == out_abs or
                            here_abs.startswith(out_abs + os.sep)):
                dirnames[:] = []
                continue
            dirnames[:] = [d for d in dirnames
                           if d not in skip_dirs and not d.startswith("out")]
            for fn in filenames:
                fl = fn.lower()
                if not fl.endswith(exts):
                    continue
                if fl.startswith(("deck", "~$", "ppt_")) or "deck" in fl:
                    continue          # our own artefacts are not the template
                hits.append(os.path.join(dirpath, fn))
        if hits:
            hits.sort()
            return os.path.abspath(hits[0]), "scan(%s)" % root
    return None, None


def find_starting_deck(work, out, explicit=None, extra_roots=()):
    if explicit:
        p = _resolve_path(work, out, explicit, extra_roots)
        if p:
            return p, "cli:--starting-deck"
        return None, None
    cons = read_json(os.path.join(work, "constraints.json")) or {}
    rel = cons.get("starting_deck_rel")
    if rel:
        p = _resolve_path(work, out, rel, extra_roots)
        if p:
            return p, "constraints.starting_deck_rel"
    return None, None


def load_outline(work, out=None):
    """outline.json (§4.5) or a degraded build from content.json."""
    p = os.path.join(work, "outline.json")
    obj = read_json(p)
    if isinstance(obj, dict) and isinstance(obj.get("pages"), list) and obj["pages"]:
        return obj, {"source": p, "degraded": False}
    c = read_json(os.path.join(work, "content.json"))
    if isinstance(c, dict) and isinstance(c.get("pages"), list) and c["pages"]:
        pages = []
        for i, pg in enumerate(c["pages"], 1):
            pages.append({
                "index": i,
                "role": pg.get("role") or ("title" if i == 1 else "evidence"),
                "claim": pg.get("claim") or "",
                "bullets": pg.get("bullets") or [],
                "evidence": pg.get("evidence") or [],
                "visual": pg.get("visual") or {"asset": "none", "mode": "none"},
                "notes": pg.get("notes") or "",
                "layout": None, "capacity": {}, "uncertainty": [],
            })
        obj = {"deck_title": c.get("deck_title") or "Untitled",
               "subtitle": c.get("subtitle") or "",
               "pages": pages, "checks": {}}
        return obj, {"source": os.path.join(work, "content.json"),
                     "degraded": True,
                     "why": "outline.json missing/empty -> built a degraded outline "
                            "from content.json (no template capacity calibration)"}
    return None, {"source": p, "degraded": True,
                  "why": "neither outline.json nor content.json has usable pages"}


def notes_for(page, deck_title, prev_claim, next_claim, cont=False, chunk_i=0,
              n_chunks=1):
    """Notes text for one emitted slide.

    Policy (keeps the .pptx and gate H in agreement):
      1. keep the page's own note only if it PASSES gate H (40..800 chars and
         notes-vs-page-body token overlap <= 0.55) -- measured with the same
         function validate.py uses;
      2. otherwise ask notes.py to author an additive note (transition /
         emphasis / anticipated question);
      3. if notes.py is unavailable, fall back to an honest inline note that
         neither restates the page nor pretends to be review-grade.
    """
    text = str(page.get("notes") or "")
    body = ""
    if NOTES_OK:
        try:
            body = notes_mod.page_body(page)
        except Exception:
            body = ""
    if not body:
        body = " ".join([str(page.get("claim") or "")] +
                        [str(b.get("text") if isinstance(b, dict) else b)
                         for b in (page.get("bullets") or [])])

    def _passes(t):
        if not NOTES_OK:
            return len(t) >= 40
        try:
            return notes_mod.note_ok(t, body)[0]
        except Exception:
            return len(t) >= 40

    if not cont and chunk_i == 0 and text and _passes(text):
        return text
    if NOTES_OK:
        try:
            gen = notes_mod.make_notes(page, deck_title=deck_title,
                                       prev_claim=prev_claim, next_claim=next_claim,
                                       continuation=(chunk_i, n_chunks) if chunk_i else None)
            if gen and _passes(gen):
                return gen
            if gen and not text:
                return gen
        except Exception:
            pass
    if cont or chunk_i > 0:
        return ("Continuation of the previous slide. Re-anchor the audience on the "
                "same claim, then cover the remaining points. " + text).strip()
    if text:
        return text
    return ("Transition: from the previous point, this slide answers the question "
            "above it. Emphasis: state the claim once, then let the audience read "
            "the bullets. Close by handing over to the next slide.")


# --------------------------------------------------------------------------
# the builder
# --------------------------------------------------------------------------
def build(work, out, template=None, starting_deck=None, dry_run=False,
          slide_count_max=None, extra_roots=()):
    """Build deck.pptx + deck_report.json + layout_model.json. Returns a dict."""
    res = {
        "ok": False, "status": "failed", "exit": 3,
        "work": os.path.abspath(work), "out": os.path.abspath(out),
        "deck": None, "report": None, "layout_model": None,
        "report_path": None, "model_path": None,
        "uncertainty": [], "fallbacks": [], "stats": {}, "dropped": [],
        "probe": probe(),
    }
    outline, osrc = load_outline(work, out)
    if outline is None:
        res["reason"] = "no usable outline: %s" % osrc.get("why")
        res["uncertainty"].append(res["reason"])
        return res
    if osrc.get("degraded"):
        res["uncertainty"].append("outline_source_degraded: " + str(osrc.get("why")))
    res["stats"]["outline_source"] = osrc

    cons = read_json(os.path.join(work, "constraints.json")) or {}
    if slide_count_max is None:
        slide_count_max = cons.get("slide_count_max")
    if slide_count_max is not None:
        try:
            slide_count_max = int(slide_count_max)
        except Exception:
            slide_count_max = None
    res["stats"]["slide_count_max"] = slide_count_max

    extra_roots = list(extra_roots) + [os.path.dirname(os.path.abspath(work))]

    css_warn = []

    if not PPTX_OK:
        # §9 named fallback: we cannot author a pptx without python-pptx, but we
        # can still produce the geometry model so a preview is possible.
        res["uncertainty"].append(
            "python_pptx_unavailable: %s -- deck.pptx could not be authored; "
            "layout model produced with the stdlib/lxml OOXML reader instead" % PPTX_ERR)
        res["fallbacks"].append("pptx_build: SKIPPED (python-pptx missing)")
        tpl, tsrc = find_template(work, out, template, extra_roots)
        if tpl:
            m = _zip_layout_inventory(tpl)
            res["layout_model"] = {"slide_w_pt": m["slide_w_pt"], "slide_h_pt": m["slide_h_pt"],
                                   "theme": {"name": "", "fonts": {}},
                                   "pages": layout_model_pages(outline, m, None, [],
                                                               slide_count_max),
                                   "source": m["source"]}
            res["model_path"] = write_json(os.path.join(work, "layout_model.json"),
                                          res["layout_model"])
        res["reason"] = "python-pptx unavailable"
        return res

    # ---- open the base (template > starting deck > built-in) --------------
    tpl, tsrc = find_template(work, out, template, extra_roots)
    base_path, base_src, template_rel = None, None, None
    if tpl:
        base_path, base_src = tpl, tsrc
        try:
            template_rel = os.path.relpath(tpl, os.path.dirname(os.path.abspath(work)))
        except Exception:
            template_rel = os.path.basename(tpl)
    else:
        sd, ssrc = find_starting_deck(work, out, starting_deck, extra_roots)
        if sd:
            base_path, base_src = sd, ssrc
            css_warn.append("template_absent; reusing the starting deck's layout set "
                            "as the layout source (%s)" % ssrc)
    if base_path is None:
        base_src = "python-pptx built-in default layout module"
        css_warn.append("template_absent: no .pptx/.potx/.pptm template was found "
                        "(no template_rel, no scan hit); built from the built-in "
                        "layout module. Gate G must degrade to warn, not pass.")

    def _open(path):
        try:
            return Presentation(path), None
        except Exception as e1:
            if path and not path.lower().endswith(".pptx"):
                alt = os.path.join(work, "_template_as_pptx.pptx")
                try:
                    shutil.copyfile(path, alt)
                    return Presentation(alt), None
                except Exception as e2:
                    return None, "%r / retry: %r" % (e1, e2)
            return None, repr(e1)

    if base_path:
        prs, err = _open(base_path)
        if prs is None:
            res["uncertainty"].append("template_open_failed: %s -> %s" % (base_path, err))
            res["fallbacks"].append("template_open: fell back to built-in layout module")
            base_path, base_src, template_rel = None, "built-in (template open failed)", None
            css_warn.append("template_present_but_unreadable: %s" % err)
            prs = Presentation()
    else:
        prs = Presentation()

    if base_path and base_src and base_src.startswith("starting_deck"):
        css_warn.append("starting_deck_used_as_layout_source")
    if base_path and os.path.basename(base_path) == "_template_as_pptx.pptx":
        res["fallbacks"].append("template .potx/.pptm re-opened via a .pptx copy")

    # ---- if we are reusing a starting deck, drop its slides ----------------
    if base_path and base_src and "starting" in str(base_src):
        try:
            sldIdLst = prs.slides._sldIdLst
            for sldId in list(sldIdLst):
                rId = sldId.get(
                    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                if rId:
                    prs.part.drop_rel(rId)
                sldIdLst.remove(sldId)
            res["fallbacks"].append("starting_deck: removed its original slides and "
                                    "rebuilt on its layout set")
        except Exception as e:
            css_warn.append("starting_deck_slide_removal_failed: %r -> using built-in" % (e,))
            prs = Presentation()
            base_path, base_src, template_rel = None, "built-in (starting deck unusable)", None

    styles = theme_styles(prs)
    tname, major, minor, tpath = theme_fonts(prs)
    if not (tname or major or minor):
        zn, zmj, zmn, zp = theme_fonts_from_zip(base_path) if base_path else ("", "", "", "")
        tname, major, minor = zn, zmj, zmn
        if zp and not tpath:
            tpath = zp
        if zn or zmj or zmn:
            res["fallbacks"].append("theme read via zipfile fallback")

    slide_w_pt = _pt(prs.slide_width) or 960.0
    slide_h_pt = _pt(prs.slide_height) or 720.0
    inv = layout_inventory(prs)
    res["stats"]["layouts_available"] = len(inv)
    res["stats"]["layout_classes"] = sorted({e["class"] for e in inv})
    res["stats"]["type_scale"] = {
        "source": styles.get("source"),
        "title_pt": (styles.get("title") or {}).get("sz_pt"),
        "body_pt": [b.get("sz_pt") for b in (styles.get("body") or [])][:5],
    }
    if not inv:
        res["uncertainty"].append("template_has_zero_slide_layouts: "
                                  "every slide will use a blank layout + textboxes")
        css_warn.append("template_has_zero_slide_layouts")

    pages = outline.get("pages") or []
    deck_title = outline.get("deck_title") or "Untitled"
    subtitle = outline.get("subtitle") or ""
    total_pages = len(pages)

    report_slides = []
    assets_placed = []
    overrides = []
    dropped_all = []
    geom_adj = []
    autofit_log = []
    emitted = 0
    model_pages = []

    for pi, page in enumerate(pages):
        role = (page.get("role") or "evidence").lower()
        claim = page.get("claim") or page.get("title") or ""
        bullets = list(page.get("bullets") or [])
        visual = page.get("visual") or {}
        mode = (visual.get("mode") or "none").lower()
        asset = visual.get("asset")
        if not asset or str(asset).lower() in ("none", "null", ""):
            mode, asset = "none", None
        asset_abs = _resolve_path(work, out, asset, extra_roots) if asset else None
        if asset and not asset_abs:
            res["uncertainty"].append("asset_not_found: slide %d references %r; "
                                     "bullet-only slide produced" % (pi + 1, asset))
            mode, asset = "none", None

        want_title = True
        want_body = bool(bullets)
        want_pic = bool(asset_abs) and mode == "figure"
        want_tab = bool(asset_abs) and mode == "table"
        is_title_page = role in ("title",) or (pi == 0 and not bullets)

        bullets_for_need, body_need_pt = _page_body_for_need(page, slide_w_pt)
        lay = choose_layout(inv, want_title=want_title, want_body=want_body,
                            want_picture=want_pic, want_table=want_tab,
                            role=role, prefer_subtitle=is_title_page,
                            bullets=bullets, claim=claim, styles=styles)
        if lay is not None and lay.get("_relaxed"):
            res["uncertainty"].append(
                "layout_filter_relaxed on page %d: %s" % (pi + 1, "; ".join(lay["_relaxed"])))
        if lay is None:
            lay = {"index": 0, "name": "Blank", "tokens": [], "class": "blank", "phs": []}

        title_ph = _pick(lay["phs"], TITLE_PH)
        body_ph = _pick(lay["phs"], (BODY_PH | TABLE_PH))
        pic_ph = _pick(lay["phs"], PICTURE_PH)
        sub_ph = _pick(lay["phs"], SUBTITLE_PH)
        title_rect = title_ph["rect"] if title_ph else None
        body_rect = body_ph["rect"] if body_ph else None

        # --- decide the picture/table placement BEFORE capacity planning, so the
        # bullets are planned against the frame they will actually live in ---
        use_pic_ph = False
        pic_rect_ph = None
        if want_pic and pic_ph and pic_ph.get("rect"):
            body_h = (body_ph["rect"][3] if body_ph and body_ph.get("rect") else None)
            if not want_body or (body_h and body_h >= 86.0):
                use_pic_ph, pic_rect_ph = True, pic_ph["rect"]
        if want_tab and _pick(lay["phs"], TABLE_PH):
            use_pic_ph, pic_rect_ph = True, _pick(lay["phs"], TABLE_PH)["rect"]

        new_body_rect, free_vis_rect = body_rect, None
        if want_pic or want_tab:
            if use_pic_ph:
                free_vis_rect = pic_rect_ph
            else:
                new_body_rect, free_vis_rect = adaptive_visual_split(
                    slide_w_pt, slide_h_pt, body_rect,
                    "table" if want_tab else "figure", bullets, styles)
        plan_rect = new_body_rect if (want_pic or want_tab) else body_rect

        claim_max, bullets_max = _claim_max(page)
        try:
            _lay_obj = prs.slide_layouts[lay["index"]]
        except Exception:
            _lay_obj = None

        def _phobj(d):
            if not d or _lay_obj is None:
                return None
            try:
                return _lay_obj.placeholders[d["idx"]]
            except Exception:
                return None

        t_autofit, t_autofit_mode = autofit_allows(_phobj(title_ph))
        b_autofit, b_autofit_mode = autofit_allows(_phobj(body_ph))
        chunks, dropped, overflow_title, title_scale = plan_page(
            page, plan_rect, title_rect, styles, slide_count_max, emitted, total_pages,
            title_autofit=t_autofit)
        dropped_all.extend(dropped)
        if title_scale < 1.0:
            autofit_log.append({"slide_page": pi + 1, "frame": "title",
                                "mode": t_autofit_mode,
                                "scale_required": title_scale,
                                "overflow": bool(overflow_title)})

        for ci, chunk in enumerate(chunks):
            emitted += 1
            cont = ci > 0
            page_claim = claim + (" (cont.)" if cont else "")
            slide = prs.slides.add_slide(prs.slide_layouts[lay["index"]])
            shapes_report = []
            theme_overridden = False
            placeholder_used = False

            # --- title (effective size after the §5/autofit shrink) ---
            t_sz = float((styles.get("title") or {}).get("sz_pt") or 32.0)
            t_eff_scale = min(1.0, max(min(1.0, TITLE_FLOOR_PT / t_sz), title_scale))
            t_eff_pt = round(t_sz * t_eff_scale, 2)
            t_text = deck_title if (is_title_page and not cont) else page_claim
            t_shape = None
            try:
                t_shape = slide.shapes.title
            except Exception:
                t_shape = None
            if t_shape is not None and t_shape.has_text_frame:
                t_shape.text_frame.clear()
                p = t_shape.text_frame.paragraphs[0]
                p.text = t_text
                placeholder_used = True
            else:
                # documented exception: the layout cannot express a title
                tb = slide.shapes.add_textbox(
                    Pt(SLIDE_MARGIN_PT), Pt(SLIDE_MARGIN_PT),
                    Pt(slide_w_pt - 2 * SLIDE_MARGIN_PT), Pt(60))
                tb.text_frame.text = t_text
                try:
                    tb.text_frame.word_wrap = True
                    for _p in tb.text_frame.paragraphs:
                        _p.font.size = Pt(t_eff_pt)
                except Exception:
                    pass
                t_shape = tb
                theme_overridden = True
                overrides.append({
                    "slide": emitted, "what": "textbox.position/size+font.size",
                    "value": "%gpt (theme title base %gpt)" % (t_eff_pt, t_sz),
                    "why": "layout %r (chosen from %d candidates) has no title "
                           "placeholder; %s. A textbox was added because no better "
                           "layout exists in this template."
                           % (lay["name"], len(inv),
                              "; ".join((lay.get("_relaxed") or
                                         ["the template offers no title-bearing layout"])))})
            shapes_report.append({"kind": "title", "chars": len(t_text),
                                  "font_pt": t_eff_pt})

            # --- subtitle (cover page) ---
            sub_text_used, sub_rect_used = "", None
            if is_title_page and not cont and sub_ph and sub_ph.get("rect"):
                sub_text = subtitle or page.get("claim") or ""
                if sub_text:
                    try:
                        sph = slide.placeholders[sub_ph["idx"]]
                        sph.text_frame.clear()
                        sph.text_frame.paragraphs[0].text = sub_text
                        placeholder_used = True
                        sub_text_used, sub_rect_used = sub_text, sub_ph["rect"]
                        shapes_report.append({
                            "kind": "body", "chars": len(sub_text),
                            "font_pt": round(float(styles.get("subtitle", {}).get("sz_pt") or 20.0), 2)})
                    except Exception:
                        pass

            # --- bullets (CONTRACT §5: measure at theme size, then shrink stepwise) ---
            final_rect = (plan_rect if ci == 0 else body_rect) or body_rect
            fit = (fit_bullets(chunk, final_rect, styles) if chunk else None)
            if fit and fit["scale"] < 0.999:
                autofit_log.append({
                    "slide": emitted, "frame": "body", "mode": b_autofit_mode,
                    "scale_used": fit["scale"], "floor_scale": fit["floor_scale"],
                    "need_pt": fit["need_pt"], "avail_pt": fit["avail_pt"],
                    "font_pt_used": fit["font_pt_level0"],
                    "overflow": False})
            if chunk:
                # §5 step 1: the template's own size is used unless the measurement
                # forces a shrink.  We only WRITE explicit sizes when the layout
                # forbids autofit (noAutofit); otherwise the theme's normAutofit
                # performs exactly this shrink at render time, so pinning sizes
                # would be a needless theme override.
                pin_sizes = (not b_autofit) and fit and fit["scale"] < 0.999
                if body_ph is not None and body_rect:
                    try:
                        bph = slide.placeholders[body_ph["idx"]]
                        # geometry adaptation (NOT a theme override): shrink the
                        # body frame so the figure/table has room. The placeholder
                        # stays a real, editable placeholder.
                        if final_rect and final_rect != body_rect:
                            if abs(final_rect[2] - body_rect[2]) > 0.5:
                                bph.width = Pt(final_rect[2])
                            if abs(final_rect[3] - body_rect[3]) > 0.5:
                                bph.height = Pt(final_rect[3])
                            if abs(final_rect[1] - body_rect[1]) > 0.5:
                                bph.top = Pt(final_rect[1])
                            geom_adj.append({
                                "slide": emitted, "layout": lay["name"],
                                "from": list(body_rect), "to": list(final_rect),
                                "why": "free space for the %s asset inside the same "
                                       "placeholder frame" % ("table" if want_tab else "figure")})
                        tf = bph.text_frame
                        tf.word_wrap = True
                        tf.clear()
                        for i, b in enumerate(chunk):
                            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                            para.text = b.get("text", "")
                            lvl = int(b.get("level") or 0)
                            if lvl:
                                para.level = min(lvl, 8)
                            if pin_sizes:
                                # honest exception: this layout declares noAutofit, so
                                # the shrink has to be written down to be real
                                para.font.size = Pt(
                                    fit["font_pt"][min(lvl, len(fit["font_pt"]) - 1)])
                        placeholder_used = True
                    except Exception as e:
                        res["uncertainty"].append(
                            "body_placeholder_write_failed slide %d: %r" % (emitted, e))
                else:
                    box = final_rect or (SLIDE_MARGIN_PT, 90.0,
                                         slide_w_pt - 2 * SLIDE_MARGIN_PT, slide_h_pt - 130.0)
                    tb = slide.shapes.add_textbox(Pt(box[0]), Pt(box[1]),
                                                  Pt(box[2]), Pt(box[3]))
                    tf = tb.text_frame
                    tf.word_wrap = True
                    for i, b in enumerate(chunk):
                        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                        para.text = b.get("text", "")
                        lvl = int(b.get("level") or 0)
                        if lvl:
                            para.level = min(lvl, 8)
                        if fit:
                            para.font.size = Pt(
                                fit["font_pt"][min(lvl, len(fit["font_pt"]) - 1)])
                    theme_overridden = True
                    overrides.append({
                        "slide": emitted, "what": "textbox.position/size+font.size",
                        "value": "l=%g t=%g w=%g h=%g pt, %gpt"
                                 % (box[0], box[1], box[2], box[3],
                                    (fit or {}).get("font_pt_level0") or 18.0),
                        "why": "layout %r (chosen from %d candidate layouts) carries no "
                               "body placeholder; %s. An explicit textbox was added "
                               "because no better layout exists in this template."
                               % (lay["name"], len(inv),
                                  "; ".join((lay.get("_relaxed") or
                                             ["the template offers no body-bearing layout"])))})
                body_chars = sum(len(b.get("text", "")) for b in chunk)
                shapes_report.append({
                    "kind": "body", "chars": body_chars,
                    "font_pt": round(float((fit or {}).get("font_pt_level0")
                                           or (styles.get("body") or [{}])[0].get("sz_pt")
                                           or 18.0), 2)})
                if pin_sizes:
                    overrides.append({
                        "slide": emitted, "what": "run.font.size",
                        "value": "%gpt (theme base %gpt, scale %.2f)"
                                 % ((fit or {}).get("font_pt_level0") or 0.0,
                                    float((styles.get("body") or [{}])[0].get("sz_pt") or 0.0),
                                    (fit or {}).get("scale") or 1.0),
                        "why": "layout %r declares noAutofit, so the §5 stepwise shrink "
                               "had to be written into the runs to make it real"
                               % lay["name"]})
                    theme_overridden = True
            else:
                fit = None

            # --- picture / table asset ---
            slide_overflow = overflow_title
            placed_source = None
            pic_fit, tbl_rect, tbl_rows = None, None, None
            if (want_pic or want_tab) and asset_abs and not cont:
                if want_pic:
                    box = pic_rect_ph if use_pic_ph else free_vis_rect
                    sz = image_size(asset_abs)
                    aspect = (sz[0] / sz[1]) if (sz and sz[1]) else None
                    pfit = fit_into(box, aspect)
                    pic_fit = pfit or box
                    try:
                        if use_pic_ph:
                            ph = slide.placeholders[pic_ph["idx"]]
                            ph.insert_picture(asset_abs)
                        else:
                            if pfit:
                                slide.shapes.add_picture(asset_abs, Pt(pfit[0]), Pt(pfit[1]),
                                                         Pt(pfit[2]), Pt(pfit[3]))
                            else:
                                slide.shapes.add_picture(asset_abs, Pt(box[0]), Pt(box[1]))
                        placed_source = "picture-placeholder" if use_pic_ph else "free-space"
                        shapes_report.append({
                            "kind": "picture", "chars": 0,
                            "font_pt": 0.0})
                    except Exception as e:
                        res["uncertainty"].append(
                            "picture_placement_failed slide %d asset=%s: %r"
                            % (emitted, os.path.basename(asset_abs), e))

                    # alt text (accessibility); not a theme change
                    try:
                        alt = visual.get("alt_text") or page.get("alt_text") or ""
                        if alt:
                            last = slide.shapes[-1]
                            last._element._nvXxPr.cNvPr.set("descr", str(alt))
                    except Exception:
                        pass
                else:
                    rows = load_table_rows(asset_abs)
                    if rows:
                        n_rows, n_cols = len(rows), max(len(r) for r in rows)
                        box = pic_rect_ph if use_pic_ph else free_vis_rect
                        tbl_rect, tbl_rows = box, rows
                        try:
                            gt = slide.shapes.add_table(n_rows, n_cols, Pt(box[0]),
                                                        Pt(box[1]), Pt(box[2]),
                                                        Pt(box[3])).table
                            chars = 0
                            for ri, row in enumerate(rows):
                                for cix in range(n_cols):
                                    val = row[cix] if cix < len(row) else ""
                                    gt.cell(ri, cix).text = str(val)
                                    chars += len(str(val))
                            placed_source = "table-placeholder" if use_pic_ph else "table-native"
                            shapes_report.append({
                                "kind": "table", "chars": chars,
                                "font_pt": round(float((styles.get("body") or [{}])[0]
                                                       .get("sz_pt") or 18.0), 2)})
                        except Exception as e:
                            res["uncertainty"].append(
                                "table_placement_failed slide %d: %r" % (emitted, e))
                    else:
                        res["uncertainty"].append(
                            "table_asset_unreadable slide %d: %s -> no table placed"
                            % (emitted, asset_abs))

            # --- overflow accounting (bullets): §5 steps 2-4, measured ---
            if chunk and body_rect:
                chunk, still = trim_to_fit(chunk, final_rect or body_rect, styles,
                                           bullets_max, dropped_all, page_claim)
                if still:
                    f2 = fit_bullets(chunk, final_rect or body_rect, styles)
                    autofit_log.append({"slide": emitted, "frame": "body-after-trim",
                                        "mode": b_autofit_mode,
                                        "scale_used": f2["scale"],
                                        "floor_scale": f2["floor_scale"],
                                        "need_pt": f2["need_pt"],
                                        "avail_pt": f2["avail_pt"],
                                        "overflow": True})
                    slide_overflow = True
                    res["uncertainty"].append(
                        "body_overflow slide %d (MEASURED, after §5 steps 2-4): at the "
                        "floor of max(0.6x base, %gpt) -- scale %.2f, %spt -- the text "
                        "still needs %.1fpt inside a %.1fpt frame; the page is already "
                        "one bullet per slide at slide_count_max=%s, so nothing more can "
                        "be split or dropped. The text is KEPT and the flag is true."
                        % (emitted, MIN_FONT_PT, f2["scale"],
                           f2["font_pt_level0"], f2["need_pt"], f2["avail_pt"],
                           slide_count_max))

            # --- notes ---
            n_text = notes_for(page, deck_title,
                               pages[pi - 1].get("claim") if pi > 0 else "",
                               pages[pi + 1].get("claim") if pi + 1 < total_pages else "",
                               cont=cont, chunk_i=ci, n_chunks=len(chunks))
            notes_ok = False
            try:
                slide.notes_slide.notes_text_frame.text = n_text
                notes_ok = True
            except Exception as e:
                res["fallbacks"].append("notes_slide unavailable on slide %d (%r); "
                                        "notes kept in layout_model.json only" % (emitted, e))
            shapes_report.append({"kind": "notes", "chars": len(n_text), "font_pt": 0.0})
            if not notes_ok:
                res["uncertainty"].append("notes_not_embedded_in_pptx slide %d" % emitted)

            report_slides.append({
                "index": emitted,
                "layout": lay["name"],
                "placeholder_used": bool(placeholder_used),
                "shapes": shapes_report,
                "overflow": bool(slide_overflow),
                "theme_overridden": bool(theme_overridden),
            })
            if placed_source and asset:
                prov = (visual.get("asset_source") or
                        (page.get("evidence") or [{}])[0].get("asset_source") or
                        "unknown")
                assets_placed.append({"slide": emitted,
                                      "asset": os.path.basename(str(asset)),
                                      "source": prov})
                res["stats"].setdefault("placement", []).append(
                    {"slide": emitted, "how": placed_source})

            render_body_rect = final_rect if (chunk and final_rect) else None
            model_pages.append({
                "index": emitted,
                "layout": lay["name"],
                "layout_class": lay["class"],
                "layout_index": lay["index"],
                "boxes": _mk_boxes(
                    page_kind=("title" if (is_title_page and not cont) else "content"),
                    title_text=t_text, title_pt=t_eff_pt,
                    title_rect=title_rect, title_align=(
                        (styles.get("title") or {}).get("algn") or "l"),
                    subtitle_text=sub_text_used, sub_rect=sub_rect_used,
                    subtitle_pt=float(styles.get("subtitle", {}).get("sz_pt") or 20.0),
                    bullets=chunk if render_body_rect else None,
                    body_rect=render_body_rect, styles=styles,
                    pic=({"rect": pic_fit, "asset": asset_abs,
                          "alt": (visual.get("alt_text") if isinstance(visual, dict) else "")}
                         if (pic_fit and asset_abs and want_pic and not cont) else None),
                    table=({"rect": tbl_rect, "rows": tbl_rows}
                           if (tbl_rect and tbl_rows) else None),
                    notes_text=n_text, slide_w=slide_w_pt, slide_h=slide_h_pt,
                    body_scale=((fit or {}).get("scale") or 1.0)),
                "overflow": bool(slide_overflow),
            })

    if emitted + 1 <= (slide_count_max or 10 ** 9):
        pass  # capacity respected by construction

    deck_path = os.path.join(out, "deck.pptx")
    os.makedirs(os.path.dirname(os.path.abspath(deck_path)), exist_ok=True)
    try:
        try:
            prs.core_properties.title = deck_title
            prs.core_properties.comments = ("built by deck.py from %s; template=%s"
                                            % (os.path.basename(str(osrc.get("source"))),
                                               os.path.basename(base_path) if base_path else "builtin"))
        except Exception:
            pass
        prs.save(deck_path)
    except Exception as e:
        res["reason"] = "pptx save failed: %r" % (e,)
        res["uncertainty"].append(res["reason"])
        return res

    report = {
        "template_rel": template_rel,
        "slides": report_slides,
        "theme": {"name": tname or "", "fonts": {"major": major or "", "minor": minor or ""},
                  "overrides": overrides},
        "assets_placed": assets_placed,
    }
    report_path = write_json(os.path.join(work, "deck_report.json"), report)
    model = {"slide_w_pt": slide_w_pt, "slide_h_pt": slide_h_pt,
             "theme": {"name": tname or "", "fonts": {"major": major or "", "minor": minor or ""}},
             "pages": model_pages,
             "source": {"template_rel": template_rel, "base": base_src,
                        "type_scale": styles.get("source")},
             }
    model_path = write_json(os.path.join(work, "layout_model.json"), model)

    dropped_path = None
    if dropped_all:
        dropped_path = write_json(os.path.join(work, "deck_dropped.json"),
                                  {"dropped": dropped_all})
        res["uncertainty"].append(
            "capacity_trim: %d bullet(s) were dropped to respect the placeholder "
            "capacity / slide_count_max; listed in %s (gate C must warn, nothing "
            "is silently lost)" % (len(dropped_all), os.path.basename(dropped_path)))

    overflows = [s["index"] for s in report_slides if s["overflow"]]
    no_placeholder = [s["index"] for s in report_slides if not s["placeholder_used"]]
    stats = {
        "slides": len(report_slides),
        "outline_pages": total_pages,
        "continuation_slides": max(0, len(report_slides) - total_pages),
        "overflows": overflows,
        "slides_without_placeholder": no_placeholder,
        "template": base_path,
        "template_source": base_src,
        "template_rel": template_rel,
        "theme_name": tname,
        "theme_fonts": {"major": major, "minor": minor},
        "theme_overrides": len(overrides),
        "assets_placed": len(assets_placed),
        "notes_embedded": sum(1 for s in report_slides
                              for sh in s["shapes"] if sh["kind"] == "notes"),
        "dropped_bullets": len(dropped_all),
        "geometry_adjustments": geom_adj,
        "autofit": autofit_log,
        "autofit_rule": ("overflow=true only when even a %.0f%% autofit shrink cannot "
                         "make the text fit" % (100 * AUTOFIT_MIN_SCALE)),
        "deck_bytes": os.path.getsize(deck_path) if os.path.exists(deck_path) else 0,
        "layout_model_pages": len(model_pages),
    }
    res.update({
        "ok": not overflows and not no_placeholder,
        "status": "ok" if (not overflows and not no_placeholder
                           and not dropped_all and not css_warn) else "partial",
        "deck": deck_path, "report": report, "report_path": report_path,
        "layout_model": model, "model_path": model_path,
        "dropped_path": dropped_path, "dropped": dropped_all,
        "stats": stats,
    })
    for w in css_warn:
        res["uncertainty"].append(w)
    if not template_rel:
        res["uncertainty"].append(
            "template_absent: built from %s; the theme is the built-in one, so gate G "
            "must report warn (never a silent pass)" % base_src)
    if overflows:
        res["uncertainty"].append(
            "overflow_slides: %s kept their full text and are flagged overflow=true"
            % (overflows,))
    res["exit"] = 0 if res["status"] == "ok" else 1
    return res


def _mk_boxes(page_kind, title_text, title_pt, title_rect, title_align,
              subtitle_text, sub_rect, subtitle_pt, bullets, body_rect, styles,
              pic, table, notes_text, slide_w, slide_h, body_scale=1.0):
    """Build the render-facing box list. Units: points, origin top-left.

    This is the ONE geometry model: render.py rasterises exactly these boxes, so
    the internal-layout preview cannot drift from the authored deck.  The font
    sizes are the *effective* ones after the §5/autofit shrink, so the model and
    `deck_report.slides[].shapes[].font_pt` agree.
    """
    scale = float(body_scale or 1.0)
    boxes = []
    if title_text:
        tr = title_rect or (round(slide_w * 0.06, 2), round(slide_h * 0.05, 2),
                            round(slide_w * 0.88, 2), 60.0)
        boxes.append({"kind": "title", "text": title_text, "rect": [round(v, 2) for v in tr],
                      "font_pt": round(float(title_pt), 2),
                      "align": "ctr" if page_kind == "title" else (title_align or "l")})
    if subtitle_text:
        sr = sub_rect or (round(slide_w * 0.12, 2), round(slide_h * 0.56, 2),
                          round(slide_w * 0.76, 2), round(slide_h * 0.15, 2))
        boxes.append({"kind": "body", "subtitle": True,
                      "items": [{"text": subtitle_text, "level": 0,
                                 "font_pt": round(float(subtitle_pt), 2), "marL_pt": 0.0,
                                 "bu": ""}],
                      "rect": [round(v, 2) for v in sr], "bullet": False})
    if bullets and body_rect:
        body = styles.get("body") or DEFAULT_STYLES["body"]
        items = []
        for b in bullets:
            lvl = max(0, min(int(b.get("level") or 0), len(body) - 1))
            st = body[lvl]
            items.append({"text": b.get("text", ""), "level": lvl,
                          "font_pt": round(float(st.get("sz_pt") or 18.0) * scale, 2),
                          "marL_pt": round(float(st.get("marL_pt") or 0.0), 2),
                          "bu": st.get("bu") or ("•" if lvl % 2 == 0 else "–")})
        boxes.append({"kind": "body", "items": items,
                      "rect": [round(v, 2) for v in body_rect], "bullet": True})
    if pic and pic.get("rect") and pic.get("asset"):
        boxes.append({"kind": "picture", "asset": pic["asset"],
                      "rect": [round(v, 2) for v in pic["rect"]],
                      "alt": pic.get("alt") or ""})
    if table and table.get("rect") and table.get("rows"):
        boxes.append({"kind": "table",
                      "rows": [[("" if c is None else str(c)) for c in r] for r in table["rows"]],
                      "rect": [round(v, 2) for v in table["rect"]],
                      "font_pt": round(float((styles.get("body") or [{}])[0].get("sz_pt")
                                             or 18.0), 2)})
    if notes_text:
        boxes.append({"kind": "notes", "text": notes_text, "rect": None, "font_pt": 0.0})
    return boxes


def layout_model_pages(outline, inv_model, styles, report_slides, slide_count_max):
    """Model-only path used when python-pptx is absent (no pptx can be authored).

    Best effort: geometry straight from the raw OOXML layout inventory, page
    text straight from the outline.  Honest, and clearly marked upstream as a
    degraded artefact (``source: lxml-ooxml-fallback``).
    """
    inv = (inv_model or {}).get("layouts") or []
    sw = (inv_model or {}).get("slide_w_pt") or 960.0
    sh = (inv_model or {}).get("slide_h_pt") or 720.0
    st = styles if isinstance(styles, dict) and styles.get("body") else DEFAULT_STYLES
    pages = []
    for i, p in enumerate(outline.get("pages") or [], 1):
        claim = p.get("claim") or ""
        bullets = p.get("bullets") or []
        title_page = (p.get("role") == "title") or (i == 1 and not bullets)
        lay = choose_layout(inv, True, bool(bullets), False, False,
                            bullets=bullets, claim=claim, styles=st) if inv else None
        phs = (lay or {}).get("phs") or []
        tph = _pick(phs, TITLE_PH)
        bph = _pick(phs, BODY_PH)
        title_rect = tph.get("rect") if tph else None
        body_rect = bph.get("rect") if bph else None
        boxes = _mk_boxes(
            page_kind=("title" if title_page else "content"),
            title_text=(outline.get("deck_title") if title_page else claim) or "",
            title_pt=float((st.get("title") or {}).get("sz_pt") or 32.0),
            title_rect=title_rect, title_align=(st.get("title") or {}).get("algn") or "l",
            subtitle_text=(outline.get("subtitle") or "") if title_page else "",
            sub_rect=None,
            subtitle_pt=float((st.get("subtitle") or {}).get("sz_pt") or 20.0),
            bullets=bullets if body_rect else None, body_rect=body_rect, styles=st,
            pic=None, table=None, notes_text=p.get("notes") or "",
            slide_w=sw, slide_h=sh)
        pages.append({"index": i, "layout": (lay or {}).get("name", ""),
                      "layout_class": (lay or {}).get("class", ""),
                      "boxes": boxes, "overflow": False})
    return pages


# --------------------------------------------------------------------------
# probe / self-description (CONTRACT §9: named fallbacks)
# --------------------------------------------------------------------------
def probe():
    v = {}
    if PPTX_OK:
        try:
            import pptx as _p
            v["python_pptx"] = getattr(_p, "__version__", "?")
        except Exception:
            v["python_pptx"] = "ok(version unknown)"
    else:
        v["python_pptx"] = "MISSING -> " + str(PPTX_ERR)
    v["Pillow"] = ("ok" if PIL_OK else "MISSING -> " + str(PIL_ERR))
    v["lxml"] = ("ok" if LXML_OK else "MISSING -> regex fallback -> " + str(LXML_ERR))
    v["notes.py"] = ("ok" if NOTES_OK else "MISSING -> inline minimal notes -> "
                     + str(NOTES_ERR))
    return v


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
USAGE = """deck.py -- template-driven editable PPTX builder (CONTRACT §5/§8)

usage:
  deck.py build --work W --out O [--template P] [--starting-deck P] [--dry-run]
  deck.py model --work W [--out O] [--template P]
  deck.py layouts --template P

exit 0 ok / 1 partial / 2 usage / 3 failed ; stdout is ONE json object.
"""


def _parse(argv):
    if not argv:
        return None, {}
    cmd = argv[0]
    opts = {"_cmd": cmd}
    i = 1
    while i < len(argv):
        a = argv[i]
        if a in ("-h", "--help"):
            opts["_help"] = True
            i += 1
            continue
        if a.startswith("--"):
            key = a[2:]
            if key == "dry-run":
                opts["dry_run"] = True
                i += 1
                continue
            val = argv[i + 1] if i + 1 < len(argv) else None
            if val is None or val.startswith("--"):
                opts[key.replace("-", "_")] = True
                i += 1
            else:
                opts[key.replace("-", "_")] = val
                i += 2
            continue
        i += 1
    return cmd, opts


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    cmd, o = _parse(argv)
    if cmd in (None, "help") or o.get("_help"):
        sys.stdout.write(json.dumps({"ok": True, "usage": USAGE.strip()},
                                    ensure_ascii=False) + "\n")
        return 0 if cmd in (None, "help") or o.get("_help") else 2
    if cmd not in ("build", "model", "layouts", "probe"):
        sys.stdout.write(json.dumps({"ok": False, "error": "unknown command %r" % cmd,
                                     "usage": USAGE.strip()}, ensure_ascii=False) + "\n")
        return 2
    if cmd == "probe":
        sys.stdout.write(json.dumps({"ok": True, "probe": probe()}, ensure_ascii=False) + "\n")
        return 0
    if cmd == "layouts":
        tpl = o.get("template")
        if not tpl or not os.path.exists(tpl):
            sys.stdout.write(json.dumps({"ok": False, "error": "--template PATH required",
                                         "usage": USAGE.strip()}, ensure_ascii=False) + "\n")
            return 2
        if not PPTX_OK:
            sys.stdout.write(json.dumps({"ok": False, "error": "python-pptx missing",
                                         "probe": probe()}, ensure_ascii=False) + "\n")
            return 3
        prs = Presentation(tpl)
        inv = layout_inventory(prs)
        sys.stdout.write(json.dumps({"ok": True, "template": os.path.abspath(tpl),
                                     "layouts": inv, "probe": probe()},
                                    ensure_ascii=False) + "\n")
        return 0

    work = o.get("work") or "/app/work"
    out = o.get("out") or "/app/out"
    if not os.path.isdir(work):
        sys.stdout.write(json.dumps({"ok": False, "exit": 3,
                                     "error": "work dir does not exist: %s" % work},
                                    ensure_ascii=False) + "\n")
        return 3
    os.makedirs(out, exist_ok=True)
    if cmd == "model":
        res = build(work, out, template=o.get("template"),
                    starting_deck=o.get("starting_deck"), dry_run=True)
        payload = {"ok": res["ok"], "status": res["status"], "exit": res["exit"],
                   "model_path": res.get("model_path"),
                   "layout_model": res.get("layout_model"),
                   "uncertainty": res["uncertainty"], "fallbacks": res["fallbacks"],
                   "stats": res["stats"], "probe": res["probe"]}
        if not res.get("model_path"):
            payload["reason"] = res.get("reason")
        sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
        return res["exit"]
    res = build(work, out, template=o.get("template"),
                starting_deck=o.get("starting_deck"), dry_run=bool(o.get("dry_run")))
    payload = {
        "ok": res["ok"], "status": res["status"], "exit": res["exit"],
        "deck": res.get("deck"), "report_path": res.get("report_path"),
        "model_path": res.get("model_path"), "dropped_path": res.get("dropped_path"),
        "reason": res.get("reason"),
        "stats": res["stats"],
        "slide_layouts": [s["layout"] for s in (res.get("report") or {}).get("slides", [])],
        "overflow_slides": res["stats"].get("overflows", []),
        "layout_index_used": None,
        "uncertainty": res["uncertainty"], "fallbacks": res["fallbacks"],
        "probe": res["probe"],
    }
    sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
    return res["exit"]


if __name__ == "__main__":
    sys.exit(main())
