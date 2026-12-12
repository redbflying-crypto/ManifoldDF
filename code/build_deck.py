"""
build_deck.py  --  Builds ../ManiDF_Lecture.pptx (python-pptx), 75-minute undergraduate lecture.

    python build_deck.py
"""
from __future__ import annotations

import json
from pathlib import Path

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

HERE = Path(__file__).resolve().parent
FIG = HERE.parent / "figures"
OUT = HERE.parent / "ManiDF_Lecture.pptx"

# ------------------------------------------------------------------ palette & type --
INK = RGBColor(0x1F, 0x2A, 0x36)
BODY = RGBColor(0x45, 0x50, 0x5E)
MUTED = RGBColor(0x6B, 0x77, 0x85)
LIGHT_BG = RGBColor(0xF6, 0xF7, 0xF8)
PANEL = RGBColor(0xE9, 0xEE, 0xF2)
DARK_BG = RGBColor(0x17, 0x22, 0x2E)
ON_DARK = RGBColor(0xEE, 0xF2, 0xF5)
ON_DARK_SOFT = RGBColor(0xB8, 0xC7, 0xD3)
RUST = RGBColor(0xB9, 0x53, 0x2A)
RUST_LIGHT = RGBColor(0xF4, 0xA2, 0x7C)
SLATE = RGBColor(0x2F, 0x6F, 0x8F)
CODE_BG = RGBColor(0x1E, 0x26, 0x30)
CODE_FG = RGBColor(0xE6, 0xED, 0xF3)
CODE_COMMENT = RGBColor(0x93, 0xA8, 0xBA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HEAD, TEXT, MONO = "Cambria", "Calibri", "Consolas"

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
SECTIONS: list[tuple[str, int]] = []   # (section name, index of first slide)
TOTAL_HINT = 35


# ------------------------------------------------------------------------- helpers --
def bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def textbox(slide, x, y, w, h, paras, size=16, color=BODY, font=TEXT, bold=False, align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.TOP, spacing_after=6, line_spacing=1.1, name=None):
    """paras: list of str | list[(text, {bold, color, italic, size, font})]"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.0)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    tf.vertical_anchor = anchor
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.space_after = Pt(spacing_after)
        para.line_spacing = line_spacing
        runs = p if isinstance(p, list) else [(p, {})]
        for txt, o in runs:
            r = para.add_run()
            r.text = txt
            f = r.font
            f.name = o.get("font", font)
            f.size = Pt(o.get("size", size))
            f.bold = o.get("bold", bold)
            f.italic = o.get("italic", False)
            f.color.rgb = o.get("color", color)
    return tb


def bullets(slide, x, y, w, h, items, size=16, color=BODY, gap=8):
    tb = textbox(slide, x, y, w, h, items, size=size, color=color, spacing_after=gap)
    for para in tb.text_frame.paragraphs:
        pPr = para._p.get_or_add_pPr()
        pPr.set("marL", str(Emu(Inches(0.28))))
        pPr.set("indent", str(-Emu(Inches(0.28))))
        for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
            for el in pPr.findall(qn(tag)):
                pPr.remove(el)
        buClr = etree.SubElement(pPr, qn("a:buClr"))
        clr = etree.SubElement(buClr, qn("a:srgbClr")); clr.set("val", "B9532A")
        bu = etree.SubElement(pPr, qn("a:buChar")); bu.set("char", "•")
    return tb


def rect(slide, x, y, w, h, fill, rounded=True, line=None, name=None):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
                                 Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        shp.adjustments[0] = 0.06
    shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line:
        shp.line.color.rgb = line; shp.line.width = Pt(1)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    if name:
        shp.name = name
    return shp


def circle_num(slide, x, y, d, label, fill=RUST, color=WHITE, size=16):
    c = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
    c.fill.solid(); c.fill.fore_color.rgb = fill; c.line.fill.background(); c.shadow.inherit = False
    tf = c.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = label
    r.font.size = Pt(size); r.font.bold = True; r.font.color.rgb = color; r.font.name = TEXT
    return c


def image(slide, path, x, y, w, h, align="center", alt=""):
    """Fit an image inside the box (keeps aspect ratio)."""
    with Image.open(path) as im:
        iw, ih = im.size
    box_r, im_r = w / h, iw / ih
    if im_r > box_r:
        ww, hh = w, w / im_r
    else:
        ww, hh = h * im_r, h
    xx = x + (w - ww) / 2 if align == "center" else x if align == "left" else x + w - ww
    yy = y + (h - hh) / 2
    pic = slide.shapes.add_picture(str(path), Inches(xx), Inches(yy), Inches(ww), Inches(hh))
    if alt:
        pic._element.nvPicPr.cNvPr.set("descr", alt)
    return pic


def code(slide, x, y, w, h, src, size=13):
    box = rect(slide, x, y, w, h, CODE_BG, name="Code panel")
    tb = slide.shapes.add_textbox(Inches(x + 0.25), Inches(y + 0.18), Inches(w - 0.5), Inches(h - 0.3))
    tb.name = "Code"
    tf = tb.text_frame; tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, line in enumerate(src.strip("\n").split("\n")):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.line_spacing = 1.08
        if "#" in line:
            k = line.index("#")
            parts = [(line[:k], CODE_FG), (line[k:], CODE_COMMENT)]
        else:
            parts = [(line, CODE_FG)]
        for txt, col in parts:
            if not txt:
                continue
            r = para.add_run(); r.text = txt
            r.font.name = MONO; r.font.size = Pt(size); r.font.color.rgb = col
    return box


def header(slide, eyebrow, title, dark=False):
    textbox(slide, 0.6, 0.38, 12.1, 0.3, [eyebrow.upper()], size=12, bold=True,
            color=RUST_LIGHT if dark else RUST, name="Eyebrow")
    textbox(slide, 0.6, 0.66, 12.1, 0.9, [title], size=30, font=HEAD, bold=True,
            color=ON_DARK if dark else INK, name="Title", anchor=MSO_ANCHOR.TOP, line_spacing=1.0)


def footer(slide, n, dark=False):
    col = ON_DARK_SOFT if dark else MUTED
    textbox(slide, 0.6, 7.02, 8, 0.25, ["ManiDF · Manifold Distortion Field for IMTS forecasting"], size=10, color=col)
    textbox(slide, 11.73, 7.02, 1.0, 0.25, [str(n)], size=10, color=col, align=PP_ALIGN.RIGHT)


def new_slide(section=None, dark=False):
    s = prs.slides.add_slide(BLANK)
    bg(s, DARK_BG if dark else LIGHT_BG)
    idx = len(prs.slides) - 1
    if section:
        SECTIONS.append((section, idx))
    return s


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text.strip()


def card(slide, x, y, w, h, title, body, num=None, fill=PANEL, title_color=INK, body_size=14, title_size=17):
    rect(slide, x, y, w, h, fill)
    tx = x + 0.25
    if num is not None:
        circle_num(slide, x + 0.25, y + 0.25, 0.48, str(num), size=15)
        tx = x + 0.88
    textbox(slide, tx, y + 0.27, w - (tx - x) - 0.2, 0.5, [title], size=title_size, bold=True, color=title_color)
    textbox(slide, x + 0.25, y + 0.85, w - 0.5, h - 1.0, body if isinstance(body, list) else [body],
            size=body_size, color=BODY)


def section_divider(n, part, title, subtitle, minutes):
    s = new_slide(section=f"Part {part}: {title}", dark=True)
    circle_num(s, 0.6, 2.35, 0.9, part, fill=RUST, size=26)
    textbox(s, 1.75, 2.3, 10.5, 1.0, [title], size=40, font=HEAD, bold=True, color=ON_DARK)
    textbox(s, 1.75, 3.35, 10.0, 1.2, [subtitle], size=18, color=ON_DARK_SOFT)
    textbox(s, 1.75, 4.6, 6, 0.4, [minutes], size=14, bold=True, color=RUST_LIGHT)
    footer(s, n, dark=True)
    return s


def table(slide, x, y, w, rows, col_w, size=13, header_fill=INK, bold_cells=(), font_color=BODY, row_h=0.36, left_cols=(0,)):
    nr, nc = len(rows), len(rows[0])
    gt = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr))
    tbl = gt.table
    tblPr = tbl._tbl.tblPr
    style = tblPr.find(qn("a:tableStyleId"))
    if style is None:
        style = etree.SubElement(tblPr, qn("a:tableStyleId"))
    style.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"   # "No Style, Table Grid"
    for j, cw in enumerate(col_w):
        tbl.columns[j].width = Inches(cw)
    for i, row in enumerate(rows):
        tbl.rows[i].height = Inches(row_h)
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.margin_top = cell.margin_bottom = Inches(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = header_fill if i == 0 else (WHITE if i % 2 else PANEL)
            tf = cell.text_frame
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j in left_cols else PP_ALIGN.CENTER
            r = p.add_run(); r.text = str(val)
            r.font.size = Pt(size); r.font.name = TEXT
            r.font.bold = (i == 0) or ((i, j) in bold_cells)
            r.font.color.rgb = WHITE if i == 0 else (INK if (i, j) in bold_cells else font_color)
    return gt


# =================================================================================== deck
n = 0


def nxt():
    global n
    n += 1
    return n


# ---------------------------------------------------------------- 1 cover
s = new_slide(section="Opening", dark=True); nxt()
cover = FIG / "nb_cover_art.png"
im = Image.open(cover); im.crop((160, 0, im.width, im.height)).save(FIG / "nb_cover_art_trim.png")
image(s, FIG / "nb_cover_art_trim.png", 6.9, 1.2, 6.0, 4.6, alt="Illustration: a fractured rust-coloured grid on the left turning into a smooth blue manifold surface on the right")
textbox(s, 0.6, 1.25, 6.1, 0.35, ["UNDERGRADUATE LECTURE · 75 MINUTES"], size=12, bold=True, color=RUST_LIGHT)
textbox(s, 0.6, 1.7, 6.1, 2.6, ["A Manifold Distortion Field for Irregular Multivariate Time-Series Forecasting"],
        size=36, font=HEAD, bold=True, color=ON_DARK, line_spacing=1.0)
textbox(s, 0.6, 4.35, 6.0, 0.9, ["From geometry to a working PyTorch model: why missing data bends the manifold, and how ManiDF measures the damage"],
        size=17, color=ON_DARK_SOFT)
textbox(s, 0.6, 5.65, 6.2, 0.9, [[("Prof. Feynmann", {"bold": True, "color": ON_DARK})],
                                 "Based on Zhu, Xu, Shao, Yu, Xu & Wang, “ManiDF”, arXiv:2612.15218 (2026)"],
        size=13, color=ON_DARK_SOFT, spacing_after=3)
notes(s, """[0:00–0:02] Welcome. Today's paper: ManiDF (Zhu et al., arXiv 2612.15218, Dec 2026).
Hook: "Ninety-six percent of the numbers in a hospital ICU dataset are missing. Most methods fill the holes and move on. Today we argue the holes are information — and we will turn that idea into 300 lines of PyTorch."
Format: first half concepts and math (no heavy prerequisites beyond calculus and linear algebra), second half we read and run the code.
Materials: slides, lecture notes (Word), and the code folder lecture/code with a notebook lecture_demo.ipynb.""")

# ---------------------------------------------------------------- 2 roadmap
s = new_slide(); nxt()
header(s, "Roadmap", "Five parts, from intuition to implementation")
parts = [("I", "Why IMTS is hard", "Irregular, asynchronous, mostly missing", "0–10 min"),
         ("II", "The geometry", "Manifolds, embeddings, Prop. 1", "10–25"),
         ("III", "The distortion field", "Step-level and variable-level damage", "25–40"),
         ("IV", "Architecture & evidence", "Four stages; results; ablations", "40–50"),
         ("V", "PyTorch implementation", "Read, run and break the code", "50–71")]
for i, (num, t, d, m) in enumerate(parts):
    x = 0.6 + i * 2.47
    rect(s, x, 1.85, 2.27, 2.85, PANEL)
    circle_num(s, x + 0.25, 2.1, 0.62, num, size=15)
    textbox(s, x + 0.25, 2.9, 1.9, 0.75, [t], size=17, bold=True, color=INK, line_spacing=1.0)
    textbox(s, x + 0.25, 3.6, 1.85, 0.8, [d], size=13, color=BODY)
    textbox(s, x + 0.25, 4.3, 1.8, 0.3, [m], size=12, bold=True, color=RUST)
textbox(s, 0.6, 4.95, 12, 0.35, ["By the end of today you should be able to:"], size=16, bold=True, color=INK)
bullets(s, 0.6, 5.35, 12.1, 1.6, [
    "explain why forcing sparse data onto a regular grid distorts the geometry of a time series;",
    "compute both parts of the Manifold Distortion Field by hand for a small example;",
    "read, run and modify a PyTorch implementation, and judge the evidence critically."], size=15, gap=4)
footer(s, n)
notes(s, """[0:02–0:03] Read the five parts; point at the time stamps so students know when the code arrives (minute ~50).
Learning objectives are on the slide; tell them the exercises at the end test exactly these three.
Remaining 3 minutes at the end: questions.""")

# ================================================================= PART I
section_divider(nxt(), "I", "Why irregular time series are hard",
                "Real sensors do not tick together. Most of the table is empty, and the empty cells have a shape.", "≈ 10 minutes")
notes(prs.slides[-1], "[0:03] Transition. Ask: who has worked with a dataset where values were missing? What did you do? (Typical answers: drop rows, fill with mean, forward-fill.) Keep those answers — we'll come back to them.")

s = new_slide(); nxt()
header(s, "Part I · The data", "In real IMTS benchmarks, missing is the default")
stats = [("96.7%", "MIMIC", "ICU stays · 96 variables · 48 h", "Healthcare"),
         ("95.0%", "USHCN", "1,114 weather stations · 5 variables", "Climate"),
         ("85.7%", "PhysioNet", "ICU · 41 variables · 48 h", "Healthcare"),
         ("75.0%", "Human Activity", "3-D sensor positions · 12 variables", "Biomechanics")]
for i, (big, name, desc, dom) in enumerate(stats):
    x = 0.6 + i * 3.08
    rect(s, x, 1.85, 2.88, 3.0, WHITE, line=PANEL)
    textbox(s, x + 0.3, 2.05, 2.4, 0.3, [dom.upper()], size=11, bold=True, color=SLATE)
    textbox(s, x + 0.3, 2.4, 2.5, 1.0, [big], size=48, font=HEAD, bold=True, color=RUST)
    textbox(s, x + 0.3, 3.45, 2.4, 0.35, [name], size=18, bold=True, color=INK)
    textbox(s, x + 0.3, 3.85, 2.4, 0.8, [desc], size=13, color=BODY)
textbox(s, 0.6, 5.1, 12, 0.35, ["Missing ratio = share of empty cells after aligning all variables on one timeline (paper, Table 5)."],
        size=13, color=MUTED)
bullets(s, 0.6, 5.6, 12, 1.3, [
    [("Irregular: ", {"bold": True, "color": INK}), ("gaps between observations vary, even for one sensor.", {})],
    [("Asynchronous: ", {"bold": True, "color": INK}), ("each variable runs on its own clock; they rarely report together.", {})]], size=16, gap=4)
footer(s, n)
notes(s, """[0:03–0:05] IMTS = Irregular Multivariate Time Series. Four benchmarks used in the paper.
Key fact: if you line up all variables on a common time axis, 75–97% of the cells are empty.
Why? In an ICU, a lab test is ordered when a doctor is worried — so missingness is informative (not random).
Weather stations fail for days at a time (structured missingness).
Vocabulary to write on the board: irregular (uneven gaps), asynchronous (variables don't report together), structured missingness (missing in blocks, not at random).""")

s = new_slide(); nxt()
header(s, "Part I · The data", "One sample: eight sensors, eight clocks, and a blackout")
image(s, FIG / "fig1_irregular_sample.png", 0.6, 1.6, 8.3, 5.3, alt="Eight stacked time series with sparse observed dots over a grey hidden true signal; a shaded blackout from about 0.04 to 0.27 and a shaded forecast window after 0.75")
card(s, 9.2, 1.7, 3.55, 1.6, "Task", "Given the blue history (t < 0.75), predict the orange values at their query times.", num=1)
card(s, 9.2, 3.45, 3.55, 1.6, "Blackout", "Yellow band: every sensor is down at once. That is the largest gap, Δmax.", num=2)
card(s, 9.2, 5.2, 3.55, 1.65, "Hidden truth", "The grey curve exists but is never seen. It lives on a low-dimensional manifold.", num=3)
footer(s, n)
notes(s, """[0:05–0:07] This sample comes from our synthetic generator (lecture/code/imts_data.py), so we know the ground truth.
Point out: (1) each row has dots at different times — asynchrony; (2) some rows have long empty stretches — sensor outages; (3) the yellow band where everyone is silent — a global blackout.
Forecasting task (as in the paper): history window → predict observed values at given future query times.
Ask: "If you had to feed this to a neural network that expects a table with fixed columns and fixed time steps, what would you do?" → leads to TRC.""")

s = new_slide(); nxt()
header(s, "Part I · The status quo", "Today’s methods first build a regular grid, then forecast")
image(s, FIG / "nb_trc.png", 0.6, 1.65, 7.6, 3.0, alt="Two panels: direct imputation pads sparse data with blocky values; alignment strategies push asynchronous points into fixed-length bins")
textbox(s, 0.6, 4.75, 7.6, 0.4, ["Visual: from the course’s NotebookLM deck “The Geometry of Missing Data”."], size=11, color=MUTED)
card(s, 8.55, 1.65, 4.2, 2.35, "Direct imputation", ["Fill the holes: zeros, decay, interpolation, neural ODE trajectories.",
                                                      "GRU-D · Latent-ODE · CRU · Neural Flow"], body_size=13)
card(s, 8.55, 4.15, 4.2, 2.35, "Alignment", ["Organise points into patches, bins or graphs on a shared grid.",
                                             "tPatchGNN · GraFITi · TimeCHEAT · HyperIMTS · APN"], body_size=13)
textbox(s, 0.6, 5.3, 7.6, 1.4, [[("Temporal Representation Construction (TRC): ", {"bold": True, "color": INK}),
                                 ("map sparse, asynchronous observations into a sequence of K representation steps z₁ … z_K, then forecast from those steps.", {})]],
        size=16)
footer(s, n)
notes(s, """[0:07–0:09] The paper groups prior work under one name: Temporal Representation Construction (TRC).
Two families: (i) direct imputation — GRU-D decays toward the mean, Neural-ODE models integrate a latent trajectory between observations; (ii) alignment — tPatchGNN cuts the timeline into patches, GraFITi/TimeCHEAT build graphs, etc.
Common assumption: the network needs a sequence of evenly indexed steps. The step index k becomes a proxy for time.
Remind them of the answers from the start (mean fill, forward fill): those are TRC too.""")

s = new_slide(); nxt()
header(s, "Part I · The question", "Does forcing sparse data onto a grid bend its shape?")
image(s, FIG / "nb_fallacy.png", 0.6, 1.7, 12.1, 3.9, alt="Three panels: true manifold trajectories; a TRC clamp forcing points onto a grid; a collapsed red point cloud labelled semantic collapse")
rect(s, 0.6, 5.85, 12.1, 0.95, PANEL)
textbox(s, 0.85, 5.95, 11.6, 0.8, [[("Thesis of the paper: ", {"bold": True, "color": RUST}),
                                    ("with >90% missing, the grid itself injects geometric distortion. Treat the missing pattern as information and measure it explicitly.", {"color": INK})]],
        size=17, anchor=MSO_ANCHOR.MIDDLE)
footer(s, n)
notes(s, """[0:09–0:10] This is the research question of the paper, nearly verbatim: "Does force-fitting highly sparse IMTS onto a unified temporal representation compromise the latent semantic space?"
Cartoon (from the NotebookLM deck): A = smooth trajectories; B = the grid clamps them; C = their shape collapses.
Tell students: we will (1) make "shape" precise with manifolds, (2) see a proof sketch that TRC must distort, (3) see what ManiDF does instead.""")

# ================================================================= PART II
section_divider(nxt(), "II", "The geometry of a time series",
                "A hidden state moves smoothly on a manifold. Sensors are a window onto it — a window with holes.", "≈ 15 minutes")
notes(prs.slides[-1], "[0:10] Transition to the mathematical core. Reassure: only calculus and the idea of 'distance' are needed.")

s = new_slide(); nxt()
header(s, "Part II · Setup", "Manifold hypothesis: a hidden path, seen through sensors")
image(s, FIG / "eq_setup.png", 0.6, 1.75, 7.4, 2.0, align="left", alt="Equations: x*(t) = Phi(gamma(t)); Phi(gamma(t_k)) gives x_k^d if observed, empty otherwise; x_k^d = G(h(gamma(t_k))_d, delta_k,d)")
card(s, 8.4, 1.7, 4.35, 1.55, "γ(t) — the hidden state", "e.g. a patient’s physiology; moves continuously on a low-dimensional manifold 𝓜.", body_size=13)
card(s, 8.4, 3.4, 4.35, 1.55, "Φ — the observation map", "the sensors: turns the hidden state into D measurable numbers.", body_size=13)
card(s, 8.4, 5.1, 4.35, 1.75, "δₖ,d — the distortion rate", "how badly the observation of variable d at step k is degraded by the sampling pattern (0 = clean, 1 = lost).", body_size=13)
bullets(s, 0.6, 4.2, 7.4, 2.7, [
    [("Regular data: ", {"bold": True, "color": INK}), ("uniform samples along γ — the geometry is preserved.", {})],
    [("IMTS: ", {"bold": True, "color": INK}), ("Φ is only partially revealed at each time; most components are ∅.", {})],
    [("ManiDF’s modelling move (Def. 4): ", {"bold": True, "color": INK}), ("what we see is the ideal value modulated by a distortion field 𝒢(·, δ).", {})]],
    size=15, gap=8)
footer(s, n)
notes(s, """[0:10–0:13] Definitions 1–4 of the paper, in plain words.
Draw on the board: a curved surface (the manifold), a curve on it (γ(t)), arrows down to a number line per sensor (Φ).
Def. 1: ideal projection x*(t) = Φ(γ(t)).
Def. 2: in IMTS each component is either observed (x_k^d) or missing (∅).
Def. 3: distortion rate δ_{k,d} in [0,1] — a field over (time step × variable).
Def. 4: observation = 𝒢(ideal value, distortion). 𝒢 is not a formula; it is "whatever the network learns" — the restoration module.
Check understanding: "What is the dimension of 𝓜 for our synthetic data?" Answer: 2 (a torus), embedded in R^4, observed through 8 sensors.""")

s = new_slide(); nxt()
header(s, "Part II · Seeing a manifold", "Delay embedding lets us see the manifold from a single sensor")
image(s, FIG / "fig2_psr_collapse.png", 0.6, 1.6, 12.1, 4.1, alt="Three 3-D delay-embedding plots: a smooth looped surface for dense ground truth; a star of points along the axes for the zero-filled grid; points folded onto lines for the forward-filled grid")
textbox(s, 0.6, 5.8, 12.1, 0.5, [[("Takens-style embedding: ", {"bold": True, "color": INK}),
                                  ("z(t) = [x(t), x(t+τ), x(t+2τ)] ∈ ℝ³ traces the shape of the hidden dynamics (paper, App. A).", {})]], size=16)
textbox(s, 0.6, 6.35, 12.1, 0.5, ["Zero-filling sends 93% of points to the axes; forward-filling folds the loop onto line segments. Both are TRC, and both destroy the shape."],
        size=15, color=BODY)
footer(s, n)
notes(s, """[0:13–0:15] Phase-space reconstruction (PSR). Takens' theorem (informally): for a generic smooth system, plotting a single measured signal against delayed copies of itself reproduces the attractor's shape up to a smooth deformation.
Figure made by make_figures.py (fig2) on our synthetic torus data, one variable, delay τ = 12 grid steps, m = 3.
Left: dense truth — a smooth looped band. Middle: keep ~7% of points in bursts, zero-fill → most delay vectors have zeros → points pile up on the axes ("collapse"). Right: forward-fill → staircase signal → points fold onto lines.
Ask: "Which picture would you rather learn from?" """)

s = new_slide(); nxt()
header(s, "Part II · Evidence from the paper", "On real data, grid models shrink the manifold")
image(s, FIG / "paper_fig2_psr.png", 0.6, 1.65, 12.1, 4.1, alt="Paper Figure 2: delay-embedding surfaces and density maps for ground truth, APN and ManiDF on MIMIC and USHCN")
textbox(s, 0.6, 5.9, 12.1, 0.9, [[("Paper Fig. 2. ", {"bold": True, "color": INK}),
                                  ("PSR of one test-set variable on MIMIC (left) and USHCN (right). APN, a strong grid-based baseline, concentrates the density in a small central region; ManiDF’s reconstruction keeps the ground truth’s spread.", {})]],
        size=15)
footer(s, n)
notes(s, """[0:15–0:16] Paper Figure 2. Top: 3-D delay embeddings; bottom: 2-D kernel density.
APN (Liu et al., 2026) is one of the strongest recent TRC baselines; its output is compressed to the centre ("manifold collapse").
Critical-thinking note for students: this is qualitative evidence — one variable, concatenated test samples, visual comparison. It motivates but does not prove. The quantitative evidence comes in Part IV.""")

s = new_slide(); nxt()
header(s, "Part II · The theory", "Proposition 1: fixed steps must stretch as gaps grow")
image(s, FIG / "eq_prop1.png", 0.6, 1.7, 7.6, 2.0, align="left", alt="Bi-Lipschitz condition (1/L) d_M <= ||z_i - z_j|| <= L d_M; TRC step bound ||z_{k+1} - z_k|| <= C_Phi; conclusion L >= v_x Delta_max / (beta C_Phi)")
bullets(s, 0.6, 4.0, 7.6, 2.9, [
    [("L ", {"bold": True, "color": INK}), ("measures how much the representation distorts manifold distances (L = 1 is perfect).", {})],
    [("C_Φ ", {"bold": True, "color": INK}), ("bounds how far one representation step can move: the index k is a ruler with a fixed tick.", {})],
    [("v_x ", {"bold": True, "color": INK}), ("is a minimum speed of the signal; β is the Lipschitz constant of the sensors.", {})],
    [("Conclusion: ", {"bold": True, "color": RUST}), ("distortion grows at least linearly with the largest gap Δmax.", {})]], size=15, gap=8)
rect(s, 8.55, 1.7, 4.2, 5.1, PANEL)
textbox(s, 8.85, 1.95, 3.7, 0.4, ["Intuition"], size=18, bold=True, color=INK)
textbox(s, 8.85, 2.45, 3.65, 4.2, [
    "Walk for 1 hour or for 10 hours without anyone watching: TRC still records each walk as a single step of bounded length.",
    "Long trips get squashed into short steps, so nearby steps no longer mean nearby states.",
    "Big gaps are not just missing numbers; they are a geometric injury to the representation."], size=14, spacing_after=10)
footer(s, n)
notes(s, """[0:16–0:19] State Proposition 1 (paper Eq. 7 / App. B.4).
Bi-Lipschitz: a map is bi-Lipschitz with constant L if it never stretches or shrinks distances by more than a factor L. L close to 1 = faithful geometry.
Assumption 1 (TRC): consecutive representation steps are at most C_Φ apart regardless of physical gap length.
Assumption 2: during the longest gap, the signal keeps moving with speed ≥ v_x.
Conclusion: L ≥ v_x Δmax / (β C_Φ). As Δmax grows (more missingness), no fixed L works → TRC cannot preserve geometry uniformly.
Intuition box: a pedometer that logs 'one step' per check-in, no matter how long you walked.""")

s = new_slide(); nxt()
header(s, "Part II · The theory", "The proof in three lines")
image(s, FIG / "eq_proof.png", 0.6, 1.75, 9.2, 2.2, align="left", alt="(1) ||x*(t_{k+1}) - x*(t_k)|| >= v_x Delta_max (Lemma 1); (2) d_M >= (1/beta)||...|| >= (v_x/beta) Delta_max; (3) (1/L) d_M <= ||z_{k+1} - z_k|| <= C_Phi implies L >= v_x Delta_max/(beta C_Phi)")
for i, (t, b) in enumerate([("Step 1 · signal moves", "Over the longest gap the signal travels at least v_x · Δmax in sensor space (Lemma 1)."),
                            ("Step 2 · back to 𝓜", "Sensors stretch distances by at most β, so on the manifold the distance is at least v_x Δmax / β."),
                            ("Step 3 · squeeze", "TRC places the two endpoints one index apart, at most C_Φ. Divide: L must be large.")]):
    card(s, 0.6 + i * 4.1, 4.35, 3.9, 2.45, t, b, num=i + 1, body_size=14)
footer(s, n)
notes(s, """[0:19–0:22] Walk through each line on the board.
(1) Lemma 1: displacement over the gap ≥ v_x Δmax.
(2) Upper bi-Lipschitz bound of the sensors: ||x*(u) − x*(v)|| ≤ β d_M(u, v) ⇒ d_M ≥ ||Δx*||/β.
(3) Left bi-Lipschitz bound of the representation at the consecutive pair (k, k+1) plus the TRC step bound C_Φ ⇒ d_M / L ≤ C_Φ ⇒ L ≥ d_M / C_Φ ≥ v_x Δmax / (β C_Φ).
Pause: "Does every line look right to you?" Give them 30 seconds — next slide reveals a subtle problem in line (1).""")

s = new_slide(); nxt()
header(s, "Part II · Read critically", "Check the lemma: a trajectory can come back")
image(s, FIG / "fig4_prop1_check.png", 0.6, 1.6, 7.3, 3.45, alt="Plot of distance versus gap: arc length grows linearly, displacement oscillates and falls below the line v_x times Delta after about 0.55")
image(s, FIG / "eq_lemma_fix.png", 0.6, 5.15, 7.3, 1.7, align="left", alt="Paper: norm of integral >= integral of norm (wrong direction). Triangle inequality: norm of integral <= integral of norm (correct)")
rect(s, 8.25, 1.65, 4.5, 5.2, PANEL)
textbox(s, 8.5, 1.85, 4.0, 0.4, ["What goes wrong, and the fix"], size=18, bold=True, color=INK)
bullets(s, 8.5, 2.35, 4.05, 4.4, [
    "The proof of Lemma 1 (App. B.3) uses ‖∫ẋ dt‖ ≥ ∫‖ẋ‖ dt. The triangle inequality gives ≤.",
    "Counter-example (left, our torus data): displacement oscillates; it drops below v_x·Δ at Δ ≈ 0.55.",
    "On a compact 𝓜, d_M is bounded by its diameter, so it cannot grow linearly forever.",
    "Repair: use the path length travelled during the gap (or assume no return). The message survives: a bounded step cannot encode an unbounded journey."],
    size=14, gap=8)
footer(s, n)
notes(s, """[0:22–0:25] A teaching moment about reading papers.
Lemma 1 claims ||x*(t_{k+1}) − x*(t_k)|| ≥ v_x Δmax, and the proof writes ||∫ ẋ dt|| ≥ ∫ ||ẋ|| dt. That inequality runs the wrong way: the triangle inequality for integrals is ||∫ ẋ dt|| ≤ ∫ ||ẋ|| dt. A periodic signal returns to its start: displacement 0, arc length positive.
Our check (make_figures.py, fig4): on the synthetic torus trajectory the displacement stays bounded (~5) while v_x Δ grows; they cross near Δ ≈ 0.55.
Also: the paper assumes 𝓜 is compact, so d_M ≤ diam(𝓜); a linear lower bound in Δmax cannot hold for all Δmax.
Repair: replace displacement with arc length ℓ = ∫||ẋ|| dt ≥ v_x Δmax, and argue that a representation step of bounded size cannot encode the path information (or restrict to gaps shorter than the time the trajectory needs to return). The intuition and the design of ManiDF do not depend on the exact constant.
Tone: this is normal in research; finding and fixing such gaps is a skill we want them to practise. (Prof.: you may wish to verify independently before class.)""")

# ================================================================= PART III
section_divider(nxt(), "III", "The Manifold Distortion Field",
                "Instead of hiding the holes, measure them: one number per time step, one per variable and step.", "≈ 15 minutes")
notes(prs.slides[-1], "[0:25] Transition. Key sentence: 'ManiDF does not fill the holes. It computes, from the pattern of holes alone, how damaged each part of the sequence is, and tells the network.'")

s = new_slide(); nxt()
header(s, "Part III · Big idea", "Measure the damage instead of papering over it")
image(s, FIG / "paper_fig1_concept.png", 0.6, 1.65, 6.6, 5.2, alt="Paper Figure 1: ManiDF restores a distorted manifold via a distortion field (top) while TRC progressively distorts it through a unified time grid (bottom)")
card(s, 7.55, 1.65, 5.2, 2.45, "Step-level distortion δˢᵗᵉᵖₖ", ["One number per time slice k: how empty is the slice, how abnormal is the gap before it?",
                                                                  "→ injected into the embedding (Stage 1)."], num=1, body_size=14)
card(s, 7.55, 4.3, 5.2, 2.55, "Variable-level distortion δᵛᵃʳₖ,d", ["One number per variable and step: how erratic is this sensor, how unstable is its local density?",
                                                                     "→ weights the aggregation (Stage 3)."], num=2, body_size=14)
footer(s, n)
notes(s, """[0:25–0:27] Paper Figure 1: top row ManiDF (distorted manifold → distortion field → restored manifold → consistent semantics); bottom row TRC (unified time grid → progressively distorted manifold → inconsistent semantics).
Two granularities, two jobs:
• step-level = global health of a time slice → tells the encoder 'this step is unreliable';
• variable-level = local reliability of one channel → decides how much each observation counts when we summarise the history.
Important: both are computed from the mask and the timestamps only. No learning, no values. (Only the mixing weights γ, λ are learned.)""")

s = new_slide(); nxt()
header(s, "Part III · Step level", "Step-level distortion: how damaged is the whole time slice?")
image(s, FIG / "eq_step.png", 0.6, 1.7, 6.2, 3.45, align="left", alt="r_k = 1 - (1/D) sum_d M_k,d; Delta-hat_k = |t-bar_k - t-bar_{k-1}| / (max_j |t-bar_j - t-bar_{j-1}| + eps); delta_step_k = clip(alpha r_k + beta Delta-hat_k, 0, 1)")
card(s, 7.15, 1.65, 5.6, 1.9, "rₖ · coverage collapse", "Fraction of the D variables absent at slice k. rₖ = 0: everyone reported; rₖ → 1: an almost empty slice.", num="a", body_size=14)
card(s, 7.15, 3.7, 5.6, 1.9, "Δ̂ₖ · interval anomaly", "Gap before slice k divided by the largest gap in the sequence. Δ̂ₖ = 1 marks the biggest hole.", num="b", body_size=14)
card(s, 7.15, 5.75, 5.6, 1.1, "Mix and clip", "α = β = 1 in the official code; no learned parameters.", num="c", body_size=14)
textbox(s, 0.6, 5.45, 6.2, 1.4, [[("Union grid: ", {"bold": True, "color": INK}),
                                  ("one step k for every instant at which at least one variable was observed. Then every observed variable at step k shares tₖ, so t̄ₖ = tₖ.", {})]],
        size=14)
footer(s, n)
notes(s, """[0:27–0:30] Paper Eqs. (8)–(11).
(a) Coverage collapse r_k: 'how many sensors are silent right now'. Fewer observed variables → lower effective dimension of the slice → the map back to the manifold is ill-posed.
(b) Temporal interval anomaly: Eq. (9) defines a mask-weighted centroid timestamp t̄_k; on the union grid used by the code, all observed variables at step k share the same timestamp, so t̄_k = t_k. Eq. (10) normalises the gap by the largest gap in the sample.
(c) δ_step = clip(α r_k + β Δ̂_k, 0, 1). α, β are fixed (official code default 1.0; the run scripts never override them).
Foreshadow an exercise: with 90%+ missingness r_k ≈ 0.9 everywhere; with α = 1, small anomalies already hit the clip at 1. Ask students what that does to the signal.""")

s = new_slide(); nxt()
header(s, "Part III · Variable level", "Variable-level distortion: how reliable is this sensor right now?")
image(s, FIG / "eq_var.png", 0.6, 1.7, 8.2, 1.55, align="left", alt="Irr_d = tanh(Std_i(log(t_i^d - t_{i-1}^d + eps))); Den_k,d = tanh(Std_r(C_k,d)); delta_var_k,d = clip(gamma Irr_d + lambda Den_k,d, 0, 1)")
card(s, 0.6, 3.55, 5.95, 3.3, "Irr_d · interval irregularity", [
    "Take the gaps between consecutive observations of variable d; measure the spread of their logarithms.",
    "Periodic sensor → all gaps equal → Irr = 0. Bursty sensor → Irr → 1.",
    "The log makes it scale-free: 1 s vs 2 s is as irregular as 1 h vs 2 h."], num="a", body_size=14)
card(s, 6.8, 3.55, 5.95, 3.3, "Den_k,d · local continuity fluctuation", [
    "C_k,d = number of observations of d in a window of ±r steps (official r = 10).",
    "Den = tanh of the standard deviation of C inside the same window.",
    "Steady sampling → flat C → 0. Bursts and blackouts → C swings → 1."], num="b", body_size=14)
textbox(s, 9.1, 1.75, 3.65, 1.5, [[("Mixing: ", {"bold": True, "color": INK}),
                                   ("γ and λ are learnable scalars, initialised at 0.5 in the official code.", {})]], size=14)
footer(s, n)
notes(s, """[0:30–0:33] Paper Eqs. (12)–(14).
Irr_d is one number per variable (constant over time): std of log inter-observation intervals, squashed by tanh into [0,1).
Den_{k,d} is local: count observations of d in a sliding window of ±r union-grid steps (note: steps, not seconds); compute the windowed standard deviation of those counts; tanh.
Implementation detail from the official repository: C is a raw count (not divided by the window size) and the std is computed as sqrt(E[C²] − E[C]²) with box filters. With raw counts the tanh can saturate — exercise.
Mixing: δ_var = clip(γ Irr + λ Den, 0, 1); the paper writes γ, λ as fixed constants; the code makes them learnable (init 0.5).
Ask: "Why is a scale-free measure useful when one dataset is in milliseconds (Human Activity) and another in days (USHCN)?" """)

s = new_slide(); nxt()
header(s, "Part III · Your turn", "Work it by hand: three variables, six time steps")
image(s, FIG / "fig5_blackboard.png", 0.6, 1.6, 7.6, 3.4, alt="Table of a 3-variable, 6-step example with masks, r_k, Delta-hat_k and delta_step values")
rect(s, 8.5, 1.65, 4.25, 5.2, PANEL)
textbox(s, 8.75, 1.85, 3.8, 0.4, ["Try these (3 minutes)"], size=18, bold=True, color=INK)
bullets(s, 8.75, 2.35, 3.85, 4.4, [
    "r at t = 1? Only x1 reported: 1 − 1/3 = 0.67.",
    "Δ̂ at t = 7? Gap 4 over the largest gap 4: 1.00.",
    "Irr for x1? Gaps 1, 1, 5, 1 → logs 0, 0, ln 5, 0 → std = ln 5 · √3 / 4 ≈ 0.70 → tanh ≈ 0.60.",
    "Why is Irr for x3 equal to 1? Only one gap: no spread can be estimated, so treat it as unreliable."], size=14, gap=8)
textbox(s, 0.6, 5.2, 7.6, 1.6, [[("Hand-check in code: ", {"bold": True, "color": INK}),
                                 ("python distortion_field.py prints every number in this table (blackboard_example).", {"font": TEXT})],
                                "With α = β = 1 two slices are clipped at 1; halving the weights keeps them apart (0.63 vs 0.67)."],
        size=14, spacing_after=6)
footer(s, n)
notes(s, """[0:33–0:37] Active learning: students compute in pairs, then reveal.
Data: t = [0, 1, 2, 3, 7, 8]; x1 observed at 0,1,2,7,8; x2 at 0,2,8; x3 at 0,7. (The empty slice at t = 3 never happens on a real union grid; it is there to show r = 1.)
Answers on the slide. Extra: Den with r = 1 for x1 at k = 0: window counts C = {2, 3} → std 0.5 → tanh 0.46.
Point at the clipping: δ_step at t = 3 and t = 7 both become 1.00 with α = β = 1, so the network can't tell a missing slice from a long gap. With α = β = 0.5 they are 0.63 and 0.67.""")

s = new_slide(); nxt()
header(s, "Part III · On real-looking data", "The whole field for one sample, computed in milliseconds")
image(s, FIG / "fig3_distortion_field.png", 0.6, 1.55, 7.9, 5.35, alt="Four panels: observation mask; step-level distortion curves; variable-level distortion heatmap; aggregation weights heatmap")
bullets(s, 8.8, 1.75, 3.95, 5.1, [
    [("Mask (top): ", {"bold": True, "color": INK}), ("86% empty; usually one sensor per step.", {})],
    [("Step level: ", {"bold": True, "color": INK}), ("the blackout spikes Δ̂; with α = β = 1 the curve sits near the clip.", {})],
    [("Variable level: ", {"bold": True, "color": INK}), ("each sensor has its own reliability band; darker = more distorted.", {})],
    [("Weights (bottom): ", {"bold": True, "color": INK}), ("only observed cells count, and reliable ones count more.", {})]], size=14, gap=10)
footer(s, n)
notes(s, """[0:37–0:40] Figure from make_figures.py (fig3) for the same synthetic sample as slide 5.
Read top to bottom. The point: the field is cheap (no learning), dense (defined everywhere on the grid) and interpretable.
Note the saturation of δ_step at α = β = 1 (black line near 1) vs α = β = 0.5 (dashed) — this is the exercise from Part V.
Bottom panel: the aggregation weights w̃ — each row sums to 1 over time; the model's summary of each variable leans on its most reliable observations.""")

# ================================================================= PART IV
section_divider(nxt(), "IV", "Architecture and evidence",
                "Two plug-in points for the field, a standard encoder in between, and what the experiments show.", "≈ 10 minutes")
notes(prs.slides[-1], "[0:40] Transition. 'Now we know what the field is. Where does it go in a network, and does it help?'")

s = new_slide(); nxt()
header(s, "Part IV · Architecture", "Four stages: embed, encode, aggregate, decode")
image(s, FIG / "paper_fig3_arch.png", 0.6, 1.55, 8.6, 5.35, alt="Paper Figure 3: ManiDF pipeline with distortion embedding, spatiotemporal encoder, distortion aggregation and forecasting decoder, plus the four field components")
for i, (t, b) in enumerate([("1 · Distortion embedding", "value + mask + time + projected δˢᵗᵉᵖ"),
                            ("2 · Spatio-temporal encoder", "Transformer over time, adaptive GNN over variables"),
                            ("3 · Distortion aggregation", "weighted sum over time with (1 − δᵛᵃʳ)·M"),
                            ("4 · Forecasting decoder", "MLP on [variable vector ‖ query time]")]):
    y = 1.6 + i * 1.33
    rect(s, 9.5, y, 3.25, 1.18, PANEL)
    textbox(s, 9.7, y + 0.12, 2.9, 0.35, [t], size=14, bold=True, color=INK)
    textbox(s, 9.7, y + 0.5, 2.9, 0.65, [b], size=13, color=BODY)
footer(s, n)
notes(s, """[0:40–0:42] Paper Figure 3. Left boxes (i)–(iv): the four field components we just computed. Right: the four stages.
Emphasise the design: the backbone (Transformer + GNN) is standard and borrowed from prior work (adaptive graph from STA-GANN). The novelty is only the two injection points of the field: Stage 1 (step level) and Stage 3 (variable level).
Size: 0.31M parameters in the official model; 6.4 s per epoch on their benchmark (paper Table 3).""")

s = new_slide(); nxt()
header(s, "Part IV · Architecture", "Where the field enters the equations")
image(s, FIG / "eq_model.png", 0.6, 1.7, 8.0, 3.1, align="left", alt="Model equations: embedding with step distortion; encoder GNN(Transformer(...)); weights w = (1 - delta_var) M and weighted sum; decoder MLP([h_d || t_j])")
card(s, 0.6, 5.05, 3.9, 1.8, "Stage 1 · Eq. 16", "δˢᵗᵉᵖ is projected to a vector and added to every variable’s token at step k.", body_size=13)
card(s, 4.7, 5.05, 3.9, 1.8, "Stage 3 · Eqs. 20–22", "Unobserved cells get weight 0; distorted cells are down-weighted; weights sum to 1 per variable.", body_size=13)
rect(s, 8.95, 1.7, 3.8, 5.15, PANEL)
textbox(s, 9.2, 1.9, 3.4, 0.4, ["Why two places?"], size=18, bold=True, color=INK)
textbox(s, 9.2, 2.4, 3.35, 4.3, [
    "Step level is global: the encoder should know a slice is unreliable before mixing information across time.",
    "Variable level is local: when compressing a whole history into one vector per variable, trust the clean observations.",
    "Ablation (next slides): removing either one hurts."], size=14, spacing_after=10)
footer(s, n)
notes(s, """[0:42–0:45] Paper Eqs. (15)–(25).
Eq. 16: z = E_val(x, M) + M·E_time(t) + e_step. Note M·E_time: the clock is only added where the variable was observed.
Eq. 17–19: feature refinement (two ReLU layers), Transformer along time for each variable, adaptive GNN across variables.
Eq. 20–22: w = (1 − δ_var)·M; normalise over time; weighted sum → one vector h_d per variable. Eq. 23: another adaptive GNN across variables.
Eq. 24: decoder MLP takes [h_d ‖ t_query] → prediction. Loss: MSE over queried points (Eq. 25).
Observation for students: the decoder sees the query time as a real number — no grid in the output either.""")

s = new_slide(); nxt()
header(s, "Part IV · Results", "Best on 5 of 8 dataset–metric pairs, second on the other 3")
res_rows = [["Method", "PhysioNet MSE", "PhysioNet MAE", "MIMIC MSE", "MIMIC MAE", "Activity MSE", "Activity MAE", "USHCN MSE", "USHCN MAE"],
            ["tPatchGNN (2024)", "4.98", "3.72", "1.69", "7.22", "2.66", "3.15", "5.00", "3.08"],
            ["GraFITi (2024)", "6.02", "3.73", "1.71", "6.94", "2.73", "3.14", "5.09", "3.09"],
            ["TimeCHEAT (2025)", "5.05", "3.89", "1.70", "7.40", "4.06", "4.65", "4.42", "3.10"],
            ["HyperIMTS (2025)", "4.59", "4.50", "1.72", "7.23", "4.36", "4.12", "5.21", "3.21"],
            ["APN (2026)", "4.99", "3.70", "1.70", "7.33", "2.83", "3.23", "5.69", "3.51"],
            ["ManiDF", "4.96", "3.63", "1.67", "7.16", "2.57", "3.10", "4.95", "3.05"]]
best = {(4, 1), (6, 2), (6, 3), (2, 4), (6, 5), (6, 6), (3, 7), (6, 8)}
table(s, 0.6, 1.7, 12.1, res_rows, [2.3] + [1.225] * 8, size=13, bold_cells=best, row_h=0.42)
textbox(s, 0.6, 4.75, 12.1, 0.6, ["Bold = best in column. Scales: PhysioNet MSE ×10⁻³, MAE ×10⁻²; MIMIC ×10⁻²; Activity MSE ×10⁻³, MAE ×10⁻²; USHCN ×10⁻¹. Means of 5 seeds (paper, Table 1; excerpt of 21 baselines)."],
         size=12, color=MUTED)
bullets(s, 0.6, 5.4, 12.1, 1.5, [
    "Consistent rather than dominant: ManiDF is never worse than second, but margins are often within one standard deviation (e.g. MIMIC MSE 1.67 ± 0.08 vs 1.69 ± 0.09).",
    "Efficient: 0.31 M parameters and 6.4 s per epoch, 12–14× faster per epoch than HyperIMTS and TimeCHEAT (paper, Table 3)."], size=15, gap=6)
footer(s, n)
notes(s, """[0:45–0:48] Paper Table 1 (excerpt; the full table has 21 baselines including regular MTS models like PatchTST and TimesNet, which do much worse).
Best per column: PhysioNet MSE — HyperIMTS (4.59 vs 4.96); MIMIC MAE — GraFITi (6.94 vs 7.16); USHCN MSE — TimeCHEAT (4.42 vs 4.95). Everywhere else ManiDF is best.
Teach statistical literacy: look at the ± std in the paper. MIMIC MSE: ManiDF 1.67±0.08 vs tPatchGNN 1.69±0.09 → overlapping. Human Activity is the clearest gain (2.57±0.04 vs 2.66±0.09).
Caution about the NotebookLM deck's 'State-of-the-art dominance' slide: it overstates; the honest summary is 'consistently top-2'.""")

s = new_slide(); nxt()
header(s, "Part IV · Evidence", "Both uses of the field matter, most at high distortion")
abl = [["Variant", "PhysioNet MSE", "USHCN MSE", "Activity MSE", "MIMIC MSE"],
       ["w/o Emb (no δˢᵗᵉᵖ)", "5.41", "5.24", "2.68", "1.79"],
       ["w/o Agg (mean pooling)", "5.16", "5.42", "2.69", "1.90"],
       ["w/o Both", "5.29", "5.26", "2.74", "1.79"],
       ["ManiDF (full)", "4.96", "4.95", "2.57", "1.67"]]
table(s, 0.6, 1.75, 6.6, abl, [2.4, 1.05, 1.05, 1.05, 1.05], size=13, bold_cells={(4, 1), (4, 2), (4, 3), (4, 4)}, row_h=0.45)
textbox(s, 0.6, 4.1, 6.6, 0.5, ["Paper Table 2 (MSE; same scales as Table 1). Bold = best."], size=12, color=MUTED)
bullets(s, 0.6, 4.6, 6.6, 2.3, [
    "Removing either component hurts on all four datasets.",
    "Oddity worth discussing: on PhysioNet and MIMIC, removing both is no worse than removing only one.",
    "Distortion groups (right): every model degrades as distortion rises; ManiDF has the lowest MSE at each level (Human Activity)."], size=14, gap=6)
image(s, FIG / "paper_fig4_levels.png", 7.5, 1.7, 5.25, 4.4, alt="Paper Figure 4: MSE versus distortion level (low, medium, high) for ManiDF, tPatchGNN, APN and HyperIMTS, bubble size proportional to MAE")
textbox(s, 7.5, 6.2, 5.25, 0.7, ["Paper Fig. 4, Human Activity. (“HyperISTS” in the legend is HyperIMTS.)"], size=12, color=MUTED)
footer(s, n)
notes(s, """[0:48–0:50] Ablation (paper Table 2): w/o Emb removes the step-level embedding; w/o Agg replaces weighted aggregation with a plain mean; w/o Both removes both.
Discussion prompt: on PhysioNet/MIMIC 'w/o Both' is not the worst. Possible reasons: interactions between components, seed noise, or each component compensating for the other's absence. A good question for a project.
Figure 4: test samples split by their distortion level using the field itself. Errors rise with distortion for everyone — supporting the claim that distortion is structured, not noise. At high distortion ManiDF ≈ 3.1e-3 vs tPatchGNN ≈ 3.25e-3, HyperIMTS ≈ 3.7e-3.
Caution: the NotebookLM deck's chart 'The Proof: Survival in High-Distortion Environments' does NOT match the paper — it shows ManiDF flat at the bottom. Use the paper's figure.""")

# ================================================================= PART V
section_divider(nxt(), "V", "From equations to PyTorch",
                "A compact re-implementation that mirrors the official code. We read it, run it, and break it on purpose.", "≈ 20 minutes")
notes(prs.slides[-1], "[0:50] Switch to the laptop if doing live coding: open lecture/code/lecture_demo.ipynb (or lecture_demo.py in VS Code). Everything runs on CPU in a few minutes.")

s = new_slide(); nxt()
header(s, "Part V · Code map", "Six files, one tensor convention")
files = [["File", "What it does", "Paper"],
         ["imts_data.py", "Torus manifold → sensors → irregular sampling; union-grid tensors", "Defs. 1–2"],
         ["distortion_field.py", "r, Δ̂, δˢᵗᵉᵖ, Irr, Den, δᵛᵃʳ — no learning", "Eqs. 8–14"],
         ["manidf_model.py", "The four stages + masked MSE", "Eqs. 15–25"],
         ["train_demo.py", "Training, early stopping, ablation table", "Table 2"],
         ["make_figures.py", "Every figure in this lecture", "Figs. 2–4"],
         ["lecture_demo.ipynb", "The live walkthrough we follow now", "—"]]
table(s, 0.6, 1.7, 7.9, files, [2.2, 4.45, 1.25], size=13, row_h=0.5, left_cols=(0, 1))
rect(s, 8.8, 1.7, 3.95, 5.15, PANEL)
textbox(s, 9.05, 1.9, 3.5, 0.4, ["Tensor shapes"], size=18, bold=True, color=INK)
code(s, 9.05, 2.45, 3.45, 2.75, """x, m    (B, L, D)
t       (B, L)
valid   (B, L)
irr     (B, D)
den     (B, L, D)
tq      (B, Lq)
xq, mq  (B, Lq, D)""", size=13)
textbox(s, 9.05, 5.35, 3.5, 1.4, ["B batch · L union-grid steps · D variables · Lq query steps."], size=13, color=BODY)
footer(s, n)
notes(s, """[0:50–0:52] Orientation. The official repository (github.com/ICT-Weijie/ManiDF, model/ManiDF.py) has the same structure; our teaching version simplifies three things (documented at the top of manidf_model.py): one Transformer layer and one GNN hop (same as the official run scripts), static adaptive adjacency, and Irr/Den precomputed in the data collate.
Union grid: every timestamp at which any variable was observed becomes a step; mask m says who reported.
Padding detail worth mentioning: padded steps repeat the last real timestamp; padding with t = 0 would create a fake Δmax.""")

s = new_slide(); nxt()
header(s, "Part V · distortion_field.py", "Step-level distortion is four lines of tensor code")
code(s, 0.6, 1.65, 8.3, 4.6, """def coverage_collapse(m):                     # Eq. 8   (B,L,D) -> (B,L)
    D = m.shape[-1]
    return 1.0 - m.sum(-1) / D

def temporal_interval_anomaly(m, t, valid):   # Eqs. 9-10
    t_d   = t.unsqueeze(-1).expand_as(m)
    t_bar = (t_d * m).sum(-1) / (m.sum(-1) + EPS)        # centroid
    t_bar = torch.where(m.sum(-1) > 0, t_bar, t)
    gap = torch.zeros_like(t_bar)
    gap[:, 1:] = (t_bar[:, 1:] - t_bar[:, :-1]).abs()
    gap = gap * valid                                    # no gaps in padding
    return gap / (gap.max(dim=1, keepdim=True).values + EPS)

def step_level_distortion(m, t, valid, alpha=1.0, beta=1.0):   # Eq. 11
    r, d_hat = coverage_collapse(m), temporal_interval_anomaly(m, t, valid)
    return torch.clamp(alpha * r + beta * d_hat, 0.0, 1.0)""", size=13)
card(s, 9.2, 1.65, 3.55, 2.2, "Read it", "Every line maps to one symbol of Eqs. 8–11. Vectorised over batch and time: no Python loops.", body_size=13)
card(s, 9.2, 4.05, 3.55, 2.2, "Ask", "What happens to Δ̂ if a sample has only one step? (Hint: EPS.)", body_size=13)
footer(s, n)
notes(s, """[0:52–0:55] Walk through line by line; ask a student to say which equation each line implements.
Answer to the 'Ask': with one step, gap is all zeros, max = 0, division by EPS gives 0/EPS = 0 → Δ̂ = 0. Safe.
Live: run blackboard_example() — cell 'The Manifold Distortion Field — first on the blackboard example' in the notebook.""")

s = new_slide(); nxt()
header(s, "Part V · distortion_field.py", "Variable-level distortion: a loop for Irr, box filters for Den")
code(s, 0.6, 1.65, 8.3, 5.2, """def interval_irregularity(m, t):                  # Eq. 12 -> (B, D)
    out = torch.ones(B, D)                         # default: unreliable
    for b in range(B):
        for d in range(D):
            obs_t = t[b][m[b, :, d] > 0]
            if obs_t.numel() >= 3:                 # need >= 2 intervals
                log_dt = torch.log(obs_t.diff().abs() + EPS)
                out[b, d] = torch.tanh(log_dt.std(unbiased=False))
    return out

def local_continuity_fluctuation(m, valid, radius=10):   # Eq. 13
    box = lambda z: conv1d(z, ones(2*radius+1), padding=radius)  # per variable
    C       = box(m * v)                           # local count C_{k,d}
    n       = box(v).clamp(min=1)                  # real steps in window
    mean    = box(C * v) / n
    mean_sq = box(C * C * v) / n
    return tanh(sqrt(mean_sq - mean**2)) * v       # Std_r(C), squashed""", size=13)
card(s, 9.2, 1.65, 3.55, 2.45, "Design choice", "Official code returns Irr = 1 only with zero intervals; we require two, since the std of one number is 0, not ‘regular’.", body_size=13)
card(s, 9.2, 4.3, 3.55, 2.55, "Why box filters?", "A window sum is a convolution with a vector of ones. E[C²] − E[C]² gives the windowed variance in O(L).", body_size=13)
footer(s, n)
notes(s, """[0:55–0:58] Slide shows a slightly condensed version of the file (the real code reshapes to (B·D, 1, L) for conv1d; open distortion_field.py to show it).
Discuss the edge-case choice: two intervals minimum. The official code uses one, which gives Irr = 0 (perfectly regular!) for a variable seen exactly twice — arguably the opposite of what we want.
Box-filter trick: windowed mean and windowed variance via three convolutions, O(L) instead of O(L·r). Clamp tiny negative variances from float round-off.""")

s = new_slide(); nxt()
header(s, "Part V · manidf_model.py", "Stages 1–2: embedding and spatio-temporal encoder")
code(s, 0.6, 1.65, 8.3, 5.2, """d_step, d_var = self.distortion_field(batch)        # (B,L), (B,L,D)

# Stage 1 - Eq. 16
z = self.value_emb(torch.stack([x, m], dim=-1))    # E_val(x, M)
z = z + m.unsqueeze(-1) * self.time_emb(t).unsqueeze(2)   # M * E_time(t)
if self.use_dist_emb:
    z = z + self.dist_emb(d_step.unsqueeze(-1)).unsqueeze(2)  # W d_step + b

# Stage 2 - Eqs. 17-19
z = self.refine(z)                                 # Linear-ReLU-Linear-ReLU
z = z.permute(0, 2, 1, 3).reshape(B * D, L, H)     # one sequence per variable
pad = (~valid).repeat_interleave(D, dim=0)
z = self.temporal(self.pos(z), src_key_padding_mask=pad)   # Transformer
z = z.reshape(B, D, L, H).permute(0, 2, 1, 3)      # back to (B, L, D, H)
h_spa = self.spatial(z)                            # adaptive GNN over variables""", size=13)
card(s, 9.2, 1.65, 3.55, 2.45, "Two clocks", "self.pos encodes the index k (the TRC ruler); time_emb encodes real time t. ManiDF keeps both.", body_size=13)
card(s, 9.2, 4.3, 3.55, 2.55, "Learned graph", "A = softmax(ReLU(E₁E₂)): nobody tells the model which sensors are related.", body_size=13)
footer(s, n)
notes(s, """[0:58–1:01] Shapes in comments. Emphasise the reshape trick: (B, L, D, H) → (B·D, L, H) so the Transformer runs once per variable, in parallel.
TimeEmbedding = one linear term + (H−1) learnable sinusoids (official embed.py). ValueEmbedding = Linear(2 → H) on [value, mask].
Ask: 'Why multiply the time embedding by m?' → so unobserved cells don't pretend to have a measurement at that time; they only carry the step distortion and the value-embedding of (0, 0).
AdaptiveGraphConv: learned adjacency, one hop (official: hop = 1).""")

s = new_slide(); nxt()
header(s, "Part V · manidf_model.py", "Stages 3–4: weight by reliability, decode at any time")
code(s, 0.6, 1.65, 8.3, 4.3, """# Stage 3 - Eqs. 20-23
w = (1.0 - d_var) * m if self.use_dist_agg else m.clone()   # Eq. 20
w = w * valid.unsqueeze(-1)
w_tilde = w / (w.sum(dim=1, keepdim=True) + 1e-6)          # Eq. 21
h = (w_tilde.unsqueeze(-1) * h_spa).sum(dim=1)              # Eq. 22: (B, D, H)
h = self.var_ln(h + self.var_gnn(h))                        # Eq. 23

# Stage 4 - Eq. 24:  x_hat = MLP([h_d || t_j])
h_rep = h.unsqueeze(1).expand(B, Lq, D, H)
t_rep = tq[:, :, None, None].expand(B, Lq, D, 1)
y_hat = self.decoder(torch.cat([h_rep, t_rep], -1)).squeeze(-1)   # (B, Lq, D)

loss = ((y_hat - xq) ** 2 * mq).sum() / mq.sum()           # Eq. 25, masked""", size=13)
textbox(s, 0.6, 6.1, 8.3, 0.75, [[("Ablation switches: ", {"bold": True, "color": INK}),
                                  ("use_dist_emb=False ↔ “w/o Emb”; use_dist_agg=False ↔ “w/o Agg” (plain mean over observed steps).", {})]], size=14)
card(s, 9.2, 1.65, 3.55, 2.45, "Gradient path", "γ and λ get gradients only through the weights w — the field is trained by the forecasting loss alone.", body_size=13)
card(s, 9.2, 4.3, 3.55, 2.55, "No output grid", "The decoder takes the query time as a real number, so it can forecast at any timestamp.", body_size=13)
footer(s, n)
notes(s, """[1:01–1:04] Stage 3 is the second injection point: the weights. Show that w̃ sums to 1 over time for each variable (notebook prints this).
Stage 4: broadcasting trick — repeat the variable vector for each query time, concatenate the time, one shared MLP.
Masked loss: only observed future points count; padding and unobserved queries are ignored.
Question: 'What would happen if a variable had no observations in the history?' → all weights 0 → h_d = 0 → the decoder still predicts from the graph-refined (Eq. 23) neighbours. Nice illustration of why the post-aggregation GNN helps.""")

s = new_slide(); nxt()
header(s, "Part V · Live demo", "Our synthetic replication of the ablation")
abl_path = HERE / "results" / "ablation.json"
if abl_path.exists():
    R = json.loads(abl_path.read_text(encoding="utf-8"))
    res, a = R["results"], R["args"]
    rows = [["Model", "Test MSE", "Test MAE"]]
    order = ["Last observed value", "w/o Both", "w/o Emb", "w/o Agg", "ManiDF (full)"]
    for k in order:
        if k in res:
            r = res[k]
            if "mse_std" in r:
                rows.append([k, f"{r['mse']:.3f} ± {r['mse_std']:.3f}", f"{r['mae']:.3f} ± {r['mae_std']:.3f}"])
            else:
                rows.append([k, f"{r['mse']:.3f}", f"{r['mae']:.3f}"])
    learned = [i for i in range(1, len(rows)) if "±" in rows[i][1]]
    best_i = min(learned, key=lambda i: float(rows[i][1].split()[0]))
    table(s, 0.6, 1.75, 6.9, rows, [2.7, 2.1, 2.1], size=14, bold_cells={(best_i, 1), (best_i, 2)}, row_h=0.5)
    setup = (f"{a['n_train']} train / {a['n_val']} val / {a['n_test']} test samples · D = {a['D']} · "
             f"{len(a['seeds'])} seeds · up to {a['epochs']} epochs · hidden {a['hidden']} · bold = lowest MSE")
    textbox(s, 0.6, 4.95, 6.9, 0.6, [setup], size=12, color=MUTED)
else:
    textbox(s, 0.6, 1.8, 6.9, 1.0, ["[Run python train_demo.py and rebuild the deck to fill this table]"], size=16, color=RUST)
code(s, 7.85, 1.75, 4.9, 1.6, """cd lecture/code
python train_demo.py              # full run
python train_demo.py --epochs 5   # in class""", size=13)
bullets(s, 7.85, 3.6, 4.9, 3.3, ["SYNTH_TAKEAWAYS"], size=14, gap=8)
footer(s, n)
notes(s, "SYNTH_NOTES")
DEMO_SLIDE = s

s = new_slide(); nxt()
header(s, "Part V · Think critically", "Four exercises that test real understanding")
ex = [("Saturation", "With 85–97% missing, rₖ ≈ 0.9. What fraction of steps hit the clip at α = β = 1? Retrain with --alpha 0.5 --beta 0.5.",
       "Where: step_level_distortion · train_demo.py"),
      ("Raw counts", "Den uses raw counts with r = 10. What is the largest possible Std_r(C)? What does tanh do to it?",
       "Where: local_continuity_fluctuation"),
      ("Repair Lemma 1", "Rewrite Lemma 1 and Proposition 1 with arc length. Which constants change, and which assumption must be added?",
       "Where: paper App. B.3–B.4 · fig4_prop1_check.png"),
      ("Ablate the clock", "Delete TimeEmbedding and keep only the index encoding. Why is this ‘TRC by the back door’?",
       "Where: ManiDF.encode, Stage 1")]
for i, (t, b, w) in enumerate(ex):
    x = 0.6 + (i % 2) * 6.15
    y = 1.75 + (i // 2) * 2.6
    card(s, x, y, 5.95, 2.4, t, b, num=i + 1, body_size=14)
    textbox(s, x + 0.25, y + 1.88, 5.4, 0.35, [w], size=12, color=SLATE, bold=True)
footer(s, n)
notes(s, """[1:08–1:11] Homework (also listed in the notebook's last cell).
1. Saturation: measured fraction in our demo batch: ≈ 47% of steps clipped at 1 with α = β = 1 (notebook prints it). Expected learning: clipping destroys information; tuning α, β (or a sigmoid instead of clip) may help.
2. Raw counts: C ∈ [0, 2r+1] = [0, 21]; max std of values in [0, 21] is 10.5 (half at 0, half at 21) → tanh(10.5) ≈ 1. Any std above ~2 is already ≈ 0.96–1: saturation again. Normalising C by the window size would keep it informative.
3. Lemma 1 repair: ℓ = ∫‖ẋ‖dt ≥ v_x Δmax; the bound must be stated for path length, or restricted to gaps shorter than the return time.
4. Clock ablation: without E_time the model only knows step indices → exactly the TRC assumption the paper criticises.""")

# ================================================================= WRAP-UP
s = new_slide(section="Wrap-up", dark=True); nxt()
textbox(s, 0.6, 0.5, 12, 0.35, ["WRAP-UP"], size=12, bold=True, color=RUST_LIGHT)
textbox(s, 0.6, 0.85, 12, 0.8, ["Three ideas to take home"], size=34, font=HEAD, bold=True, color=ON_DARK)
take = [("Missingness has geometry", "Large, structured gaps bend the representation of a trajectory; fixed-step grids cannot follow."),
        ("Measure, then use", "The distortion field is computed from masks and timestamps alone, then steers the embedding and the aggregation."),
        ("Read with a pencil", "Results are consistent but modest; one lemma needs repair. Good science invites both checks.")]
for i, (t, b) in enumerate(take):
    x = 0.6 + i * 4.1
    circle_num(s, x, 2.2, 0.75, str(i + 1), size=22)
    textbox(s, x, 3.15, 3.8, 0.9, [t], size=21, font=HEAD, bold=True, color=ON_DARK, line_spacing=1.0)
    textbox(s, x, 4.1, 3.75, 2.0, [b], size=15, color=ON_DARK_SOFT)
footer(s, n, dark=True)
notes(s, """[1:11–1:13] Recap the three ideas. Connect back to the opening question: 'the holes are information'.
If time is short, skip the exercises slide and assign it as homework.""")

s = new_slide(); nxt()
header(s, "Resources", "Where to go next")
bullets(s, 0.6, 1.75, 7.3, 5.0, [
    [("Paper: ", {"bold": True, "color": INK}), ("W. Zhu, B. Xu, Z. Shao, C. Yu, Y. Xu, F. Wang. ManiDF: A Manifold Distortion Field for Irregular Multivariate Time Series Forecasting. arXiv:2612.15218, 2026.", {})],
    [("Official code: ", {"bold": True, "color": INK}), ("github.com/ICT-Weijie/ManiDF (PyTorch; PhysioNet, MIMIC, USHCN, Human Activity loaders).", {})],
    [("Teaching code: ", {"bold": True, "color": INK}), ("lecture/code (this lecture): data, field, model, training, figures, notebook.", {})],
    [("Background: ", {"bold": True, "color": INK}), ("tPatchGNN (Zhang et al., ICML 2024) for the union-grid pipeline; Takens embedding for PSR; Latent-ODE (Rubanova et al., 2019) for continuous-time TRC.", {})]],
    size=15, gap=12)
rect(s, 8.3, 1.75, 4.45, 3.6, PANEL)
textbox(s, 8.55, 1.95, 4.0, 0.4, ["Questions"], size=20, font=HEAD, bold=True, color=INK)
textbox(s, 8.55, 2.5, 3.95, 4.0, [
    "Is a missing value ever ‘just missing’?",
    "Where else does a fixed grid distort geometry? (Images? Point clouds? Graphs?)",
    "How would you learn α, β instead of fixing them, without the clip saturating?"], size=15, spacing_after=14)
footer(s, n)
notes(s, "[1:13–1:15] Questions. Suggested seed questions are on the slide. Point students to the code folder and the notebook for the exercises.")


# ---------------------------------------------------------------- synthetic results text
def fill_demo_slide():
    s = DEMO_SLIDE
    if not abl_path.exists():
        take, note = ["Run the training script to fill in results."], "Run train_demo.py first."
    else:
        res = json.loads(abl_path.read_text(encoding="utf-8"))["results"]
        full, both = res.get("ManiDF (full)"), res.get("w/o Both")
        emb, agg = res.get("w/o Emb"), res.get("w/o Agg")
        lv = res.get("Last observed value")
        learned = {k: res[k] for k in ["ManiDF (full)", "w/o Emb", "w/o Agg", "w/o Both"]}
        spread = max(v["mse"] for v in learned.values()) - min(v["mse"] for v in learned.values())
        noise = max(v["mse_std"] for v in learned.values())
        best = min(learned, key=lambda k: learned[k]["mse"])
        verdict = ("All four variants lie within one seed-to-seed standard deviation: no measurable gain from the field here."
                   if spread < noise else f"Lowest mean MSE: {best}.")
        take = [f"Every learned variant beats ‘repeat the last value’ ({lv['mse']:.2f} MSE) by about 3×.",
                verdict,
                "Why? Our missingness is independent of the signal, and δˢᵗᵉᵖ is clipped at 1 on ≈ 47% of steps.",
                "Lesson: the field can only help when the sampling pattern carries information."]
        note = (f"[1:04–1:08] Results of python train_demo.py on the synthetic torus data (results/ablation.md; 3 seeds, 2000 training samples, ~16 min on a GPU). "
                f"MSE mean±std — full {full['mse']:.4f}±{full['mse_std']:.4f}; w/o Emb {emb['mse']:.4f}±{emb['mse_std']:.4f}; "
                f"w/o Agg {agg['mse']:.4f}±{agg['mse_std']:.4f}; w/o Both {both['mse']:.4f}±{both['mse_std']:.4f}; last value {lv['mse']:.4f}. "
                "Be candid: on this toy problem the variants are statistically indistinguishable. Two reasons worth discussing: "
                "(1) in our generator, sensor outages and blackouts are drawn independently of the hidden state, so the missing pattern says nothing about the values — "
                "in ICU data a test is ordered because the patient looks unwell (informative missingness); "
                "(2) with alpha = beta = 1 the step-level signal is clipped at 1 on about half the steps. "
                "Turn this into an experiment: make outages depend on the latent state (e.g. drop observations when |x| is large) or set --alpha 0.5 --beta 0.5, and rerun. "
                "This is also why the paper reports 5 seeds with standard deviations. In class: run the short notebook version while talking.")
    for shp in s.shapes:
        if shp.has_text_frame and shp.text_frame.text == "SYNTH_TAKEAWAYS":
            tf = shp.text_frame
            first = tf.paragraphs[0]
            first.runs[0].text = take[0]
            for t in take[1:]:
                newp = tf.add_paragraph()
                newp._p.insert(0, etree.fromstring(etree.tostring(first._p.pPr)))
                newp.space_after = Pt(8)
                r = newp.add_run(); r.text = t
                r.font.size = Pt(14); r.font.name = TEXT; r.font.color.rgb = BODY
    s.notes_slide.notes_text_frame.text = note


fill_demo_slide()


# ---------------------------------------------------------------- sections (PowerPoint 2010+ extension)
def add_sections():
    pres = prs.part._element
    sld_ids = [sid.get("id") for sid in pres.sldIdLst]
    P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
    extLst = pres.find(qn("p:extLst"))
    if extLst is None:
        extLst = etree.SubElement(pres, qn("p:extLst"))
    ext = etree.SubElement(extLst, qn("p:ext")); ext.set("uri", "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
    lst = etree.SubElement(ext, f"{{{P14}}}sectionLst", nsmap={"p14": P14})
    bounds = SECTIONS + [("", len(sld_ids))]
    for (name, start), (_, end) in zip(bounds[:-1], bounds[1:]):
        sec = etree.SubElement(lst, f"{{{P14}}}section")
        sec.set("name", name)
        sec.set("id", "{" + f"{start + 1:08X}-0000-4000-8000-{start:012X}" + "}")
        ids = etree.SubElement(sec, f"{{{P14}}}sldIdLst")
        for sid in sld_ids[start:end]:
            etree.SubElement(ids, f"{{{P14}}}sldId").set("id", sid)


add_sections()
prs.core_properties.title = "A Manifold Distortion Field for Irregular Multivariate Time-Series Forecasting"
prs.core_properties.subject = "75-minute undergraduate lecture on ManiDF (arXiv:2612.15218)"
prs.save(OUT)
print(f"saved {OUT} with {len(prs.slides)} slides")
