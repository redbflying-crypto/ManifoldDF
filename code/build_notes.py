"""
build_notes.py  --  Builds ../ManiDF_Lecture_Notes.docx (python-docx)

    python build_notes.py
"""
from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT  # noqa: F401
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = Path(__file__).resolve().parent
FIG = HERE.parent / "figures"
OUT = HERE.parent / "ManiDF_Lecture_Notes.docx"
RES = HERE / "results" / "ablation.json"

INK = RGBColor(0x1F, 0x2A, 0x36)
RUST = RGBColor(0xB9, 0x53, 0x2A)
SLATE = RGBColor(0x2F, 0x6F, 0x8F)
MUTED = RGBColor(0x6B, 0x77, 0x85)

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
sec.left_margin = sec.right_margin = Cm(2.2)
sec.top_margin = sec.bottom_margin = Cm(2.0)
TEXT_W = 21.0 - 4.4  # cm

# ----------------------------------------------------------------------------- styles
st = doc.styles
st["Normal"].font.name = "Calibri"
st["Normal"].font.size = Pt(11)
st["Normal"].element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
st["Normal"].paragraph_format.space_after = Pt(6)
st["Normal"].paragraph_format.line_spacing = 1.12
for name, size, color, before, after in [("Title", 26, INK, 0, 6), ("Heading 1", 18, INK, 18, 8),
                                         ("Heading 2", 14, RUST, 14, 6), ("Heading 3", 12, SLATE, 10, 4)]:
    s = st[name]
    s.font.name = "Cambria"; s.font.size = Pt(size); s.font.bold = True; s.font.color.rgb = color
    rpr = s.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(a), "Cambria")
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    pf = s.paragraph_format
    pf.space_before, pf.space_after, pf.keep_with_next = Pt(before), Pt(after), True
st["Title"].font.size = Pt(26)

code_style = st.add_style("CodeBlock", 1)
code_style.font.name = "Consolas"; code_style.font.size = Pt(9)
code_style.paragraph_format.space_after = Pt(0); code_style.paragraph_format.line_spacing = 1.0
code_style.element.get_or_add_rPr()


# ---------------------------------------------------------------------------- helpers
def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def para(text="", bold_lead=None, style=None, italic=False, color=None, size=None, align=None, after=None):
    p = doc.add_paragraph(style=style)
    if bold_lead:
        r = p.add_run(bold_lead); r.bold = True
        if color:
            r.font.color.rgb = color
    if text:
        r = p.add_run(text); r.italic = italic
        if size:
            r.font.size = Pt(size)
        if color and not bold_lead:
            r.font.color.rgb = color
    if align:
        p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def bullet(text, lead=None, level=0, numbered=False):
    p = doc.add_paragraph(style="List Number" if numbered else ("List Bullet" if level == 0 else "List Bullet 2"))
    if lead:
        r = p.add_run(lead); r.bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(3)
    return p


def h1(t):
    return doc.add_heading(t, level=1)


def h2(t):
    return doc.add_heading(t, level=2)


def h3(t):
    return doc.add_heading(t, level=3)


def figure(path, width_cm, caption):
    doc.add_picture(str(path), width=Cm(width_cm))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    c = para(caption, italic=True, color=MUTED, size=9.5, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)
    return c


def equation(name, width_cm):
    doc.add_picture(str(FIG / f"{name}.png"), width=Cm(width_cm))
    doc.paragraphs[-1].paragraph_format.space_after = Pt(8)


def table(rows, widths_cm, header=True, bold_cells=(), size=9.5, zebra=True, align_center_from=1):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for j, w in enumerate(widths_cm):
        t.columns[j].width = Cm(w)
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            cell.width = Cm(widths_cm[j])
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            if j >= align_center_from:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(str(val))
            r.font.size = Pt(size)
            if header and i == 0:
                r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); shade(cell, "1F2A36")
            else:
                if (i, j) in bold_cells:
                    r.bold = True
                if zebra and i % 2 == 0:
                    shade(cell, "EEF2F5")
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def code(src):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = t.cell(0, 0); cell.width = Cm(TEXT_W)
    shade(cell, "F1F3F5")
    cell.text = ""
    lines = src.strip("\n").split("\n")
    for k, line in enumerate(lines):
        p = cell.paragraphs[0] if k == 0 else cell.add_paragraph()
        p.style = doc.styles["CodeBlock"]
        r = p.add_run(line if line else " ")
        r.font.name = "Consolas"; r.font.size = Pt(9)
        if line.lstrip().startswith("#"):
            r.font.color.rgb = MUTED
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def callout(title, body_lines, fill="FBEFE9"):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = t.cell(0, 0); cell.width = Cm(TEXT_W)
    shade(cell, fill)
    cell.text = ""
    p = cell.paragraphs[0]
    r = p.add_run(title); r.bold = True; r.font.color.rgb = RUST
    for line in body_lines:
        q = cell.add_paragraph(); q.paragraph_format.space_after = Pt(2)
        q.add_run(line)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def script(lines):
    """Speaker script in a slate box."""
    callout("Say it like this", lines, fill="EAF1F5")


def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def add_field(paragraph, instr):
    r = paragraph.add_run()
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = "1"
    f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end")
    r._r.append(f1); r._r.append(it); r._r.append(f2); r._r.append(t); r._r.append(f3)


# ------------------------------------------------------------------- footer page numbers
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
rr = fp.add_run("ManiDF lecture notes · page "); rr.font.size = Pt(9); rr.font.color.rgb = MUTED
add_field(fp, "PAGE")
for r in fp.runs:
    r.font.size = Pt(9)

# ================================================================================ TITLE
p = para("UNDERGRADUATE LECTURE · 75 MINUTES · INSTRUCTOR NOTES", color=RUST, size=10, after=4)
p.runs[0].bold = True
doc.add_paragraph("A Manifold Distortion Field for Irregular Multivariate Time-Series Forecasting", style="Title")
para("From geometry to a working PyTorch model — conceptual track first, then a drill-down into the implementation.",
     italic=True, color=SLATE, size=12, after=14)
table([["Item", "Detail"],
       ["Lecturer", "Prof. Feynmann"],
       ["Prepared by", "Research assistant (mathematics), December 2026"],
       ["Source paper", "W. Zhu, B. Xu, Z. Shao, C. Yu, Y. Xu, F. Wang — “ManiDF: A Manifold Distortion Field for Irregular Multivariate Time Series Forecasting”, arXiv:2612.15218 (9 Dec 2026)"],
       ["Audience", "Undergraduates with calculus, linear algebra and basic Python; some exposure to neural networks helps but is not required"],
       ["Companion files", "ManiDF_Lecture.pptx (35 slides, speaker notes on every slide) · code/ folder · code/lecture_demo.ipynb · figures/"]],
      [3.5, 13.1], size=10, align_center_from=9)

cp = para("Contents", color=RUST, size=14, after=6); cp.runs[0].bold = True; cp.runs[0].font.name = "Cambria"
toc_p = doc.add_paragraph()
add_field(toc_p, 'TOC \\o "1-2" \\h \\z \\u')
page_break()

# ======================================================================= 0. how to use
h1("1. How to use these notes")
para("These notes follow the slide deck one-to-one. Each part gives: the timing, the core content you need to master "
     "before class, a suggested script (blue boxes), board work, questions to ask, and the pitfalls we found while "
     "checking the paper and the official code (orange boxes). Section 9 collects anticipated student questions, "
     "section 10 has full exercise solutions.")
h2("1.1 Files in the lecture folder")
table([["Path", "What it is"],
       ["ManiDF_Lecture.pptx", "Slide deck, 35 slides, sections per part; every slide has timed speaker notes."],
       ["ManiDF_Lecture_Notes.docx", "This document."],
       ["code/imts_data.py", "Synthetic IMTS generator: torus manifold → observation map → irregular, structured sampling; union-grid tensors."],
       ["code/distortion_field.py", "Manifold Distortion Field (Eqs. 8–14) and the blackboard example."],
       ["code/manidf_model.py", "Teaching re-implementation of ManiDF (Eqs. 15–25)."],
       ["code/train_demo.py", "Training with early stopping; ablation table (w/o Emb, w/o Agg, w/o Both)."],
       ["code/make_figures.py, make_equations.py", "Regenerate every figure and equation image used in the deck."],
       ["code/lecture_demo.ipynb (and .py)", "The live-coding walkthrough for Part V (17 cells)."],
       ["code/build_deck.py, build_notes.py", "Rebuild the deck and these notes (e.g. after re-running the training)."]],
      [5.2, 11.4], size=9.5, align_center_from=9)
h2("1.2 Before class: setup checklist")
for t in ["Python 3.10+ with torch, numpy, matplotlib (CPU is enough).",
          "From the lecture/code folder run: python distortion_field.py (prints the blackboard numbers), then python lecture_demo.py once to warm the cache (≈1–2 minutes on CPU).",
          "Open lecture_demo.ipynb in Jupyter or VS Code; run the first cells so the kernel is ready.",
          "Optional: python train_demo.py --epochs 5 --seeds 1 for a fast in-class ablation; the full run (3 seeds × 4 variants) is already in code/results/.",
          "Print or keep at hand: the worked example of Section 4.4 and the Lemma 1 discussion of Section 3.5."]:
    bullet(t)

h2("1.3 The lecture at a glance")
table([["Part", "Minutes", "Slides", "Core idea", "Activity"],
       ["Opening", "0–3", "1–2", "Why the holes are information", "Hook question"],
       ["I · Why IMTS is hard", "3–10", "3–7", "Irregular, asynchronous, >90% missing; TRC status quo", "Poll: how do you handle missing data?"],
       ["II · Geometry", "10–25", "8–14", "Manifold hypothesis, delay embedding, Proposition 1 and a flaw in Lemma 1", "Board proof; ‘spot the error’"],
       ["III · Distortion field", "25–40", "15–20", "Step-level and variable-level distortion", "Pair exercise by hand (3 min)"],
       ["IV · Architecture & evidence", "40–50", "21–25", "Four stages; where the field enters; results and ablation", "Read a results table critically"],
       ["V · PyTorch", "50–71", "26–33", "Read and run the implementation; ablation on synthetic data", "Live notebook"],
       ["Wrap-up & questions", "71–75", "34–35", "Three take-home ideas", "Q&A"]],
      [3.4, 1.6, 1.5, 6.0, 4.1], size=9, align_center_from=1)
h2("1.4 Learning objectives")
for t in ["Explain why forcing sparse, asynchronous observations onto a regular grid distorts the geometry of a time series.",
          "Compute the step-level and variable-level components of the Manifold Distortion Field by hand for a small example.",
          "Read, run and modify a PyTorch implementation of ManiDF, and judge the experimental evidence critically."]:
    bullet(t, numbered=True)

# ======================================================================= PART I
h1("2. Opening and Part I — Why irregular time series are hard (0:00–0:10)")
h2("2.1 Opening hook (slides 1–2, 3 min)")
script(["“In an ICU dataset, about 97 out of 100 numbers you would expect to see are missing. Most methods fill those holes and move on. "
        "Today we argue that the pattern of holes is itself information — and by the end we will have turned that idea into a few hundred lines of PyTorch.”",
        "Walk through the five-part roadmap; tell students the code arrives at minute 50 and that the exercises test the three objectives on slide 2."])
h2("2.2 What IMTS data look like (slides 3–5)")
para("An irregular multivariate time series (IMTS) sample is a set of D univariate series, each with its own list of "
     "(time, value) pairs: O = {oᵈ}, oᵈ = {(tᵢᵈ, xᵢᵈ)}. Three properties make it hard:")
bullet("the gaps between observations vary, even for a single sensor.", "Irregular: ")
bullet("each variable has its own clock; variables rarely report at the same instant.", "Asynchronous: ")
bullet("values are missing in blocks (a sensor fails for a day, a lab test is only ordered when a clinician is worried) — so missingness is informative, not random.", "Structured missingness: ")
para("Aligning all variables on one shared time axis leaves most cells empty (paper, Table 5):")
table([["Dataset", "Domain", "Variables", "Missing ratio", "Forecasting task"],
       ["PhysioNet", "ICU", "41", "85.7%", "first 24 h → next 24 h"],
       ["MIMIC", "ICU", "96", "96.7%", "first 24 h → next 24 h"],
       ["Human Activity", "Biomechanics", "12", "75.0%", "first 3,000 ms → next 1,000 ms"],
       ["USHCN", "Climate", "5", "95.0%", "24 months → next month"]],
      [3.2, 2.6, 2.2, 2.6, 6.0], size=9.5)
figure(FIG / "fig1_irregular_sample.png", 15.5,
       "Figure 1. A synthetic sample from code/imts_data.py: grey = hidden true signal, blue = observed history, orange = values to forecast, yellow = global blackout (the largest gap Δmax).")
para("The synthetic generator matters pedagogically: the hidden trajectory is a curve on a 2-torus, observed through a fixed smooth map into "
     "8 sensors. Each sensor has its own Poisson clock and its own outages; global blackouts hit all sensors at once. "
     "On the union grid the missing ratio is about 85%, close to PhysioNet.")
h2("2.3 The status quo: Temporal Representation Construction (slides 6–7)")
para("The paper groups prior work under one name, Temporal Representation Construction (TRC): first map the sparse "
     "observations to a sequence of K representation steps z₁, …, z_K, then forecast from those steps.")
bullet("zero-padding, decay toward the mean (GRU-D), interpolation, continuous latent trajectories (Latent-ODE, CRU, Neural Flow).", "Direct imputation: ")
bullet("patches, bins or graphs on a shared grid (tPatchGNN, GraFITi, TimeCHEAT, HyperIMTS, APN, KAFNet).", "Alignment strategies: ")
para("Research question of the paper (slide 7): does force-fitting highly sparse IMTS onto a unified temporal representation compromise the latent semantic space? "
     "Remind students that the everyday answers from the opening poll (drop rows, mean-fill, forward-fill) are all TRC.")
page_break()

# ======================================================================= PART II
h1("3. Part II — The geometry of a time series (0:10–0:25)")
h2("3.1 The manifold hypothesis (slide 9)")
equation("eq_setup", 12.5)
bullet("a hidden state moving continuously on a low-dimensional manifold 𝓜 (Definition 1).", "γ(t): ")
bullet("the observation map (the sensors); the ideal observation is x*(t) = Φ(γ(t)).", "Φ: ")
bullet("at a time stamp t_k each component is either observed (x_kᵈ) or missing (∅) — Φ is only partially revealed (Definition 2).", "IMTS: ")
bullet("a field δ_{k,d} ∈ [0, 1] over time steps × variables (Definition 3); the observation is modelled as 𝒢(ideal value, δ) where 𝒢 is the learned restoration module (Definition 4).", "Distortion rate: ")
para("Board: draw a curved surface, a curve on it, and arrows down to one number line per sensor; erase most of the arrows to show missingness.")
h2("3.2 Seeing a manifold: delay embedding (slides 10–11)")
para("Phase-space reconstruction (PSR) plots a single signal against delayed copies of itself, z(t) = [x(t), x(t+τ), x(t+2τ)]. "
     "By Takens-type results this reproduces the shape of the hidden dynamics up to a smooth change of coordinates. "
     "It is how the paper visualises ‘manifold collapse’ (paper, App. A; m = 3).")
figure(FIG / "fig2_psr_collapse.png", 16.0,
       "Figure 2. Our PSR on the synthetic torus data (code/make_figures.py). Zero-filling a 93%-missing signal sends most delay vectors to the coordinate axes; forward-filling folds the loop onto line segments.")
figure(FIG / "paper_fig2_psr.png", 16.0,
       "Figure 3. Paper Figure 2: PSR and density on MIMIC and USHCN for ground truth, APN (a strong TRC baseline) and ManiDF.")
callout("Teaching caution", ["Paper Figure 2 is qualitative: one variable per dataset, test-set values concatenated into one long series. "
                             "Present it as motivation; the quantitative evidence is Tables 1–2."])

h2("3.3 Proposition 1 (slide 12)")
para("Setting (paper App. B). 𝓜 is a compact Riemannian manifold with geodesic distance d_𝓜. The observation map h is bi-Lipschitz: "
     "α·d_𝓜(u,v) ≤ ‖h(u) − h(v)‖ ≤ β·d_𝓜(u,v). Two assumptions:")
bullet("a TRC places consecutive representation steps at most C_Φ apart, ‖z_{k+1} − z_k‖ ≤ C_Φ, whatever the physical gap.", "Assumption 1 (bounded step): ")
bullet("over the longest gap (length Δmax) the ideal signal keeps moving: ‖ẋ*(t)‖ ≥ v_x > 0.", "Assumption 2 (non-degenerate dynamics): ")
equation("eq_prop1", 13.5)
para("Statement: any L satisfying the bi-Lipschitz equivalence between the TRC representation and the manifold must satisfy "
     "L ≥ v_x·Δmax / (β·C_Φ). So the geometric distortion of a finite-step representation grows (at least) linearly with the largest sampling gap.")
script(["“Think of a pedometer that records ‘one step’ each time it is checked, however long you walked in between. "
        "Long walks get squashed into a step of fixed size, so nearby steps in the record no longer mean nearby positions.”"])

h2("3.4 The proof in three lines (slide 13)")
equation("eq_proof", 13.5)
bullet("Lemma 1 bounds the displacement over the gap below by v_x·Δmax.", "Line 1: ")
bullet("the upper bi-Lipschitz bound of the sensors converts this into a lower bound on the manifold distance.", "Line 2: ")
bullet("the left bi-Lipschitz bound of the representation at the pair (k, k+1), together with Assumption 1, gives d_𝓜/L ≤ C_Φ; rearrange.", "Line 3: ")

h2("3.5 Read critically: a flaw in Lemma 1 and how to repair it (slide 14)")
callout("Important — verify before class", [
    "The proof of Lemma 1 (App. B.3) writes ‖∫ ẋ* dt‖ ≥ ∫ ‖ẋ*‖ dt. The triangle inequality for integrals gives the opposite direction, ‖∫ ẋ* dt‖ ≤ ∫ ‖ẋ*‖ dt.",
    "Counter-example: any periodic signal returns to its starting point; displacement 0, path length > 0.",
    "Consequence for Proposition 1 as stated: the paper assumes 𝓜 compact, so d_𝓜 ≤ diam(𝓜). A lower bound growing linearly in Δmax cannot hold for all Δmax.",
    "Numerical check (Figure 4): on our torus trajectory the displacement stays below ≈ 5 while v_x·Δ grows; they cross at Δ ≈ 0.55."])
figure(FIG / "fig4_prop1_check.png", 13.0,
       "Figure 4. Arc length grows linearly with the gap; displacement does not (code/make_figures.py, fig4).")
equation("eq_lemma_fix", 12.5)
para("Repair options (good discussion material):")
bullet("State Lemma 1 for the path length ℓ = ∫ ‖ẋ*‖ dt ≥ v_x·Δmax, which is true, and argue that a representation step of bounded size cannot encode the path information travelled during the gap.", "Arc length: ")
bullet("Add an assumption that the trajectory does not return during the gap (e.g. Δmax below the shortest return time); then a displacement bound of order v_x·Δmax holds on that range.", "Restrict the range: ")
para("The qualitative message — big gaps are a geometric injury that a fixed-step grid cannot absorb — and the design of ManiDF do not depend on the exact constant. "
     "Use this as a model of how to read a proof: check each inequality’s direction.")
page_break()

# ======================================================================= PART III
h1("4. Part III — The Manifold Distortion Field (0:25–0:40)")
h2("4.1 Big idea (slide 16)")
para("ManiDF does not fill the holes. From the observation mask and the timestamps alone it computes how damaged each "
     "part of the sequence is, at two granularities, and hands these numbers to the network:")
table([["Granularity", "Symbol", "Shape", "Question it answers", "Where it is used"],
       ["Step level", "δˢᵗᵉᵖ_k", "(B, L)", "How damaged is the whole time slice k?", "Added to the embedding (Stage 1)"],
       ["Variable level", "δᵛᵃʳ_{k,d}", "(B, L, D)", "How reliable is variable d around step k?", "Weights the temporal aggregation (Stage 3)"]],
      [2.6, 2.2, 1.9, 5.2, 4.7], size=9.5)
figure(FIG / "paper_fig1_concept.png", 11.0, "Figure 5. Paper Figure 1: explicit distortion restoration (top) versus TRC (bottom).")

h2("4.2 Step-level distortion (slide 17; paper Eqs. 8–11)")
equation("eq_step", 9.5)
bullet("fraction of the D variables absent at slice k. On a union grid at least one variable is present, so r_k ≤ 1 − 1/D.", "Coverage collapse r_k: ")
bullet("the gap before slice k divided by the largest gap of the sample. Eq. (9)’s centroid timestamp equals t_k on a union grid because all variables observed at step k share that time.", "Interval anomaly Δ̂_k: ")
bullet("clip(α r_k + β Δ̂_k, 0, 1). The official code uses α = β = 1 (fall-back defaults that the run scripts never override). No learned parameters.", "Combination: ")
callout("Pitfall to discuss: saturation", ["With 85–97% missing, r_k ≈ 0.9 almost everywhere. With α = β = 1, any Δ̂_k above ≈ 0.1 pushes the sum past 1 and the clip flattens it. "
                                          "In our demo batch about 47% of steps are clipped at exactly 1, so the network cannot distinguish a blackout from an ordinary step there."])

h2("4.3 Variable-level distortion (slide 18; paper Eqs. 12–14)")
equation("eq_var", 14.0)
bullet("standard deviation of the log inter-observation intervals of variable d, squashed by tanh. Periodic sensor → 0; bursty sensor → close to 1. "
       "The log makes the measure scale-free: multiplying all times by c adds log c to every log-interval and leaves the standard deviation unchanged.", "Interval irregularity Irr_d: ")
bullet("C_{k,d} is the number of observations of d within ±r union-grid steps (r = 10 in the official code). Den is tanh of the windowed standard deviation of C. "
       "Flat sampling → 0; bursts and blackouts → close to 1.", "Local continuity fluctuation Den_{k,d}: ")
bullet("clip(γ Irr_d + λ Den_{k,d}, 0, 1). The paper presents γ, λ as constants; the official code makes them learnable scalars initialised at 0.5 (named gamma and delta).", "Combination: ")

h2("4.4 Worked example for the board (slide 19)")
para("Three variables, six union-grid steps, t = (0, 1, 2, 3, 7, 8). The slice at t = 3 is empty — this never happens on a real union grid, "
     "but it shows r_k = 1. Ask pairs of students to fill the r_k and Δ̂_k rows (3 minutes), then reveal.")
figure(FIG / "fig5_blackboard.png", 14.0, "Figure 6. The worked example; python distortion_field.py prints all values.")
h3("Solutions")
bullet("r = 1 − 1/3 = 0.67 at t = 1 (only x1 reported); r = 1 at t = 3; r = 0.33 where two of three report.", "Coverage: ")
bullet("gaps (0), 1, 1, 1, 4, 1; the largest is 4, so Δ̂ = 0, 0.25, 0.25, 0.25, 1.00, 0.25.", "Interval anomaly: ")
bullet("α = β = 1 gives 0, 0.92, 0.58, 1.00, 1.00, 0.58 — the empty slice and the long gap become indistinguishable. α = β = 0.5 gives 0.63 and 0.67 for those two slices.", "Step distortion: ")
bullet("x1 is observed at 0, 1, 2, 7, 8 → intervals 1, 1, 5, 1 → logs 0, 0, ln 5, 0. Mean = ln5/4, standard deviation = ln5·√3/4 ≈ 0.697, tanh ≈ 0.60.", "Irr for x1: ")
bullet("x2 at 0, 2, 8 → intervals 2, 6 → std of (ln 2, ln 6) = ln 3/2 ≈ 0.549 → tanh ≈ 0.50.", "Irr for x2: ")
bullet("x3 at 0, 7 → only one interval; a standard deviation cannot be estimated, so our code returns 1 (‘unreliable’). The official code would return 0 here — see Section 8.", "Irr for x3: ")
bullet("with r = 1, x1’s window counts at k = 0 are C = (2, 3) → std 0.5 → tanh 0.46.", "Den example: ")

h2("4.5 The field on a realistic sample (slide 20)")
figure(FIG / "fig3_distortion_field.png", 15.5,
       "Figure 7. Mask, step-level components, variable-level distortion and resulting aggregation weights for the sample of Figure 1.")
para("Read top to bottom: the mask is 86% empty with usually one sensor per step; δˢᵗᵉᵖ sits near the clip for α = β = 1 (dashed line: α = β = 0.5); each sensor "
     "has its own reliability band; the aggregation weights are non-zero only where a variable was observed and sum to 1 over time for each variable.")
page_break()

# ======================================================================= PART IV
h1("5. Part IV — Architecture and evidence (0:40–0:50)")
h2("5.1 Four stages (slides 22–23)")
figure(FIG / "paper_fig3_arch.png", 16.0, "Figure 8. Paper Figure 3: the field (left) and the four stages (right).")
equation("eq_model", 13.5)
table([["Stage", "Equation", "What happens", "Role of the field"],
       ["1 · Distortion embedding", "Eqs. 15–16", "z = E_val(x, M) + M·E_time(t) + W·δˢᵗᵉᵖ + b", "Step distortion added to every token of slice k"],
       ["2 · Spatio-temporal encoder", "Eqs. 17–19", "Two ReLU layers; Transformer over time per variable; adaptive GNN over variables", "—"],
       ["3 · Distortion aggregation", "Eqs. 20–23", "w = (1 − δᵛᵃʳ)·M, normalised over time; weighted sum → one vector per variable; adaptive GNN", "Down-weights distorted observations"],
       ["4 · Forecasting decoder", "Eqs. 24–25", "MLP on [h_d ‖ t_query]; masked MSE", "—"]],
      [3.6, 2.0, 6.6, 4.4], size=9, align_center_from=9)
para("Emphasise that the backbone is standard (the adaptive graph comes from earlier spatio-temporal work); the novelty lies only in the two injection points. "
     "The official model has 0.31 M parameters and trains in 6.4 s per epoch (paper, Table 3), 12–14× faster per epoch than HyperIMTS and TimeCHEAT.")

h2("5.2 Main results (slide 24)")
table([["Method", "PhysioNet MSE", "PhysioNet MAE", "MIMIC MSE", "MIMIC MAE", "Activity MSE", "Activity MAE", "USHCN MSE", "USHCN MAE"],
       ["tPatchGNN", "4.98", "3.72", "1.69", "7.22", "2.66", "3.15", "5.00", "3.08"],
       ["GraFITi", "6.02", "3.73", "1.71", "6.94", "2.73", "3.14", "5.09", "3.09"],
       ["TimeCHEAT", "5.05", "3.89", "1.70", "7.40", "4.06", "4.65", "4.42", "3.10"],
       ["HyperIMTS", "4.59", "4.50", "1.72", "7.23", "4.36", "4.12", "5.21", "3.21"],
       ["APN", "4.99", "3.70", "1.70", "7.33", "2.83", "3.23", "5.69", "3.51"],
       ["ManiDF", "4.96", "3.63", "1.67", "7.16", "2.57", "3.10", "4.95", "3.05"]],
      [2.4] + [1.775] * 8, size=8.5, bold_cells={(4, 1), (6, 2), (6, 3), (2, 4), (6, 5), (6, 6), (3, 7), (6, 8)})
para("Excerpt of paper Table 1 (5 seeds; bold = best in column). Scales: PhysioNet MSE ×10⁻³, MAE ×10⁻²; MIMIC ×10⁻²; Activity MSE ×10⁻³, MAE ×10⁻²; USHCN ×10⁻¹.",
     italic=True, color=MUTED, size=9)
bullet("ManiDF is best on 5 of 8 dataset–metric pairs and second on the other 3 (HyperIMTS wins PhysioNet MSE, GraFITi MIMIC MAE, TimeCHEAT USHCN MSE).", "Honest summary: ")
bullet("several margins sit inside one standard deviation (MIMIC MSE: 1.67 ± 0.08 vs tPatchGNN 1.69 ± 0.09). The clearest gain is Human Activity MSE (2.57 ± 0.04 vs 2.66 ± 0.09).", "Statistical literacy: ")

h2("5.3 Ablation and distortion levels (slide 25)")
table([["Variant (MSE)", "PhysioNet ×10⁻³", "USHCN ×10⁻¹", "Activity ×10⁻³", "MIMIC ×10⁻²"],
       ["w/o Emb", "5.41", "5.24", "2.68", "1.79"],
       ["w/o Agg", "5.16", "5.42", "2.69", "1.90"],
       ["w/o Both", "5.29", "5.26", "2.74", "1.79"],
       ["ManiDF (full)", "4.96", "4.95", "2.57", "1.67"]],
      [4.0, 3.15, 3.15, 3.15, 3.15], size=9.5, bold_cells={(4, 1), (4, 2), (4, 3), (4, 4)})
bullet("removing either component hurts on every dataset.", "Finding: ")
bullet("on PhysioNet and MIMIC, removing both components is not worse than removing one. Possible explanations: interaction between components, seed noise. A good project question.", "Oddity: ")
figure(FIG / "paper_fig4_levels.png", 9.5, "Figure 9. Paper Figure 4 (Human Activity): MSE by distortion level; bubble size = MAE. The legend’s “HyperISTS” is HyperIMTS.")
para("All models degrade as distortion rises, which supports the claim that distortion is structured rather than noise; at high distortion ManiDF ≈ 3.1×10⁻³ against "
     "≈ 3.25×10⁻³ for tPatchGNN and ≈ 3.7×10⁻³ for HyperIMTS.")
page_break()

# ======================================================================= PART V
h1("6. Part V — From equations to PyTorch (0:50–1:11)")
para("The teaching code mirrors the official implementation (github.com/ICT-Weijie/ManiDF, model/ManiDF.py and model/embed.py) with three documented simplifications: "
     "one Transformer layer and one graph hop (the official run scripts use the same: nlayer = 1, tf_layer = 1, nhead = 1, hop = 1); a static adaptive adjacency "
     "(the official one is also gated per time step); and Irr/Den pre-computed in the data collate, since they have no parameters.")
h2("6.1 Tensor convention (slide 27)")
table([["Tensor", "Shape", "Meaning"],
       ["x, m", "(B, L, D)", "values and 0/1 mask on the union grid (one step per instant at which any variable was observed)"],
       ["t, valid", "(B, L)", "timestamps; False on padding. Padding repeats the last real time so no fake gap appears"],
       ["irr / den", "(B, D) / (B, L, D)", "pre-computed Irr_d and Den_{k,d}"],
       ["tq; xq, mq", "(B, Lq); (B, Lq, D)", "query times; targets and their mask"]],
      [2.6, 3.6, 10.4], size=9.5, align_center_from=1)
h2("6.2 distortion_field.py (slides 28–29)")
code('''def coverage_collapse(m):                         # Eq. 8   (B,L,D) -> (B,L)
    return 1.0 - m.sum(-1) / m.shape[-1]

def temporal_interval_anomaly(m, t, valid):       # Eqs. 9-10
    t_d   = t.unsqueeze(-1).expand_as(m)
    t_bar = (t_d * m).sum(-1) / (m.sum(-1) + EPS)
    t_bar = torch.where(m.sum(-1) > 0, t_bar, t)
    gap = torch.zeros_like(t_bar)
    gap[:, 1:] = (t_bar[:, 1:] - t_bar[:, :-1]).abs()
    gap = gap * valid
    return gap / (gap.max(dim=1, keepdim=True).values + EPS)

def step_level_distortion(m, t, valid, alpha=1.0, beta=1.0):     # Eq. 11
    r, d_hat = coverage_collapse(m), temporal_interval_anomaly(m, t, valid)
    return torch.clamp(alpha * r + beta * d_hat, 0.0, 1.0)''')
para("Irr_d is computed with a readable double loop over (sample, variable): select the observed times, take log of the differences, "
     "population standard deviation, tanh. Den uses three box filters (1-D convolutions with a vector of ones): the windowed count C, "
     "then E[C] and E[C²] over the same window; Std = √(E[C²] − E[C]²), clamped at 0 to absorb round-off. This is O(L) per variable.")
h2("6.3 manidf_model.py (slides 30–31)")
code('''# Stage 1 - Eq. 16
z = self.value_emb(torch.stack([x, m], dim=-1))              # E_val(x, M): Linear(2 -> H)
z = z + m.unsqueeze(-1) * self.time_emb(t).unsqueeze(2)      # M * E_time(t)
if self.use_dist_emb:
    z = z + self.dist_emb(d_step.unsqueeze(-1)).unsqueeze(2) # W d_step + b
# Stage 2 - Eqs. 17-19
z = self.refine(z)                                           # Linear-ReLU-Linear-ReLU
z = z.permute(0, 2, 1, 3).reshape(B * D, L, H)               # one sequence per variable
z = self.temporal(self.pos(z), src_key_padding_mask=pad)     # Transformer over time
z = z.reshape(B, D, L, H).permute(0, 2, 1, 3)
h_spa = self.spatial(z)                                      # adaptive GNN over variables
# Stage 3 - Eqs. 20-23
w = (1.0 - d_var) * m if self.use_dist_agg else m.clone()
w_tilde = w / (w.sum(dim=1, keepdim=True) + 1e-6)
h = (w_tilde.unsqueeze(-1) * h_spa).sum(dim=1)              # (B, D, H)
h = self.var_ln(h + self.var_gnn(h))                        # Eq. 23
# Stage 4 - Eq. 24
y_hat = self.decoder(torch.cat([h_rep, t_rep], dim=-1)).squeeze(-1) # (B, Lq, D)''')
bullet("TimeEmbedding = one linear term plus H−1 learnable sinusoids (as in the official embed.py); PositionalEncoding encodes the index k. ManiDF keeps both clocks.", "Two clocks: ")
bullet("A = softmax(ReLU(E₁E₂)) with learnable node embeddings; nobody tells the model which sensors are related.", "Learned graph: ")
bullet("γ and λ receive gradients only through the aggregation weights; the field is trained by the forecasting loss alone.", "Gradient path: ")
bullet("the decoder receives the query time as a real number; there is no grid in the output either.", "No output grid: ")

h2("6.4 Live demo script (slide 32)")
for t in ["Cell 1–2: build a dataset, print shapes and the missing ratio (≈ 85%). Ask why each mask row usually has a single 1.",
          "Cell 3: blackboard_example() — the numbers of Section 4.4.",
          "Cell 4: a real batch — mean r_k ≈ 0.85, mean δˢᵗᵉᵖ ≈ 0.96, ≈ 47% of steps clipped at 1.",
          "Cell 5: model shapes; aggregation weights sum to 1 over time.",
          "Cell 6: eight-epoch training of the full model and of ‘w/o Both’ on 800 samples (≈ 1 minute on CPU; one seed — say explicitly that this is not evidence).",
          "Cell 7: plot the learned adjacency."]:
    bullet(t)

h2("6.5 Synthetic ablation results")
if RES.exists():
    R = json.loads(RES.read_text(encoding="utf-8"))
    res, a = R["results"], R["args"]
    rows = [["Model", "Test MSE", "Test MAE"]]
    for k in ["Last observed value", "w/o Both", "w/o Emb", "w/o Agg", "ManiDF (full)"]:
        if k in res:
            r = res[k]
            rows.append([k, f"{r['mse']:.4f} ± {r['mse_std']:.4f}" if "mse_std" in r else f"{r['mse']:.4f}",
                         f"{r['mae']:.4f} ± {r['mae_std']:.4f}" if "mae_std" in r else f"{r['mae']:.4f}"])
    table(rows, [5.0, 5.8, 5.8], size=10)
    para(f"Setup: {a['n_train']} training / {a['n_val']} validation / {a['n_test']} test samples, D = {a['D']}, hidden size {a['hidden']}, "
         f"up to {a['epochs']} epochs with patience {a['patience']}, Adam lr {a['lr']}, seeds {a['seeds']}. Mean ± standard deviation over seeds. "
         "Command: python train_demo.py.", italic=True, color=MUTED, size=9.5)
    para("SYNTH_INTERPRETATION")
else:
    para("[Run python train_demo.py, then python build_notes.py to insert the table here.]", color=RUST)
page_break()

# ======================================================================= Wrap / exercises / Q&A
h1("7. Wrap-up (1:11–1:15)")
for lead, t in [("Missingness has geometry. ", "Large, structured gaps bend the representation of a trajectory; a fixed-step grid cannot follow."),
                ("Measure, then use. ", "The distortion field comes from masks and timestamps alone; it steers the embedding and the aggregation."),
                ("Read with a pencil. ", "The gains are consistent but modest, and one lemma needs repair; good science invites both checks.")]:
    bullet(t, lead)

h1("8. Paper, official code and teaching code: differences to know")
table([["Item", "Paper", "Official code", "Teaching code"],
       ["α, β (Eq. 11)", "fixed, ≥ 0", "1.0 / 1.0 (getattr defaults; not set by scripts)", "1.0 / 1.0, configurable --alpha/--beta"],
       ["γ, λ (Eq. 14)", "constants", "learnable, init 0.5 (λ named delta)", "learnable, init 0.5"],
       ["C_{k,d} in Den", "local observation count", "raw count; std via E[C²] − E[C]²", "same, padding-aware windows"],
       ["Irr with few observations", "not specified", "1.0 only if no interval", "1.0 if fewer than two intervals"],
       ["Density window r", "a hyper-parameter (Fig. 5)", "10", "10"],
       ["Encoder depth", "Transformer + GNN", "nlayer = tf_layer = nhead = hop = 1 in scripts", "same"],
       ["Adaptive graph", "learned adjacency", "node embeddings gated per time step", "static learned adjacency"],
       ["Lemma 1 proof", "‖∫ẋ‖ ≥ ∫‖ẋ‖", "—", "flagged; repaired with arc length (Section 3.5)"]],
      [3.4, 3.5, 5.0, 4.7], size=9, align_center_from=9)

h1("9. Anticipated student questions")
qa = [("Why not just impute better?", "Any imputation produces values on a grid and so inherits the finite-step limitation; better imputation reduces but cannot remove the distortion when gaps are long. ManiDF keeps the real timestamps and tells the network where the data are thin."),
      ("Is the distortion field learned?", "Its components are not: they are computed from the mask and timestamps. Only the mixing weights γ, λ (and the linear projection of δˢᵗᵉᵖ) are learned."),
      ("Why the logarithm in Irr?", "To make the measure scale-free: multiplying all times by c shifts every log-interval by log c, which does not change the standard deviation."),
      ("Isn’t the positional encoding itself a grid?", "Yes — the index encoding is the TRC ruler. ManiDF adds a real-time embedding and the distortion signals on top, so the network can tell a short step from a long one."),
      ("What does ‘manifold’ mean for a hospital patient?", "A modelling assumption: the many measurements are driven by a few underlying physiological factors that change smoothly. It is not proven, but it explains why low-dimensional structure appears in PSR plots."),
      ("Are the improvements significant?", "Some are (Human Activity), some are within one standard deviation (MIMIC MSE). The paper reports 5 seeds; a paired test per dataset would be the next step."),
      ("Could the field help other models?", "Yes in principle: δˢᵗᵉᵖ can be added to any token embedding and δᵛᵃʳ can weight any pooling. Trying it on tPatchGNN is a natural student project.")]
for q, a_ in qa:
    p = doc.add_paragraph(); r = p.add_run("Q. " + q); r.bold = True; r.font.color.rgb = INK
    p.paragraph_format.space_after = Pt(1); p.paragraph_format.keep_with_next = True
    para(a_, after=8)

h1("10. Exercises with solutions")
ex = [("Saturation.", "With 85–97% missing, what fraction of steps hit the clip at α = β = 1? Retrain with --alpha 0.5 --beta 0.5.",
       "In the demo batch ≈ 47% of steps equal 1 exactly. Clipping destroys the ordering between ‘empty slice’ and ‘long gap’ (Section 4.4). Lower α, β, or a smooth squashing such as a sigmoid, keeps the signal informative. Whether it improves accuracy is an empirical question — run it."),
      ("Raw counts.", "Den uses raw counts with r = 10. What is the largest possible Std_r(C)? What does tanh do?",
       "C ∈ [0, 2r+1] = [0, 21]. The largest standard deviation of numbers in [0, 21] is 10.5 (half at each end). tanh(10.5) ≈ 1, and tanh is already above 0.96 at std 2. So Den saturates quickly; dividing C by the window size (a density in [0, 1]) would keep it graded."),
      ("Repair Lemma 1.", "Rewrite Lemma 1 and Proposition 1 with arc length.",
       "ℓ = ∫_{t_k}^{t_{k+1}} ‖ẋ*‖ dt ≥ v_x Δmax holds. Proposition 1 must then compare a path quantity rather than the endpoint distance, or add the assumption that the trajectory does not return within the gap; under that assumption ‖x*(t_{k+1}) − x*(t_k)‖ ≥ c·v_x Δmax for some c ∈ (0, 1] and the original argument goes through with v_x replaced by c·v_x."),
      ("Ablate the clock.", "Remove TimeEmbedding and keep only the index encoding. Why is this ‘TRC by the back door’?",
       "Without E_time the model only knows step indices k, i.e. exactly the finite-step representation the paper criticises; only δˢᵗᵉᵖ (through Δ̂) still carries information about gap lengths. Expect worse accuracy, most visibly on samples with blackouts."),
      ("Scale invariance (notebook).", "Prove Irr_d is unchanged if all timestamps are multiplied by c > 0.",
       "Intervals become c·Δt; logs become log c + log Δt; the standard deviation is shift-invariant. The line log_dt = torch.log(obs_t.diff().abs() + EPS) makes this true (up to the tiny EPS).")]
for i, (t, q, sol) in enumerate(ex, 1):
    p = doc.add_paragraph(); r = p.add_run(f"Exercise {i} — {t} "); r.bold = True; r.font.color.rgb = RUST
    p.add_run(q); p.paragraph_format.keep_with_next = True; p.paragraph_format.space_after = Pt(2)
    p2 = para(sol, bold_lead="Solution. ", after=10)

h1("11. Notes on the provided course resources")
bullet("the deck’s illustrations are used on slides 1, 6 and 7 (credited). Three statements in it should not be repeated in class: "
       "(i) the chart “The Proof: Survival in High-Distortion Environments” shows ManiDF flat across distortion levels, which contradicts paper Figure 4 (its error rises to ≈ 3.1×10⁻³); "
       "(ii) “State-of-the-Art Dominance” overstates — ManiDF is best on 5 of 8 pairs; "
       "(iii) “Catastrophic failure” of TRC at >90% sparsity is not shown in the paper.", "NotebookLM deck “The Geometry of Missing Data”: ")
bullet("the “Accepted to AAAI 2027” label in that deck and the official repository README is not stated in the arXiv paper; cite the arXiv version.", "Venue: ")
bullet("the audio overview (How_Missing_Data_Improves_AI_Forecasting.m4a) and video (ManiDF.mp4) were not transcribed — no transcription tool was available on this machine. They are likely generated summaries of the same paper; preview them before recommending them to students.", "Audio and video: ")

h1("12. References")
for ref in ["W. Zhu, B. Xu, Z. Shao, C. Yu, Y. Xu, F. Wang. ManiDF: A Manifold Distortion Field for Irregular Multivariate Time Series Forecasting. arXiv:2612.15218, 2026.",
            "Official code: https://github.com/ICT-Weijie/ManiDF",
            "W. Zhang, C. Yin, H. Liu, X. Zhou, H. Xiong. Irregular Multivariate Time Series Forecasting: A Transformable Patching Graph Neural Networks Approach (tPatchGNN). ICML 2024.",
            "Z. Che, S. Purushotham, K. Cho, D. Sontag, Y. Liu. Recurrent Neural Networks for Multivariate Time Series with Missing Values (GRU-D). Scientific Reports, 2018.",
            "Y. Rubanova, R. T. Q. Chen, D. Duvenaud. Latent ODEs for Irregularly-Sampled Time Series. NeurIPS 2019.",
            "F. Takens. Detecting strange attractors in turbulence. Lecture Notes in Mathematics 898, 1981.",
            "C. Anil, J. Lucas, R. Grosse. Sorting Out Lipschitz Function Approximation. ICML 2019."]:
    bullet(ref)


# ------------------------------------------------------------------ synthetic interpretation
def interpretation():
    if not RES.exists():
        return
    res = json.loads(RES.read_text(encoding="utf-8"))["results"]
    lv = res["Last observed value"]
    learned = ["ManiDF (full)", "w/o Emb", "w/o Agg", "w/o Both"]
    best = min(learned, key=lambda k: res[k]["mse"])
    spread = max(res[k]["mse"] for k in learned) - min(res[k]["mse"] for k in learned)
    noise = max(res[k]["mse_std"] for k in learned)
    txt = (f"Interpretation. Every learned variant is about three times better than repeating the last observed value (MSE {lv['mse']:.3f}), so the pipeline learns. "
           f"Between the four variants, however, the spread of mean MSE ({spread:.4f}) is smaller than the seed-to-seed standard deviation (up to {noise:.4f}); "
           f"the lowest mean belongs to “{best}”. On this toy problem the distortion field gives no measurable gain. "
           "Two reasons make this a useful class discussion. First, our generator draws sensor outages and blackouts independently of the hidden state, so the sampling "
           "pattern carries no information about the values; in ICU data, by contrast, a test is ordered because a patient looks unwell (informative missingness). "
           "Second, with α = β = 1 the step-level signal is clipped at 1 on about half the steps. Suggested follow-up experiments: make outages depend on the latent state, "
           "or rerun with --alpha 0.5 --beta 0.5. The result also illustrates why the paper reports five seeds with standard deviations.")
    for p in doc.paragraphs:
        if p.text == "SYNTH_INTERPRETATION":
            p.runs[0].text = txt


interpretation()
doc.core_properties.title = "Lecture notes: A Manifold Distortion Field for Irregular Multivariate Time-Series Forecasting"
doc.core_properties.subject = "ManiDF (arXiv:2612.15218) — 75-minute undergraduate lecture"
doc.save(OUT)
print("saved", OUT)
