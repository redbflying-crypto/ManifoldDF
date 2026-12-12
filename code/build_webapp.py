"""
build_webapp.py  --  Fills the Slides, Lecture notes and Python labs sections of ../webapp/index.html

    python build_webapp.py            # reuse cached notebook outputs if present
    python build_webapp.py --rerun    # re-execute lecture_demo.ipynb to refresh its outputs

Content is written between marker comments in index.html, so the hand-written learning
stops are never touched:  <!--SLIDES-->…<!--/SLIDES-->, <!--NOTES-->…<!--/NOTES-->, <!--LABS-->…<!--/LABS-->
"""
from __future__ import annotations

import contextlib
import html
import io
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
LECT = HERE.parent
APP = LECT / "docs" if (LECT / "docs" / "index.html").exists() else LECT / "webapp"   # docs/ in the GitHub repo
PPTX = LECT / "ManiDF_Lecture.pptx"
DOCX = LECT / "ManiDF_Lecture_Notes.docx"
INDEX = APP / "index.html"
esc = lambda s: html.escape(s, quote=True)


def put(src: str, tag: str, body: str) -> str:
    a, b = f"<!--{tag}-->", f"<!--/{tag}-->"
    i, j = src.index(a) + len(a), src.index(b)
    return src[:i] + "\n" + body + "\n" + src[j:]


# ================================================================== slides
def build_slides():
    from pptx import Presentation
    from lxml import etree
    out = APP / "slides"
    if out.exists():
        shutil.rmtree(out)
    out.mkdir(parents=True)
    pdf = APP / "_deck.pdf"
    ps = (f'$p=New-Object -ComObject PowerPoint.Application;'
          f'$d=$p.Presentations.Open("{PPTX}",-1,0,0);$d.SaveAs("{pdf}",32);$d.Close();$p.Quit()')
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)
    subprocess.run(["pdftoppm", "-jpeg", "-jpegopt", "quality=82", "-scale-to-x", "1600", "-scale-to-y", "-1",
                    str(pdf), str(out / "s")], check=True)
    pdf.unlink()
    for f in sorted(out.glob("s-*.jpg")):            # s-01.jpg -> s01.jpg
        f.rename(out / ("s" + f.stem.split("-")[1] + ".jpg"))

    prs = Presentation(str(PPTX))
    ns = {"p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
          "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
    root = prs.part._element
    sec_of = {}
    for sec in etree.ElementBase.xpath(root, ".//p14:section", namespaces=ns):
        for sid in etree.ElementBase.xpath(sec, ".//p14:sldId/@id", namespaces=ns):
            sec_of[int(sid)] = sec.get("name")
    ids = [int(x) for x in etree.ElementBase.xpath(root, "./p:sldIdLst/p:sldId/@id", namespaces=ns)]
    data = []
    for n, (slide, sid) in enumerate(zip(prs.slides, ids), 1):
        best, size = "", 0
        for shp in slide.shapes:
            if not shp.has_text_frame:
                continue
            for para in shp.text_frame.paragraphs:
                for run in para.runs:
                    s = run.font.size.pt if run.font.size else 0
                    if s > size and run.text.strip():
                        size, best = s, para.text.strip()
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        data.append({"n": n, "title": best, "section": sec_of.get(sid, ""), "notes": notes,
                     "src": f"slides/s{n:02d}.jpg"})
    print(f"slides: {len(data)} images")
    return "<script type=\"application/json\" id=\"slides-data\">" + json.dumps(data, ensure_ascii=False).replace("<", "\\u003c") + "</script>"


# ================================================================== notes
def build_notes():
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    from docx.oxml.ns import qn

    out = APP / "notes"
    if out.exists():
        shutil.rmtree(out)
    out.mkdir(parents=True)
    doc = Document(str(DOCX))
    body = doc.element.body
    parts, toc, list_open, img_n = [], [], None, 0
    used_ids = set()

    def slug(t):
        s = "n-" + re.sub(r"[^a-z0-9]+", "-", t.lower()).strip("-")[:50]
        k, i = s, 2
        while k in used_ids:
            k, i = f"{s}-{i}", i + 1
        used_ids.add(k)
        return k

    def runs_html(p):
        nonlocal img_n
        h = []
        for r in p.runs:
            blips = r._r.xpath(".//a:blip/@r:embed")
            for rid in blips:
                part = doc.part.related_parts[rid]
                img_n += 1
                ext = Path(part.partname).suffix or ".png"
                name = f"img{img_n:02d}{ext}"
                (out / name).write_bytes(part.blob)
                cx = r._r.xpath(".//wp:extent/@cx")
                wpx = round(int(cx[0]) / 9525 * 1.15) if cx else 600
                h.append(f'<img src="notes/{name}" alt="" loading="lazy" style="width:{wpx}px">')
            t = r.text
            if not t:
                continue
            t = esc(t)
            if r.bold:
                t = f"<strong>{t}</strong>"
            if r.italic:
                t = f"<em>{t}</em>"
            if r.font.subscript:
                t = f"<sub>{t}</sub>"
            if r.font.superscript:
                t = f"<sup>{t}</sup>"
            h.append(t)
        return "".join(h)

    def close_list():
        nonlocal list_open
        if list_open:
            parts.append(f"</{list_open}>")
            list_open = None

    for el in body.iterchildren():
        if el.tag == qn("w:p"):
            p = Paragraph(el, doc)
            style = (p.style.name if p.style is not None else "") or ""
            txt = p.text.strip()
            if style.lower().startswith("toc") or txt == "Contents":
                continue
            inner = runs_html(p)
            if not inner.strip():
                continue
            if style in ("List Bullet", "List Bullet 2", "List Number"):
                kind = "ol" if style == "List Number" else "ul"
                if list_open != kind:
                    close_list()
                    parts.append(f"<{kind}>")
                    list_open = kind
                parts.append(f"<li>{inner}</li>")
                continue
            close_list()
            if style == "Title":
                parts.append(f"<h2 class=\"dt\">{inner}</h2>")
            elif style.startswith("Heading"):
                lvl = int(style.split()[-1])
                hid = slug(txt)
                if lvl == 1:
                    toc.append((hid, txt))
                parts.append(f"<h{lvl + 2} id=\"{hid}\">{esc(txt)}</h{lvl + 2}>")
            elif "<img" in inner and not txt:
                parts.append(f"<figure>{inner}</figure>")
            elif p.alignment is not None and int(p.alignment) == 1 and all(r.italic for r in p.runs if r.text.strip()):
                parts.append(f"<p class=\"cap\">{esc(txt)}</p>")
            else:
                parts.append(f"<p>{inner}</p>")
        elif el.tag == qn("w:tbl"):
            close_list()
            t = Table(el, doc)
            rows = t.rows
            if len(rows) == 1 and len(t.columns) == 1:
                cell = rows[0].cells[0]
                ps = [q for q in cell.paragraphs]
                if ps and ps[0].style is not None and ps[0].style.name == "CodeBlock":
                    code = "\n".join(q.text for q in ps)
                    parts.append(f"<div class=\"codewrap\"><button class=\"copy sec\" type=\"button\">Copy</button><pre><code>{esc(code)}</code></pre></div>")
                else:
                    head, rest = ps[0].text.strip(), ps[1:]
                    kind = "say" if head.startswith("Say it") else "warn"
                    parts.append(f"<div class=\"callout {kind}\"><p class=\"ct\">{esc(head)}</p>" +
                                 "".join(f"<p>{runs_html(q)}</p>" for q in rest if q.text.strip()) + "</div>")
            else:
                h = ["<div class=\"scroll\"><table class=\"dtab\">"]
                for i, row in enumerate(rows):
                    tag = "th" if i == 0 else "td"
                    cells = "".join(f"<{tag}>" + "<br>".join(runs_html(q) for q in c.paragraphs if q.text.strip()) + f"</{tag}>"
                                    for c in row.cells)
                    h.append(f"<tr>{cells}</tr>")
                h.append("</table></div>")
                parts.append("".join(h))
    close_list()
    links = "".join(f'<button type="button" class="jump" data-to="{i}">{esc(t.split(" — ")[0].split(" (")[0])}</button>' for i, t in toc)
    print(f"notes: {len(parts)} blocks, {img_n} images, {len(toc)} sections")
    return f'<nav class="scroll jumps" aria-label="Sections of the notes">{links}</nav>\n<article class="doc">' + "\n".join(parts) + "</article>"


# ================================================================== labs
def md(src: str) -> str:
    """Tiny Markdown for the notebook's own cells: headings, lists, bold/italic/code; $math$ kept for KaTeX."""
    def inline(s):
        s = esc(s)
        s = re.sub(r"`([^`]+)`", r"<code>\1</code>", s)
        s = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", s)
        s = re.sub(r"(?<![\w*])\*([^*\n]+)\*(?!\*)", r"<em>\1</em>", s)
        return s
    out, lst, para = [], None, []

    def flush():
        nonlocal para
        if para:
            out.append("<p>" + inline(" ".join(para)) + "</p>")
            para = []
    for line in src.split("\n"):
        m_h = re.match(r"^(#{1,3})\s+(.*)", line)
        m_o = re.match(r"^\s*\d+\.\s+(.*)", line)
        m_u = re.match(r"^\s*[-*]\s+(.*)", line)
        if m_h:
            flush()
            if lst:
                out.append(f"</{lst}>"); lst = None
            lvl = len(m_h.group(1)) + 2
            out.append(f"<h{lvl}>{inline(m_h.group(2))}</h{lvl}>")
        elif m_o or m_u:
            flush()
            kind = "ol" if m_o else "ul"
            if lst != kind:
                if lst:
                    out.append(f"</{lst}>")
                out.append(f"<{kind}>"); lst = kind
            out.append(f"<li>{inline((m_o or m_u).group(1))}</li>")
        elif not line.strip():
            flush()
            if lst:
                out.append(f"</{lst}>"); lst = None
        elif lst and line.startswith("   "):
            out[-1] = out[-1][:-5] + " " + inline(line.strip()) + "</li>"
        else:
            para.append(line.strip())
    flush()
    if lst:
        out.append(f"</{lst}>")
    return "".join(out)


def run_notebook(cells, figdir):
    """Execute the notebook's code cells in order, capturing printed output and figures."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    os.chdir(HERE)
    sys.path.insert(0, str(HERE))
    ns, outs, fig_n = {"__name__": "__notebook__"}, [], 0

    def show(*a, **k):
        nonlocal fig_n
        fig_n += 1
        name = f"nbfig{fig_n}.png"
        plt.gcf().savefig(figdir / name, dpi=130, bbox_inches="tight")
        plt.close("all")
        print(f"[[FIG:{name}]]")
    plt.show = show
    for c in cells:
        if c["cell_type"] != "code":
            outs.append(None)
            continue
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            exec(compile("".join(c["source"]), "<cell>", "exec"), ns)
        outs.append(buf.getvalue())
        print(f"  ran cell {len(outs) - 1}", file=sys.__stdout__)
    return outs


def build_labs(rerun: bool):
    out = APP / "labs"
    out.mkdir(parents=True, exist_ok=True)
    nb = json.loads((HERE / "lecture_demo.ipynb").read_text(encoding="utf-8"))
    cache = HERE / "results" / "notebook_outputs.json"
    if rerun or not cache.exists():
        for f in out.glob("nbfig*.png"):
            f.unlink()
        outs = run_notebook(nb["cells"], out)
        cache.write_text(json.dumps(outs, ensure_ascii=False, indent=1), encoding="utf-8")
    else:
        outs = json.loads(cache.read_text(encoding="utf-8"))

    cells = []
    for c, o in zip(nb["cells"], outs):
        src = "".join(c["source"])
        if c["cell_type"] == "markdown":
            cells.append(f'<div class="md">{md(src)}</div>')
            continue
        res = ""
        if o:
            txt, figs = [], []
            for line in o.rstrip("\n").split("\n"):
                m = re.match(r"\[\[FIG:(.+)\]\]", line)
                (figs.append(m.group(1)) if m else txt.append(line))
            if any(x.strip() for x in txt):
                res += f'<pre class="out"><code>{esc(chr(10).join(txt))}</code></pre>'
            res += "".join(f'<figure class="nbfig"><img src="labs/{f}" alt="Figure produced by this cell" loading="lazy"></figure>' for f in figs)
        cells.append(f'<div class="cellc"><div class="codewrap"><button class="copy sec" type="button">Copy</button><pre><code>{esc(src)}</code></pre></div>{res}</div>')
    nb_html = "\n".join(cells)

    files = [("imts_data.py", "Synthetic irregular data: a hidden torus, sensors with their own clocks, blackouts, the union grid."),
             ("distortion_field.py", "The Manifold Distortion Field, Eqs. 8–14, plus the blackboard example."),
             ("manidf_model.py", "The four-stage ManiDF network, Eqs. 15–25."),
             ("train_demo.py", "Training with early stopping and the four-way ablation."),
             ("make_figures.py", "Every figure used in the slides and notes."),
             ("lecture_demo.py", "The notebook as a plain script (cells marked with # %%).")]
    tabs, panes, bundle = [], [], {}
    for i, (f, what) in enumerate(files):
        src = (HERE / f).read_text(encoding="utf-8")
        bundle[f] = src
        lines = src.count("\n") + 1
        tabs.append(f'<button type="button" class="ftab" role="tab" id="ft-{i}" aria-selected="{str(i == 0).lower()}" aria-controls="fp-{i}">{esc(f)}</button>')
        panes.append(f'<div class="fpane" role="tabpanel" id="fp-{i}" aria-labelledby="ft-{i}"{"" if i == 0 else " hidden"}>'
                     f'<p class="fwhat">{esc(what)} <span>{lines} lines</span></p>'
                     f'<div class="codewrap"><button class="copy sec" type="button">Copy</button><pre class="long"><code>{esc(src)}</code></pre></div></div>')
    bundle["lecture_demo.ipynb"] = (HERE / "lecture_demo.ipynb").read_text(encoding="utf-8")
    bundle["results/ablation.md"] = (HERE / "results" / "ablation.md").read_text(encoding="utf-8")
    abl = (HERE / "results" / "ablation.md").read_text(encoding="utf-8")
    rows = [r for r in abl.splitlines() if r.startswith("|") and not r.startswith("|---")]
    abl_html = "<div class=\"scroll\"><table class=\"dtab\">" + "".join(
        "<tr>" + "".join(f"<{'th' if k == 0 else 'td'}>{esc(c.strip())}</{'th' if k == 0 else 'td'}>" for c in r.strip("|").split("|")) + "</tr>"
        for k, r in enumerate(rows)) + "</table></div>"
    bundle_js = "<script type=\"application/json\" id=\"labs-bundle\">" + json.dumps(bundle, ensure_ascii=False).replace("<", "\\u003c") + "</script>"
    print(f"labs: {len(nb['cells'])} notebook cells, {len(files)} source files")
    return nb_html, "".join(tabs), "".join(panes), abl_html, bundle_js


def main():
    rerun = "--rerun" in sys.argv
    src = INDEX.read_text(encoding="utf-8")
    src = put(src, "SLIDES", build_slides())
    src = put(src, "NOTES", build_notes())
    nb_html, tabs, panes, abl, bundle = build_labs(rerun)
    src = put(src, "LAB-NOTEBOOK", nb_html)
    src = put(src, "LAB-TABS", tabs)
    src = put(src, "LAB-PANES", panes)
    src = put(src, "LAB-RESULTS", abl)
    src = put(src, "LAB-BUNDLE", bundle)
    INDEX.write_text(src, encoding="utf-8")
    print("written", INDEX, f"({INDEX.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
