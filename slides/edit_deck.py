"""Make the IOP 2026 lecture deck from the 2020 workshop deck with small, targeted edits.

    python slides/edit_deck.py      # reads slides/slides.pptx, writes slides/micromagnetics-iop2026.pptx

The original deck is never modified. Every text edit asserts that the old text is found, so a
failed edit stops the script instead of passing silently. Layouts, fonts, animations and videos of
the original slides are kept exactly as they are; new slides use the same layout and run styles.

Inputs besides the original deck:
  slides/assets/sims/round{1..5}.mp4 (+ .poster.png, .end.png)   made by slides/render3d.py
Equation images are rendered with XeLaTeX (Caladea, metric-compatible with Cambria) in the
deck's colours, cached in slides/assets/eq/.
"""
import copy
import hashlib
import io
import pathlib
import re
import shutil
import subprocess
import tempfile

import imageio_ffmpeg
import qrcode
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Emu

HERE = pathlib.Path(__file__).parent
SRC, OUT = HERE / "slides.pptx", HERE / "micromagnetics-iop2026.pptx"
SIMS, EQ = HERE / "assets" / "sims", HERE / "assets" / "eq"
E = 914400  # EMU per inch
W, H = 24384000 / E, 13716000 / E  # 26.67 x 15 in

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = {"a": A_NS, "m": M_NS, "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"}

BINDER = ("https://mybinder.org/v2/gh/marijanbeg/2026-iop-winter-school/HEAD"
          "?urlpath=lab/tree/notebooks/micromagnetics-demo.ipynb")
COLAB = ("https://colab.research.google.com/github/marijanbeg/2026-iop-winter-school/"
         "blob/main/notebooks/micromagnetics-demo.ipynb")
GREY, BLUE = "838686", "007FFF"  # equation colours of the original deck


# ----------------------------------------------------------------------------- text helpers
def xp(el, path):
    return etree.ElementBase.xpath(el, path, namespaces=NS)


def replace(slide, old, new, count=1):
    """Replace text inside a single run (keeps its formatting). Asserts the number of hits."""
    hits = 0
    for t in xp(slide._element, ".//a:t"):
        if t.text and old in t.text:
            t.text = t.text.replace(old, new)
            hits += 1
    assert hits == count, f"slide '{title(slide)}': expected {count} hit(s) of {old!r}, got {hits}"


def title(slide):
    for sh in slide.shapes:
        if sh.is_placeholder and sh.placeholder_format.type == 1:
            return sh.text_frame.text
    return "?"


def para_with(slide, text):
    ps = [p for p in xp(slide._element, ".//a:p") if text in "".join(p.itertext())]
    assert len(ps) == 1, f"slide '{title(slide)}': {len(ps)} paragraphs contain {text!r}"
    return ps[0]


HIGHLIGHT = f"""<a:rPr xmlns:a="{A_NS}" b="1"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
<a:latin typeface="Avenir Next Regular"/><a:ea typeface="Avenir Next Regular"/>
<a:cs typeface="Avenir Next Regular"/><a:sym typeface="Avenir Next Regular"/></a:rPr>"""


def runs(markup):
    """'plain **highlight** plain' -> list of <a:r> (highlight = bold accent colour, as in the deck)."""
    out = []
    for k, part in enumerate(re.split(r"\*\*(.+?)\*\*", markup)):
        if not part:
            continue
        r = etree.SubElement(etree.Element(qn("a:p")), qn("a:r"))
        if k % 2:
            r.append(etree.fromstring(HIGHLIGHT))
        etree.SubElement(r, qn("a:t")).text = part
        out.append(r)
    return out


def set_runs(p, markup):
    """Replace all runs of paragraph p (keeps its pPr, i.e. level, bullet, size, code font)."""
    for r in xp(p, "./a:r|./a:br|./a:fld|./mc:AlternateContent"):
        p.remove(r)
    end = p.find(qn("a:endParaRPr"))
    for r in runs(markup):
        (end.addprevious(r) if end is not None else p.append(r))


def new_para_after(p, markup, template=None):
    """Insert a paragraph after p, formatted like template (default: p)."""
    q = copy.deepcopy(template if template is not None else p)
    set_runs(q, markup)
    p.addnext(q)
    return q


def fill_body(shape, items, templates):
    """Fill a text frame with paragraphs. items: [(kind, markup)]; templates: {kind: <a:p>}."""
    body = shape._element.txBody
    for p in xp(body, "./a:p"):
        body.remove(p)
    for kind, markup in items:
        q = copy.deepcopy(templates[kind])
        set_runs(q, markup)
        body.append(q)


# ----------------------------------------------------------------------------- equations
PREAMBLE = r"""\documentclass[border=1pt,varwidth=60cm]{standalone}
\usepackage{xcolor}\usepackage{unicode-math}
\setmathfont{Latin Modern Math}
\setmathfont[range={up/{latin,Latin,num}}]{Caladea}
\setmathfont[range={it/{latin,Latin}}]{Caladea Italic}
\setmathfont[range={bfup/{latin,Latin}}]{Caladea Bold}
\definecolor{g}{HTML}{%s}\definecolor{b}{HTML}{%s}
\newcommand{\vm}{{\color{b}\symbfup{m}}}\newcommand{\vM}{{\color{b}\symbfup{M}}}
\newcommand{\vH}{\symbfup{H}}\newcommand{\vB}{\symbfup{B}}\newcommand{\vr}{\symbfup{r}}
\newcommand{\vn}{\symbfup{n}}\newcommand{\tN}{\symbfup{N}}
\begin{document}\color{g}\fontsize{40}{48}\selectfont
""" % (GREY, BLUE)


def equation(latex):
    """Render display-style LaTeX to a transparent PNG (cached). Returns the path."""
    EQ.mkdir(parents=True, exist_ok=True)
    out = EQ / (hashlib.sha1((PREAMBLE + latex).encode()).hexdigest()[:12] + ".png")
    if not out.exists():
        with tempfile.TemporaryDirectory() as tmp:
            tex = pathlib.Path(tmp) / "e.tex"
            tex.write_text(PREAMBLE + "$\\displaystyle " + latex + "$\n\\end{document}\n")
            r = subprocess.run(["xelatex", "-interaction=nonstopmode", "e.tex"], cwd=tmp,
                               capture_output=True, text=True)
            assert r.returncode == 0, f"xelatex failed for {latex}:\n{r.stdout[-1500:]}"
            subprocess.run(["pdftocairo", "-png", "-transp", "-r", "300", "-singlefile",
                            str(tex.with_suffix(".pdf")), str(out.with_suffix(""))], check=True)
    return out


def replace_fallback(slide, alt, png):
    """Point the picture fallback of an equation (mc:AlternateContent) at a new PNG.

    The height is kept; the width follows the new image's aspect ratio (both the equation's
    text box and the fallback picture).
    """
    blip = xp(alt, "./mc:Fallback//a:blip")[0]
    _, rid = slide.part.get_or_add_image_part(str(png))
    blip.set(qn("r:embed"), rid)
    iw, ih = Image.open(png).size
    for ext in xp(alt, ".//p:spPr/a:xfrm/a:ext"):
        ext.set("cx", str(int(int(ext.get("cy")) * iw / ih)))


def alt_with(slide, text):
    alts = [a for a in xp(slide._element, ".//mc:AlternateContent")
            if text in "".join(xp(a, "./mc:Choice")[0].itertext())]
    assert len(alts) == 1, f"slide '{title(slide)}': {len(alts)} equations contain {text!r}"
    return alts[0]


# ----------------------------------------------------------------------------- media helpers
def duration_ms(path):
    out = subprocess.run([imageio_ffmpeg.get_ffmpeg_exe(), "-i", str(path)],
                         capture_output=True, text=True).stderr
    hh, mm, ss = re.search(r"Duration: (\d+):(\d+):([\d.]+)", out).groups()
    return int((int(hh) * 3600 + int(mm) * 60 + float(ss)) * 1000)


def fit(path, x, y, w, h):
    iw, ih = Image.open(path).size
    s = min(w / iw, h / ih)
    return x + (w - iw * s) / 2, y + (h - ih * s) / 2, iw * s, ih * s


def picture(slide, path, box):
    x, y, w, h = fit(path, *box)
    return slide.shapes.add_picture(str(path), Emu(int(x * E)), Emu(int(y * E)), Emu(int(w * E)), Emu(int(h * E)))


def movie(slide, path, box, poster):
    """Embed an mp4 that plays on click, exactly like the videos of the original deck."""
    x, y, w, h = fit(poster, *box)
    shp = slide.shapes.add_movie(str(path), Emu(int(x * E)), Emu(int(y * E)), Emu(int(w * E)), Emu(int(h * E)),
                                 poster_frame_image=str(poster), mime_type="video/mp4")
    sld = slide._element
    for t in sld.findall(qn("p:timing")):
        sld.remove(t)
    sid, dur = shp.shape_id, duration_ms(path)
    timing = etree.fromstring(f"""<p:timing xmlns:p="{NS['p']}"><p:tnLst><p:par>
<p:cTn id="1" dur="indefinite" restart="never" fill="hold" nodeType="tmRoot"><p:childTnLst>
<p:seq concurrent="1" prevAc="none" nextAc="seek"><p:cTn id="2" dur="indefinite" fill="hold" nodeType="mainSeq"><p:childTnLst>
<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="5" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect">
<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>
<p:cTn id="6" dur="{dur}" fill="hold"/><p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>
<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
<p:video><p:cMediaNode vol="100000"><p:cTn id="7" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/>
</p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl></p:cMediaNode></p:video>
</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>""")
    ext = sld.find(qn("p:extLst"))
    (ext.addprevious(timing) if ext is not None else sld.append(timing))
    return shp


def qr(slide, url, x, y, size):
    EQ.mkdir(parents=True, exist_ok=True)
    p = EQ / ("qr-" + hashlib.sha1(url.encode()).hexdigest()[:10] + ".png")
    qrcode.make(url, border=1).save(p)
    slide.shapes.add_picture(str(p), Emu(int(x * E)), Emu(int(y * E)), Emu(int(size * E)), Emu(int(size * E)))


def textbox(slide, x, y, w, h, markup, size=28, color=GREY, align="l", url=None):
    tb = slide.shapes.add_textbox(Emu(int(x * E)), Emu(int(y * E)), Emu(int(w * E)), Emu(int(h * E)))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]._p
    if align != "l":
        etree.SubElement(p, qn("a:pPr")).set("algn", {"c": "ctr", "r": "r"}[align])
    for r in runs(markup):
        rpr = r.find(qn("a:rPr"))
        if rpr is None:
            rpr = etree.Element(qn("a:rPr"))
            fill = etree.SubElement(rpr, qn("a:solidFill"))
            etree.SubElement(fill, qn("a:srgbClr")).set("val", color)
            for tag in ("a:latin", "a:ea", "a:cs", "a:sym"):
                etree.SubElement(rpr, qn(tag)).set("typeface", "Avenir Next Regular")
            r.insert(0, rpr)
        rpr.set("sz", str(int(size * 100)))
        if url:
            rid = slide.part.relate_to(url, NS["r"] + "/hyperlink", is_external=True)
            etree.SubElement(rpr, qn("a:hlinkClick")).set(qn("r:id"), rid)
        p.append(r)
    return tb


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def check_bounds(prs, slides):
    for i, s in enumerate(prs.slides, 1):
        if s not in slides:
            continue
        for sh in s.shapes:
            r, b = (sh.left + sh.width) / E, (sh.top + sh.height) / E
            if sh.left < -0.05 * E or sh.top < -0.05 * E or r > W + 0.05 or b > H + 0.05:
                print(f"WARNING slide {i}: '{sh.name}' outside the slide (right {r:.2f} in, bottom {b:.2f} in)")


# ----------------------------------------------------------------------------- build
def main():
    prs = Presentation(SRC)
    old = list(prs.slides)  # old[n - 1] is slide n of the original deck
    S = lambda n: old[n - 1]  # noqa: E731
    templates = {  # paragraph styles reused for new text
        "b0": para_with(S(48), "organisation"),             # level-0 bullet, 43.7 pt
        "b1": para_with(S(48), "API Reference"),            # level-1 bullet
        "code": para_with(S(46), "md = oc.MinDriver()"),     # level-1 code line (Courier)
    }
    templates = {k: copy.deepcopy(v) for k, v in templates.items()}

    # --- 1. title slide: event and date instead of "last updated"; drop the PDF warning
    replace(S(1), "Last updated: 25 June 2020", "IOP Magnetism Winter School · 18 December 2026")
    warn = [sh for sh in S(1).shapes if sh.has_text_frame and sh.text_frame.text.startswith("WARNING")]
    assert len(warn) == 1
    warn[0]._element.getparent().remove(warn[0]._element)
    for sh in S(1).shapes:  # widen the date box so the longer text fits on one line
        if sh.has_text_frame and "Winter School" in sh.text_frame.text:
            sh.left, sh.width = Emu(int(12.2 * E)), Emu(int(14.1 * E))
            for p in xp(sh._element, ".//a:p"):
                pPr = p.find(qn("a:pPr"))
                (pPr if pPr is not None else etree.SubElement(p, qn("a:pPr"))).set("algn", "r")

    # --- 2. factual fixes
    alt = alt_with(S(10), "𝑥")  # |m| = sqrt(mx^2 + my^2 + mz^2) = 1
    om = xp(alt, ".//m:oMath")[0]
    sups = xp(om, "./m:sSup")
    assert len(sups) == 3
    first, last = sups[0], sups[-1]
    kids = list(om)
    inside = kids[kids.index(first):kids.index(last) + 1]
    rad = etree.Element(qn("m:rad"))
    rad_pr = etree.SubElement(rad, qn("m:radPr"))
    etree.SubElement(rad_pr, qn("m:degHide")).set(qn("m:val"), "1")
    etree.SubElement(rad, qn("m:deg"))
    e = etree.SubElement(rad, qn("m:e"))
    first.addprevious(rad)
    for k in inside:
        e.append(k)
    replace_fallback(S(10), alt, equation(
        r"|\vm| = \sqrt{{\color{b}m_x}^2 + {\color{b}m_y}^2 + {\color{b}m_z}^2} = 1"))

    replace(S(17), "parallel to antiparallel", "parallel or antiparallel")

    replace(S(29), "wants to change in order to minimise its energy.", "changes in time.")
    alt = alt_with(S(29), "∑")  # dm/dt = f1 + f1 + ... -> f1 + f2 + ...
    subs = [s for s in xp(alt, ".//m:sSub") if "".join(xp(s, "./m:sub//m:t/text()")) == "1"]
    assert len(subs) == 2, len(subs)
    xp(subs[1], "./m:sub//m:t")[0].text = "2"
    replace_fallback(S(29), alt, equation(
        r"\frac{d\vm}{dt} = f_1(\vm, \vH_{\mathrm{eff}}, \ldots) + f_2(\vm, \vH_{\mathrm{eff}}, \ldots) + \cdots"
        r" = \sum_i f_i(\vm, \vH_{\mathrm{eff}}, \ldots)"))

    replace(S(32), "Landau-lifschitz-gilbert", "Landau-Lifshitz-Gilbert")

    p = para_with(S(46), "eff = 0")
    set_runs(p, "iterates until |**m** × Heff| is below a tolerance: a **local** minimum, which depends on the initial **m**")

    # --- 3. code and links (current Ubermag API; one alias, oc = oommfc, as in the docs and the demo)
    replace(S(38), "driver (mc)", "driver (oc)")
    replace(S(38), "mc = oommfc/mumax3c", "oc = oommfc (or mc = mumax3c)")
    replace(S(46), "import oommfc as mc", "import oommfc as oc")
    replace(S(46), "td.drive(system)", "td.drive(system, t=1e-9, n=100)")
    replace(S(40), "dim=…", "nvdim=…")
    p = para_with(S(40), "dimension of the value")
    set_runs(p, "nvdim: number of value components, 3 for a vector field (int)")
    for n in (41, 42, 44):
        for t in xp(S(n)._element, ".//a:t"):
            if t.text and "System(name=" in t.text:
                t.text = re.sub(r"[‘’“”]", '"', t.text)
    replace(S(44), "Then, energy equation is defined", "Then, dynamics equation is defined")
    replace(S(44), "system.dynamics = Precession(", "system.dynamics = mm.Precession(")
    replace(S(48), "[package_name].", "")
    replace(S(48), "readthedocs.io", "ubermag.github.io")
    for r in xp(S(48)._element, ".//a:r[a:t='ubermag.github.io']//a:hlinkClick"):
        S(48).part.rels[r.get(qn("r:id"))]._target = "https://ubermag.github.io"
    replace(S(48), "Each package has an ", "All packages share one ")
    cell = [c for sh in S(45).shapes if sh.has_table for row in sh.table.rows for c in row.cells
            if c.text == "in x-direction"]
    assert len(cell) == 1
    xp(cell[0]._tc, ".//a:t")[0].text = "scalar u: along x; vector u: any direction"
    replace(S(52), ", 56025 (2017). ", ", 056025 (2017). ")
    p = para_with(S(52), "AIP Advances")
    q = copy.deepcopy(p)  # same run styles: italic journal, bold volume, linked DOI
    texts = ["M. Beg, M. Lang, and H. Fangohr. Ubermag: Toward more effective micromagnetic workflows. ",
             "IEEE Transactions on Magnetics", " ", "58", ", 7300205 (2022). ",
             "https://doi.org/10.1109/TMAG.2021.3078896"]
    ts = xp(q, "./a:r/a:t")
    assert len(ts) == len(texts), [t.text for t in ts]
    for t, new_text in zip(ts, texts):
        t.text = new_text
    for link in xp(q, ".//a:hlinkClick"):
        link.set(qn("r:id"), S(52).part.relate_to("https://doi.org/10.1109/TMAG.2021.3078896",
                                                  NS["r"] + "/hyperlink", is_external=True))
    p.addprevious(q)  # newest first
    for n in range(47, 53):  # Part 0 is gone, so Part 4 becomes Part 3
        for t in xp(S(n)._element, ".//a:t"):
            if t.text in ("Part 4 - Ubermag", "Part 4"):
                t.text = t.text.replace("4", "3")

    # --- 4b. demagnetisation: more intuition on slide 24, plus one equations slide
    s24 = S(24)
    set_runs(para_with(s24, "Computationally expensive"),
             "**Computationally expensive**: every cell interacts with every other cell (FFT: N log N).")
    p = para_with(s24, "More details in the next sessions")
    set_runs(p, "m avoids **magnetic charges** at surfaces: shape anisotropy, flux closure, vortices.")
    new_para_after(p, "Thin films are often approximated by K_eff = K − μ0Ms²/2.")

    layout = S(48).slide_layout
    new = {}

    def slide(header, title_text, items=None, body_box=None, note=""):
        s = prs.slides.add_slide(layout)
        for ph in list(s.placeholders):
            idx = ph.placeholder_format.idx
            if idx == 21:
                ph.text_frame.text = header
            elif idx == 0:
                ph.text_frame.text = title_text
            elif idx == 1 and items:
                fill_body(ph, items, templates)
                if body_box:
                    ph.left, ph.top, ph.width, ph.height = (Emu(int(v * E)) for v in body_box)
            elif idx != 2:
                ph._element.getparent().remove(ph._element)
        if note:
            notes(s, note)
        return s

    s = slide("Part 1 - micromagnetics", "Demagnetisation: the full machinery", note=(
        "Do not derive this. The point: one innocent-looking term hides magnetostatics, a Poisson problem "
        "with volume and surface charges, and a convolution of M with the demag tensor over the whole "
        "sample (FFT). The 1/2 avoids counting every pair of cells twice. All of it is mm.Demag()."))
    steps = [
        ("Magnetostatics, no currents", r"\nabla\cdot\vB = 0,\qquad \nabla\times\vH_\mathrm{d} = 0,\qquad"
                                        r" \vB = \mu_0(\vH_\mathrm{d} + \vM)"),
        ("Scalar potential", r"\vH_\mathrm{d} = -\nabla\phi \quad\Rightarrow\quad \nabla^2\phi = \nabla\cdot\vM"),
        ("Volume and surface \"charges\"", r"\phi(\vr) = \frac{1}{4\pi}\left[\,-\!\int_V"
                                           r" \frac{\nabla'\cdot\vM(\vr')}{|\vr-\vr'|}\,dV' + \oint_S"
                                           r" \frac{\vM(\vr')\cdot\vn'}{|\vr-\vr'|}\,dS'\right]"),
        ("Demag tensor: a convolution (FFT)", r"\vH_\mathrm{d}(\vr_i) = -\sum_j \tN(\vr_i - \vr_j)\,\vM(\vr_j)"),
        ("Energy density", r"w_\mathrm{d} = -\frac{1}{2}\,\mu_0 M_\mathrm{s}\,\vm\cdot\vH_\mathrm{d}"),
    ]
    pngs = [equation(latex) for _, latex in steps]
    hs = [Image.open(png).size[1] / 300 for png in pngs]  # inches at the 40 pt render size
    gap, top, bottom = 0.35, 4.0, 12.9
    scale = min(1.6, (bottom - top - gap * (len(steps) - 1)) / sum(hs))
    y = top
    for (label, _), png, h in zip(steps, pngs, hs):
        h *= scale
        textbox(s, 0.83, y + h / 2 - 0.4, 8.0, 0.8, label, size=34)
        picture(s, png, (9.0, y, 16.8, h))
        y += h + gap
    textbox(s, 0.83, 13.4, 25, 0.8, "All of this is hidden in **mm.Demag()**. You will not need to derive it.", size=34)
    new["demag"] = s

    rounds = [
        ("exchange + Zeeman (H along x)", "100 × 100 × 2 nm³ thin film", "random",
         "**Uniform state** along **H**", "Both terms agree: exchange wants neighbours parallel, Zeeman wants m along H."),
        ("exchange + uniaxial anisotropy (easy axis z)", "80 × 10 × 2 nm³ strip", "left half up, right half down",
         "**Domain wall**", "Anisotropy wants ±z, exchange wants slow changes. Wall width δ = π√(A/K) ≈ 19 nm."),
        ("exchange + demagnetisation", "permalloy disk, 200 nm wide, 20 nm thick", "random",
         "**Vortex**", "Demag avoids surface charges (m follows the edge); exchange turns the core out of plane."),
        ("exchange + bulk DMI", "126 × 126 × 2 nm³ film, periodic in x and y", "in plane along x, plus a little noise",
         "**Helix** (spin spiral)", "DMI wants neighbours perpendicular, exchange parallel: m rotates with period "
         "L_D = 4πA/D ≈ 63 nm."),
        ("exchange + bulk DMI + uniaxial anisotropy", "100 × 100 × 2 nm³ film, periodic in x and y",
         "up, with a small reversed core", "**Skyrmion** (Bloch type)",
         "Anisotropy wants ±z, DMI wants a fixed sense of rotation: a whirl that is stable in a uniform background."),
    ]
    for k, (energy, sample, start, answer, why) in enumerate(rounds, 1):
        mp4 = SIMS / f"round{k}.mp4"
        wide = k == 2
        box = (0.9, 8.6, 24.9, 5.2) if wide else (15.0, 3.9, 10.9, 10.4)
        body = (0.83, 4.1, 25.0, 4.4) if wide else (0.83, 4.1, 13.6, 9.4)
        tt = f"What will we get? ({k}/5)"
        s = slide("Part 1 - micromagnetics", tt, [
            ("b0", f"**Energy**: {energy}"), ("b0", f"**Sample**: {sample}"),
            ("b0", f"**Initial state**: {start}"), ("b0", "What does each term want? What will they agree on?")],
            body, note="Ask the audience to predict the result before moving on. Initial state shown.")
        picture(s, SIMS / f"round{k}.poster.png", box)
        new[f"q{k}"] = s
        s = slide("Part 1 - micromagnetics", tt, [
            ("b0", f"**Energy**: {energy}"), ("b0", f"Result: {answer}"), ("b1", why)],
            body, note=f"Click to play the relaxation. {why} Made with notebooks/textures.ipynb.")
        movie(s, mp4, box, SIMS / f"round{k}.poster.png")
        new[f"a{k}"] = s

    s = slide("Part 2 - first ubermag simulation", "Live demo", [
        ("b0", "**Domain-wall pair → skyrmion**: Y. Zhou and M. Ezawa, Nature Communications 5, 4652 (2014)"),
        ("b0", "**Energy**: exchange + DMI (Cnv) + uniaxial anisotropy"),
        ("b0", "**Dynamics**: LLG + spin-transfer torque (Zhang-Li): a current pushes a domain-wall pair "
               "from a narrow into a wide region"),
        ("b0", "Run it yourself, nothing to install:")], (0.83, 4.1, 25.0, 6.0), note=(
        "Switch to the notebook. Build up the energy term by term, relax, then drive with a current and "
        "watch the domain-wall pair turn into a skyrmion. Binder takes 1-2 minutes; Colab is the backup."))
    for i, (label, url) in enumerate((("Binder", BINDER), ("Colab (backup)", COLAB))):
        x = 4.6 + i * 12.0
        qr(s, url, x + 0.6, 10.25, 3.2)
        textbox(s, x - 1.1, 13.5, 6.6, 0.8, f"**{label}**", size=34, align="c", url=url)
    new["demo"] = s

    # --- order: delete obsolete slides, insert the new ones
    order = []
    for n in range(1, 55):
        if n in (2, 3, 4, 5, 6, 50, 51, 53, 54):  # Part 0 organisation; licence, ask, contribute, survey
            continue
        order.append(S(n))
        if n == 24:
            order.append(new["demag"])
        if n == 28:
            order += [new[f"{q}{k}"] for k in range(1, 6) for q in "qa"]
        if n == 46:
            order.append(new["demo"])
    lst = prs.slides._sldIdLst
    wanted = [s.slide_id for s in order]  # look ids up before the list is changed
    els = {int(el.get("id")): el for el in lst}
    for el in list(lst):
        lst.remove(el)
        if int(el.get("id")) not in wanted:
            prs.part.drop_rel(el.get(qn("r:id")))
    for i in wanted:
        lst.append(els[i])

    check_bounds(prs, list(new.values()))
    prs.save(OUT)
    print(f"wrote {OUT} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
