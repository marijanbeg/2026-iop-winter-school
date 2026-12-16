"""Make the IOP 2026 lecture deck from the 2020 workshop deck with small, targeted edits.

    python slides/edit_deck.py      # reads slides/slides.pptx, writes slides/micromagnetics-iop2026.pptx

The original deck is never modified. Every text edit asserts that the old text is found, so a
failed edit stops the script instead of passing silently. Layouts, fonts, animations and videos of
the original slides are kept, except the font (Calibri), the equations (rebuilt, see below) and
the videos (re-simulated; Keynote's click-on-video triggers are removed, so space starts each clip).
New slides use the same layout and run styles; some are clones of original slides.

Inputs besides the original deck:
  slides/sims/<name>.mp4 (+ .poster.png), made by slides/sims/sims.py: every animation, including
  new versions of the 2020 deck's clips, which replace the old ones in place
Equations stay editable PowerPoint math (OMML). Rebuilt and new ones are written in LaTeX, turned
into OMML with pandoc and coloured like the deck, one box per equation (multi-line ones as one
aligned block), so nothing overlaps. Their picture fallbacks (shown by Keynote) are rendered with
XeLaTeX (Caladea, metric-compatible with Cambria) and cached in slides/assets/eq/; figures are
drawn with matplotlib into slides/assets/fig/.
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
SIMS, EQ, FIG = HERE / "sims", HERE / "assets" / "eq", HERE / "assets" / "fig"
E = 914400  # EMU per inch
W, H = 24384000 / E, 13716000 / E  # 26.67 x 15 in

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = {"a": A_NS, "m": M_NS, "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006"}

BINDER = ("https://mybinder.org/v2/gh/marijanbeg/2026-iop-winter-school/HEAD"
          "?urlpath=lab/tree/notebooks/micromagnetics-demo.ipynb")
GREY, BLUE, RED = "838686", "007FFF", "AD0000"  # equation colours of the original deck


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
\definecolor{g}{HTML}{%s}\definecolor{b}{HTML}{%s}\definecolor{r}{HTML}{%s}
\newcommand{\vm}{{\color{b}\symbfup{m}}}\newcommand{\vM}{{\color{b}\symbfup{M}}}
\newcommand{\vH}{\symbfup{H}}\newcommand{\vB}{\symbfup{B}}\newcommand{\vr}{\symbfup{r}}
\newcommand{\vn}{\symbfup{n}}\newcommand{\tN}{\symbfup{N}}
\begin{document}\color{g}\fontsize{40}{48}\selectfont
""" % (GREY, BLUE, RED)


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


# LaTeX macros of the rebuilt equations: (for pandoc -> OMML, for XeLaTeX -> fallback picture, the
# letter drawn red in OMML: parameters are red, m is blue, everything else grey, as in the deck)
MACROS = {
    "vm": (r"\mathbf{m}", r"\vm", None), "vM": (r"\mathbf{M}", r"\vM", None),
    "vS": (r"\mathbf{S}", r"{\color{b}\symbfup{S}}", None), "vB": (r"\mathbf{B}", r"\vB", None),
    "vH": (r"\mathbf{H}", r"\vH", None), "vr": (r"\mathbf{r}", r"\vr", None), "vn": (r"\mathbf{n}", r"\vn", None),
    "vd": (r"\mathbf{d}", r"\symbfup{d}", None), "vg": (r"\mathbf{g}", r"\symbfup{g}", None),
    "vA": (r"\mathbf{A}", r"\symbfup{A}", None), "hx": (r"\hat{\mathbf{x}}", r"\hat{\symbfup{x}}", None),
    "hy": (r"\hat{\mathbf{y}}", r"\hat{\symbfup{y}}", None), "hz": (r"\hat{\mathbf{z}}", r"\hat{\symbfup{z}}", None),
    "pH": (r"\mathbf{H}", r"{\color{r}\symbfup{H}}", "H"), "pu": (r"\mathbf{u}", r"{\color{r}\symbfup{u}}", "u"),
    "pvD": (r"\mathbf{D}", r"{\color{r}\symbfup{D}}", "D"), "pK": ("K", r"{\color{r}K}", "K"),
    "pA": ("A", r"{\color{r}A}", "A"), "pD": ("D", r"{\color{r}D}", "D"),
    "pal": (r"\alpha", r"{\color{r}\alpha}", "α"), "pga": (r"\gamma_0", r"{\color{r}\gamma_0}", "γ"),
    "pbe": (r"\beta", r"{\color{r}\beta}", "β"),
    "vmu": (r"\boldsymbol{\mu}", r"{\color{b}\symbfit{\mu}}", None),
}


def expand(latex, target):
    """Expand the macros above (target 0: pandoc, 1: XeLaTeX); also returns the red letters."""
    red = set()
    for name in sorted(MACROS, key=len, reverse=True):
        pat = re.compile(r"\\" + name + r"(?![A-Za-z])")
        if pat.search(latex):
            if MACROS[name][2]:
                red.add(MACROS[name][2])
            latex = pat.sub(lambda _: MACROS[name][target] + " ", latex)
    if target == 1:  # components m_x of the magnetisation are blue too
        latex = re.sub(r"(?<![\\A-Za-z])m_", r"{\\color{b}m}_", latex)
    return latex, red


_OMML = {}


def omml(latex):
    """LaTeX -> <m:oMathPara> via pandoc (one call per new equation, cached)."""
    key = expand(latex, 0)[0]
    if key not in _OMML:
        with tempfile.TemporaryDirectory() as tmp:
            md = pathlib.Path(tmp) / "e.md"
            md.write_text("$$" + key + "$$\n")
            subprocess.run([shutil.which("pandoc") or str(HERE.parent / ".tools/env/bin/pandoc"),
                            str(md), "-o", str(md.with_suffix(".docx"))], check=True)
            import zipfile
            doc = etree.fromstring(zipfile.ZipFile(md.with_suffix(".docx")).read("word/document.xml"))
        paras = doc.findall(".//" + qn("m:oMathPara"))
        assert len(paras) == 1, latex
        _OMML[key] = paras[0]
    return copy.deepcopy(_OMML[key])


def math_letters(text, style):
    """Plain letters -> Unicode math italic/bold letters, as PowerPoint stores them itself."""
    if style not in ("i", "b"):
        return text
    out = []
    for c in text:
        if "a" <= c <= "z":
            out.append(("\u210e" if c == "h" else chr(0x1D44E + ord(c) - 97)) if style == "i"
                       else chr(0x1D41A + ord(c) - 97))
        elif "A" <= c <= "Z":
            out.append(chr((0x1D434 if style == "i" else 0x1D400) + ord(c) - 65))
        elif "α" <= c <= "ω" and style == "i":
            out.append(chr(0x1D6FC + ord(c) - ord("α")))
        else:
            out.append(c)
    return "".join(out)


STRUCT = ("f", "d", "sSup", "sSub", "sSubSup", "nary", "limLow", "limUpp", "rad", "acc", "bar", "groupChr",
          "func", "eqArr", "m")


def style_omml(para, size, red):
    """Colour and size pandoc's OMML like the deck: Cambria Math, m blue, parameters red."""
    def rpr(colour, bold=False):
        r = etree.Element(qn("a:rPr"), nsmap={"a": NS["a"]}, lang="en-GB", sz=str(int(size * 100)))
        r.set("b", "1" if bold else "0")
        r.set("i", "0" if bold else "1")
        etree.SubElement(etree.SubElement(r, qn("a:solidFill")), qn("a:srgbClr")).set("val", colour)
        etree.SubElement(r, qn("a:latin"), typeface="Cambria Math", panose="02040503050406030204",
                         pitchFamily="18", charset="0")
        return r
    for el in list(para.iter()):  # drop Word run properties
        if isinstance(el.tag, str) and el.tag.startswith("{http://schemas.openxmlformats.org/wordprocessingml"):
            el.getparent().remove(el)
    for jc in para.iter(qn("m:jc")):
        jc.set(qn("m:val"), "left")
    for r in list(para.iter(qn("m:r"))):
        t = r.find(qn("m:t"))
        mrpr = r.find(qn("m:rPr"))
        sty = mrpr.find(qn("m:sty")) if mrpr is not None else None
        style = sty.get(qn("m:val")) if sty is not None else ("nor" if mrpr is not None and
                                                              mrpr.find(qn("m:nor")) is not None else "i")
        if style == "bi":  # vectors are bold upright, as in the original deck
            sty.set(qn("m:val"), "b")
            style = "b"
        text = t.text or ""
        if style in ("i", "b") and len(text) > 1 and text.isalpha():  # one run per letter, to colour them
            for ch in reversed(text[1:]):
                q = copy.deepcopy(r)
                q.find(qn("m:t")).text = ch
                r.addnext(q)
            t.text = text[0]
    for r in para.iter(qn("m:r")):
        t = r.find(qn("m:t"))
        mrpr = r.find(qn("m:rPr"))
        sty = mrpr.find(qn("m:sty")) if mrpr is not None else None
        style = sty.get(qn("m:val")) if sty is not None else ("nor" if mrpr is not None else "i")
        text = t.text or ""
        colour = GREY
        if style in ("i", "b"):
            if text in red:
                colour = RED
            elif text == "m" or (style == "b" and text == "M"):
                colour = BLUE
        rp = rpr(colour, style == "b")
        if style not in ("i", "b"):
            rp.set("i", "0")
        t.addprevious(rp)
        t.text = math_letters(text, style)
    for name in STRUCT:  # control properties of the structures (fraction bars, brackets): grey
        for el in list(para.iter(qn("m:" + name))):
            pr = el.find(qn("m:" + name + "Pr"))
            if pr is None:
                pr = etree.Element(qn("m:" + name + "Pr"))
                el.insert(0, pr)
            if pr.find(qn("m:ctrlPr")) is None:
                etree.SubElement(pr, qn("m:ctrlPr")).append(rpr(GREY))
    return para


TEMPLATE = {}  # an equation shape (mc:AlternateContent) of the original deck, used as a template


def new_id(slide):
    return max(int(i) for i in xp(slide._element, ".//p:cNvPr/@id")) + 1


def set_eq(slide, latex, x=None, y=None, size=None, max_w=None, center=None, alt=None):
    """Write `latex` into an equation shape (a new one if alt is None) as editable OMML, with a
    matching fallback picture. size in pt (default: the shape's current size), shrunk to max_w (in);
    center: horizontal centre (in) instead of the left edge x. Returns (alt, (x, y, w, h))."""
    if alt is None:
        alt = copy.deepcopy(TEMPLATE["alt"])
        slide.shapes._spTree.append(alt)
        i = new_id(slide)
        for c in xp(alt, ".//p:cNvPr"):
            c.set("id", str(i))
    choice = xp(alt, "./mc:Choice")[0]
    if size is None:
        size = int(xp(choice, ".//a:rPr/@sz")[0]) / 100
    off = xp(choice, ".//p:spPr/a:xfrm/a:off")[0]
    ext = xp(choice, ".//p:spPr/a:xfrm/a:ext")[0]
    x = int(off.get("x")) / E if x is None and center is None else x
    y = int(off.get("y")) / E if y is None else y
    if center is None and x is None:
        x = int(off.get("x")) / E
    tex, red = expand(latex, 1)
    png = equation(tex)
    iw, ih = Image.open(png).size
    w40, h40 = iw / 300, ih / 300  # rendered at 40 pt
    if max_w:
        size = min(size, 40 * max_w / w40)
    w, h = w40 * size / 40, h40 * size / 40
    if center is not None:
        x = center - w / 2
    for o in xp(alt, ".//p:spPr/a:xfrm/a:off"):
        o.set("x", str(int(x * E))); o.set("y", str(int(y * E)))
    for e in xp(alt, ".//p:spPr/a:xfrm/a:ext"):
        e.set("cx", str(int(w * E))); e.set("cy", str(int(h * E)))
    holder = xp(choice, ".//a14:m", ) if False else [el for el in choice.iter() if el.tag.endswith("}m")
                                                     and el.tag.startswith("{http://schemas.microsoft.com")]
    holder = holder[0]
    for c in list(holder):
        holder.remove(c)
    holder.append(style_omml(omml(latex), size, red))
    blip = xp(alt, "./mc:Fallback//a:blip")[0]
    blip.set(qn("r:embed"), slide.part.get_or_add_image_part(str(png))[1])
    for fr in xp(alt, "./mc:Fallback//a:fillRect"):
        for k in ("l", "t", "r", "b"):
            fr.attrib.pop(k, None)
    return alt, (x, y, w, h)


def alts(slide):
    return xp(slide._element, ".//mc:AlternateContent")


def eq_text(alt):
    return "".join(xp(alt, "./mc:Choice//m:t/text()"))


def drop(el):
    el.getparent().remove(el)


def drop_shapes(slide, names=(), texts=(), eqs=()):
    """Remove shapes by name, by text, and equations whose text starts with one of `eqs`."""
    n = 0
    for sh in list(slide.shapes):
        if sh.name in names or (sh.has_text_frame and sh.text_frame.text.strip() in texts):
            drop(sh._element); n += 1
    for a in alts(slide):
        if any(eq_text(a).startswith(e) for e in eqs):
            drop(a); n += 1
    return n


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
    return movies(slide, [(path, box, poster)])[0]


def movies(slide, items):
    """Embed mp4s (path, box, poster) that all start together on one click; replaces the slide's timing."""
    shapes = []
    for path, box, poster in items:
        x, y, w, h = fit(poster, *box)
        shapes.append(slide.shapes.add_movie(str(path), Emu(int(x * E)), Emu(int(y * E)), Emu(int(w * E)),
                                             Emu(int(h * E)), poster_frame_image=str(poster), mime_type="video/mp4"))
    sld = slide._element
    for t in sld.findall(qn("p:timing")):
        sld.remove(t)
    ids = iter(range(5, 100))
    calls, nodes = "", ""
    for k, (shp, (path, _, _)) in enumerate(zip(shapes, items)):
        a, b = next(ids), next(ids)
        kind = "clickEffect" if k == 0 else "withEffect"
        calls += f"""<p:par><p:cTn id="{a}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="{kind}">
<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>
<p:cTn id="{b}" dur="{duration_ms(path)}" fill="hold"/><p:tgtEl><p:spTgt spid="{shp.shape_id}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>"""
    for shp in shapes:
        nodes += f"""<p:video><p:cMediaNode vol="100000"><p:cTn id="{next(ids)}" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/>
</p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{shp.shape_id}"/></p:tgtEl></p:cMediaNode></p:video>"""
    timing = etree.fromstring(f"""<p:timing xmlns:p="{NS['p']}"><p:tnLst><p:par>
<p:cTn id="1" dur="indefinite" restart="never" fill="hold" nodeType="tmRoot"><p:childTnLst>
<p:seq concurrent="1" prevAc="none" nextAc="seek"><p:cTn id="2" dur="indefinite" fill="hold" nodeType="mainSeq"><p:childTnLst>
<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
{calls}
</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>
<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
{nodes}
</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>""")
    ext = sld.find(qn("p:extLst"))
    (ext.addprevious(timing) if ext is not None else sld.append(timing))
    return shapes


# the 2020 deck's videos (by media file) -> the re-simulated clips that replace them in place
REPLACE = {
    "media1": "01_zeeman_chain", "media2": "02_easy-axis-anisotropy_chain",
    "media3": "03_easy-plane-anisotropy_chain", "media4": "04_cubic-anisotropy_chain",
    "media5": "05_exchange_chain", "media6": "06_dmi-bulk_chain", "media7": "07_dmi-interfacial_chain",
    "media8": "09_exchange-zeeman_chain", "media9": "10_exchange-dmi-bulk_chain",
    "media10": "11_2d-sample_exchange-dmi-anisotropy-zeeman",
}
# the six single-spin clips (a side and a top view of each) become one clip per slide with both views
SPIN = {"media11": "15_precession_spin", "media12": "15_precession_spin",
        "media13": "16_damping_spin", "media14": "16_damping_spin",
        "media15": "17_llg_spin", "media16": "17_llg_spin"}


def one_trigger(slide):
    """Keep only the main click sequence: Keynote also added "play when the video is clicked"
    triggers, which PowerPoint shows as a play button. Then space (next) always starts the video."""
    for seq in xp(slide._element, ".//p:timing//p:seq[p:cTn[@nodeType='interactiveSeq']]"):
        drop(seq)


def drop_leftovers(slide, box):
    """Remove static drawings inside a video's frame (the 2020 annotations next to the old clips,
    e.g. H, u, D): the new clips draw their own. box = (x, y, w, h) of the video in inches."""
    x, y, w, h = box
    gone = []
    for sh in list(slide.shapes):
        if sh.is_placeholder or sh._element.xpath(".//*[local-name()='videoFile']") or sh.width is None:
            continue
        cx, cy = (sh.left + sh.width / 2) / E, (sh.top + sh.height / 2) / E
        if x <= cx <= x + w and y + 0.3 <= cy <= y + h:
            gone.append(sh.name)
            drop(sh._element)
    return gone


LEFTOVERS = []


def replace_videos(slide):
    """Point every old video on a slide to its new clip: media, poster and play duration.
    Position and size are kept when the aspect ratio is unchanged; otherwise the clip is fitted
    into the free area below the title, centred on the old position."""
    from pptx.media import Video
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    part = slide.part
    olds = [pathlib.PurePosixPath(str(part.related_part(link.get(qn("r:link"))).partname)).stem
            for link in xp(slide._element, ".//a:videoFile")]
    if any(o in SPIN for o in olds):
        return spin_slide(slide, list(dict.fromkeys(SPIN[o] for o in olds)))
    done = []
    one_trigger(slide)
    for pic in xp(slide._element, ".//p:pic[.//a:videoFile]"):
        sh = [s for s in slide.shapes if s._element is pic][0]
        LEFTOVERS.extend(f"'{title(slide)}': {n}" for n in drop_leftovers(
            slide, (sh.left / E, sh.top / E, sh.width / E, sh.height / E)))
        link = xp(pic, ".//a:videoFile")[0]
        old_rid = link.get(qn("r:link"))
        name = REPLACE[pathlib.PurePosixPath(str(part.related_part(old_rid).partname)).stem]
        mp4, poster = SIMS / f"{name}.mp4", SIMS / f"{name}.poster.png"
        media_part = part.package.get_or_add_media_part(Video.from_path_or_file_like(str(mp4), "video/mp4"))
        media_el = pic.xpath(".//*[local-name()='media']")[0]
        blip = xp(pic, ".//p:blipFill/a:blip")[0]
        old_rids = {old_rid, media_el.get(qn("r:embed")), blip.get(qn("r:embed"))}
        link.set(qn("r:link"), part.relate_to(media_part, RT.VIDEO))
        media_el.set(qn("r:embed"), part.relate_to(media_part, RT.MEDIA))
        blip.set(qn("r:embed"), part.get_or_add_image_part(str(poster))[1])
        for r in old_rids:
            part.drop_rel(r)
        off, ext = xp(pic, "./p:spPr/a:xfrm/a:off")[0], xp(pic, "./p:spPr/a:xfrm/a:ext")[0]
        x, y, w, h = (int(off.get("x")) / E, int(off.get("y")) / E, int(ext.get("cx")) / E, int(ext.get("cy")) / E)
        iw, ih = Image.open(poster).size
        if abs(iw / ih - w / h) > 0.02:
            nx, ny, nw, nh = fit(poster, x, 3.9, w, H - 3.9 - 0.25)
            off.set("x", str(int(nx * E))); off.set("y", str(int(ny * E)))
            ext.set("cx", str(int(nw * E))); ext.set("cy", str(int(nh * E)))
        sid = xp(pic, "./p:nvPicPr/p:cNvPr")[0].get("id")
        timing = slide._element.find(qn("p:timing"))
        for tgt in (timing.iter(qn("p:spTgt")) if timing is not None else []):
            cbhvr = tgt.getparent().getparent()
            cmd = cbhvr.getparent()
            if tgt.get("spid") == sid and cmd.tag == qn("p:cmd") and cmd.get("cmd", "").startswith("playFrom"):
                cbhvr.find(qn("p:cTn")).set("dur", str(duration_ms(mp4)))
        done.append(name)
    return done


def spin_slide(slide, names):
    """Precession, damping and LLG slides: remove the old side/top clips and the H_eff drawings next
    to them (the new clips draw H_eff themselves), and add one clip per dynamics with both views."""
    for shp in list(slide.shapes):
        el = shp._element
        low = shp.top is not None and shp.top / E >= 8.0
        text = shp.text_frame.text.strip() if shp.has_text_frame else ""
        drawing = shp.name.startswith(("Line", "Circle")) or text in ("Heff", "=", "+")
        if el.xpath(".//*[local-name()='videoFile']") or (low and drawing):
            el.getparent().remove(el)
    name = "17_llg_spin" if len(names) > 1 else names[0]  # the LLG slide had all six old clips
    mp4, poster = SIMS / f"{name}.mp4", SIMS / f"{name}.poster.png"
    # precession, damping: one 2:1 clip right of the "Parameter" note; LLG: one wide clip (LLG = precession
    # + damping, with "=" and "+" drawn in the clip)
    box = (0.6, 8.0, 25.5, 6.6) if name.startswith("17_") else (7.0, 8.1, 17.6, 6.7)
    movies(slide, [(mp4, box, poster)])
    return [name]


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


# Fonts that every target has, with metric-compatible clones on Linux (LibreOffice substitutes
# Carlito for Calibri and Liberation Mono for Courier New, with identical letter widths), so line
# breaks are the same in PowerPoint (Mac, Windows, web/OneDrive), Keynote and LibreOffice.
FONTS = {
    "Avenir Next Regular": ("Calibri", False), "Avenir Next Medium": ("Calibri", False),
    "Avenir Next Demi Bold": ("Calibri", True), "DIN Condensed Bold": ("Calibri", True),
    "DIN Alternate Bold": ("Calibri", True), "Helvetica": ("Calibri", False),
    "Helvetica Neue": ("Calibri", False), "Arial": ("Calibri", False), "Courier": ("Courier New", False),
}
RUN_PROPS = {qn("a:rPr"), qn("a:defRPr"), qn("a:endParaRPr")}


def _swap_fonts(root):
    n = 0
    for el in root.iter():
        face = el.get("typeface")
        if face in FONTS:
            new, bold = FONTS[face]
            el.set("typeface", new)
            parent = el.getparent()
            if bold and parent is not None and parent.tag in RUN_PROPS and parent.get("b") is None:
                parent.set("b", "1")  # the old face was a bold face: keep it bold
            n += 1
    return n


def universal_fonts(prs):
    """Replace Mac-only fonts in every XML part (slides, layouts, masters, theme, notes, table styles)."""
    n = 0
    for part in prs.part.package.iter_parts():
        if not part.content_type.endswith("+xml"):
            continue
        if hasattr(part, "_element"):
            n += _swap_fonts(part._element)
        else:  # parts python-pptx keeps as bytes, e.g. the theme
            root = etree.fromstring(part.blob)
            k = _swap_fonts(root)
            if k:
                part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                n += k
    return n


CALIBRI = "/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf"  # Calibri's metrics


def _title_size(shape):
    """Font size (pt) the title is drawn with: run > paragraph > shape > layout > master."""
    el = shape._element
    for path in (".//a:r/a:rPr/@sz", ".//a:pPr/a:defRPr/@sz", "./p:txBody/a:lstStyle/a:lvl1pPr/a:defRPr/@sz"):
        v = xp(el, path)
        if v:
            return int(v[0]) / 100
    lay = shape.part.slide_layout.placeholders
    for ph in lay:
        if ph.placeholder_format.type == shape.placeholder_format.type:
            v = xp(ph._element, ".//a:lstStyle/a:lvl1pPr/a:defRPr/@sz")
            if v:
                return int(v[0]) / 100
    return 87.0  # master titleStyle


def _lines(words, font, size, width_in):
    """Greedy word wrap; returns the number of lines, or None if a single word is too wide."""
    pt = lambda t: font.getlength(t) / 100 * size / 72  # noqa: E731  (inches)
    lines, cur = 1, ""
    for w in words:
        if pt(w) > width_in:
            return None
        trial = (cur + " " + w).strip()
        if pt(trial) <= width_in:
            cur = trial
        else:
            lines, cur = lines + 1, w
    return lines


def fit_titles(prs):
    """Shrink titles that no longer fit with Calibri. Others are untouched."""
    from PIL import ImageFont
    font = ImageFont.truetype(CALIBRI, 100)
    changed = []
    for i, slide in enumerate(prs.slides, 1):
        for sh in slide.placeholders:
            if sh.placeholder_format.type not in (1, 3) or not sh.text_frame.text.strip():  # title, ctrTitle
                continue
            text = sh.text_frame.text.upper().replace("\v", " ").replace("\n", " ")
            words = text.split()
            width, height = sh.width / E - 0.25, sh.height / E  # minus default insets
            size = size0 = _title_size(sh)
            one_line = height < 2.0  # content-slide titles: a single line
            while size > 20:
                n = _lines(words, font, size, width)
                if n is not None and (n == 1 if one_line else n * size * 0.8 * 1.2 / 72 <= height + 0.2):
                    break
                size *= 0.97
            if size < size0 - 0.01:
                for r in xp(sh._element, ".//a:r"):
                    rpr = r.find(qn("a:rPr"))
                    if rpr is None:
                        rpr = etree.Element(qn("a:rPr"))
                        r.insert(0, rpr)
                    rpr.set("sz", str(int(size * 100)))
                changed.append(f"{i}: {size0:.0f}->{size:.0f} pt '{sh.text_frame.text[:40]}'")
    return changed


def check_bounds(prs, slides):
    for i, s in enumerate(prs.slides, 1):
        if s.slide_id not in {x.slide_id for x in slides}:
            continue
        for sh in s.shapes:
            r, b = (sh.left + sh.width) / E, (sh.top + sh.height) / E
            if sh.left < -0.05 * E or sh.top < -0.05 * E or r > W + 0.05 or b > H + 0.05:
                print(f"WARNING slide {i}: '{sh.name}' outside the slide (right {r:.2f} in, bottom {b:.2f} in)")



# ----------------------------------------------------------------------------- slide cloning helpers
def clone_el(src, dst, el):
    """Deep copy of a shape element of slide src for slide dst, with its relationships (images, links)."""
    new = copy.deepcopy(el)
    r_ns = "{%s}" % NS["r"]
    for node in new.iter():
        if not isinstance(node.tag, str):
            continue
        for k, v in list(node.attrib.items()):
            if k.startswith(r_ns) and v in src.part.rels:
                rel = src.part.rels[v]
                node.set(k, dst.part.relate_to(rel.target_ref, rel.reltype, is_external=True) if rel.is_external
                         else dst.part.relate_to(rel.target_part, rel.reltype))
    return new


def has_video(el):
    return bool(el.xpath(".//*[local-name()='videoFile']"))


def duplicate(prs, src):
    """A copy of slide src (same layout, all shapes except videos; no timing)."""
    s = prs.slides.add_slide(src.slide_layout)
    for ph in list(s.placeholders):
        drop(ph._element)
    for el in src.shapes._spTree:
        if el.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")) or has_video(el):
            continue
        s.shapes._spTree.append(clone_el(src, s, el))
    return s


def shape_at(slide, x, y, tol=0.06):
    """The top-level shape whose top-left corner is at (x, y) inches."""
    hits = [sh for sh in slide.shapes if sh.left is not None and abs(sh.left / E - x) < tol
            and abs(sh.top / E - y) < tol]
    assert len(hits) == 1, f"slide '{title(slide)}': {len(hits)} shapes at ({x}, {y})"
    return hits[0]


def send_back(sh):
    """Move a shape behind everything else (the clips of the cloned slides overlap the question boxes)."""
    tree = sh._element.getparent()
    tree.remove(sh._element)
    tree.insert(2, sh._element)


def place(shape, x=None, y=None, scale=1.0):
    if x is not None:
        shape.left = Emu(int(x * E))
    if y is not None:
        shape.top = Emu(int(y * E))
    if scale != 1.0:
        shape.width, shape.height = Emu(int(shape.width * scale)), Emu(int(shape.height * scale))


def copy_shape(src, dst, shape, x, y):
    """Copy one top-level shape of slide src onto slide dst at (x, y) inches, with fresh shape ids."""
    new = clone_el(src, dst, shape._element)
    i = new_id(dst)
    for k, c in enumerate(xp(new, ".//p:cNvPr")):
        c.set("id", str(i + k))
    dst.shapes._spTree.append(new)
    sh = [s for s in dst.shapes if s._element is new][0]
    place(sh, x, y)
    return sh


def retext(slide, old, new, exact=False):
    """Replace the whole text of the one text body (also inside groups) that contains (or is) `old`."""
    bodies = [b for b in xp(slide._element, ".//p:txBody")
              if (old == "".join(xp(b, ".//a:t/text()")).strip() if exact else old in "".join(xp(b, ".//a:t/text()")))]
    assert len(bodies) == 1, f"slide '{title(slide)}': {len(bodies)} text bodies contain {old!r}"
    ps = xp(bodies[0], "./a:p")
    ts = xp(ps[0], ".//a:t")
    ts[0].text = new
    for t in ts[1:]:
        t.text = ""
    for q in ps[1:]:
        bodies[0].remove(q)


def set_title(slide, text):
    ph = [sh for sh in slide.placeholders if sh.placeholder_format.type == 1][0]
    ts = xp(ph._element, ".//a:t")
    ts[0].text = text
    for t in ts[1:]:
        t.text = ""


def alt_exact(slide, text):
    hits = [a for a in alts(slide) if eq_text(a) == text]
    assert len(hits) == 1, f"slide '{title(slide)}': {len(hits)} equations are {text!r}"
    return hits[0]


def eq_box(alt):
    off = xp(alt, "./mc:Choice//p:spPr/a:xfrm/a:off")[0]
    ext = xp(alt, "./mc:Choice//p:spPr/a:xfrm/a:ext")[0]
    return (int(off.get("x")) / E, int(off.get("y")) / E, int(ext.get("cx")) / E, int(ext.get("cy")) / E)


def code_box(slide, x, y, w, h, lines, size=20):
    """Courier New code, one paragraph per line, grey; '#' comments in the accent blue."""
    tb = slide.shapes.add_textbox(Emu(int(x * E)), Emu(int(y * E)), Emu(int(w * E)), Emu(int(h * E)))
    tf = tb.text_frame
    tf.word_wrap = False
    for k, line in enumerate(lines):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.space_before, p.space_after, p.line_spacing = Emu(0), Emu(0), 1.0
        code, _, comment = line.partition("#")
        for text, colour in ((code, GREY), ("#" + comment if comment else "", BLUE)):
            if not text:
                continue
            r = p.add_run()
            r.text = text
            r.font.size = Emu(int(size * 12700))
            r.font.name = "Courier New"
            r.font.color.rgb = __import__("pptx").dml.color.RGBColor.from_string(colour)
        if not line:
            p.add_run().text = " "
    return tb


# ----------------------------------------------------------------------------- build
def main():
    prs = Presentation(SRC)
    old = list(prs.slides)  # old[n - 1] is slide n of the original deck
    S = lambda n: old[n - 1]  # noqa: E731
    TEMPLATE["alt"] = copy.deepcopy(alts(S(17))[0])
    replaced = [name for sl in old for name in replace_videos(sl)]
    print(f"videos: {len(replaced)} old videos now play the re-simulated clips")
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

    # --- 4. equations: rebuilt as single, editable OMML boxes (fixed layout), fact fixes
    # uniaxial: one line, the constant underlined in words; |m| = |u| = 1 below it
    s16 = S(16)
    drop_shapes(s16, names=("Oval Oval",), texts=("const.",))
    _, (x, y, w, h) = set_eq(s16, r"w_\mathrm{ua} = -\pK(\vm\cdot\pu)^2 = -\pK\cos^2\theta"
                                  r" = \underbrace{-\pK}_{\text{const.}} + \pK\sin^2\theta",
                             alt=alt_with(s16, "sin"), x=1.0, y=6.2, max_w=15.8)
    set_eq(s16, r"|\vm| = 1,\quad |\pu| = 1", alt=alt_with(s16, "|𝐦|=1"), x=1.0, y=y + h + 0.2)
    set_runs(para_with(s16, "Changing on the sign"),
             "The sign of K changes its character: K > 0 easy axis, K < 0 easy plane.")
    # cubic: w = +K(...): K > 0 gives easy axes along u1, u2, u3 (as OOMMF's CubicAnisotropy)
    s19 = S(19)
    set_eq(s19, r"w_\mathrm{ca} = \pK\,(m_1^2 m_2^2 + m_2^2 m_3^2 + m_3^2 m_1^2)", alt=alt_with(s19, "𝑚22𝑚32"))
    set_eq(s19, r"|\vm| = 1,\quad |\pu_i| = 1,\quad m_i = \vm\cdot\pu_i", alt=alt_with(s19, "𝑚𝑖"))
    # exchange: one aligned block instead of overlapping pieces
    s20 = S(20)
    eqs = sorted(alts(s20), key=lambda a: -eq_box(a)[2])
    main_eq, rest = eqs[0], eqs[1:]
    for a in rest:
        drop(a)
    drop_shapes(s20, names=("Oval Oval",), texts=("just a convention", "vector Laplacian"))
    set_eq(s20, r"\begin{aligned} w_\mathrm{ex} &= \pA\left[(\nabla m_x)^2 + (\nabla m_y)^2 + (\nabla m_z)^2\right]"
                r" \equiv \pA(\nabla\vm)^2 \\ &= -\pA\,\vm\cdot\nabla^2\vm \qquad (|\vm| = 1)\end{aligned}",
           alt=main_eq, x=1.0, y=6.0, max_w=14.0)
    # the other equations: same place and size, rebuilt clean (the 2020 boxes were cut or overlapping)
    def rebuild(sl, prefix, latex, right_of=None, below=None, keep_centre=False):
        hits = [a for a in alts(sl) if eq_text(a).startswith(prefix)]
        assert len(hits) == 1, f"slide '{title(sl)}': {len(hits)} equations start with {prefix!r}"
        x, y, w, h = eq_box(hits[0])
        kw = {}
        if right_of:
            kw = dict(x=right_of[0] + right_of[2] + 0.6, y=right_of[1] + (right_of[3] - h) / 2)
        elif below:
            kw = dict(x=below[0], y=below[1] + below[3] + 0.15)
        elif keep_centre:
            kw = dict(center=x + w / 2)
        return set_eq(sl, latex, alt=hits[0], **kw)[1]

    b = rebuild(S(15), "𝑤z", r"w_\mathrm{z} = -\vM\cdot\vB = -\mu_0 M_\mathrm{s}\,\vm\cdot\pH")
    rebuild(S(15), "𝐁=", r"(\vB = \mu_0\pH,\quad \vM = M_\mathrm{s}\vm)", below=b)
    for n in (17, 18):
        b = rebuild(S(n), "𝑤ua", r"w_\mathrm{ua} = -\pK(\vm\cdot\pu)^2")
        rebuild(S(n), "|𝐦|", r"(|\vm| = 1,\quad |\pu| = 1)", right_of=b)
    rebuild(S(21), "𝑤𝑖𝑗", r"w_{ij}^\mathrm{dmi} = (\pm)\,\pvD\cdot(\vS_i\times\vS_j)")
    b = rebuild(S(22), "𝑤dmi", r"w_\mathrm{dmi} = (\pm)\,\pD\,\vm\cdot(\nabla\times\vm)")
    rebuild(S(22), "𝐃=", r"(\pvD = \pD\,\vr_{ij})", right_of=b)
    rebuild(S(23), "𝑤dmi", r"w_\mathrm{dmi} = (\pm)\,\pD\,(\vm\cdot\nabla m_z - m_z\nabla\cdot\vm)")
    rebuild(S(23), "𝐃=", r"(\pvD = \pD\,(\vr_{ij}\times\hz))")
    rebuild(S(29), "𝑑𝐦𝑑𝑡=𝑓1", r"\frac{d\vm}{dt} = f_1(\vm, \vH_\mathrm{eff}, \ldots) + f_2(\vm, \vH_\mathrm{eff}, \ldots)"
            r" + \cdots = \sum_i f_i(\vm, \vH_\mathrm{eff}, \ldots)")
    b = rebuild(S(30), "𝑑𝐦𝑑𝑡=−", r"\frac{d\vm}{dt} = -\pga\,\vm\times\vH_\mathrm{eff}")
    rebuild(S(30), "(𝛾", r"(\pga = \mu_0\gamma)", right_of=b)
    b = rebuild(S(31), "𝑑𝐦𝑑𝑡=𝛼", r"\frac{d\vm}{dt} = \pal\,\vm\times\frac{d\vm}{dt}")
    rebuild(S(31), "(𝛼", r"(\pal > 0)", right_of=b)
    rebuild(S(32), "𝑑𝐦𝑑𝑡=−𝛾0𝐦", r"\frac{d\vm}{dt} = -\pga\,\vm\times\vH_\mathrm{eff} + \pal\,\vm\times\frac{d\vm}{dt}",
            keep_centre=True)
    rebuild(S(32), "𝑑𝐦𝑑𝑡=−𝛾01", r"\frac{d\vm}{dt} = -\frac{\pga}{1+\pal^2}\,\vm\times\vH_\mathrm{eff}"
            r" - \frac{\pga\pal}{1+\pal^2}\,\vm\times(\vm\times\vH_\mathrm{eff})", keep_centre=True)

    # effective field: from the energy E[m] (a functional), not from the energy density
    s29 = S(29)
    set_runs(para_with(s29, "first variational derivative"),
             "The effective field is the variational derivative of the energy E[m]:")
    a = alt_exact(s29, "𝐇eff=−1𝜇0𝑀s𝛿𝑤(𝐦)𝛿𝐦")
    bx = eq_box(a)
    set_eq(s29, r"\vH_\mathrm{eff} = -\frac{1}{\mu_0 M_\mathrm{s}}\frac{\delta E[\vm]}{\delta\vm}", alt=a,
           center=bx[0] + bx[2] / 2)
    a = alt_exact(s29, "𝑤(𝐦)")
    set_eq(s29, r"E[\vm]", alt=a)
    for sl in (s29, S(33), S(35), S(36), S(37), S(38)):  # the H_eff box of the diagrams
        a = alt_exact(sl, "−1𝜇0𝑀s𝛿𝑤(𝐦)𝛿𝐦")
        bx = eq_box(a)
        set_eq(sl, r"-\frac{1}{\mu_0 M_\mathrm{s}}\frac{\delta E}{\delta\vm}", alt=a, center=bx[0] + bx[2] / 2)
    # the small equations of the opening and diagram slides: same text, one clean box each
    SMALL = {
        "𝐌=𝐌(𝐫,𝑡)": r"\vM = \vM(\vr, t)",
        "𝑀s=|𝐌|=const.": r"M_\mathrm{s} = |\vM| = \text{const.}",
        "𝐦(𝐫,𝑡)=𝐌(𝐫,𝑡)𝑀s": r"\vm(\vr, t) = \frac{\vM(\vr, t)}{M_\mathrm{s}}",
        "|𝐦|=𝑚𝑥2+𝑚𝑦2+𝑚𝑧2=1": r"|\vm| = \sqrt{m_x^2 + m_y^2 + m_z^2} = 1",
        "𝐌=𝑖∈𝑉𝝁𝑖𝑉": r"\vM = \frac{\sum_{i\in V}\vmu_i}{V}",
        "𝐌(𝐫)": r"\vM(\vr)",
        "𝐌(𝐫𝑖,𝑡𝑖)=(𝑀𝑥,𝑀𝑦,𝑀𝑧)": r"\vM(\vr_i, t_i) = (M_x, M_y, M_z)",
        "∑𝑖𝑤𝑖(𝐦)": r"\sum_i w_i(\vm)",
        "∫𝑉𝑤(𝐦)𝑑𝑉": r"\int_V w(\vm)\,dV",
        "𝑤(𝐦)": r"w(\vm)",
        "𝐸": r"E",
        "𝑤(𝐦)=𝑤1(𝐦)+𝑤2(𝐦)+𝑤3(𝐦)+…=∑𝑖𝑤𝑖(𝐦)": r"w(\vm) = w_1(\vm) + w_2(\vm) + w_3(\vm) + \cdots = \sum_i w_i(\vm)",
        "𝐸[𝐦]=∫𝑉𝑤(𝐦)𝑑𝑉": r"E[\vm] = \int_V w(\vm)\,dV",
        "𝑑𝐦𝑑𝑡=𝑓(𝐇eff,𝐦)": r"\frac{d\vm}{dt} = f(\vH_\mathrm{eff}, \vm)",
        "𝐇eff": r"\vH_\mathrm{eff}",
        "𝑑𝐦𝑑𝑡": r"\frac{d\vm}{dt}",
        "𝑑𝐦𝑑𝑡Δ𝑡": r"\frac{d\vm}{dt}\,\Delta t",
        "Δ𝐦": r"\Delta\vm",
        "𝐦": r"\vm",
    }
    n_small = 0
    for n in (9, 10, 12, 13, 14, 29, 36, 38):
        for a in alts(S(n)):
            if eq_text(a) in SMALL:
                bx = eq_box(a)
                set_eq(S(n), SMALL[eq_text(a)], alt=a, center=bx[0] + bx[2] / 2)
                n_small += 1
    print(f"equations: rebuilt {n_small} small equations")
    set_runs(para_with(S(10), "norm is constant"), "The norm of the magnetisation field is constant in space and "
             "time (within one material, at a fixed temperature).")

    # --- 4b. demagnetisation: more intuition on slide 24, plus one equations slide
    s24 = S(24)
    set_runs(para_with(s24, "Computationally expensive"),
             "**Computationally expensive**: every cell interacts with every other cell (FFT: N log N).")
    p = para_with(s24, "More details in the next sessions")
    set_runs(p, "m avoids **magnetic charges** at surfaces: shape anisotropy, flux closure, vortices.")
    new_para_after(p, "Thin films are often approximated by K_eff = K − μ0Ms²/2.")

    layout = S(48).slide_layout
    new = {}

    def slide(header, title_text, items=None, body_box=None, note="", size=None):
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
                if size:
                    for r in xp(ph._element, ".//a:rPr|.//a:endParaRPr|.//a:defRPr"):
                        r.set("sz", str(int(size * 100)))
                    bp = xp(ph._element, ".//a:bodyPr")[0]
                    for c in list(bp):
                        drop(c)
                    etree.SubElement(bp, qn("a:noAutofit"))
            elif idx != 2:
                ph._element.getparent().remove(ph._element)
        if note:
            notes(s, note)
        return s

    P1 = "Part 1 - micromagnetics"
    s = slide(P1, "Demagnetisation: the full machinery", note=(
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

    s = slide(P1, "Demagnetisation: what does it do?", [
        ("b0", "Twelve separate magnetic cubes on a ring."),
        ("b0", "They interact **only** through their stray fields: demagnetisation, no exchange between cubes."),
        ("b0", "**Start**: random."),
        ("b0", "How will they arrange?")],
        (0.83, 4.1, 12.6, 9.5), note="Ask first, then press space to play. Answer: head-to-tail around the ring, "
        "a closed loop of magnetic flux (flux closure): no magnetic charges, almost no stray field. "
        "Simulation: slides/sims/sims.py, entry 08_demag_ring.")
    movie(s, SIMS / "08_demag_ring.mp4", (14.0, 3.9, 12.0, 10.9), SIMS / "08_demag_ring.poster.png")
    new["demag-ring"] = s

    # --- 4c. combining energies: no answers on the slides, no numbering (Marijan may reorder them)
    ASK = "Do they need a compromise?"
    clip = lambda n: (SIMS / f"{n}.mp4", SIMS / f"{n}.poster.png")  # noqa: E731
    s25, s26, s27, s28 = S(25), S(26), S(27), S(28)
    for sl in (s25, s26):  # ticks and crosses next to the question boxes give the answer away
        for sh in list(sl.shapes):
            if sh.shape_type == 6 and sh.width / E < 1.0 and sh.name == "Group":
                drop(sh._element)
    retext(s25, "No compromise is needed.", ASK)
    retext(s26, "compete and reach", ASK)
    retext(s27, "compete and reach", ASK)
    note = ("Ask the audience: what does each term want, what will they agree on? Then press space to "
            "relax from the random start shown. Simulation: slides/sims/sims.py, entry {}.")
    for sl, name in ((s25, "09_exchange-zeeman_chain"), (s26, "10_exchange-dmi-bulk_chain")):
        textbox(sl, 0.83, 7.45, 4.2, 0.8, "**Start**: random", size=30)
        notes(sl, note.format(name))
    set_title(s27, "More complicated case in a 2D sample")
    set_title(s28, "More complicated case in a 2D sample")
    textbox(s28, 0.83, 4.3, 8.0, 4.5, "Exchange + DMI + uniaxial anisotropy + Zeeman, thin film, periodic in "
            "x and y.", size=30)
    textbox(s28, 0.83, 8.0, 8.0, 3.0, "**Start**: random, slightly biased (down in the middle).", size=30)
    notes(s28, note.format("11_2d-sample_exchange-dmi-anisotropy-zeeman") +
          " Top view: up and down spins are marked with dots and crosses. Bottom: the row of spins through the middle.")
    chain_box = (0.0, 9.2, 26.67, 5.8)

    anis = duplicate(prs, s25)
    set_title(anis, "Exchange and uniaxial anisotropy")
    drop(shape_at(anis, 17.48, 2.51)._element)  # Zeeman diagram -> anisotropy diagram of the 2D slide
    copy_shape(s27, anis, shape_at(s27, 17.56, 4.49), 17.5, 2.55)
    retext(anis, "parallel to H", "All magnetic moments along u?")
    movie(anis, *clip("12_exchange-anisotropy_cube-row")[:1], chain_box, clip("12_exchange-anisotropy_cube-row")[1])
    send_back(anis.shapes[-1])
    notes(anis, note.format("12_exchange-anisotropy_cube-row") + " Sample: an 80 nm cube; shown: the row of spins "
          "through its middle. Demagnetisation is switched off.")

    andm = duplicate(prs, anis)
    set_title(andm, "Exchange, anisotropy and demagnetisation")
    textbox(andm, 12.55, 3.7, 4.8, 2.6, "+ demagnetisation: no magnetic charges at the surfaces?", size=30, align="c")
    movie(andm, *clip("13_exchange-anisotropy-demag_cube-row")[:1], chain_box,
          clip("13_exchange-anisotropy-demag_cube-row")[1])
    send_back(andm.shapes[-1])
    notes(andm, note.format("13_exchange-anisotropy-demag_cube-row") + " The same cube and the same random start "
          "as before; only demagnetisation is added.")

    exdm = duplicate(prs, s25)  # exchange and demagnetisation: the disk clip is tall, so it goes right
    set_title(exdm, "Exchange and demagnetisation")
    drop(shape_at(exdm, 17.48, 2.51)._element)
    for sh in list(exdm.shapes):  # the arrows between the boxes no longer point at anything
        if sh.name == "Line Line" and sh.top / E > 8.0:
            drop(sh._element)
    place(shape_at(exdm, 3.1, 3.59), 1.6, 3.6)
    place(shape_at(exdm, 5.1, 7.24), 1.2, 7.5)
    retext(exdm, "parallel to H", "No magnetic charges at the surfaces?")
    place(shape_at(exdm, 17.82, 7.24), 8.4, 7.5)
    place(shape_at(exdm, 11.8, 8.36), 5.4, 9.6)
    for sh in exdm.shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith("Start"):
            place(sh, 0.83, 12.0)
    textbox(exdm, 0.83, 12.8, 14.0, 0.8, "Permalloy disk, 200 nm wide, 20 nm thick", size=30)
    movie(exdm, *clip("14_exchange-demag_disk")[:1], (15.2, 3.75, 11.2, 11.0), clip("14_exchange-demag_disk")[1])
    send_back(exdm.shapes[-1])
    notes(exdm, note.format("14_exchange-demag_disk") + " Top view of the disk and, below, the row of spins "
          "through its middle.")
    new.update(anis=anis, andm=andm, exdm=exdm)

    # --- 4d. more dynamics, the simulator and its drivers (system vs driver)
    s = slide(P1, "More dynamics terms")
    textbox(s, 0.83, 3.9, 25.0, 0.9, "Spin-polarised currents exert torques on **m**. They are simply added to "
            "dm/dt, like precession and damping.", size=34)
    textbox(s, 0.83, 5.2, 25.0, 0.9, "**Zhang-Li**: current flows in the plane, through a texture "
            "(e.g. a domain wall); u = spin-drift velocity", size=32)
    set_eq(s, r"\frac{d\vm}{dt} = -\frac{1+\pal\pbe}{1+\pal^2}\,\vm\times\left[\vm\times(\pu\cdot\nabla)\vm\right]"
              r" - \frac{\pbe-\pal}{1+\pal^2}\,\vm\times(\pu\cdot\nabla)\vm", x=2.0, y=6.25, size=44, max_w=23.5)
    textbox(s, 0.83, 8.4, 25.0, 0.9, "**Slonczewski**: current flows through a fixed polariser layer "
            "(magnetisation m_p) into a thin free layer", size=32)
    set_eq(s, r"\frac{d\vm}{dt} = \pga\beta\,\frac{\epsilon+\pal\epsilon'}{1+\pal^2}\,\vm\times(\vm_\mathrm{p}\times\vm)"
              r" - \pga\beta\,\frac{\epsilon'-\pal\epsilon}{1+\pal^2}\,\vm\times\vm_\mathrm{p}",
           x=2.0, y=9.45, size=44, max_w=23.5)
    set_eq(s, r"\beta = \left|\frac{\hbar}{\mu_0 e}\right|\frac{J}{t\,M_\mathrm{s}},\qquad"
              r" \epsilon = \frac{P\Lambda^2}{(\Lambda^2+1)+(\Lambda^2-1)\,\vm\cdot\vm_\mathrm{p}}",
           x=2.0, y=11.5, size=36, max_w=20.0)
    code_box(s, 0.83, 13.65, 25.0, 0.8, ["system.dynamics = mm.Precession(...) + mm.Damping(...) + "
                                         "mm.ZhangLi(u=..., beta=...)"], size=24)
    notes(s, "Equations as in the Ubermag documentation (mm.ZhangLi, mm.Slonczewski). J: current density, "
             "t: free-layer thickness, P: spin polarisation, Lambda: asymmetry parameter, epsilon': secondary "
             "spin-transfer term. We will use Zhang-Li in the demo to push domain walls.")
    new["stt"] = s

    s36 = S(36)  # the simulator diagram with system and driver marked: the time driver
    replace(s36, "Part 2 - first ubermag simulation", P1)
    set_title(s36, "(Oversimplified) simulator: time driver")
    retext(s36, "driver", "driver: time integration", exact=True)
    shape_at(s36, 11.35, 13.89).width = Emu(int(8 * E))
    notes(s36, "The system (red) is the physics: energy, dynamics, magnetisation. The driver (orange) is the "
               "algorithm. Time driver: integrate the LLG equation step by step.")

    s = slide(P1, "Energy minimisation", [
        ("b0", "Often we only want an **equilibrium** state: a minimum of the energy E[m]. Time and precession "
               "do not matter."),
        ("b0", "Start from an initial **m** and go downhill until the torque vanishes: |**m** × Heff| < tolerance."),
        ("b0", "We find a **local** minimum. Which one depends on where we start.")],
        (0.83, 4.1, 12.6, 10.0), size=36,
        note="The same system, a different driver. Balls: three starting points (open) and the minima they "
             "roll into (filled).")
    picture(s, FIG / "energy-landscape.png", (13.6, 4.2, 12.5, 9.5))
    new["min"] = s

    s = slide(P1, "Conjugate gradient", [
        ("b0", "**Steepest descent**: step along the downhill direction g = −∂E/∂m, on the sphere |m| = 1: "
               "g ∝ −m × (m × Heff). In long, narrow valleys it zig-zags."),
        ("b0", "**Conjugate gradient**: mix in the previous direction, d_k = g_k + β_k d_(k−1)"),
        ("b0", "**Line search**: the step λ that minimises E along d_k, then m ← m + λ d_k, renormalised to |m| = 1"),
        ("b0", "Repeat until |m × Heff| < tolerance.")],
        (0.83, 4.1, 13.0, 10.3), size=36,
        note="Figure: a quadratic valley. Steepest descent (grey) zig-zags; conjugate gradient (blue) needs "
             "two steps in 2D (in general: at most as many steps as dimensions for a quadratic energy).")
    picture(s, FIG / "conjugate-gradient.png", (14.2, 4.0, 11.9, 9.0))
    new["cg"] = s

    s = slide(P1, "The initial state matters", [
        ("b0", "Same sample, same energy (exchange + DMI + anisotropy + Zeeman), same driver: only the start differs.")],
        (0.83, 3.9, 25.0, 1.4), size=36,
        note="Both end states are (local) energy minima. The skyrmion is metastable: the uniform state is "
             "reached from a uniform start and the driver never leaves it. Simulations: entries 18 and 11.")
    cols = [("18_initial-state_uniform_film", "poster", "start: uniform"),
            ("18_initial-state_uniform_film", "end", "end"),
            ("11_2d-sample_exchange-dmi-anisotropy-zeeman", "poster", "start: random, biased"),
            ("11_2d-sample_exchange-dmi-anisotropy-zeeman", "end", "end")]
    for k, (name, which, label) in enumerate(cols):
        x = [0.9, 7.15, 14.0, 20.25][k]
        picture(s, SIMS / f"{name}.{which}.png", (x, 5.6, 5.6, 7.6))
        textbox(s, x - 0.4, 13.3, 6.4, 0.8, label, size=30, align="c")
        if k % 2 == 0:
            textbox(s, x + 5.45, 8.4, 0.9, 1.2, "→", size=60, align="c")
    new["init"] = s

    def driver_slide(name, eq, label, explanation, loop=True):
        d = duplicate(prs, s36)
        set_title(d, f"(Oversimplified) simulator: {name}")
        retext(d, "driver: time integration", label, exact=True)
        a = alt_exact(d, "𝑑𝐦𝑑𝑡\u2009Δ𝑡")
        bx = eq_box(a)
        set_eq(d, eq, alt=a, center=bx[0] + bx[2] / 2, y=bx[1] + 0.25, max_w=2.9)
        if not loop:
            for xy in ((4.94, 12.97), (1.11, 8.93), (5.02, 4.72)):
                drop(shape_at(d, *xy)._element)
            drop(alt_exact(d, "Δ𝐦"))
        textbox(d, 14.6, 11.2, 11.5, 3.4, explanation, size=28)
        return d

    new["minsim"] = driver_slide(
        "energy minimisation", r"\lambda_k\vd_k", "driver: minimisation",
        "No time: the driver steps **m** along d_k (built from **m** × (**m** × Heff)) until |**m** × Heff| < "
        "tolerance. The system is unchanged.")

    s = slide(P1, "Eigenvalue solver", [
        ("b0", "Small oscillations about an equilibrium **m**₀: **m** = **m**₀ + δ**m** exp(iωt)"),
        ("b0", "Linearise the LLG equation: iω δ**m** = A δ**m**, an **eigenvalue problem**"),
        ("b0", "Eigenvalues: resonance **frequencies**. Eigenvectors: **mode shapes**. All modes at once: no time "
               "stepping, no ringdown and Fourier transform."),
        ("b0", "Available, e.g., in finmag.")],
        (0.83, 4.0, 25.0, 5.4), size=36,
        note="Figure: spin waves of a chain of 12 spins (exchange + field): the spectrum and the three lowest "
             "modes. The time-driver alternative: excite, record m(t), Fourier transform.")
    picture(s, FIG / "eigenmodes.png", (2.5, 9.7, 21.7, 5.1))
    new["eig"] = s
    new["eigsim"] = driver_slide(
        "eigenvalue solver", r"A\mathbf{v} = i\omega\mathbf{v}", "driver: eigenvalue solver",
        "No loop: linearise the dynamics about the equilibrium and solve one eigenvalue problem: all "
        "frequencies and mode shapes at once.", loop=False)

    # --- 4e. Part 2, short: the package map, a skeleton, the demo
    P2 = "Part 2 - first ubermag simulation"
    s = slide(P2, "Ubermag organisation", [
        ("b0", "**df** discretisedfield: mesh, fields, plots"),
        ("b0", "**mm** micromagneticmodel: the system (energy, dynamics)"),
        ("b0", "**oc**, **mc** oommfc, mumax3c: calculators with the drivers"),
        ("b0", "**md** micromagneticdata: results of all drives"),
        ("b0", "**mag2exp**: virtual experiments"),
        ("b0", "Swap the driver, keep the system.")],
        (0.83, 4.0, 11.2, 10.5), size=36,
        note="The modularity of Part 1 maps directly onto packages: the system lives in mm, the field in df, "
             "the drivers in the calculator (oc for OOMMF, mc for mumax3).")
    code_box(s, 12.6, 4.1, 13.6, 10.4, [
        "import discretisedfield as df",
        "import micromagneticmodel as mm",
        "import oommfc as oc",
        "",
        "mesh = df.Mesh(p1=(0, 0, 0), p2=(100e-9, 50e-9, 5e-9),",
        "               n=(20, 10, 1))",
        "",
        "system = mm.System(name=\"demo\")",
        "system.energy = mm.Exchange(A=1.3e-11) + mm.Demag()",
        "system.dynamics = (mm.Precession(gamma0=mm.consts.gamma0)",
        "                   + mm.Damping(alpha=0.02))",
        "system.m = df.Field(mesh, nvdim=3, value=(1, 0, 0),",
        "                    norm=8e5)",
        "",
        "oc.TimeDriver().drive(system, t=1e-9, n=100)  # time",
        "oc.MinDriver().drive(system)  # or: energy minimum",
    ], size=24)
    new["org"] = s

    s = slide(P2, "Live demo", [
        ("b0", "**Domain-wall pair → skyrmion**: Y. Zhou and M. Ezawa, Nature Communications 5, 4652 (2014)"),
        ("b0", "**Energy**: exchange + DMI (Cnv) + uniaxial anisotropy"),
        ("b0", "**Dynamics**: LLG + spin-transfer torque (Zhang-Li): a current pushes a domain-wall pair "
               "from a narrow into a wide region"),
        ("b0", "Run it yourself, nothing to install:")], (0.83, 4.1, 25.0, 6.0), note=(
        "Switch to the notebook. Build up the energy term by term, relax, then drive with a current and "
        "watch the domain-wall pair turn into a skyrmion. Binder takes 1-2 minutes to start."))
    qr(s, BINDER, (W - 3.2) / 2, 10.25, 3.2)
    textbox(s, (W - 6.6) / 2, 13.5, 6.6, 0.8, "**Binder**", size=34, align="c", url=BINDER)
    new["demo"] = s

    # every equation box: no wrapping, so no app re-flows it
    for sl in prs.slides:
        for a in alts(sl):
            for bp in xp(a, "./mc:Choice//a:bodyPr"):
                bp.set("wrap", "none")

    # --- order: delete obsolete slides, insert the new ones
    order = [S(1)] + [S(n) for n in range(7, 25)] + [new["demag-ring"], new["demag"]]
    order += [s25, new["anis"], new["andm"], s26, new["exdm"], s27, s28]
    order += [S(n) for n in range(29, 33)]
    order += [new["stt"], s36, new["min"], new["cg"], new["init"], new["minsim"], new["eig"], new["eigsim"]]
    order += [S(34), S(38), new["org"], new["demo"]]
    order += [S(47), S(48), S(49), S(52)]
    lst = prs.slides._sldIdLst
    wanted = [s.slide_id for s in order]  # look ids up before the list is changed
    els = {int(el.get("id")): el for el in lst}
    for el in list(lst):
        lst.remove(el)
        if int(el.get("id")) not in wanted:
            prs.part.drop_rel(el.get(qn("r:id")))
    for i in wanted:
        lst.append(els[i])

    print("removed static leftovers inside the video frames:")
    for x in LEFTOVERS:
        print("  ", x)
    print(f"fonts: replaced {universal_fonts(prs)} font references with Calibri / Courier New")
    for c in fit_titles(prs):
        print("  title resized, slide", c)
    check_bounds(prs, list(new.values()))
    prs.save(OUT)
    print(f"wrote {OUT} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
