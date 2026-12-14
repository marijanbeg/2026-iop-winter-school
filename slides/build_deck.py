"""Build the lecture deck: slides/micromagnetics-iop2026.pptx

Single source of truth for the slides. Requires the assets produced by
slides/prepare_assets.py and notebooks/textures.ipynb (see README).

    python slides/build_deck.py
"""

import hashlib
import pathlib
import re

import matplotlib
import qrcode
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

HERE = pathlib.Path(__file__).resolve().parent
A = HERE / "assets"
IMG, VID, SIM, EQ = A / "img", A / "video", A / "sims", A / "eq"
OUT = HERE / "micromagnetics-iop2026.pptx"

REPO = "marijanbeg/2026-iop-winter-school"
NB = "notebooks/micromagnetics-demo.ipynb"
BINDER = f"https://mybinder.org/v2/gh/{REPO}/HEAD?urlpath=lab/tree/{NB}"
COLAB = f"https://colab.research.google.com/github/{REPO}/blob/main/{NB}"

# ---------------------------------------------------------------- style
FONT = "Avenir Next"
FONT_BOLD = "Avenir Next Demi Bold"
MONO = "Menlo"
INK = RGBColor(0x1F, 0x2A, 0x37)
MUTED = RGBColor(0x6B, 0x77, 0x85)
FAINT = RGBColor(0xD5, 0xDC, 0xE3)
BLUE = RGBColor(0x1E, 0x88, 0xD0)
RED = RGBColor(0xC1, 0x27, 0x2D)
ORANGE = RGBColor(0xE8, 0x7A, 0x1E)
CHIP = RGBColor(0xEE, 0xF4, 0xFA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

W, H = 13.333, 7.5
L = 0.65  # left margin
FOOTER = "M. Beg · Micromagnetic modelling and simulation · IOP Magnetism Winter School 2026"

plt.rcParams.update({
    "text.usetex": True,
    "text.latex.preamble": (
        r"\usepackage{amsmath}\usepackage{amssymb}\usepackage{lmodern}\usepackage{bm}\usepackage{xcolor}"
        r"\definecolor{mb}{HTML}{1E88D0}\definecolor{pr}{HTML}{C1272D}"
        r"\definecolor{mu}{HTML}{6B7785}"
        r"\newcommand{\m}{{\color{mb}\mathbf{m}}}"
        r"\newcommand{\p}[1]{{\color{pr}#1}}"
        r"\newcommand{\Heff}{\mathbf{H}_\text{eff}}"
        r"\newcommand{\Ms}{M_\text{s}}"
    ),
})


# ---------------------------------------------------------------- helpers
def inch(v):
    return Inches(v)


def eq_png(latex, size):
    """Render LaTeX (math mode content) to a transparent PNG; returns (path, w_in, h_in)."""
    EQ.mkdir(parents=True, exist_ok=True)
    key = hashlib.sha1(f"{latex}|{size}".encode()).hexdigest()[:16]
    path = EQ / f"{key}.png"
    dpi = 600
    if not path.exists():
        fig = plt.figure(figsize=(0.01, 0.01))
        fig.text(0, 0, f"$\\displaystyle {latex}$", fontsize=size, color="#1F2A37")
        fig.savefig(path, dpi=dpi, bbox_inches="tight", pad_inches=0.03, transparent=True)
        plt.close(fig)
    from PIL import Image
    w, h = Image.open(path).size
    return path, w / dpi, h / dpi


class Deck:
    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = inch(W), inch(H)
        self.layout = self.prs.slide_layouts[6]  # blank
        self.n = 0

    def save(self):
        self.prs.save(OUT)
        print(f"wrote {OUT} ({self.n} slides)")


class Slide:
    def __init__(self, deck, section=None, title=None, notes=None, footer=True):
        deck.n += 1
        self.deck = deck
        self.s = deck.prs.slides.add_slide(deck.layout)
        self.videos = []  # (shape, duration_ms)
        if section:
            self.text(L, 0.38, 9, 0.3, section.upper(), size=11, color=MUTED, spacing=150)
        if title:
            self.text(L, 0.62, W - 2 * L, 0.8, title, size=30, bold=True, color=INK)
        if footer:
            self.text(L, H - 0.42, 9, 0.25, FOOTER, size=9, color=MUTED)
            self.text(W - L - 1, H - 0.42, 1, 0.25, str(deck.n), size=9, color=MUTED, align="r")
        if notes:
            self.s.notes_slide.notes_text_frame.text = notes

    # ---- text with light markup: **accent**, __red__, `code`
    def _runs(self, para, text, size, color, bold, font=FONT):
        for part in re.split(r"(\*\*.+?\*\*|__.+?__|`.+?`)", text):
            if not part:
                continue
            r = para.add_run()
            f = r.font
            f.size = Pt(size)
            f.name = font
            f.color.rgb = color
            f.bold = bold
            if part.startswith("**"):
                r.text = part[2:-2]
                f.color.rgb = BLUE
                f.name = FONT_BOLD
            elif part.startswith("__"):
                r.text = part[2:-2]
                f.color.rgb = RED
            elif part.startswith("`"):
                r.text = part[1:-1]
                f.name = MONO
                f.size = Pt(size * 0.85)
            else:
                r.text = part
            if bold:
                f.name = FONT_BOLD
                f.bold = False

    def text(self, x, y, w, h, text, size=20, color=INK, bold=False, align="l",
             anchor="t", spacing=None, font=FONT, line=None):
        tb = self.s.shapes.add_textbox(inch(x), inch(y), inch(w), inch(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
        for i, ln in enumerate(text.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
            if line:
                p.line_spacing = line
            self._runs(p, ln, size, color, bold, font)
            if spacing:
                for r in p.runs:
                    r.font._rPr.set("spc", str(spacing))
        return tb

    def bullets(self, x, y, w, h, items, size=20, gap=10, color=INK):
        """items: str or (level, str). Level-1 items are smaller and muted-bulleted."""
        tb = self.s.shapes.add_textbox(inch(x), inch(y), inch(w), inch(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        for i, it in enumerate(items):
            lvl, txt = it if isinstance(it, tuple) else (0, it)
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            sz = size if lvl == 0 else size - 3
            self._runs(p, txt, sz, color if lvl == 0 else MUTED, False)
            p.space_before = Pt(gap if (i and lvl == 0) else 3)
            pPr = p._p.get_or_add_pPr()
            indent = 0.28 + 0.3 * lvl
            pPr.set("marL", str(int(Inches(indent))))
            pPr.set("indent", str(int(-Inches(0.28))))
            bu = etree.SubElement(pPr, qn("a:buClr"))
            etree.SubElement(bu, qn("a:srgbClr")).set("val", "1E88D0" if lvl == 0 else "9AA5B1")
            etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Arial")
            etree.SubElement(pPr, qn("a:buChar")).set("char", "•" if lvl == 0 else "–")
        return tb

    def eq(self, latex, x, y, size=26, align="l", valign="t"):
        path, w, h = eq_png(latex, size)
        if align == "c":
            x -= w / 2
        elif align == "r":
            x -= w
        if valign == "m":
            y -= h / 2
        self.s.shapes.add_picture(str(path), inch(x), inch(y), inch(w), inch(h))
        return w, h

    def image(self, path, x, y, w=None, h=None):
        from PIL import Image
        iw, ih = Image.open(path).size
        if w and h:  # fit inside the box, centred
            s = min(w / iw, h / ih)
            pw, ph = iw * s, ih * s
            x, y, w, h = x + (w - pw) / 2, y + (h - ph) / 2, pw, ph
        elif w:
            h = w * ih / iw
        else:
            w = h * iw / ih
        self.s.shapes.add_picture(str(path), inch(x), inch(y), inch(w), inch(h))
        return x, y, w, h

    def video(self, path, x, y, w=None, h=None, duration=None, end_poster=False):
        poster = path.with_suffix(".end.png" if end_poster else ".poster.png")
        from PIL import Image
        iw, ih = Image.open(poster).size
        if w and h:
            s = min(w / iw, h / ih)
            pw, ph = iw * s, ih * s
            x, y, w, h = x + (w - pw) / 2, y + (h - ph) / 2, pw, ph
        elif w:
            h = w * ih / iw
        else:
            w = h * iw / ih
        shp = self.s.shapes.add_movie(str(path), inch(x), inch(y), inch(w), inch(h),
                                      poster_frame_image=str(poster), mime_type="video/mp4")
        if duration is None:
            duration = _duration_ms(path)
        self.videos.append((shp, duration))
        return x, y, w, h

    def rect(self, x, y, w, h, fill=None, line=None, lw=1.25, rounded=False, dash=False, radius=0.08):
        shp = self.s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
                                      inch(x), inch(y), inch(w), inch(h))
        if rounded:
            shp.adjustments[0] = radius
        if fill is None:
            shp.fill.background()
        else:
            shp.fill.solid()
            shp.fill.fore_color.rgb = fill
        if line is None:
            shp.line.fill.background()
        else:
            shp.line.color.rgb = line
            shp.line.width = Pt(lw)
            if dash:
                shp.line.dash_style = 4  # dash
        shp.shadow.inherit = False
        shp.text_frame.text = ""
        return shp

    def arrow(self, x1, y1, x2, y2, color=MUTED, lw=1.75, head=True):
        c = self.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, inch(x1), inch(y1), inch(x2), inch(y2))
        c.line.color.rgb = color
        c.line.width = Pt(lw)
        if head:
            ln = c.line._get_or_add_ln()
            etree.SubElement(ln, qn("a:tailEnd")).attrib.update({"type": "triangle", "w": "med", "len": "med"})
        return c

    def chip(self, code, x, y, size=13, label="Ubermag"):
        """Small code chip: `label` tag + monospace code."""
        cw = 0.61 * size / 72 * len(code) + 0.35
        lw = 0.105 * size / 13 * len(label) + 0.3
        self.rect(x, y, lw + cw, 0.42 * size / 13, fill=CHIP, rounded=True, radius=0.3)
        self.text(x + 0.14, y, lw, 0.42 * size / 13, label, size=size - 3, color=BLUE,
                  bold=True, anchor="m")
        self.text(x + lw, y, cw, 0.42 * size / 13, code, size=size, color=INK, font=MONO, anchor="m")
        return lw + cw

    def pill(self, label, x, y, color=BLUE, size=16):
        w = 0.125 * size / 16 * len(label) + 0.5
        shp = self.rect(x, y, w, 0.48 * size / 16, fill=WHITE, line=color, lw=1.75, rounded=True, radius=0.5)
        self.text(x, y, w, 0.48 * size / 16, label, size=size, color=color, align="c", anchor="m", bold=True)
        return w

    def code(self, x, y, w, h, src, size=14):
        self.rect(x, y, w, h, fill=CHIP, rounded=True, radius=0.03)
        tb = self.text(x + 0.25, y + 0.2, w - 0.5, h - 0.4, "", size=size, font=MONO)
        tf = tb.text_frame
        lines = src.strip("\n").split("\n")
        for i, ln in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            r = p.add_run()
            r.text = ln if ln else " "
            r.font.name, r.font.size = MONO, Pt(size)
            r.font.color.rgb = MUTED if ln.lstrip().startswith("#") else INK

    def qr(self, url, x, y, size):
        img = qrcode.make(url, border=1)
        A.joinpath("qr").mkdir(exist_ok=True)
        p = A / "qr" / (hashlib.sha1(url.encode()).hexdigest()[:10] + ".png")
        img.save(p)
        self.s.shapes.add_picture(str(p), inch(x), inch(y), inch(size), inch(size))

    def finish(self):
        for shp in self.s.shapes:  # warn about anything that leaves the slide
            r, btm = (shp.left + shp.width) / 914400, (shp.top + shp.height) / 914400
            if shp.left < 0 or shp.top < 0 or r > W + 0.01 or btm > H + 0.01:
                print(f"WARNING slide {self.deck.n}: '{shp.name}' outside the slide "
                      f"(right {r:.2f} in, bottom {btm:.2f} in)")
        if self.videos:
            _autoplay(self.s, self.videos)


def _duration_ms(path):
    import subprocess

    import imageio_ffmpeg
    out = subprocess.run([imageio_ffmpeg.get_ffmpeg_exe(), "-i", str(path)],
                         capture_output=True, text=True).stderr
    hh, mm, ss = re.search(r"Duration: (\d+):(\d+):([\d.]+)", out).groups()
    return int((int(hh) * 3600 + int(mm) * 60 + float(ss)) * 1000)


def _autoplay(slide, videos):
    """Replace python-pptx's click-to-play timing with 'start automatically' for all videos."""
    sld = slide._element
    for t in sld.findall(qn("p:timing")):
        sld.remove(t)
    ids = iter(range(1, 1000))
    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    nid = lambda: str(next(ids))  # noqa: E731
    root_id, seq_id, par_id, inner_id = nid(), nid(), nid(), nid()
    effects = []
    for k, (shp, dur) in enumerate(videos):
        effects.append(f"""
<p:par><p:cTn id="{nid()}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold"
  nodeType="{'afterEffect' if k == 0 else 'withEffect'}"><p:stCondLst><p:cond delay="0"/></p:stCondLst>
<p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}" fill="hold"/>
<p:tgtEl><p:spTgt spid="{shp.shape_id}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>""")
    media = "".join(f"""
<p:video><p:cMediaNode vol="80000"><p:cTn id="{nid()}" fill="hold" display="0"><p:stCondLst>
<p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{shp.shape_id}"/></p:tgtEl>
</p:cMediaNode></p:video>""" for shp, _ in videos)
    xml = f"""<p:timing xmlns:p="{P}"><p:tnLst><p:par><p:cTn id="{root_id}" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
<p:seq concurrent="1" nextAc="seek"><p:cTn id="{seq_id}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
<p:par><p:cTn id="{par_id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="{seq_id}"/></p:cond></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="{inner_id}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
{''.join(effects)}
</p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
{media}
</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"""
    timing = etree.fromstring(xml)
    ext = sld.find(qn("p:extLst"))
    if ext is not None:
        ext.addprevious(timing)
    else:
        sld.append(timing)


# ---------------------------------------------------------------- diagrams
def box(sl, x, y, w, h, latex, size=22, fill=None, line=MUTED, lw=1.25):
    sl.rect(x, y, w, h, fill=fill, line=line, lw=lw)
    sl.eq(latex, x + w / 2, y + h / 2, size=size, align="c", valign="m")


def energy_pipeline(sl, y, x0=1.3):
    """m -> [sum_i w_i] -> w(m) -> [int_V w dV] -> E"""
    sl.text(x0 - 0.2, y + 0.18, 1.5, 0.4, "vector field", size=13, color=MUTED, align="c")
    sl.eq(r"\m(\mathbf{r})", x0 + 0.55, y + 0.85, size=22, align="c", valign="m")
    sl.arrow(x0 + 1.15, y + 0.85, x0 + 1.75, y + 0.85)
    box(sl, x0 + 1.8, y + 0.3, 2.4, 1.1, r"\sum_i w_i(\m)")
    sl.arrow(x0 + 4.2, y + 0.85, x0 + 5.2, y + 0.85)
    sl.text(x0 + 3.95, y + 0.18, 1.5, 0.4, "scalar field", size=13, color=MUTED, align="c")
    sl.eq(r"w(\m)", x0 + 4.7, y + 1.18, size=18, align="c", valign="m")
    box(sl, x0 + 5.25, y + 0.3, 2.5, 1.1, r"\int_V w(\m)\,\mathrm{d}V")
    sl.arrow(x0 + 7.75, y + 0.85, x0 + 8.6, y + 0.85)
    sl.text(x0 + 7.6, y + 0.18, 1.5, 0.4, "number", size=13, color=MUTED, align="c")
    sl.eq(r"E", x0 + 8.9, y + 0.85, size=24, align="c", valign="m")


def simulator(sl, stage):
    """The (oversimplified) micromagnetic simulator. stage 0: loop, 1: system/driver, 2: packages."""
    hl = CHIP if stage >= 2 else None
    # boxes
    box(sl, 2.7, 1.75, 1.1, 0.8, r"\m", size=26, fill=hl)
    box(sl, 4.3, 1.55, 2.2, 1.2, r"\sum_i w_i(\m)", fill=hl)
    box(sl, 7.4, 1.55, 2.2, 1.2, r"\int_V w\,\mathrm{d}V")
    box(sl, 5.55, 3.45, 2.8, 1.35, r"-\frac{1}{\mu_0\Ms}\frac{\delta w}{\delta\m}")
    box(sl, 1.8, 3.45, 2.9, 1.35, r"\frac{\mathrm{d}\m}{\mathrm{d}t} = f(\m, \Heff)", size=21, fill=hl)
    box(sl, 2.15, 5.6, 2.2, 1.0, r"\Delta\m = \frac{\mathrm{d}\m}{\mathrm{d}t}\,\Delta t", size=20, fill=hl)
    # arrows
    sl.arrow(3.8, 2.15, 4.3, 2.15)
    sl.arrow(6.5, 2.15, 7.4, 2.15)
    sl.eq(r"w(\m)", 6.95, 1.95, size=16, align="c", valign="m")
    sl.arrow(6.95, 2.15, 6.95, 3.45)
    sl.arrow(9.6, 2.15, 10.2, 2.15)
    sl.eq("E", 10.45, 2.15, size=22, align="c", valign="m")
    sl.arrow(5.55, 4.12, 4.7, 4.12)
    sl.eq(r"\Heff", 5.12, 3.85, size=16, align="c", valign="m")
    sl.arrow(3.25, 2.55, 3.25, 3.45)
    sl.arrow(3.25, 4.8, 3.25, 5.6)
    sl.eq(r"\tfrac{\mathrm{d}\m}{\mathrm{d}t}", 3.38, 5.2, size=15, valign="m")
    # loop back
    sl.arrow(2.15, 6.1, 1.15, 6.1, head=False)
    sl.arrow(1.15, 6.1, 1.15, 2.15, head=False)
    sl.arrow(1.15, 2.15, 2.7, 2.15)
    sl.eq(r"\m \leftarrow \m + \Delta\m", 0.45, 6.2, size=15)
    if stage >= 1:
        sl.rect(1.6, 1.3, 8.25, 3.65, line=RED, lw=2.25, rounded=True, radius=0.04)
        sl.text(8.3, 4.55, 1.45, 0.35, "system", size=16, color=RED, align="r", bold=True)
        sl.rect(1.95, 5.45, 2.6, 1.3, line=ORANGE, lw=2.25, rounded=True, radius=0.08)
        sl.text(4.65, 6.35, 1.2, 0.35, "driver", size=16, color=ORANGE, bold=True)
    if stage >= 2:
        lab = dict(size=13, color=BLUE, bold=True)
        sl.text(2.7, 1.4, 1.6, 0.3, "df.Field", **lab)
        sl.text(4.3, 2.8, 2.2, 0.3, "mm.System.energy", **lab)
        sl.text(3.4, 3.12, 2.2, 0.3, "mm.System.dynamics", **lab)
        sl.text(4.65, 5.6, 1.8, 0.6, "oc.MinDriver\noc.TimeDriver", **lab)


# ---------------------------------------------------------------- slides
def build():
    d = Deck()

    # 1 ---------------------------------------------------------- title
    s = Slide(d, footer=False, notes=(
        "Welcome. 45 minutes: ~35 min of slides, then a live notebook. "
        "Ask people to open the Binder link on the next slide now."))
    s.image(IMG / "cones.jpeg", 6.6, 0.7, w=W - 6.6 - 0.25, h=6.2)
    s.text(L, 1.7, 7.2, 0.4, "IOP MAGNETISM WINTER SCHOOL 2026", size=13, color=BLUE, bold=True, spacing=150)
    s.text(L, 2.15, 7.3, 1.6, "Micromagnetic modelling\nand simulation", size=38, bold=True, line=0.95)
    s.text(L, 3.85, 5.8, 0.9, "From spins to skyrmions, and your first Ubermag simulation",
           size=20, color=MUTED)
    s.rect(L, 5.2, 0.6, 0.04, fill=BLUE)
    s.text(L, 5.4, 6, 0.4, "Marijan Beg", size=18, bold=True)
    s.text(L, 5.78, 6, 0.4, "Imperial College London", size=16, color=MUTED)
    s.text(L, 6.15, 6, 0.4, "18 December 2026", size=16, color=MUTED)
    s.finish()

    # 2 ---------------------------------------------------------- jump over the barrier
    s = Slide(d, "Introduction", "Jump over the barrier", notes=(
        "Modelling = translating the physics into something a computer understands; "
        "simulation = running it. Computational magnetism is now the third pillar next to theory and "
        "experiment: simulations accompany measurements and often turn an observation into an explanation. "
        "This deserves a whole module; today we only cover the basics so that you can run, judge, and learn "
        "on your own. Ask everyone to scan the QR code now, since Binder takes a minute or two to start."))
    s.bullets(L, 1.65, 7.6, 3.2, [
        "**Modelling**: translating the physics into something a computer understands",
        "**Simulation**: running that model",
        "Computational magnetism: the **third pillar** next to theory and experiment",
        (1, "simulations routinely accompany measurements, and often turn an observation into an explanation"),
        "Today: the **basics**, so you can run, judge, and learn micromagnetics on your own",
    ], size=20)
    steps = ["1 · Model", "2 · Energy", "3 · Dynamics", "4 · Ubermag + demo"]
    for i, st in enumerate(steps):
        s.rect(L + i * 1.95, 5.25, 1.8, 0.95, fill=CHIP, rounded=True, radius=0.12)
        s.text(L + i * 1.95 + 0.15, 5.25, 1.55, 0.95, st, size=14, color=INK, anchor="m", bold=True)
    s.rect(9.1, 1.6, 3.6, 4.65, fill=WHITE, line=FAINT, rounded=True, radius=0.05)
    s.text(9.1, 1.8, 3.6, 0.4, "Launch the notebook now", size=16, bold=True, align="c")
    s.qr(BINDER, 9.75, 2.3, 2.3)
    s.text(9.25, 4.7, 3.3, 0.6, "Binder: nothing to install.\nIt takes 1–2 minutes to start.",
           size=13, color=MUTED, align="c")
    s.text(9.25, 5.45, 3.3, 0.6, f"github.com/{REPO}", size=11, color=BLUE, align="c")
    s.finish()

    # 3 ---------------------------------------------------------- magnetisation field
    sec = "1 · Micromagnetic model"
    s = Slide(d, sec, "From atomic spins to a continuous field", notes=(
        "We replace the individual atomic moments by a continuous magnetisation field M(r, t). "
        "Two assumptions: M varies slowly in space and time compared with the lattice constant, and "
        "its magnitude is constant (Ms), which is valid well below the Curie temperature. "
        "We usually work with the unit vector field m. Note |m| = 1 is a constraint."))
    s.bullets(L, 1.65, 7.0, 3.4, [
        "Continuum approximation: magnetisation is a **continuous vector field**",
        "Assumptions",
        (1, "**M** changes slowly in space (compared with the lattice constant) and in time"),
        (1, "its norm is constant: the saturation magnetisation __M__s (well below the Curie temperature)"),
        "We work with the normalised field **m**",
    ], size=20)
    s.eq(r"\mathbf{M}(\mathbf{r}, t) = \Ms\,\m(\mathbf{r}, t)", L + 0.4, 5.05, size=28)
    s.eq(r"|\m| = \sqrt{m_x^2 + m_y^2 + m_z^2} = 1", L + 0.4, 5.85, size=24)
    s.image(IMG / "field-cube.png", 8.3, 1.55, h=4.9)
    s.finish()

    # 4 ---------------------------------------------------------- discretisation
    s = Slide(d, sec, "Discretisation: from a field to numbers", notes=(
        "To solve numerically we divide the sample into cells. Finite differences: cuboid cells, "
        "one vector per cell (OOMMF, mumax3, so Ubermag). Finite elements: tetrahedra, better for curved geometries. "
        "Cells must be large enough to ignore the crystal lattice (continuum), and small enough to resolve the "
        "textures. The rule of thumb is the exchange length, about 5.7 nm in permalloy. "
        "Always test: halve the cell size, and check that the result does not change."))
    s.image(IMG / "fd-discretisation.png", L, 1.45, w=7.4)
    s.eq(r"\mathbf{M} = \frac{\sum_{i\in V}\boldsymbol{\mu}_i}{V}", 8.45, 1.75, size=26)
    s.text(8.45, 2.95, 4.3, 0.8, "one vector per **discretisation cell** of volume V", size=16, color=MUTED)
    s.bullets(L, 4.25, 7.3, 2.2, [
        "**Finite differences**: cuboid cells (OOMMF, mumax3, so Ubermag)",
        "**Finite elements**: tetrahedra, for curved geometries",
        "Cells: large enough for the continuum, small enough to resolve textures",
    ], size=18, gap=8)
    s.rect(8.3, 4.15, 4.4, 2.3, fill=CHIP, rounded=True, radius=0.06)
    s.text(8.55, 4.3, 4, 0.4, "Rule of thumb", size=15, color=BLUE, bold=True)
    s.eq(r"\Delta x \lesssim l_\text{ex} = \sqrt{\frac{2\p{A}}{\mu_0 \Ms^2}}", 8.55, 4.7, size=22)
    s.text(8.55, 5.85, 4, 0.5, "≈ 5.7 nm in permalloy. Test: halve the cell size.", size=13, color=MUTED)
    s.chip("df.Mesh(region=region, cell=(2e-9, 2e-9, 2e-9))", L, 6.6)
    s.finish()

    # 5 ---------------------------------------------------------- energy equation
    sec = "2 · Energy"
    s = Slide(d, sec, "Energy: what does the magnetisation want?", notes=(
        "The energy equation maps the magnetisation field to an energy density, a sum of terms. "
        "Integrating over the sample gives one number, the energy E. Each term has an opinion about what m "
        "should do; equilibrium is the compromise, a (local) minimum of E. "
        "We now go through the terms one by one, asking what each one wants."))
    s.eq(r"w(\m) = w_1(\m) + w_2(\m) + \dots = \sum_i w_i(\m)", W / 2, 1.85, size=28, align="c")
    s.eq(r"E[\m] = \int_V w(\m)\,\mathrm{d}V", W / 2, 2.75, size=28, align="c")
    energy_pipeline(s, 3.75, x0=1.9)
    s.text(L, 5.65, W - 2 * L, 0.5, "Each term has an opinion about **m**. Equilibrium is the compromise: "
           "a (local) **minimum** of E.", size=18, align="c")
    s.chip("system.energy = mm.Exchange(...) + mm.Zeeman(...) + ...", 3.4, 6.45)
    s.finish()

    def energy_slide(title, eq_tex, wants, param, chip, image, video, notes, extra=None, img_h=2.7):
        s = Slide(d, sec, title, notes=notes)
        s.bullets(L, 1.6, 6.6, 1.4, [f"Wants: {wants}", f"Parameter: {param}"], size=20, gap=6)
        s.eq(eq_tex, L + 0.3, 3.05, size=28)
        if extra:
            s.text(L, 3.95, 6.6, 0.8, extra, size=14, color=MUTED)
        s.image(IMG / image, 7.5, 1.45, w=5.2, h=img_h)
        s.chip(chip, L, 4.65)
        s.video(VID / video, 0.4, 5.2, w=W - 0.8, h=1.95)
        s.finish()

    # 6 ---------------------------------------------------------- Zeeman
    energy_slide(
        "Zeeman energy", r"w_\text{z} = -\mu_0\Ms\,\m\cdot\p{\mathbf{H}}",
        "**m** parallel to the applied field __H__", "__H__ (A/m)",
        "mm.Zeeman(H=(0, 0, 1e5))", "zeeman.png", "zeeman.mp4",
        "Interaction with the applied field. It wants m parallel to H. In Ubermag the parameter is H in A/m, "
        "not B in tesla: B = μ0 H, so 1 T corresponds to about 8×10^5 A/m. In the animation, independent "
        "moments all turn towards H.",
        extra="Ubermag takes H in A/m, not B in T (μ0H = 1 T ⇔ H ≈ 8×10⁵ A/m)")

    # 7 ---------------------------------------------------------- uniaxial anisotropy
    s = Slide(d, sec, "Uniaxial anisotropy", notes=(
        "Crystal or interface anisotropy: a preferred axis u. The same formula covers both cases: "
        "K > 0 gives an easy axis (m parallel or antiparallel to u, both are equally good), and K < 0 gives an "
        "easy plane (m perpendicular to u). Be careful with the sign of K and use a unit vector u."))
    s.bullets(L, 1.6, 6.6, 1.6, [
        "Wants: **m** along an axis __u__ (either direction)",
        "Parameters: __K__ (J/m³), __u__ (|__u__| = 1)",
    ], size=20, gap=6)
    s.eq(r"w_\text{ua} = -\p{K}\,(\m\cdot\p{\mathbf{u}})^2", L + 0.3, 3.05, size=28)
    s.text(L, 3.95, 6.6, 0.6, "__K__ > 0: easy axis (**m** ∥ ±__u__)     __K__ < 0: easy plane (**m** ⊥ __u__)",
           size=16)
    s.image(IMG / "uniaxial.png", 7.4, 1.4, w=5.4, h=3.2)
    s.chip("mm.UniaxialAnisotropy(K=0.5e6, u=(0, 0, 1))", L, 4.65)
    s.video(VID / "uniaxial-easy-axis.mp4", 0.4, 5.35, w=6.15)
    s.video(VID / "uniaxial-easy-plane.mp4", 6.8, 5.35, w=6.15)
    s.text(0.4, 5.2, 2, 0.3, "K > 0", size=12, color=RED, bold=True)
    s.text(6.8, 5.2, 2, 0.3, "K < 0", size=12, color=RED, bold=True)
    s.finish()

    # 8 ---------------------------------------------------------- exchange
    energy_slide(
        "Exchange energy",
        r"w_\text{ex} = \p{A}\left[(\nabla m_x)^2 + (\nabla m_y)^2 + (\nabla m_z)^2\right]",
        "neighbouring moments **parallel** (it penalises any variation of **m**)", "__A__ (J/m)",
        "mm.Exchange(A=15e-12)", "exchange.png", "exchange.mp4",
        "Ferromagnetic exchange: a quantum-mechanical, short-range interaction. In the continuum it penalises any "
        "spatial variation of m. Equivalent form: −A m·∇²m (Ubermag docs), equal up to a boundary term. "
        "A < 0 (antiferromagnetic) is not justified in this continuum model. In the animation all moments "
        "become parallel, but in no particular direction.",
        extra="Equivalent: −A m·∇²m (up to a surface term). A < 0 is not justified in the continuum model.")

    # 9/10 ------------------------------------------------------- DMI
    for title, eqt, img, vid, chip, txt, notes in [
        ("Dzyaloshinskii–Moriya interaction: bulk",
         r"w_\text{dmi} = \p{D}\,\m\cdot(\nabla\times\m)",
         "dmi-bulk.png", "dmi-bulk.mp4", 'mm.DMI(D=1.6e-3, crystalclass="T")',
         "Crystal classes T, O (e.g. B20 FeGe, MnSi): **D**∥**r**ᵢⱼ, Bloch-type twisting",
         "DMI exists only without inversion symmetry. Atomistically D·(Si × Sj): it wants neighbours "
         "perpendicular, with a fixed sense of rotation (chirality). Bulk DMI in B20 crystals gives Bloch-type "
         "twists. Sign conventions differ between codes and papers, so always check!"),
        ("Dzyaloshinskii–Moriya interaction: interfacial",
         r"w_\text{dmi} = \p{D}\,(\m\cdot\nabla m_z - m_z\,\nabla\cdot\m)",
         "dmi-interfacial.png", "dmi-interfacial.mp4", 'mm.DMI(D=3e-3, crystalclass="Cnv_z")',
         "Crystal class Cₙᵥ (heavy metal / ferromagnet interfaces, e.g. Pt/Co): **D**∥**r**ᵢⱼ×**z**, Néel-type",
         "Interfacial DMI at a heavy-metal/ferromagnet interface; Néel-type twisting. This is the term in our demo."),
    ]:
        s = Slide(d, sec, title, notes=notes)
        s.bullets(L, 1.6, 6.6, 1.6, [
            "Wants: neighbours **perpendicular**, with a fixed sense of rotation (**chirality**)",
            "Parameter: __D__ (J/m²); needs broken inversion symmetry",
        ], size=19, gap=6)
        s.eq(eqt, L + 0.3, 3.15, size=26)
        s.text(L, 4.0, 6.7, 0.6, txt, size=14, color=MUTED)
        s.text(L, 4.5, 6.7, 0.4, "Sign conventions differ between codes and papers. Always check.",
               size=14, color=RED)
        s.image(IMG / img, 7.5, 1.35, w=5.2, h=3.45)
        s.video(VID / vid, 0.4, 5.45, w=W - 0.8, h=1.7)
        s.chip(chip, L, 5.0, size=12)
        s.finish()

    # 11 --------------------------------------------------------- demag
    s = Slide(d, sec, "Demagnetisation (magnetostatic) energy", notes=(
        "Each moment feels the stray field of all the others: a long-range interaction. No parameter, since it is "
        "computed from m (and Ms). It wants to avoid magnetic charges at surfaces, which gives flux closure "
        "(domains, vortices) and shape anisotropy. It is the most expensive term (FFT), and in ultrathin films it is "
        "often approximated by an effective anisotropy. Whether demag is included is a modelling choice to "
        "look for when reading a paper."))
    s.bullets(L, 1.6, 7.6, 3.6, [
        "**Long-range**: every moment feels the stray field of all others",
        "Wants: **no magnetic charges** at surfaces, which gives flux closure and **shape anisotropy**",
        "No parameter: computed from **m** (and __M__s)",
        "**Computationally expensive**: usually dominates the run time",
        (1, "thin films: often approximated by an effective anisotropy K − μ₀Ms²/2"),
    ], size=19)
    s.eq(r"w_\text{d} = -\frac{1}{2}\mu_0\Ms\,\m\cdot\mathbf{H}_\text{d}(\m)", L + 0.3, 5.15, size=26)
    s.image(IMG / "demag.png", 8.9, 1.35, h=5.2)
    s.chip("mm.Demag()", L, 6.35)
    s.finish()

    # 12/13 ------------------------------------------------------ competition
    for title, img, vid, notes in [
        ("Exchange + Zeeman: no conflict", "exchange-zeeman.png", "exchange-zeeman.mp4",
         "Both terms want the same thing: everything parallel to each other and to H. No compromise is needed."),
        ("Exchange + DMI: competition", "exchange-dmi.png", "exchange-dmi.mp4",
         "Exchange wants parallel, DMI wants perpendicular: the energies have to compete and reach a compromise, "
         "a canted, chiral arrangement. This competition is what gives rise to textures."),
    ]:
        s = Slide(d, sec, title, notes=notes)
        s.image(IMG / img, L, 1.5, w=W - 2 * L, h=3.6)
        s.video(VID / vid, 0.4, 5.2, w=W - 0.8, h=1.95)
        s.finish()

    # predict -> reveal rounds -----------------------------------
    rounds = [
        dict(k=1, terms=["exchange", "Zeeman"],
             setup="100 × 100 × 2 nm³ film\nH = 10⁵ A/m along x\nrandom initial state",
             answer="Uniform state along H",
             why="Both terms agree: exchange wants parallel moments, Zeeman wants them along **H**. "
                 "No compromise is needed.",
             eqn=None, chip="mm.Exchange(A=A) + mm.Zeeman(H=(1e5, 0, 0))"),
        dict(k=2, terms=["exchange", "uniaxial anisotropy"],
             setup="80 × 10 × 2 nm³ strip\neasy axis along z\nleft half up, right half down",
             answer="Domain wall",
             why="Anisotropy wants ±z, exchange wants slow variation. The compromise is a **domain wall** "
                 "of finite width.",
             eqn=r"\delta = \pi\sqrt{\p{A}/\p{K}} \approx 17\ \text{nm}",
             chip="mm.Exchange(A=A) + mm.UniaxialAnisotropy(K=K, u=(0, 0, 1))"),
        dict(k=3, terms=["exchange", "demagnetisation"],
             setup="Permalloy disk\nØ 200 nm, 20 nm thick\nrandom initial state",
             answer="Vortex",
             why="Demagnetisation wants flux closure (no surface charges). Exchange makes **m** curl smoothly, "
                 "and the core points out of plane.",
             eqn=None, chip="mm.Exchange(A=13e-12) + mm.Demag()"),
        dict(k=4, terms=["exchange", "DMI"],
             setup="200 × 200 × 2 nm³ film\ninterfacial DMI, no anisotropy\nrandom initial state",
             answer="Chiral spin spirals",
             why="DMI wants perpendicular neighbours, exchange wants parallel ones. The result is **spirals** with a "
                 "fixed sense of rotation, forming a labyrinth.",
             eqn=r"L_D = 4\pi \p{A}/|\p{D}| \approx 63\ \text{nm}",
             chip='mm.Exchange(A=A) + mm.DMI(D=D, crystalclass="Cnv_z")'),
        dict(k=5, terms=["exchange", "DMI", "anisotropy"],
             setup="film (+ applied field), or\ndisk Ø 100 nm, 2 nm thick:\nup, with a small reversed core",
             answer="Skyrmion",
             why="Anisotropy (or field) wants ±z, DMI wants a fixed rotation, exchange wants smoothness. "
                 "The compromise is a **skyrmion**: a localised, topologically non-trivial texture.",
             eqn=None,
             chip='mm.Exchange(A=A) + mm.DMI(D=D, crystalclass="Cnv_z")\n+ mm.UniaxialAnisotropy(K=K, u=(0, 0, 1))'),
    ]
    for r in rounds:
        k = r["k"]
        s = Slide(d, "2 · Energy · predict", f"Round {k}: what will we get?", notes=(
            "Ask the audience to predict before revealing. What does each term want? "
            "How can they compromise?"))
        if k == 5:
            s.image(VID / "relaxation-2d.poster.png", L - 0.1, 1.5, w=6.4, h=2.6)
            s.image(SIM / "round5_initial.png", 2.4, 4.1, w=2.4, h=2.4)
        else:
            s.image(SIM / f"round{k}_initial.png", L, 1.45, w=5.0, h=4.6)
        s.text(L, 6.2 if k != 5 else 6.55, 5.0, 0.35, "initial state", size=13, color=MUTED,
               align="c" if k != 5 else "l")
        x = 7.4
        s.text(x, 1.6, 5, 0.4, "ENERGY TERMS", size=12, color=MUTED, spacing=150)
        xx = x
        for t in r["terms"]:
            xx += s.pill(t, xx, 2.05) + 0.15
        s.text(x, 2.95, 5, 0.4, "GEOMETRY", size=12, color=MUTED, spacing=150)
        s.text(x, 3.35, 5.3, 1.3, r["setup"], size=18, line=1.1)
        s.text(x, 4.95, 5, 1.0, "?", size=60, color=BLUE, bold=True)
        s.finish()

        s = Slide(d, "2 · Energy · reveal", f"Round {k}: reveal", notes=(
            "Reveal: initial state, high-damping relaxation (movie), then the energy minimum. "
            "All of this is in notebooks/textures.ipynb, so participants can rerun it."))
        if k == 5:
            s.video(VID / "relaxation-2d.mp4", 0.3, 1.5, w=6.6, end_poster=True)
            s.text(0.4, 4.25, 6.4, 0.3, "2D film: exchange + DMI + anisotropy + Zeeman", size=12, color=MUTED)
            s.video(SIM / "round5.mp4", 3.3, 4.55, h=2.55, end_poster=True)
            s.text(0.4, 6.2, 2.8, 0.6, "disk Ø 100 nm:\nexchange + DMI + anisotropy", size=12, color=MUTED)
        elif k == 2:
            s.image(SIM / "round2_final.png", L, 1.55, w=6.0)
            s.image(SIM / "round2_profile.png", L + 0.5, 2.75, h=3.6)
        else:
            s.video(SIM / f"round{k}.mp4", L, 1.35, h=5.4, end_poster=True)
        x = 7.4
        s.text(x, 1.6, 5.3, 0.6, r["answer"], size=26, color=BLUE, bold=True)
        s.text(x, 2.35, 5.3, 2.0, r["why"], size=18, line=1.1)
        if r["eqn"]:
            s.eq(r["eqn"], x, 4.35, size=24)
        lines = r["chip"].split("\n")
        for i, ln in enumerate(lines):
            s.text(x, 5.35 + 0.32 * i, 5.6, 0.3, ln, size=11, font=MONO, color=INK)
        s.text(x, 5.05, 5, 0.3, "UBERMAG", size=10, color=BLUE, bold=True, spacing=150)
        s.finish()

    # 3 · Dynamics -----------------------------------------------
    sec = "3 · Dynamics"
    s = Slide(d, sec, "How does m change? The effective field", notes=(
        "Dynamics: how m changes in time. Everything the energy wants is summarised in the effective field, "
        "the (negative) variational derivative of the energy density. The dynamics equation is again a sum "
        "of terms. In equilibrium, m is parallel to H_eff: the torque m × H_eff vanishes. "
        "Note: the dynamics do NOT simply minimise energy (precession conserves it); only damping dissipates."))
    s.eq(r"\Heff = -\frac{1}{\mu_0\Ms}\frac{\delta w(\m)}{\delta\m}", W / 2, 1.6, size=30, align="c")
    s.eq(r"\frac{\mathrm{d}\m}{\mathrm{d}t} = \sum_i f_i(\m, \Heff, \dots)", W / 2, 3.05, size=28, align="c")
    y = 4.45
    s.eq(r"w(\m)", 1.75, y + 0.55, size=22, align="c", valign="m")
    s.arrow(2.4, y + 0.55, 3.0, y + 0.55)
    box(s, 3.0, y, 2.8, 1.1, r"-\frac{1}{\mu_0\Ms}\frac{\delta w}{\delta\m}", size=20)
    s.arrow(5.8, y + 0.55, 6.85, y + 0.55)
    s.eq(r"\Heff", 6.32, y + 0.28, size=17, align="c", valign="m")
    box(s, 6.85, y, 2.9, 1.1, r"\frac{\mathrm{d}\m}{\mathrm{d}t} = f(\m, \Heff)", size=20)
    s.arrow(9.75, y + 0.55, 10.5, y + 0.55)
    s.eq(r"\frac{\mathrm{d}\m}{\mathrm{d}t}", 10.95, y + 0.55, size=22, align="c", valign="m")
    s.text(L, 6.15, W - 2 * L, 0.5, "Equilibrium: **m** ∥ **H**eff, i.e. the torque **m** × **H**eff = 0",
           size=18, align="c")
    s.finish()

    s = Slide(d, sec, "Precession", notes=(
        "Precession: m rotates around H_eff, like a spinning top. γ0 = μ0|γ| ≈ 2.211×10^5 m/(A s). "
        "Ubermag uses γ0, not γ. Precession alone conserves the energy: m never reaches H_eff."))
    s.bullets(L, 1.6, 6.4, 1.5, ["Makes **m** precess around **H**eff", "Parameter: __γ__₀ (m/(A s))"],
              size=20, gap=6)
    s.eq(r"\frac{\mathrm{d}\m}{\mathrm{d}t} = -\p{\gamma_0}\,\m\times\Heff", L + 0.3, 2.95, size=30)
    s.text(L, 4.2, 6.4, 1.0, "γ₀ = μ₀|γ| ≈ 2.211×10⁵ m/(A s). Ubermag takes γ₀, not γ.\n"
           "**Conserves energy**: on its own, **m** never reaches **H**eff.", size=15, color=MUTED)
    s.chip("mm.Precession(gamma0=mm.consts.gamma0)", L, 5.35)
    s.image(IMG / "precession.png", 8.2, 1.25, h=3.0)
    s.video(VID / "precession-side.mp4", 6.95, 4.35, w=2.85)
    s.video(VID / "precession-top.mp4", 9.9, 4.35, w=2.85)
    s.finish()

    s = Slide(d, sec, "Gilbert damping", notes=(
        "Damping: phenomenological energy dissipation, which makes m spiral towards H_eff. α is dimensionless: "
        "from ~1e-4 (YIG) and ~0.01 (permalloy) to ~0.1 in Pt/Co-type films. Large α (0.5–1) is often used just to "
        "relax quickly; that is fine for statics, but not for dynamics."))
    s.bullets(L, 1.6, 6.4, 1.5, ["Makes **m** align with **H**eff", "Parameter: __α__ > 0 (dimensionless)"],
              size=20, gap=6)
    s.eq(r"\frac{\mathrm{d}\m}{\mathrm{d}t} = \p{\alpha}\left(\m\times\frac{\mathrm{d}\m}{\mathrm{d}t}\right)",
         L + 0.3, 2.95, size=30)
    s.text(L, 4.2, 6.4, 1.0, "**Dissipates energy**. Real materials: α ≈ 10⁻⁴ (YIG) to ~0.1 (Pt/Co films).\n"
           "Large α only to relax faster: fine for statics, wrong for dynamics.", size=15, color=MUTED)
    s.chip("mm.Damping(alpha=0.01)", L, 5.35)
    s.image(IMG / "damping.png", 8.6, 1.25, h=3.0)
    s.video(VID / "damping-side.mp4", 6.95, 4.35, w=2.85)
    s.video(VID / "damping-top.mp4", 9.9, 4.35, w=2.85)
    s.finish()

    s = Slide(d, sec, "Landau–Lifshitz–Gilbert (LLG) equation", notes=(
        "Putting both together: the LLG equation. The second line is the equivalent explicit Landau–Lifshitz form "
        "that solvers integrate. Precession plus damping: m spirals into H_eff. Other dynamics terms can be added, "
        "such as spin-transfer torques (Zhang–Li for currents in the plane, Slonczewski for spin valves) and thermal "
        "fields. We use Zhang–Li in the demo."))
    s.eq(r"\frac{\mathrm{d}\m}{\mathrm{d}t} = \underbrace{-\p{\gamma_0}\,\m\times\Heff}_\text{precession}"
         r" + \underbrace{\p{\alpha}\left(\m\times\frac{\mathrm{d}\m}{\mathrm{d}t}\right)}_\text{damping}",
         W / 2, 1.5, size=28, align="c")
    s.eq(r"\Leftrightarrow\quad \frac{\mathrm{d}\m}{\mathrm{d}t} = -\frac{\p{\gamma_0}}{1+\p{\alpha}^2}\,\m\times\Heff"
         r" - \frac{\p{\gamma_0}\p{\alpha}}{1+\p{\alpha}^2}\,\m\times(\m\times\Heff)",
         W / 2, 2.95, size=22, align="c")
    s.video(VID / "llg-side.mp4", 1.6, 4.0, h=2.25)
    s.video(VID / "precession-side.mp4", 5.3, 4.0, h=2.25)
    s.video(VID / "damping-side.mp4", 9.0, 4.0, h=2.25)
    s.text(4.7, 4.75, 0.6, 0.6, "=", size=32, color=MUTED, align="c")
    s.text(8.4, 4.75, 0.6, 0.6, "+", size=32, color=MUTED, align="c")
    s.text(L, 6.4, W - 2 * L, 0.4, "More terms can be added: spin-transfer torques (**Zhang–Li**, **Slonczewski**), "
           "thermal fields, …", size=15, color=MUTED, align="c")
    s.finish()

    # simulator --------------------------------------------------
    sim_notes = [
        "This is the whole algorithm. Start from m, compute the energy density, and from it H_eff. The dynamics "
        "equation gives dm/dt. The driver takes a step Δm and updates m. Repeat until done (equilibrium reached, "
        "or the final time).",
        "Two parts. The SYSTEM describes the physics: the magnetisation, the energy and the dynamics equations. "
        "The DRIVER decides how we advance: it is part of a specific calculator (OOMMF, mumax3).",
        "This is exactly how Ubermag is organised: df for fields and meshes, mm for the system (energy and dynamics), "
        "oc (or mumax3c) for the drivers. The same system can be run with different calculators.",
    ]
    for stage in range(3):
        s = Slide(d, "3 · Dynamics", "An (oversimplified) micromagnetic simulator", notes=sim_notes[stage])
        simulator(s, stage)
        x = 10.25
        if stage == 0:
            s.text(x, 3.3, 2.7, 3.0, "One iteration:\n1. energy → **H**eff\n2. dynamics → d**m**/dt\n"
                   "3. step: **m** ← **m** + Δ**m**\n\nRepeat until done.", size=16, line=1.15)
        elif stage == 1:
            s.text(x, 3.3, 2.7, 3.0, "__System__: the physics\n(**m**, energy, dynamics)\n\n"
                   "**Driver**: how we advance\n(part of a calculator)", size=16, line=1.15)
        else:
            s.text(x, 3.3, 2.9, 3.0, "`df` = discretisedfield\n`mm` = micromagneticmodel\n"
                   "`oc` = oommfc\n(or `mc` = mumax3c)", size=16, line=1.3)
        s.finish()

    s = Slide(d, sec, "Drivers: what do we want to know?", notes=(
        "Two main drivers. Minimisation: directly minimise E (e.g. conjugate gradient) until the maximum torque "
        "is below a tolerance; it finds a LOCAL minimum, which depends on the initial state, and there is no physical "
        "time. Time driver: integrate LLG over a time t, saving n snapshots; this gives physical dynamics "
        "(switching, resonance, current-driven motion). Relaxing with a time driver and large α gives a "
        "realistic-looking path, but the timescale is not physical."))
    for i, (head, items, chip) in enumerate([
        ("Energy minimisation", [
            "Lowers E directly until max|**m** × **H**eff| < tolerance",
            "Finds a **local** minimum, which depends on the **initial state**",
            "No physical time: equilibrium states, hysteresis loops",
        ], "oc.MinDriver().drive(system)"),
        ("Time evolution", [
            "Integrates the LLG equation for a time t, saving n snapshots",
            "**Physical dynamics**: switching, resonance, current-driven motion",
            "Needs a realistic α and enough snapshots",
        ], "oc.TimeDriver().drive(system, t=1e-9, n=100)"),
    ]):
        x = L + i * 6.15
        s.rect(x, 1.55, 5.85, 4.45, fill=CHIP, rounded=True, radius=0.04)
        s.text(x + 0.3, 1.75, 5.3, 0.5, head, size=22, color=BLUE, bold=True)
        s.bullets(x + 0.3, 2.45, 5.3, 2.9, items, size=17, gap=8)
        s.text(x + 0.3, 5.4, 5.4, 0.4, chip, size=12, font=MONO)
    s.text(L, 6.25, W - 2 * L, 0.5, "Different initial states can relax into **different** minima: "
           "try several!", size=17, align="c")
    s.finish()

    s = Slide(d, sec, "Can I trust this simulation?", notes=(
        "Questions to ask of any micromagnetic result, yours or one in a paper. Model: which terms are included "
        "(is demag neglected?), parameters and units, sign conventions, and T = 0 (no thermal fluctuations). "
        "Numerics: mesh convergence, boundaries and sample size, initial state and metastability, and the driver "
        "settings. Show the demo's own answers in the notebook."))
    cols = [
        ("The model", [
            "Are all relevant **energy terms** included? (Is demag neglected?)",
            "**Parameters** and **units**: H in A/m, not T",
            "**Sign conventions** of D, K",
            "T = 0 K: no thermal fluctuations",
        ]),
        ("The numerics", [
            "Cell ≲ exchange length, wall width: **halve it** and compare",
            "**Boundaries**: sample size, periodic boundary conditions",
            "**Initial state**: is this the ground state or just a local minimum?",
            "**Driver**: realistic α for dynamics, convergence tolerance",
        ]),
    ]
    for i, (head, items) in enumerate(cols):
        x = L + i * 6.15
        s.text(x, 1.6, 5.8, 0.5, head, size=22, color=BLUE, bold=True)
        s.rect(x, 2.15, 5.8, 0.03, fill=FAINT)
        s.bullets(x, 2.4, 5.8, 3.8, items, size=18, gap=10)
    s.text(L, 6.3, W - 2 * L, 0.4, "Ask these of every simulation: yours, and the ones in papers.",
           size=17, color=MUTED, align="c")
    s.finish()

    # 4 · Ubermag -----------------------------------------------
    sec = "4 · Ubermag"
    s = Slide(d, sec, "Ubermag: micromagnetics in Python", notes=(
        "Ubermag: Python packages that sit on top of existing calculators (OOMMF, mumax3). You describe the "
        "model in Python, in Jupyter, and analyse the results in the same place. The code mirrors the equations: "
        "region and mesh, field, system with energy and dynamics, and a driver."))
    s.image(IMG / "ubermag-logo.png", 10.6, 0.45, h=1.3)
    s.code(L, 1.55, 7.9, 5.25, """
import discretisedfield as df
import micromagneticmodel as mm
import oommfc as oc

region = df.Region(p1=(0, 0, 0), p2=(100e-9, 100e-9, 2e-9))
mesh = df.Mesh(region=region, cell=(2e-9, 2e-9, 2e-9))

system = mm.System(name="my_first_simulation")
system.energy = (mm.Exchange(A=15e-12)
                 + mm.DMI(D=3e-3, crystalclass="Cnv_z")
                 + mm.UniaxialAnisotropy(K=0.5e6, u=(0, 0, 1)))
system.dynamics = (mm.Precession(gamma0=mm.consts.gamma0)
                   + mm.Damping(alpha=0.3))
system.m = df.Field(mesh, nvdim=3, value=(0, 0, 1), norm=5.8e5)

oc.MinDriver().drive(system)
system.m.sel("z").mpl()
""", size=14)
    s.bullets(8.9, 2.15, 3.9, 4.5, [
        "**Geometry**: region + mesh",
        "**System**: energy, dynamics, **m**",
        "**Driver**: run a calculator (OOMMF or mumax3)",
        "**Analysis** in the same notebook",
        (1, "the code mirrors the equations"),
    ], size=17, gap=10)
    s.finish()

    s = Slide(d, sec, "Energy terms in Ubermag", notes="Reference table: keep for later.")
    rows = [
        ("term", "energy density w", "Ubermag", "watch out"),
        ("exchange", r"\p{A}(\nabla\m)^2", "mm.Exchange(A)", "A > 0"),
        ("Zeeman", r"-\mu_0\Ms\,\m\cdot\p{\mathbf{H}}", "mm.Zeeman(H)", "H in A/m, not B"),
        ("uniaxial anis.", r"-\p{K}(\m\cdot\p{\mathbf{u}})^2", "mm.UniaxialAnisotropy(K, u)", "sign of K, |u| = 1"),
        ("cubic anis.", r"-\p{K}\sum_{i<j}(\m\cdot\p{\mathbf{u}}_i)^2(\m\cdot\p{\mathbf{u}}_j)^2",
         "mm.CubicAnisotropy(K, u1, u2)", "sign of K, u1 ⊥ u2"),
        ("DMI", r"\p{D}\,\m\cdot(\nabla\times\m),\ \dots", "mm.DMI(D, crystalclass)", "sign of D, crystal class"),
        ("demag", r"-\tfrac{1}{2}\mu_0\Ms\,\m\cdot\mathbf{H}_\text{d}", "mm.Demag()", "expensive"),
    ]
    xs = [L, 3.0, 6.9, 10.35]
    for i, row in enumerate(rows):
        y = 1.55 + i * 0.72
        if i:
            s.rect(L, y - 0.08, W - 2 * L, 0.01, fill=FAINT)
        for j, cell in enumerate(row):
            if i == 0:
                s.text(xs[j], y, min(3.6, W - L - xs[j]), 0.4, cell.upper(), size=11, color=MUTED, spacing=120)
            elif j == 1:
                s.eq(cell, xs[j], y + 0.25, size=17, valign="m")
            elif j == 2:
                s.text(xs[j], y + 0.08, 3.4, 0.4, cell, size=12, font=MONO)
            else:
                s.text(xs[j], y + 0.06, min(3.6, W - L - xs[j]), 0.4, cell, size=15,
                       color=INK if j == 0 else MUTED)
    s.finish()

    s = Slide(d, sec, "Live demo: from a domain-wall pair to a skyrmion", notes=(
        "Switch to the notebook. Reproduce Zhou & Ezawa, Nat. Commun. 5, 4652 (2014). Steps: geometry, then "
        "exchange+anisotropy only (the pair annihilates), then add DMI (the pair is stable), then push it with a "
        "current (Zhang–Li) and watch it turn into a skyrmion, with Q going from 0 to -1. "
        "If OOMMF hangs, restart the kernel."))
    for i in range(3):
        s.image(SIM / f"demo-{i}.png", L, 1.55 + i * 1.6, h=1.45)
    s.arrow(4.95, 2.6, 4.95, 3.2, color=FAINT)
    s.arrow(4.95, 4.2, 4.95, 4.8, color=FAINT)
    s.text(L, 6.4, 7, 0.4, "Y. Zhou and M. Ezawa, Nat. Commun. 5, 4652 (2014)", size=13, color=MUTED)
    s.bullets(6.0, 1.6, 3.6, 4.0, [
        "exchange + DMI + anisotropy",
        "**MinDriver**: stable domain-wall pair",
        "+ spin-polarised current (Zhang–Li)",
        "**TimeDriver**: pair turns into a skyrmion",
    ], size=16, gap=10)
    for j, (name, url) in enumerate([("Binder", BINDER), ("Colab (backup)", COLAB)]):
        x = 9.75 + j * 1.6
        s.qr(url, x, 1.75, 1.4)
        s.text(x - 0.1, 3.2, 1.6, 0.3, name, size=12, color=MUTED, align="c")
    s.text(9.6, 3.7, 3.2, 1.0, "notebooks/\nmicromagnetics-demo.ipynb", size=12, color=BLUE, font=MONO)
    s.finish()

    s = Slide(d, sec, "Where next?", notes="Thank you. Questions.")
    s.bullets(L, 1.6, 7.2, 4.2, [
        "**Documentation & examples**: ubermag.github.io",
        "**Questions**: github.com/ubermag/help",
        f"**This lecture** (slides + notebooks): github.com/{REPO}",
        (1, "notebooks/textures.ipynb: the five predict-and-reveal rounds"),
        (1, "notebooks/micromagnetics-demo.ipynb: the demo"),
    ], size=19, gap=12)
    s.text(L, 5.0, 7.4, 0.4, "If Ubermag helps your research, please cite", size=14, color=MUTED)
    s.text(L, 5.35, 7.6, 1.0, "M. Beg, M. Lang, and H. Fangohr, IEEE Trans. Magn. 58, 7300205 (2022)\n"
           "M. Beg, R. A. Pepper, and H. Fangohr, AIP Adv. 7, 056025 (2017)", size=13, line=1.2)
    s.text(8.6, 2.6, 4.1, 1.0, "Thank you!", size=40, color=BLUE, bold=True, align="c")
    s.text(8.6, 3.6, 4.1, 0.5, "Questions?", size=22, color=MUTED, align="c")
    s.finish()

    # backup -----------------------------------------------------
    s = Slide(d, "Backup", "Cubic anisotropy", notes="Backup slide.")
    s.bullets(L, 1.6, 7, 1.6, ["Wants: **m** along one of the axes __u__₁, __u__₂, __u__₃",
                                "Parameters: __K__ (J/m³), __u__₁, __u__₂ (__u__₃ = __u__₁ × __u__₂)"],
              size=20, gap=6)
    s.eq(r"w_\text{ca} = -\p{K}\left[(\m\cdot\p{\mathbf{u}}_1)^2(\m\cdot\p{\mathbf{u}}_2)^2"
         r" + (\m\cdot\p{\mathbf{u}}_2)^2(\m\cdot\p{\mathbf{u}}_3)^2 + (\m\cdot\p{\mathbf{u}}_3)^2(\m\cdot\p{\mathbf{u}}_1)^2\right]",
         L + 0.3, 3.1, size=22)
    s.text(L, 4.2, 12, 0.5, "Ubermag/OOMMF sign convention shown. Many textbooks write +K₁(…), so check the sign.",
           size=15, color=RED)
    s.chip("mm.CubicAnisotropy(K=-1e4, u1=(1, 0, 0), u2=(0, 1, 0))", L, 4.75)
    s.video(VID / "cubic.mp4", 0.4, 5.2, w=W - 0.8, h=1.95)
    s.finish()

    s = Slide(d, "Backup", "Dynamics terms in Ubermag", notes="Backup slide.")
    rows = [("term", "parameters", "Ubermag"),
            ("precession", "γ₀", "mm.Precession(gamma0)"),
            ("damping", "α", "mm.Damping(alpha)"),
            ("Zhang–Li STT", "u (m/s), β", "mm.ZhangLi(u, beta)"),
            ("Slonczewski STT", "J, mp, P, Λ, ε′", "mm.Slonczewski(J, mp, P, Lambda, eps_prime)")]
    for i, row in enumerate(rows):
        y = 1.6 + i * 0.7
        if i:
            s.rect(L, y - 0.1, W - 2 * L, 0.01, fill=FAINT)
        for j, cell in enumerate(row):
            x = [L, 4.0, 7.0][j]
            if i == 0:
                s.text(x, y, 4, 0.4, cell.upper(), size=11, color=MUTED, spacing=120)
            else:
                s.text(x, y, 6, 0.4, cell, size=13 if j == 2 else 16, font=MONO if j == 2 else FONT,
                       color=RED if j == 1 else INK)
    s.finish()

    d.save()


if __name__ == "__main__":
    build()
