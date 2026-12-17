"""Small additions to the lecture deck *in place*, on top of the edits made by hand in PowerPoint.

    .tools/env/bin/python slides/patch_deck.py     # patches slides/micromagnetics-iop2026.pptx

edit_deck.py rebuilds the deck from the 2020 original and would wipe the edits made in PowerPoint,
so later changes go here. Slides are found by their title, not their number. Every step checks
whether it was done already, so running the script twice changes nothing.

  1. Part 0 (motivation): a divider and two slides right after the title slide
  2. "Magnetisation field": an animated M(r, t) (slides/sims/00_magnetisation-field.mp4)
  3. "Demagnetisation": K_eff of thin films as an equation
  4. Part 3 "Ubermag": a screenshot of ubermag.github.io (slides/assets/fig/ubermag-website.png)
  5. title slide: email under the affiliation
  6. "Micromagnetic codes": a line about me, and a link to my Imperial profile
  7. "Why are we here?": one bullet on why we simulate
  8. Part 3: a "Why Ubermag?" slide after the website screenshot
  9. a closing "Thank you!" slide: collaboration, help, email

After re-rendering clips in slides/sims/, swap them into the deck without touching anything else:

    cp slides/sims/<name>.* OLD/                    # before re-rendering
    python slides/sims/sims.py render <name>
    .tools/env/bin/python slides/patch_deck.py --refresh OLD

Every video, poster and picture in the deck that is byte-identical to a file in OLD gets the new
file of the same name from slides/sims/. A video whose aspect ratio changed keeps its height and
centre.
"""
import argparse
import copy
import hashlib
import io
import pathlib

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from edit_deck import (E, FIG, GREY, OUT, SIMS, TEMPLATE, W, alts, check_bounds, drop, duplicate,
                       fill_body, movies, new_para_after, para_with, retext, set_runs, title,
                       universal_fonts, xp)

PART0 = "Part 0 - motivation"
PART3 = "Part 3 - Ubermag"
EMAIL = "m.beg@imperial.ac.uk"
PROFILE = "profiles.imperial.ac.uk/m.beg"
PROFILE_URL = "https://" + PROFILE


def find(prs, text, header=None):
    """The one slide whose title is `text` (ignoring a "(skip) " prefix), optionally with this header."""
    hits = [s for s in prs.slides if title(s).replace("(skip)", "").strip().lower() == text.lower()
            and (header is None or any(sh.has_text_frame and sh.text_frame.text == header for sh in s.shapes))]
    assert len(hits) == 1, f"{len(hits)} slides titled {text!r}"
    return hits[0]


def has_text(prs, text):
    return any(sh.has_text_frame and sh.text_frame.text == text for s in prs.slides for sh in s.shapes)


def templates(prs):
    """Bullet paragraphs, level 0 and 1, as on the "Ubermag organisation" slide."""
    org = find(prs, "Ubermag organisation")
    b0 = copy.deepcopy(para_with(org, "discretisedfield: mesh"))
    b1 = copy.deepcopy(b0)
    ppr = b1.find(qn("a:pPr"))
    ppr.set("lvl", "1"); ppr.set("marL", str(2 * 577850))
    for el in xp(b1, ".//a:defRPr|.//a:rPr"):
        el.set("sz", "3400")
    ppr.find(qn("a:spcBef")).find(qn("a:spcPts")).set("val", "1800")
    return {"b0": b0, "b1": b1}


def bullet_slide(prs, header, title_text, items, box=(0.83, 4.0, 25.0, 10.5)):
    """A new "Title & Bullets Alt" slide (at the end) with a header, a title and bullets."""
    org = find(prs, "Ubermag organisation")
    s = prs.slides.add_slide(org.slide_layout)
    for ph in list(s.placeholders):
        idx = ph.placeholder_format.idx
        if idx == 21:
            ph.text_frame.text = header
        elif idx == 0:
            ph.text_frame.text = title_text
        elif idx == 1:
            fill_body(ph, items, templates(prs))
            ph.left, ph.top, ph.width, ph.height = (Emu(int(v * E)) for v in box)
        elif idx != 2:
            drop(ph._element)
    return s


def move_to(prs, slide, k):
    """Put the slide at position k (0-based)."""
    lst = prs.slides._sldIdLst
    el = [i for i in lst if int(i.get("id")) == slide.slide_id][0]
    lst.remove(el)
    lst.insert(k, el)


def index(prs, slide):
    return [s.slide_id for s in prs.slides].index(slide.slide_id)


def link(shape, text, url):
    """Make every run of the shape whose text is `text` a hyperlink to url."""
    hits = [r for p in shape.text_frame.paragraphs for r in p.runs if r.text == text]
    assert hits, f"no run {text!r}"
    for r in hits:
        r.hyperlink.address = url


def textbox(slide, x, y, w, h, lines):
    """A centred text box. lines: [(text, size pt, bold, accent colour, url or None)]."""
    tb = slide.shapes.add_textbox(*(Emu(int(v * E)) for v in (x, y, w, h)))
    tf = tb.text_frame
    tf.word_wrap = True
    for k, (text, size, bold, accent, url) in enumerate(lines):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = text
        r.font.size, r.font.bold, r.font.name = Pt(size), bold, "Calibri"
        if accent:
            r.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
        else:
            r.font.color.rgb = RGBColor.from_string(GREY)
        if url:
            r.hyperlink.address = url
    return tb


# ----------------------------------------------------------------------------- 1. Part 0
def part0(prs):
    if has_text(prs, PART0):
        return "Part 0: already there"
    divider = [s for s in prs.slides if any(sh.has_text_frame and sh.text_frame.text == "Part 1" for sh in s.shapes)]
    assert len(divider) == 1
    d = duplicate(prs, divider[0])
    retext(d, "Part 1", "Part 0", exact=True)
    retext(d, "Micromagnetics", "Motivation", exact=True)

    a = bullet_slide(prs, PART0, "Why are we here?", [
        ("b0", "Micromagnetics deserves **several modules**: a lot of physics, mathematics, numerical methods, "
               "computing, …"),
        ("b0", "We have **45 minutes**."),
        ("b0", "The plan: build some **basic intuition** for what things mean, and get everyone to run their "
               "**(first) micromagnetic simulation**."),
        ("b0", "I hope everybody learns something. If you have never run a simulation, I hope you find it "
               "**useful, and not scary**."),
        ("b0", "I will **skip** some slides on purpose, marked **(skip)**. They are in for completeness, and for "
               "when you feel nerdy and want to learn more."),
    ])
    b = bullet_slide(prs, PART0, "Micromagnetic codes", [
        ("b0", "I worked on several codes, implemented **from scratch**:"),
        ("b1", "**finmag**: finite elements"),
        ("b1", "**fidimag**: finite differences, atomistic and micromagnetic"),
        ("b1", "**Ubermag**: Python, with **OOMMF** and **mumax3** as computational backends"),
        ("b0", "Each one has its benefits. Ubermag is the simplest to use: **we will use Ubermag** today."),
    ])
    for k, s in enumerate((d, a, b), start=1):  # right after the title slide
        move_to(prs, s, k)
    return "Part 0: divider + 2 slides added after the title slide"


# ----------------------------------------------------------------------------- 2. M(r, t) clip
def field_clip(prs):
    s = find(prs, "Magnetisation field")
    if s._element.xpath(".//*[local-name()='videoFile']"):
        return "M(r, t) clip: already there"
    assert s._element.find(qn("p:timing")) is None, "slide has animations; movies() would replace them"
    name = "00_magnetisation-field"
    box = (1.0, 8.35, W - 2.0, 6.35)
    (shp,) = movies(s, [(SIMS / f"{name}.mp4", box, SIMS / f"{name}.poster.png")])
    for ctn in xp(s._element, ".//p:timing//p:video/p:cMediaNode/p:cTn"):  # loop until the next slide
        ctn.set("repeatCount", "indefinite")
    return f"M(r, t) clip: added at ({shp.left / E:.2f}, {shp.top / E:.2f}) in, {shp.width / E:.2f} in wide"


# ----------------------------------------------------------------------------- 3. K_eff
def k_eff(prs):
    from edit_deck import set_eq
    s = find(prs, "Demagnetisation")
    if any("eff" in "".join(xp(a, ".//m:t/text()")) or "𝐾" in "".join(xp(a, ".//m:t/text()")) for a in alts(s)):
        return "K_eff: already there"
    film = para_with(s, "Thin films are often approximated by")
    ts = xp(film, ".//a:t")
    ts[0].text = "Thin films: often approximated by an effective anisotropy"
    for t in ts[1:]:
        t.text = ""
    drop(para_with(s, "K_eff"))
    alt, (x, y, w, h) = set_eq(s, r"K_\mathrm{eff} = \pK - \frac{\mu_0 M_\mathrm{s}^2}{2}", x=1.5, y=12.85, size=48)
    # only the parameter K is red, K_eff (the first K) is grey
    k = [r for r in xp(alt, "./mc:Choice//m:r") if "".join(xp(r, "./m:t/text()")) == "𝐾"][0]
    xp(k, ".//a:srgbClr")[0].set("val", GREY)
    return f"K_eff: equation at ({x:.2f}, {y:.2f}) in, {w:.2f} x {h:.2f} in"


# ----------------------------------------------------------------------------- 4. website screenshot
def website(prs):
    s = find(prs, "Ubermag", header="Part 3 - Ubermag")
    if any(sh.shape_type == 13 for sh in s.shapes):
        return "website screenshot: already there"
    png = FIG / "ubermag-website.png"
    link = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip() == "ubermag.github.io"]
    assert len(link) == 1
    pic_h = 9.4
    pic_w = pic_h * 2400 / 1500
    x, y = (W - pic_w) / 2, 3.75
    pic = s.shapes.add_picture(str(png), Emu(int(x * E)), Emu(int(y * E)), Emu(int(pic_w * E)), Emu(int(pic_h * E)))
    pic.line.color.rgb = __import__("pptx").dml.color.RGBColor.from_string("BFBFBF")
    pic.line.width = Emu(12700)
    lk = link[0]
    lk.left, lk.top, lk.width, lk.height = (Emu(int(v * E)) for v in ((W - 14.25) / 2, y + pic_h + 0.2, 14.25, 1.1))
    bp = lk.text_frame._txBody.find(qn("a:bodyPr"))
    bp.set("anchor", "t")
    for r in xp(lk._element, ".//a:rPr|.//a:endParaRPr"):
        r.set("sz", "4000")
    for p in xp(lk._element, ".//a:p"):
        ppr = p.find(qn("a:pPr"))
        if ppr is None:
            ppr = etree.SubElement(p, qn("a:pPr")); p.insert(0, ppr)
        ppr.set("algn", "ctr")
    return "website screenshot: added, link moved under it"


# ----------------------------------------------------------------------------- 5. email on the title slide
def title_email(prs):
    s = prs.slides[0]
    if any(EMAIL in sh.text_frame.text for sh in s.shapes if sh.has_text_frame):
        return "title email: already there"
    (box,) = [sh for sh in s.shapes if sh.has_text_frame and "Imperial College London" in sh.text_frame.text]
    p = para_with(s, "Imperial College London")
    q = copy.deepcopy(p)
    for r in xp(q, "./a:r")[:-1]:  # drop the superscript "1"
        q.remove(r)
    xp(q, "./a:r/a:t")[0].text = EMAIL
    xp(q, ".//a:spcBef/a:spcPts")[0].set("val", "600")
    p.addnext(q)
    box.height = Emu(int(box.height + 0.55 * E))  # grows down, towards the date line
    link(box, EMAIL, "mailto:" + EMAIL)
    return "title email: added under the affiliation"


# ----------------------------------------------------------------------------- 6. about me (Part 0)
def about_me(prs):
    s = find(prs, "Micromagnetic codes", header=PART0)
    if has_text(prs, PROFILE):
        return "about me: already there"
    p = para_with(s, "I worked on several codes")
    first = copy.deepcopy(p)
    set_runs(first, "**Senior Teaching Fellow**, Imperial College London. My research is in "
                    "**computational magnetism**: skyrmions, Bloch points, spintronics.")
    p.addprevious(first)
    set_runs(p, "I **design and develop simulation tools from scratch**, and then **use them to discover new "
                "physics**:")
    textbox(s, 0.83, 13.55, 25.0, 0.8, [(PROFILE, 24, False, True, PROFILE_URL)])
    return "about me: 1 bullet + profile link on 'Micromagnetic codes'"


# ----------------------------------------------------------------------------- 7. motivation
def motivation(prs):
    s = find(prs, "Why are we here?")
    if any("cannot easily see" in "".join(p.itertext()) for p in xp(s._element, ".//a:p")):
        return "motivation: already there"
    new_para_after(para_with(s, "We have"), "Simulations show what experiments **cannot easily see** (inside a "
                   "sample, picosecond dynamics), and let us **test ideas before building anything**.")
    return "motivation: 1 bullet added to 'Why are we here?'"


# ----------------------------------------------------------------------------- 8. why Ubermag
def why_ubermag(prs):
    if has_text(prs, "Why Ubermag?"):
        return "why Ubermag: already there"
    s = bullet_slide(prs, PART3, "Why Ubermag?", [
        ("b0", "**Easy to install**: conda install -c conda-forge ubermag (OOMMF included), or Binder with "
               "nothing to install."),
        ("b0", "**Easy to use**: a short **Python** interface that describes the physics (energy, dynamics), "
               "not the numerics."),
        ("b0", "**Lives in Jupyter**: simulation, analysis and plots in one notebook, reproducible and easy to "
               "share."),
        ("b0", "Swap the backend (**OOMMF**, **mumax3**) without rewriting the model."),
        ("b0", "**AI assistants are very good at writing Ubermag code**: you can set up simulations even if you "
               "are not a confident programmer (but do check the physics)."),
        ("b0", "Open source, documented, lots of examples: **give it a go on your own problem**."),
    ])
    cmd = "conda install -c conda-forge ubermag"
    (r,) = [r for r in xp(s._element, ".//a:r") if cmd in "".join(xp(r, "./a:t/text()"))]
    before, after = r.find(qn("a:t")).text.split(cmd)
    for text, code in ((before, False), (cmd, True), (after, False)):
        q = copy.deepcopy(r)
        q.find(qn("a:t")).text = text
        if code:  # the deck's code font
            rpr = q.find(qn("a:rPr"))
            if rpr is None:
                rpr = etree.Element(qn("a:rPr"))
                q.insert(0, rpr)
            etree.SubElement(rpr, qn("a:latin")).set("typeface", "Courier New")
        r.addprevious(q)
    r.getparent().remove(r)
    move_to(prs, s, index(prs, find(prs, "Ubermag", header=PART3)) + 1)
    return "why Ubermag: slide added after the website screenshot"


# ----------------------------------------------------------------------------- 9. closing slide
def thank_you(prs):
    if has_text(prs, "Thank you!"):
        return "thank you: already there"
    s = bullet_slide(prs, PART3, "Thank you!", [
        ("b0", "Have a **problem you would like to model and simulate**? Come and talk to me: I am always happy "
               "to discuss ideas, and to **collaborate**."),
        ("b0", "If I can **help with anything** (simulations, Ubermag, getting started), let me know."),
    ], box=(0.83, 4.0, 25.0, 5.2))
    textbox(s, 0.83, 10.0, 25.0, 3.0, [(EMAIL, 60, True, True, "mailto:" + EMAIL),
                                       (PROFILE, 36, False, False, PROFILE_URL)])
    return "thank you: closing slide added at the end"


# ----------------------------------------------------------------------------- re-rendered clips
def refresh(prs, old_dir):
    new = {}  # sha1 of the old bytes -> new bytes
    for f in pathlib.Path(old_dir).iterdir():
        g = SIMS / f.name
        if f.is_file() and g.exists() and f.read_bytes() != g.read_bytes():
            new[hashlib.sha1(f.read_bytes()).hexdigest()] = (f.name, g.read_bytes())
    swapped = {}
    for part in prs.part.package.iter_parts():
        if str(part.partname).startswith("/ppt/media/") and hasattr(part, "_blob"):
            k = hashlib.sha1(part.blob).hexdigest()
            if k in new:
                part._blob = new[k][1]
                swapped[str(part.partname)] = new[k][0]
    for slide in prs.slides:  # a changed aspect ratio: keep the height and the centre of the video
        for pic in xp(slide._element, ".//p:pic[.//a:videoFile]"):
            blip = xp(pic, ".//p:blipFill/a:blip")[0]
            poster = slide.part.related_part(blip.get(qn("r:embed")))
            if str(poster.partname) not in swapped:
                continue
            iw, ih = Image.open(io.BytesIO(poster.blob)).size
            off, ext = xp(pic, "./p:spPr/a:xfrm/a:off")[0], xp(pic, "./p:spPr/a:xfrm/a:ext")[0]
            cx, cy = int(ext.get("cx")), int(ext.get("cy"))
            w = int(cy * iw / ih)
            if abs(w - cx) > 0.005 * cx:
                off.set("x", str(int(off.get("x")) + (cx - w) // 2))
                ext.set("cx", str(w))
    for name, f in sorted(swapped.items(), key=lambda x: x[1]):
        print(f"  {name} <- {f}")
    return f"refresh: {len(swapped)} media parts replaced"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--refresh", metavar="OLD", help="folder with the clips as they were before re-rendering")
    args = ap.parse_args()
    prs = Presentation(OUT)
    if args.refresh:
        print(refresh(prs, args.refresh))
        prs.save(OUT)
        print(f"wrote {OUT}")
        return
    TEMPLATE["alt"] = copy.deepcopy(alts(find(prs, "Magnetisation field"))[0])
    before = {s.slide_id for s in prs.slides}
    for step in (part0, field_clip, k_eff, website, title_email, about_me, motivation, why_ubermag,
                 thank_you):
        print(step(prs))
    changed = [s for s in prs.slides if s.slide_id not in before] + [
        find(prs, "Magnetisation field"), find(prs, "Demagnetisation"), find(prs, "Ubermag", "Part 3 - Ubermag"),
        prs.slides[0], find(prs, "Micromagnetic codes"), find(prs, "Why are we here?")]
    universal_fonts(prs)  # new runs are made with the 2020 deck's font names: Calibri, as everywhere
    check_bounds(prs, changed)
    prs.save(OUT)
    print(f"wrote {OUT} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
