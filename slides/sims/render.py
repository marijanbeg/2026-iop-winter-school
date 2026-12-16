"""Render a recorded simulation (slides/sims/data/<name>.npz) as an H.264 movie in the deck's style:
light-blue spheres with dark-grey 3D arrows, evenly paced.

Called by `python slides/sims/sims.py render [name ...]`.
"""
import pathlib
import shutil
import subprocess
import tempfile

import imageio_ffmpeg
import numpy as np
import pyvista as pv
from PIL import Image, ImageDraw, ImageFont

pv.OFF_SCREEN = True
HERE = pathlib.Path(__file__).resolve().parent

SPHERE = "#8fb2d3"   # light blue of the 2020 clips
ARROW = "#4a4d52"    # dark grey arrows
NOTE = "#6b9bc8"     # annotation blue (H, u, D) of the 2020 clips
GREY = "#7f7f7f"     # labels and time axis
RED = "#c1272d"      # time marker
FPS = 25
FONT = "/usr/share/fonts/truetype/liberation/LiberationSans-{}.ttf"  # Arial metrics
for _d in (pathlib.Path.home() / "Library/Fonts", pathlib.Path("/Library/Fonts")):  # macOS (brew font-liberation)
    if not pathlib.Path(FONT.format("Regular")).exists() and (_d / "LiberationSans-Regular.ttf").exists():
        FONT = str(_d / "LiberationSans-{}.ttf")


def font(size, style="Regular"):
    return ImageFont.truetype(FONT.format(style), size)



# ----------------------------------------------------------------------------- cameras
def basis(view="side", elevation=0.0, azimuth=0.0):
    """Unit vectors (screen right, screen up, towards the viewer) of an orthographic camera.

    view "top": looking down -z, tilted by `elevation` degrees towards -y (0 = straight down).
    view "side": looking along +y (so -y points at the viewer), turned by `azimuth` degrees
    towards looking along +x, and raised by `elevation` degrees.
    """
    if view == "top":
        e = np.radians(elevation)
        r = np.array([1.0, 0, 0])
        u = np.array([0, np.cos(e), np.sin(e)])
        return r, u, np.cross(r, u)
    a, e = np.radians(azimuth), np.radians(elevation)
    w = np.array([-np.sin(a) * np.cos(e), -np.cos(a) * np.cos(e), np.sin(e)])
    r = np.array([np.cos(a), -np.sin(a), 0.0])
    u = np.cross(w, r)
    return r, u / np.linalg.norm(u), w


VIEWS = {"side": basis("side"), "top": basis("top"),
         # looking along the chain axis from its +x end: screen right = +y, screen up = +z
         "end": (np.array([0, 1.0, 0]), np.array([0, 0, 1.0]), np.array([1.0, 0, 0]))}


class Panel:
    """An orthographic view with a known world -> pixel map: world point `anchor` (screen
    coordinates) lands on pixel `anchor_px`; `scale` is pixels per world unit."""

    def __init__(self, cam, size, scale, anchor=(0, 0), anchor_px=None):
        w, h = size
        self.size, self.scale = size, scale
        self.r, self.u, self.w = cam
        ax, ay = anchor_px if anchor_px is not None else (w / 2, h / 2)
        cu = anchor[0] + (w / 2 - ax) / scale
        cv = anchor[1] + (ay - h / 2) / scale
        self.center = (cu, cv)
        self.pl = pv.Plotter(off_screen=True, window_size=size)
        self.pl.set_background("white")
        self.pl.enable_parallel_projection()
        focal = cu * self.r + cv * self.u
        self.pl.camera.focal_point = tuple(focal)
        self.pl.camera.position = tuple(focal + 100 * self.w)
        self.pl.camera.up = tuple(self.u)
        self.pl.camera.parallel_scale = h / 2 / scale
        self.pl.camera.clipping_range = (1, 300)
        self.pl.enable_anti_aliasing("ssaa")
        self.actors = []

    def screen(self, p):
        return float(np.dot(p, self.r)), float(np.dot(p, self.u))

    def to_px(self, p):
        """World point (x, y, z) -> pixel."""
        u, v = self.screen(p)
        w, h = self.size
        return w / 2 + (u - self.center[0]) * self.scale, h / 2 - (v - self.center[1]) * self.scale

    def draw(self, pts, vecs, radius, length, spheres=True):
        """pts, vecs: (N, 3) in world units. Returns an RGBA image with a transparent background."""
        for a in self.actors:
            self.pl.remove_actor(a)
        self.actors = []
        keep = np.linalg.norm(vecs, axis=1) > 0.5
        pts, vecs = pts[keep], vecs[keep]
        if len(pts):
            cloud = pv.PolyData(np.asarray(pts, float))
            cloud["v"] = np.asarray(vecs, float)
            if spheres and radius > 0:
                sph = cloud.glyph(geom=pv.Sphere(radius=radius, theta_resolution=28, phi_resolution=28),
                                  orient=False, scale=False)
                self.actors.append(self.pl.add_mesh(sph, color=SPHERE, smooth_shading=True,
                                                    ambient=0.35, diffuse=0.7, specular=0.15))
            arrow = pv.Arrow(start=(0, 0, 0), direction=(1, 0, 0), tip_length=0.36, tip_radius=0.13,
                             shaft_radius=0.045, scale=length, tip_resolution=28, shaft_resolution=20)
            arr = cloud.glyph(geom=arrow, orient="v", scale=False)
            self.actors.append(self.pl.add_mesh(arr, color=ARROW, smooth_shading=True, ambient=0.25,
                                                diffuse=0.8, specular=0.4, specular_power=20))
        img = self.pl.screenshot(transparent_background=True, return_img=True)
        return Image.fromarray(img).convert("RGBA")

    def close(self):
        self.pl.close()


# ----------------------------------------------------------------------------- 2D annotations
def arrow2d(d, start, end, colour=NOTE, width=7, head=22):
    d.line([start, end], fill=colour, width=width)
    v = np.subtract(end, start, dtype=float)
    v /= np.linalg.norm(v)
    n = np.array([-v[1], v[0]])
    tip = np.array(end)
    d.polygon([tuple(tip + v * head * 0.4), tuple(tip - v * head + n * head * 0.55),
               tuple(tip - v * head - n * head * 0.55)], fill=colour)


def dotted(d, start, end, colour=NOTE, width=6, step=16):
    start, end = np.array(start, float), np.array(end, float)
    n = int(np.linalg.norm(end - start) / step)
    for i in range(n + 1):
        p = start + (end - start) * i / max(n, 1)
        d.ellipse([p[0] - width / 2, p[1] - width / 2, p[0] + width / 2, p[1] + width / 2], fill=colour)


def out_of_screen(d, c, r=17, into=False, colour=NOTE):
    d.ellipse([c[0] - r, c[1] - r, c[0] + r, c[1] + r], outline=colour, width=5)
    if into:
        k = r * 0.6
        d.line([(c[0] - k, c[1] - k), (c[0] + k, c[1] + k)], fill=colour, width=5)
        d.line([(c[0] - k, c[1] + k), (c[0] + k, c[1] - k)], fill=colour, width=5)
    else:
        d.ellipse([c[0] - 5, c[1] - 5, c[0] + 5, c[1] + 5], fill=colour)


def label(d, xy, text, size=40, colour=NOTE, style="Bold", anchor="lm"):
    d.text(xy, text, fill=colour, font=font(size, style), anchor=anchor)


def label_sub(d, xy, main, sub, size=40, colour=NOTE):
    """Bold main text with a subscript, e.g. H_eff; xy is the left-middle point."""
    d.text(xy, main, fill=colour, font=font(size, "Bold"), anchor="lm")
    w = d.textlength(main, font=font(size, "Bold"))
    d.text((xy[0] + w + 2, xy[1] + size * 0.3), sub, fill=colour, font=font(int(size * 0.62), "Regular"),
           anchor="lm")


def vector_note(d, cam, vec, c, name, extra=None, kind="arrow", reach=95):
    """Draw a parameter vector (H, D, u) as seen by a camera, centred at pixel c."""
    r, u, w = cam
    su, sv = float(np.dot(vec, r)), float(np.dot(vec, u))
    if np.hypot(su, sv) < 0.5:  # mostly along the line of sight
        out_of_screen(d, c, into=np.dot(vec, w) < 0)
        label(d, (c[0] + 22, c[1] - 34), name)
    elif kind == "axis":
        dv = np.array([su, -sv]) / np.hypot(su, sv)
        dotted(d, np.array(c) - dv * reach, np.array(c) + dv * reach)
        label(d, (c[0] + dv[0] * reach + 14, c[1] + dv[1] * reach - 8), name, anchor="lb")
    else:
        dv = np.array([su, -sv]) / np.hypot(su, sv)
        arrow2d(d, tuple(np.array(c) - dv * reach * 0.8), tuple(np.array(c) + dv * reach * 0.8))
        label(d, (c[0] + dv[0] * reach * 0.8 + 10, c[1] + dv[1] * reach * 0.8 - 26), name)
    if extra:
        label(d, (c[0] + 30, c[1] + 50), extra, size=34, style="Italic")


def time_axis(d, x0, x1, y, frac):
    """The 2020 clips' time axis: 0 ... T t, with a red marker at frac = t / T."""
    xT = x0 + 0.88 * (x1 - x0)
    d.line([(x0, y), (x1, y)], fill=GREY, width=5)
    arrow2d(d, (x1 - 30, y), (x1 + 10, y), colour=GREY, width=5, head=24)
    for xx, txt in ((x0, "0"), (xT, "T")):
        d.ellipse([xx - 7, y - 7, xx + 7, y + 7], fill=GREY)
        label(d, (xx, y + 30), txt, size=34, colour=GREY, style="Italic" if txt == "T" else "Regular", anchor="mm")
    label(d, (x1 + 40, y + 6), "t", size=38, colour=GREY, style="Italic", anchor="mm")
    xm = x0 + (xT - x0) * frac
    d.ellipse([xm - 9, y - 9, xm + 9, y + 9], fill=RED)
    d.polygon([(xm - 13, y - 34), (xm + 13, y - 34), (xm, y - 14)], fill=RED)


# ----------------------------------------------------------------------------- pacing
def pace(data, kind, seconds):
    """Snapshot positions (floats) of the frames, so that every frame shows about the same amount
    of change. Single-spin clips use uniform physical time instead."""
    t = data["t"]
    if kind == "spin":
        return np.interp(np.linspace(0, t[-1], int(seconds * FPS)), t, np.arange(len(t)))
    v = np.concatenate([data["top"], data["side"]], axis=1)
    step = np.sqrt(np.mean(np.sum(np.diff(v, axis=0) ** 2, axis=2), axis=1))
    c = np.concatenate([[0], np.cumsum(step)])
    return np.interp(np.linspace(0, c[-1], int(seconds * FPS)), c, np.arange(len(c)))


def at(arr, x):
    """Normalised linear interpolation between snapshots."""
    i = int(np.floor(x))
    if i >= len(arr) - 1:
        return arr[-1]
    w = x - i
    v = (1 - w) * arr[i] + w * arr[i + 1]
    n = np.linalg.norm(v, axis=-1, keepdims=True)
    return np.where(n > 1e-9, v / np.where(n > 1e-9, n, 1), 0)


# ----------------------------------------------------------------------------- layouts
def chain_frames(name, entry, data):
    """One row of spins seen exactly from the side, with the view along the chain axis on the left
    (looking down the chain you see only its first atom, with all spins superposed), the parameter
    vectors and the time axis. Same 4.6:1 frame as the 2020 clips."""
    W, H = 2944, 640
    cam = VIEWS["side"]
    m_all = data["side"]
    n = m_all.shape[1]
    x0, x1, yc = 760, 2860, 270
    pitch_px = (x1 - x0) / (n - 0.2)
    s = pitch_px  # pixels per world unit (one spin spacing = 1)
    length = min(0.8, 180 / s)  # arrow length in spacings, at most 180 px
    panel = Panel(cam, (W, H), s, (0, 0), (x0, yc))
    end = Panel(VIEWS["end"], (W, H), 180, (0, 0), (230, yc))  # 1 world unit = 180 px
    pts = np.array([(i, 0, 0) for i in range(n)], float)
    origin = np.zeros((n, 3))
    radius = min(0.11 * pitch_px, 26)
    notes = entry.get("notes", [])
    t = data["t"]

    def frame(x):
        m = at(m_all, x)
        img = Image.new("RGBA", (W, H), "white")
        img.alpha_composite(end.draw(origin, m, radius / 180, 1.0))
        img.alpha_composite(panel.draw(pts, m, radius / s, length))
        d = ImageDraw.Draw(img)
        for vec, nm, kind, extra in notes:
            vector_note(d, cam, np.array(vec, float), (520, yc), nm, extra, kind)
        time_axis(d, x0, 2560, 575, float(np.interp(x, np.arange(len(t)), t)) / t[-1])
        return img.convert("RGB")

    return frame, lambda: (panel.close(), end.close())


def marks(d, panel, pts, m, scale):
    """Out-of-plane spins in a view from above: the usual circle with a dot (up, towards the viewer)
    or with a cross (down), fading in as the spin turns out of the plane."""
    r = 0.2 * scale
    for p, v in zip(pts, m):
        a = float(np.clip((abs(v[2]) - 0.75) / 0.2, 0, 1))
        if a == 0:
            continue
        c = panel.to_px(p)
        col = tuple(int(255 + (int(ARROW[k:k + 2], 16) - 255) * a) for k in (1, 3, 5))
        d.ellipse([c[0] - r, c[1] - r, c[0] + r, c[1] + r], fill="white", outline=col, width=max(3, int(r / 6)))
        if v[2] > 0:
            q = r * 0.28
            d.ellipse([c[0] - q, c[1] - q, c[0] + q, c[1] + q], fill=col)
        else:
            k = r * 0.62
            d.line([(c[0] - k, c[1] - k), (c[0] + k, c[1] + k)], fill=col, width=max(3, int(r / 6)))
            d.line([(c[0] - k, c[1] + k), (c[0] + k, c[1] - k)], fill=col, width=max(3, int(r / 6)))


def core_window(data, window):
    """For a periodic sample recorded on every cell: an n x n window (wrapping around the periodic
    edges) centred on the cell where m_z is lowest at the end, and the row through that cell as the
    side view. Positions are re-centred so the core sits at the origin."""
    tp = data["top_pts"]
    ux, uy = np.unique(tp[:, 0]), np.unique(tp[:, 1])
    nx, ny = len(ux), len(uy)
    top = data["top"].reshape(len(data["t"]), ny, nx, 3)
    n, step = window  # n x n spins, every step-th cell
    j, i = np.unravel_index(np.argmin(top[-1, :, :, 2]), (ny, nx))
    half = n // 2
    off = step * np.arange(-half, half + 1)
    rows, cols = (j + off) % ny, (i + off) % nx
    win = top[:, rows][:, :, cols]
    pitch = (ux[1] - ux[0]) * step
    g = (np.arange(n) - half) * pitch
    pts = np.array([(x, y, 0.0) for y in g for x in g])
    side_pts = np.column_stack([g, np.zeros(n), np.zeros(n)])
    return dict(data, top=win.reshape(len(data["t"]), n * n, 3), top_pts=pts,
                side=win[:, half], side_pts=side_pts)


# show every k-th spin of the recorded side row, so the glyphs stay large where detail is not needed
SIDE_STEP = {"14": 2}


def film_frames(name, entry, data):
    """2D textures: the top view, straight down, and below it a side view of the row on the dotted
    line. In the top view the spheres are smaller than the arrow heads: a spin pointing up shows its
    dark arrow tip, a spin pointing down a dark ring (the back of its arrow head) round a blue dot."""
    if entry.get("window"):  # periodic sample: show a window centred on the texture's core
        data = core_window(data, entry["window"])
    k = SIDE_STEP.get(name[:2], 1)
    data = dict(data, side=data["side"][:, k // 2::k], side_pts=data["side_pts"][k // 2::k])
    tp, sp = data["top_pts"], data["side_pts"]
    W = 1440
    ux, uy = np.unique(tp[:, 0]), np.unique(tp[:, 1])
    pitch = ux[1] - ux[0]
    nx, ny = len(ux), len(uy)
    top_cam = VIEWS["top"]
    s_top = W / (nx + 0.6)
    Ht = int(round(s_top * (ny * float(top_cam[1][1]) + 0.9)))
    spitch = abs(sp[1, 0] - sp[0, 0])
    s_side = W / (len(sp) + 1.0)
    Hs = int(round(s_side * 2 * 0.95 + 40))
    H = Ht + Hs + 10
    H += (-H) % 16
    c_top = np.array([(ux[0] + ux[-1]) / 2 / pitch, (uy[0] + uy[-1]) / 2 / pitch, 0])
    top = Panel(top_cam, (W, Ht), s_top, (float(np.dot(c_top, top_cam[0])), float(np.dot(c_top, top_cam[1]))))
    side = Panel(VIEWS["side"], (W, Hs), s_side, (sp[:, 0].mean() / spitch, 0), (W / 2, Hs / 2))
    tpts = np.column_stack([tp[:, 0] / pitch, tp[:, 1] / pitch, np.zeros(len(tp))])
    spts = np.column_stack([sp[:, 0] / spitch, np.zeros(len(sp)), np.zeros(len(sp))])
    a = np.array([sp[0, 0] / pitch, sp[0, 1] / pitch, 0])
    b = np.array([sp[-1, 0] / pitch, sp[-1, 1] / pitch, 0])

    def frame(x):
        mt, ms = at(data["top"], x), at(data["side"], x)
        img = Image.new("RGBA", (W, H), "white")
        d = ImageDraw.Draw(img)
        pa, pb = np.array(top.to_px(a)), np.array(top.to_px(b))
        ext = (pb - pa) / np.linalg.norm(pb - pa) * s_top * 0.45
        dotted(d, pa - ext, pb + ext, colour="#c9d6e3", width=6, step=18)
        hide = np.abs(mt[:, 2]) >= 0.95  # fully marked as up/down: no glyph under the mark
        img.alpha_composite(top.draw(tpts, np.where(hide[:, None], 0.0, mt), 0.075, 0.85), (0, 0))
        marks(ImageDraw.Draw(img), top, tpts, mt, s_top)
        img.alpha_composite(side.draw(spts, ms, 0.21, 0.85), (0, Ht + 10))
        return img.convert("RGB")

    return frame, lambda: (top.close(), side.close())


def ring_frames(name, entry, data):
    """Separate magnets on a ring, seen from above, with the time axis underneath."""
    tp = data["top_pts"]
    c = 4.0  # nm between grid cells: world unit = one cell
    pts = np.column_stack([tp[:, 0] / c, tp[:, 1] / c, np.zeros(len(tp))])
    W, Hr = 1200, 1040
    s = Hr / (2 * np.abs(pts[:, :2]).max() + 2.6)
    panel = Panel(VIEWS["top"], (W, Hr), s, (0, 0), (W / 2, Hr / 2))
    H = Hr + 112
    t = data["t"]

    def frame(x):
        img = Image.new("RGBA", (W, H), "white")
        img.alpha_composite(panel.draw(pts, at(data["top"], x), 0.17, 1.25), (0, 0))
        time_axis(ImageDraw.Draw(img), 120, 1000, Hr + 40, float(np.interp(x, np.arange(len(t)), t)) / t[-1])
        return img.convert("RGB")

    return frame, panel.close


def spin_pair(P, L):
    """A side panel and a top panel of P x P pixels for one moment of length L pixels."""
    return [Panel(VIEWS["side"], (P, P), L, (0, 0), (P / 2, P * 0.8)),
            Panel(VIEWS["top"], (P, P), L, (0, 0), (P / 2, P / 2))]


def draw_spin(panel, side, traj, i, m, L, size):
    """One moment (unit vector m) with H_eff and the path of its tip; returns an RGBA layer."""
    P = panel.size[0]
    layer = Image.new("RGBA", (P, P), (255, 255, 255, 0))
    d = ImageDraw.Draw(layer)
    tail = panel.to_px((0, 0, 0))
    if side:  # H_eff along z: an arrow in the side view
        tip = panel.to_px((0, 0, 1.25))
        arrow2d(d, tail, tip, width=max(5, L // 40), head=max(18, L // 12))
        label_sub(d, (tip[0] + 16, tip[1] + size * 0.5), "H", "eff", size=size)
    else:  # out of the screen in the top view
        out_of_screen(d, tail, r=max(22, L // 8))
        label_sub(d, (tail[0] + L * 0.13, tail[1] + L * 0.2), "H", "eff", size=size)
    trail = [panel.to_px(v) for v in traj[: i + 1: 5]]
    if len(trail) > 1:
        d.line(trail, fill="#c9d6e3", width=max(4, L // 55), joint="curve")
    layer.alpha_composite(panel.draw(np.zeros((1, 3)), m[None], 0.06, 1.0))
    return layer


def spin_frames(name, entry, data):
    """One moment and H_eff: side view (left) and top view (right), with the path of the tip."""
    P, L = 800, 360  # panel size and arrow length (px)
    panels = spin_pair(P, L)
    traj = data["top"][:, 0, :]

    def frame(x):
        i = int(min(x, len(traj) - 1))
        m = at(data["top"], x)[0]
        img = Image.new("RGBA", (2 * P, P), "white")
        for k, panel in enumerate(panels):
            img.alpha_composite(draw_spin(panel, k == 0, traj, i, m, L, 58), (k * P, 0))
        return img.convert("RGB")

    return frame, lambda: [p.close() for p in panels]


def llg_frames(name, entry, data):
    """LLG = precession + damping: three side/top pairs in one row, with "=" and "+" between them and
    a name under each pair. All three start together and use the same time."""
    P, L, gap, lab = 600, 260, 170, 90
    panels = spin_pair(P, L)
    W, H = 6 * P + 2 * gap, P + lab
    names = entry["parts"]

    def frame(x):
        i = int(min(x, len(data["t"]) - 1))
        ms = at(data["top"], x)
        img = Image.new("RGBA", (W, H), "white")
        d = ImageDraw.Draw(img)
        for k in range(3):
            x0 = k * (2 * P + gap)
            for j, panel in enumerate(panels):
                img.alpha_composite(draw_spin(panel, j == 0, data["top"][:, k, :], i, ms[k], L, 46),
                                    (x0 + j * P, 0))
            label(d, (x0 + P, P + lab / 2), names[k], size=56, colour=GREY, style="Regular", anchor="mm")
            if k < 2:
                label(d, (x0 + 2 * P + gap / 2, P / 2), "=+"[k], size=110, colour=GREY, style="Regular",
                      anchor="mm")
        return img.convert("RGB")

    return frame, lambda: [p.close() for p in panels]


def field_frames(name, entry, data):
    """A vector field M(r, t) on a grid of spins, seen from above at an angle, with the time axis.
    Used for an analytic field (no simulation), paced uniformly in time and looping."""
    tp = data["top_pts"]
    ux, uy = np.unique(tp[:, 0]), np.unique(tp[:, 1])
    pitch = ux[1] - ux[0]
    pts = np.column_stack([tp[:, 0] / pitch, tp[:, 1] / pitch, np.zeros(len(tp))])
    cam = basis("top", elevation=entry.get("elevation", 55))
    W, nx, ny = 2400, len(ux), len(uy)
    s = W / (nx + 1.2)
    Hf = int(round(s * (ny * float(cam[1][1]) + 1.3)))
    Hf += (-Hf) % 2
    c = pts.mean(axis=0)
    panel = Panel(cam, (W, Hf), s, (float(np.dot(c, cam[0])), float(np.dot(c, cam[1]))), (W / 2, Hf / 2))
    H = Hf + 110
    t = data["t"]

    def frame(x):
        img = Image.new("RGBA", (W, H), "white")
        img.alpha_composite(panel.draw(pts, at(data["top"], x), 0.16, 0.72), (0, 0))
        time_axis(ImageDraw.Draw(img), 500, 1900, Hf + 35, float(np.interp(x, np.arange(len(t)), t)) / t[-1])
        return img.convert("RGB")

    return frame, panel.close


# ----------------------------------------------------------------------------- movie
def encode(frames_dir, out):
    subprocess.run([imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-loglevel", "error", "-framerate", str(FPS),
                    "-i", str(frames_dir / "f%05d.png"),
                    "-vf", "pad=ceil(iw/16)*16:ceil(ih/16)*16:(ow-iw)/2:(oh-ih)/2:color=white,setsar=1,format=yuv420p",
                    "-c:v", "libx264", "-profile:v", "main", "-crf", "18", "-movflags", "+faststart", "-an",
                    str(out)], check=True)


def write_movie(frame, xs, out, hold=(0.8, 2.0)):
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        k = 0
        first = frame(xs[0])
        for _ in range(int(hold[0] * FPS)):
            first.save(tmp / f"f{k:05d}.png"); k += 1
        for x in xs:
            img = frame(x)
            img.save(tmp / f"f{k:05d}.png"); k += 1
        for _ in range(int(hold[1] * FPS)):
            img.save(tmp / f"f{k:05d}.png"); k += 1
        encode(tmp, out)
        first.save(out.with_suffix(".poster.png"))
        img.save(out.with_suffix(".end.png"))
    print(f"{out.relative_to(HERE.parent.parent)}: {k / FPS:.1f} s", flush=True)


LAYOUTS = {"chain": chain_frames, "film": film_frames, "spin": spin_frames, "ring": ring_frames,
           "llg": llg_frames, "field": field_frames}


def render(name, entry, frames_only=None):
    data = dict(np.load(HERE / "data" / f"{name}.npz"))
    kind = entry["kind"]
    layout = "llg" if entry.get("parts") else entry.get("display", kind)
    frame, close = LAYOUTS[layout](name, entry, data)
    seconds = 9.0 if layout == "llg" else {"spin": 6.0, "field": 8.0}.get(kind, 7.0)
    xs = pace(data, "spin" if kind == "field" else kind, seconds)
    if frames_only:  # quick look: a few frames
        imgs = [frame(xs[int(i)]) for i in np.linspace(0, len(xs) - 1, frames_only)]
        close()
        return imgs
    if kind == "field":  # a seamless loop: no hold, and the last frame (= the first) left out
        xs = xs[:-1]
    hold = {"spin": (0.6, 1.4), "field": (0, 0)}.get(kind, (0.8, 2.0))
    write_movie(frame, xs, HERE / f"{name}.mp4", hold=hold)
    close()
