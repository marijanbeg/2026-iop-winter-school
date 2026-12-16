"""Every simulation behind the lecture's animations, one named entry each.

    python slides/sims/sims.py list                 # names, slides and descriptions
    python slides/sims/sims.py run   [name ...]     # simulate -> slides/sims/data/<name>.npz
    python slides/sims/sims.py render [name ...]    # -> slides/sims/<name>.mp4 (+ .poster.png, .end.png)

Run from the repository root with the .tools env (OOMMF on PATH). With no names, all entries.

A run records the relaxation with a TimeDriver in segments of growing length (3x each), so that
the fast start is sampled as densely as the slow end. It stops once the magnetisation no longer
changes, and a final MinDriver step gives the converged state. Only the spins shown in the movie
are stored: a coarse "top" grid and one "side" row through the centre (the cross-section).
The single-spin clips (precession, damping, LLG) integrate the LLG equation of one moment directly.
"""
import argparse
import os
import pathlib
import shutil
import sys
import tempfile

import numpy as np

HERE = pathlib.Path(__file__).resolve().parent
DATA = HERE / "data"

# thin-film parameters of the 2D skyrmion sample (as in notebooks/textures.ipynb)
MS, A, D, K = 5.8e5, 15e-12, 3e-3, 0.4e6


# ----------------------------------------------------------------------------- initial states
def random_unit(rng, n):
    v = rng.normal(size=(n, 3))
    return v / np.linalg.norm(v, axis=1, keepdims=True)


CHAIN_N = 10
CHAIN_START = random_unit(np.random.default_rng(7), CHAIN_N)  # the same start for all chain clips


def chain_start(point):
    i = min(int(point[0] / 1e-9), CHAIN_N - 1)
    return tuple(CHAIN_START[i])


def random_m(seed):
    rng = np.random.default_rng(seed)
    return lambda point: 2 * rng.random(3) - 1


# ----------------------------------------------------------------------------- simulation entries
SIMS = {}


def sim(name, slide, description, **opts):
    """Register a simulation. opts: alpha, d0 (first segment length, s), t_max, top, side, side_axis."""
    def wrap(build):
        SIMS[name] = dict(build=build, slide=slide, description=description, **opts)
        return build
    return wrap


def chain(energy, n=CHAIN_N, start=CHAIN_START, pitch=1e-9, gap=False, norm=8e5, bc=""):
    """n spins in a row along x. With gap=True every other cell is empty (separate magnets)."""
    import discretisedfield as df
    import micromagneticmodel as mm
    cells = 2 * n - 1 if gap else n
    mesh = df.Mesh(p1=(0, 0, 0), p2=(cells * pitch, pitch, pitch), cell=(pitch, pitch, pitch), bc=bc)

    def value(p):
        i = min(int(p[0] / pitch), cells - 1)
        return tuple(start[i // 2 if gap else i])

    def ms(p):
        return 0 if gap and int(p[0] / pitch) % 2 else norm

    system = mm.System(name="chain")
    system.energy = energy
    system.m = df.Field(mesh, nvdim=3, value=value, norm=ms, valid="norm")
    return system


# chain clips: one row of spins seen exactly from the side (perpendicular to the chain), with the
# view along the chain axis on the left (all spins superposed, as you would see them looking down
# the chain) and a time axis
CHAIN = dict(alpha=0.5, d0=2e-13, t_max=5e-9, top=None, side=None, kind="chain")
# notes: parameter vectors drawn next to the chain: (vector, name, "arrow" or "axis", extra text)
H_Z = [((0, 0, 1), "H", "arrow", None)]
D_X = [((1, 0, 0), "D", "arrow", None)]


def _mm():
    import micromagneticmodel as mm
    return mm


@sim("01_zeeman_chain", "Zeeman", "Zeeman only (H along z): each spin turns to H on its own.",
     notes=H_Z, **CHAIN)
def _():
    return chain(_mm().Zeeman(H=(0, 0, 1e6)))


@sim("02_easy-axis-anisotropy_chain", "Easy axis uniaxial anisotropy",
     "Uniaxial anisotropy K>0, u along z: each spin goes to +z or -z, whichever is closer.",
     notes=[((0, 0, 1), "u", "axis", "K>0")], **CHAIN)
def _():
    return chain(_mm().UniaxialAnisotropy(K=1e6, u=(0, 0, 1)))


@sim("03_easy-plane-anisotropy_chain", "Easy plane uniaxial anisotropy",
     "Uniaxial anisotropy K<0, u along z: each spin falls into the xy plane.",
     notes=[((0, 0, 1), "u", "axis", "K<0")], **CHAIN)
def _():
    return chain(_mm().UniaxialAnisotropy(K=-1e6, u=(0, 0, 1)))


@sim("04_cubic-anisotropy_chain", "Cubic anisotropy",
     "Cubic anisotropy with axes x, y, z: each spin goes to its nearest axis.",
     notes=[((1, 0, 0), "u₁", "axis", None), ((0, 1, 0), "u₂", "axis", None), ((0, 0, 1), "u₃", "axis", None)],
     **CHAIN)
def _():
    return chain(_mm().CubicAnisotropy(K=1e6, u1=(1, 0, 0), u2=(0, 1, 0)))


@sim("05_exchange_chain", "(Ferromagnetic) exchange",
     "Exchange only: all spins become parallel (in a direction set by the start).", notes=[], **CHAIN)
def _():
    return chain(_mm().Exchange(A=2e-12))


@sim("06_dmi-bulk_chain", "Dzyaloshinskii-Moriya (T, O)",
     "Bulk DMI only (class T): neighbours become perpendicular (90 degrees), turning about the chain "
     "axis x, i.e. in the plane perpendicular to D.", notes=D_X, **CHAIN)
def _():
    return chain(_mm().DMI(D=3e-3, crystalclass="T"))


@sim("07_dmi-interfacial_chain", "Dzyaloshinskii-Moriya (Cnv)",
     "Interfacial DMI only (class Cnv_z): neighbours become perpendicular, turning in the xz plane "
     "(the plane of the side view); looking along the chain they all lie on a vertical line.",
     notes=[((0, -1, 0), "D", "arrow", None)], **CHAIN)
def _():
    return chain(_mm().DMI(D=3e-3, crystalclass="Cnv_z"))


RING = dict(n=12, R=18e-9, size=4e-9, cell=2e-9, seed=int(os.environ.get("RING_SEED", 1)))


def ring_centres():
    """Centres (m) of RING["n"] separate cubes on a circle in the xy plane, snapped to grid nodes so
    that each cube is exactly 2 x 2 x 2 cells."""
    c = RING["cell"]
    a = np.linspace(0, 2 * np.pi, RING["n"], endpoint=False)
    xy = np.round(RING["R"] * np.column_stack([np.cos(a), np.sin(a)]) / c) * c
    return np.column_stack([xy, np.full(len(a), RING["size"] / 2)])


@sim("08_demag_ring", "Demagnetisation: what does it do?",
     "Twelve separate 4 nm magnetic cubes on a ring, random start. Exchange acts only inside each cube "
     "(keeping it uniform); between the cubes there is only demag. Coupled only by their stray fields, they end up circulating head-to-tail around the ring: a closed "
     "loop of flux with no free magnetic charges.",
     alpha=0.5, d0=2e-12, t_max=60e-9, points=ring_centres, kind="film", display="ring")
def _():
    import discretisedfield as df
    mm = _mm()
    centres = ring_centres()
    h = RING["size"] / 2
    start = random_unit(np.random.default_rng(RING["seed"]), len(centres))
    L = RING["R"] + 3 * RING["size"]

    def which(p):
        k = np.nonzero((np.abs(centres[:, 0] - p[0]) < h) & (np.abs(centres[:, 1] - p[1]) < h))[0]
        return int(k[0]) if len(k) else -1

    mesh = df.Mesh(p1=(-L, -L, 0), p2=(L, L, RING["size"]), cell=(RING["cell"],) * 3)
    system = mm.System(name="ring")
    # exchange only keeps each cube uniform: the empty cells between the cubes carry none, so the
    # cubes interact only through their stray fields
    system.energy = mm.Exchange(A=1.3e-11) + mm.Demag()
    system.m = df.Field(mesh, nvdim=3, value=lambda p: tuple(start[which(p)]) if which(p) >= 0 else (0, 0, 1),
                        norm=lambda p: 8e5 if which(p) >= 0 else 0, valid="norm")
    return system


@sim("09_exchange-zeeman_chain", "Exchange and Zeeman",
     "Exchange + Zeeman: no conflict, all spins turn to H together.", notes=H_Z, **CHAIN)
def _():
    mm = _mm()
    return chain(mm.Exchange(A=2e-12) + mm.Zeeman(H=(0, 0, 1e6)))


HELIX_START = random_unit(np.random.default_rng(3), 12)


@sim("10_exchange-dmi-bulk_chain", "Exchange and DMI (T)",
     "Exchange + bulk DMI, 12 spins, periodic along the chain, random start: a helix turning about the "
     "chain by 30 degrees per spin, i.e. exactly one full period (D chosen so that tan(30) = D d / 2A).",
     notes=D_X, **CHAIN)
def _():
    mm = _mm()
    A_, d = 1e-11, 1e-9
    D_ = 2 * A_ * np.tan(np.radians(30)) / d
    return chain(mm.Exchange(A=A_) + mm.DMI(D=D_, crystalclass="T"), n=12, start=HELIX_START, bc="x")


FILM = dict(alpha=0.5, d0=1e-12, t_max=30e-9, kind="film")


def film(p1, p2, cell, energy, value, norm=MS, bc="", valid=None):
    import discretisedfield as df
    import micromagneticmodel as mm
    mesh = df.Mesh(p1=p1, p2=p2, cell=cell, bc=bc)
    system = mm.System(name="film")
    system.energy = energy
    kw = dict(valid=valid) if valid else {}
    system.m = df.Field(mesh, nvdim=3, value=value, norm=norm, **kw)
    return system


@sim("11_2d-sample_exchange-dmi-anisotropy-zeeman", "More complicated case in a 2D sample",
     "A 64 x 64 x 2 nm film, periodic in x and y, all four terms (H = 0.1 MA/m along z). Noisy start "
     "(random, slightly biased down in a 14 nm circle): one skyrmion in a uniform background. Sample "
     "size, field and bias chosen from a sweep (48 and 56 nm boxes let the skyrmion collapse). Shown: "
     "every second cell, centred on the skyrmion core.",
     top=(32, 32), side=32, side_axis="x", window=(15, 2), **FILM)
def _():
    mm = _mm()
    rng = np.random.default_rng(1)

    def noisy_reversed_core(p):
        bias = (0, 0, -1) if p[0] ** 2 + p[1] ** 2 < (14e-9) ** 2 else (0, 0, 1)
        return np.array(bias) + 2 * (2 * rng.random(3) - 1)

    return film((-32e-9, -32e-9, 0), (32e-9, 32e-9, 2e-9), (2e-9, 2e-9, 2e-9),
                mm.Exchange(A=A) + mm.DMI(D=D, crystalclass="T")
                + mm.UniaxialAnisotropy(K=K, u=(0, 0, 1)) + mm.Zeeman(H=(0, 0, 1e5)),
                noisy_reversed_core, bc="xy")


@sim("18_initial-state_uniform_film", "The initial state matters",
     "The same sample and energy as 11, but starting uniform (+z): it stays uniform. Only the end "
     "frame is used, next to 11's skyrmion.", top=(32, 32), side=32, side_axis="x", window=(15, 2), **FILM)
def _():
    mm = _mm()
    return film((-32e-9, -32e-9, 0), (32e-9, 32e-9, 2e-9), (2e-9, 2e-9, 2e-9),
                mm.Exchange(A=A) + mm.DMI(D=D, crystalclass="T")
                + mm.UniaxialAnisotropy(K=K, u=(0, 0, 1)) + mm.Zeeman(H=(0, 0, 1e5)), (0, 0, 1), bc="xy")


DW = dict(L=80e-9, K=0.25e6, Ms=1e6, seed=2, row=20)  # from a sweep of size, K and seed: see the README


def _dw_sample(demag):
    """The same perpendicular-anisotropy cube, with and without demagnetisation."""
    mm = _mm()
    energy = mm.Exchange(A=1e-11) + mm.UniaxialAnisotropy(K=DW["K"], u=(0, 0, 1))
    if demag:
        energy += mm.Demag()
    L = DW["L"]
    return film((0, 0, 0), (L, L, L), (4e-9, 4e-9, 4e-9), energy, random_m(DW["seed"]), norm=DW["Ms"])


ROW = dict(FILM, top=(1, 1), side=DW["row"], side_axis="x", display="chain", view="side",
           notes=[((0, 0, 1), "u", "axis", "K>0")])


@sim("12_exchange-anisotropy_cube-row", "Exchange and uniaxial anisotropy",
     "A cube with exchange + uniaxial anisotropy (easy axis z), random start: uniform. "
     "Shown: the row of spins through the middle of the cube.", **ROW)
def _():
    return _dw_sample(demag=False)


@sim("13_exchange-anisotropy-demag_cube-row", "Exchange, anisotropy and demagnetisation",
     "The same cube and start with demagnetisation added: two domains and a domain wall. "
     "Shown: the row of spins through the middle of the cube.", **ROW)
def _():
    return _dw_sample(demag=True)


@sim("14_exchange-demag_disk", "Exchange and demagnetisation",
     "Permalloy disk (200 nm wide, 20 nm thick), exchange + demag, random start: a vortex.",
     top=(11, 11), side=25, side_axis="x", **FILM)
def _():
    mm = _mm()
    return film((-100e-9, -100e-9, 0), (100e-9, 100e-9, 20e-9), (4e-9, 4e-9, 4e-9),
                mm.Exchange(A=13e-12) + mm.Demag(), random_m(1),
                norm=lambda p: 8e5 if p[0] ** 2 + p[1] ** 2 <= (100e-9) ** 2 else 0, valid="norm")


# single-spin dynamics: dm/dt for H_eff along z, integrated directly; one clip shows a side and a top view
SPIN = dict(kind="spin")


def _spin(precession, damping, alpha, turns):
    """One moment starting 50 degrees from H (along z). Returns times and unit vectors."""
    th = np.radians(50)
    m = np.array([np.sin(th), 0, np.cos(th)])
    H = np.array([0, 0, 2 * np.pi])  # time unit: one precession period
    dt = 1e-3
    ts, ms = [0.0], [m.copy()]

    def rhs(m):
        mxh = np.cross(m, H)
        return -precession * mxh / (1 + alpha ** 2) - damping * alpha / (1 + alpha ** 2) * np.cross(m, mxh)

    t = 0.0
    while t < turns - 1e-12:  # RK4
        k1 = rhs(m); k2 = rhs(m + dt / 2 * k1); k3 = rhs(m + dt / 2 * k2); k4 = rhs(m + dt * k3)
        m = m + dt / 6 * (k1 + 2 * k2 + 2 * k3 + k4)
        m /= np.linalg.norm(m)
        t += dt
        ts.append(t); ms.append(m.copy())
    return np.array(ts), np.array(ms)


@sim("15_precession_spin", "Precession",
     "Precession only (alpha = 0): the moment circles around H_eff at a fixed angle, two turns.", **SPIN)
def _():
    return _spin(1, 0, 0.0, turns=2)


@sim("16_damping_spin", "Gilbert damping",
     "Damping only: the moment turns straight towards H_eff, without circling.", **SPIN)
def _():
    return _spin(0, 1, 1.0, turns=1.2)


@sim("17_llg_spin", "Landau-Lifshitz-Gilbert equation",
     "LLG = precession + damping, alpha = 0.1, the same start and time for all three: LLG spirals in "
     "towards H_eff, precession alone circles, damping alone turns straight to H_eff.",
     parts=["LLG", "precession", "damping"], **SPIN)
def _():
    runs = [_spin(1, 1, 0.1, turns=6), _spin(1, 0, 0.1, turns=6), _spin(0, 1, 0.1, turns=6)]
    return runs[0][0], np.stack([m for _, m in runs], axis=1)


# an analytic field for the "Magnetisation field" slide: no simulation, just some M(r, t)
@sim("00_magnetisation-field", "Magnetisation field",
     "Not a simulation: an analytic field m(r, t) on a 14 x 8 grid, varying in space and in time "
     "(tilt and in-plane angle are travelling waves), periodic in t so the clip loops.",
     kind="field", elevation=40)
def _():
    nx, ny, nt = 14, 8, 401
    x, y = np.meshgrid(np.arange(nx), np.arange(ny))
    x, y = x.ravel().astype(float), y.ravel().astype(float)
    t = np.linspace(0, 1, nt)
    ms = []
    for ti in t:
        ph = 2 * np.pi * ti
        theta = 1.0 + 0.7 * np.sin(2 * np.pi * x / nx - ph) * np.cos(2 * np.pi * y / ny + ph)
        phi = 2 * np.pi * (x + 0.5 * y) / nx + ph + 0.8 * np.sin(2 * np.pi * y / ny - 2 * ph)
        ms.append(np.column_stack([np.sin(theta) * np.cos(phi), np.sin(theta) * np.sin(phi), np.cos(theta)]))
    pts = np.column_stack([x, y, np.zeros_like(x)])  # nm, one cell per nm
    return t, np.array(ms), pts


# ----------------------------------------------------------------------------- sampling and running
def grid_points(field, top, side, side_axis):
    """Positions (nm) of the top grid and of the side row, at the middle z layer."""
    pmin = np.array(field.mesh.region.pmin)
    pmax = np.array(field.mesh.region.pmax)
    zc = 0.5 * (pmin[2] + pmax[2])
    if top is None:  # a chain: every cell, top and side are the same row
        xs = field.mesh.cells[0]
        pts = np.array([(x, 0.5 * (pmin[1] + pmax[1]), zc) for x in xs])
        return pts, pts
    nx, ny = top
    xs = pmin[0] + (np.arange(nx) + 0.5) * (pmax[0] - pmin[0]) / nx
    ys = pmin[1] + (np.arange(ny) + 0.5) * (pmax[1] - pmin[1]) / ny
    toppts = np.array([(x, y, zc) for y in ys for x in xs])
    c = 0.5 * (pmin + pmax)
    if side_axis == "x":
        s = pmin[0] + (np.arange(side) + 0.5) * (pmax[0] - pmin[0]) / side
        sidepts = np.array([(x, c[1], zc) for x in s])
    else:
        s = pmin[1] + (np.arange(side) + 0.5) * (pmax[1] - pmin[1]) / side
        sidepts = np.array([(c[0], y, zc) for y in s])
    return toppts, sidepts


def probe(field, pts):
    """Unit vectors at points (nearest cell); zero where the field is empty."""
    arr = field.array
    pmin = np.array(field.mesh.region.pmin)
    cell = np.array(field.mesh.cell)
    idx = np.clip(((pts - pmin) / cell).astype(int), 0, np.array(field.mesh.n) - 1)
    v = arr[idx[:, 0], idx[:, 1], idx[:, 2]]
    n = np.linalg.norm(v, axis=1, keepdims=True)
    return np.where(n > 0, v / np.where(n > 0, n, 1), 0.0)


def run(name):
    entry = SIMS[name]
    DATA.mkdir(exist_ok=True)
    if entry["kind"] == "field":
        t, m, pts = entry["build"]()
        np.savez_compressed(DATA / f"{name}.npz", t=t, top=m.astype(np.float32), side=m.astype(np.float32),
                            top_pts=pts, side_pts=pts, side_axis="x")
        print(f"{name}: {len(t)} frames (analytic)")
        return
    if entry["kind"] == "spin":
        t, m = entry["build"]()
        m = m if m.ndim == 3 else m[:, None, :]
        np.savez_compressed(DATA / f"{name}.npz", t=t, top=m, side=m,
                            top_pts=np.zeros((1, 3)), side_pts=np.zeros((1, 3)), side_axis="x")
        print(f"{name}: {len(t)} steps")
        return
    import discretisedfield as df
    import micromagneticmodel as mm
    import oommfc as oc
    system = entry["build"]()
    side_axis = entry.get("side_axis", "x")
    work = pathlib.Path(tempfile.mkdtemp(dir=DATA, prefix="_work-"))
    cwd = pathlib.Path.cwd()
    try:
        os.chdir(work)
        system.dynamics = mm.Precession(gamma0=mm.consts.gamma0) + mm.Damping(alpha=entry["alpha"])
        if entry.get("points"):  # explicit sample points, e.g. the centres of separate magnets
            top_pts = side_pts = entry["points"]()
        else:
            top_pts, side_pts = grid_points(system.m, entry.get("top"), entry.get("side"),
                                            "x" if side_axis == "auto" else side_axis)
        if entry.get("top") is None and not entry.get("points"):  # a chain: keep only the magnetic cells
            keep = np.linalg.norm(probe(system.m, top_pts), axis=1) > 0
            top_pts = side_pts = top_pts[keep]
        rows = [side_pts]
        if side_axis == "auto":  # record rows along x and y; keep the one along which m varies
            rows.append(grid_points(system.m, entry["top"], entry["side"], "y")[1])
        all_pts = np.vstack([top_pts, *rows])
        snaps, times = [probe(system.m, all_pts)], [0.0]
        t, d, k = 0.0, entry["d0"], 0
        while t < entry["t_max"]:
            oc.TimeDriver().drive(system, t=d, n=15, verbose=0)
            drive = sorted(pathlib.Path(system.name).glob("drive-*"), key=lambda p: int(p.name.split("-")[1]))[-1]
            files = sorted(drive.glob("*Magnetization*.omf"))
            for i, f in enumerate(files):
                snaps.append(probe(df.Field.from_file(f), all_pts))
                times.append(t + d * (i + 1) / len(files))
            t += d
            change = np.sqrt(np.mean(np.sum((snaps[-1] - snaps[-len(files) - 1]) ** 2, axis=1)))
            k += 1
            print(f"  {name}: t = {t * 1e9:.4f} ns, change over the last segment {change:.2e}", flush=True)
            if change < 2e-3 and k >= 4:  # converged (after at least a few segments)
                break
            d *= 3
        oc.MinDriver().drive(system, verbose=0)
        final = probe(system.m, all_pts)
        jump = np.sqrt(np.mean(np.sum((final - snaps[-1]) ** 2, axis=1)))
        snaps.append(final)
        times.append(t)
        s = np.array(snaps)
        nt, ns = len(top_pts), len(side_pts)
        side, axis = s[:, nt:nt + ns], "x"
        if side_axis == "auto":
            sy = s[:, nt + ns:]
            if np.abs(np.diff(sy[-1], axis=0)).sum() > np.abs(np.diff(side[-1], axis=0)).sum():
                side, side_pts, axis = sy, rows[1], "y"
        np.savez_compressed(DATA / f"{name}.npz", t=np.array(times), top=s[:, :nt].astype(np.float32),
                            side=side.astype(np.float32), top_pts=top_pts * 1e9, side_pts=side_pts * 1e9,
                            side_axis=axis)
        print(f"{name}: {len(times)} snapshots up to {t * 1e9:.3f} ns; MinDriver moved it by {jump:.3f} at the end")
    finally:
        os.chdir(cwd)
        shutil.rmtree(work, ignore_errors=True)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("what", choices=["list", "run", "render"])
    ap.add_argument("names", nargs="*")
    a = ap.parse_args()
    names = [n for n in SIMS if not a.names or any(n.startswith(x) for x in a.names)]
    if a.what == "list":
        for n in names:
            print(f"{n:45s} slide '{SIMS[n]['slide']}'\n{'':45s} {SIMS[n]['description']}")
    elif a.what == "run":
        for n in names:
            run(n)
    else:
        sys.path.insert(0, str(HERE))
        import render
        for n in names:
            render.render(n, SIMS[n])
