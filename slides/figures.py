"""Figures for the driver slides (energy minimisation, conjugate gradient, eigenvalue solver).

Run: python slides/figures.py  -> slides/assets/fig/*.png (used by edit_deck.py)
                                   notebooks/figures/llg-simulator.png, sample.png (demo notebook)
"""
import pathlib

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402

OUT = pathlib.Path(__file__).resolve().parent / "assets" / "fig"
NOTEBOOKS = pathlib.Path(__file__).resolve().parents[1] / "notebooks" / "figures"
GREY, BLUE, RED, LIGHT, ORANGE, GREEN = "#838686", "#007FFF", "#AD0000", "#D0D3D3", "#F26B21", "#1E9E5A"
plt.rcParams.update({"font.family": "Carlito", "font.size": 22, "axes.edgecolor": GREY, "axes.labelcolor": GREY,
                     "xtick.color": GREY, "ytick.color": GREY, "text.color": GREY})


def landscape():
    x = np.linspace(0, 10, 800)
    E = lambda x: 0.12 * (x - 5) ** 2 + 1.1 * np.cos(1.6 * x) + 0.4 * np.sin(3.1 * x)  # noqa: E731
    fig, ax = plt.subplots(figsize=(10, 5.2))
    ax.plot(x, E(x), color=GREY, lw=4)
    dE = lambda x: (E(x + 1e-4) - E(x - 1e-4)) / 2e-4  # noqa: E731
    for x0, c in ((1.2, BLUE), (4.6, RED), (8.7, BLUE)):
        xs = [x0]
        for _ in range(400):
            xs.append(xs[-1] - 0.02 * dE(xs[-1]))
        xs = np.array(xs)
        ax.plot(xs[::40], E(xs[::40]) + 0.25, "o", color=c, alpha=0.25, ms=16)
        ax.plot([x0], [E(x0) + 0.25], "o", color=c, ms=20, mfc="white", mew=3)
        ax.plot([xs[-1]], [E(xs[-1]) + 0.25], "o", color=c, ms=20)
    ax.set_xlabel("magnetisation configuration m")
    ax.set_ylabel("energy E[m]")
    ax.set_xticks([]); ax.set_yticks([])
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    fig.tight_layout()
    fig.savefig(OUT / "energy-landscape.png", dpi=200, transparent=True)


def cg():
    A = np.array([[1.0, 0.0], [0.0, 8.0]])
    R = np.array([[np.cos(0.5), -np.sin(0.5)], [np.sin(0.5), np.cos(0.5)]])
    A = R @ A @ R.T
    f = lambda p: 0.5 * np.einsum("...i,ij,...j", p, A, p)  # noqa: E731
    x0 = np.array([-4.3, -0.6])
    # steepest descent with exact line search
    sd = [x0]
    for _ in range(14):
        g = A @ sd[-1]
        a = g @ g / (g @ A @ g)
        sd.append(sd[-1] - a * g)
    # conjugate gradient
    x, r = x0.copy(), -(A @ x0)
    d = r.copy()
    cgp = [x.copy()]
    for _ in range(2):
        a = r @ r / (d @ A @ d)
        x = x + a * d
        rn = r - a * (A @ d)
        d = rn + (rn @ rn) / (r @ r) * d
        r = rn
        cgp.append(x.copy())
    X, Y = np.meshgrid(np.linspace(-5, 5, 300), np.linspace(-3.5, 3.5, 300))
    Z = f(np.stack([X, Y], -1))
    fig, ax = plt.subplots(figsize=(10, 7))
    ax.contour(X, Y, Z, levels=np.geomspace(0.05, 60, 12), colors=LIGHT, linewidths=2)
    sd, cgp = np.array(sd), np.array(cgp)
    ax.plot(*sd.T, "-o", color=GREY, lw=3, ms=8, label="steepest descent")
    ax.plot(*cgp.T, "-o", color=BLUE, lw=4, ms=10, label="conjugate gradient")
    ax.plot([0], [0], "*", color=RED, ms=26, zorder=5)
    ax.set_aspect("equal"); ax.axis("off")
    ax.legend(loc="upper right", frameon=False)
    fig.tight_layout()
    fig.savefig(OUT / "conjugate-gradient.png", dpi=200, transparent=True)


def eigen():
    """Spin waves of a chain of n spins (exchange + field): omega_k = omega_H + c (1 - cos(k pi / n)),
    free ends -> standing waves cos(k pi (j + 1/2) / n)."""
    n = 12
    k = np.arange(n)
    w = 1.0 + 4.0 * (1 - np.cos(k * np.pi / n))
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(14, 5.4), gridspec_kw=dict(width_ratios=[1, 1.25]))
    a1.vlines(w, 0, 1, color=GREY, lw=4)
    a1.vlines(w[:3], 0, 1, color=[BLUE, RED, "#2CA02C"], lw=6)
    a1.set_xlabel("frequency ω"); a1.set_yticks([]); a1.set_ylim(0, 1.15)
    a1.set_title("eigenvalues: frequencies", color=GREY)
    j = np.arange(n)
    for kk, c, off in ((0, BLUE, 2.4), (1, RED, 0.0), (2, "#2CA02C", -2.4)):
        amp = np.cos(kk * np.pi * (j + 0.5) / n)
        a2.plot(j, off + amp, "-", color=c, lw=2, alpha=0.5)
        a2.plot(j, off + amp, "o", color=c, ms=12)
        a2.axhline(off, color=LIGHT, lw=1, zorder=0)
    a2.set_xticks([]); a2.set_yticks([]); a2.set_xlabel("spin in the chain")
    a2.set_title("eigenvectors: mode shapes δm", color=GREY)
    for a in (a1, a2):
        for s in ("top", "right", "left"):
            a.spines[s].set_visible(False)
    fig.tight_layout()
    fig.savefig(OUT / "eigenmodes.png", dpi=200, transparent=True)


def simulator():
    """The deck's "(Oversimplified) simulator: LLG" diagram, with the three ingredients numbered."""
    from matplotlib.patches import FancyArrowPatch, Rectangle
    plt.rcParams["mathtext.fontset"] = "stix"
    fig, ax = plt.subplots(figsize=(16, 7.6))
    ax.set_xlim(0, 16); ax.set_ylim(0, 7.6); ax.axis("off")

    def box(x, y, w, h, text, edge=GREY, size=30, lw=3):
        ax.add_patch(Rectangle((x, y), w, h, fill=False, ec=edge, lw=lw))
        ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=size)

    def arrow(p, q, text=None, dx=0.0, dy=0.25):
        ax.add_patch(FancyArrowPatch(p, q, arrowstyle="-|>", mutation_scale=28, color=GREY, lw=3))
        if text:
            ax.text((p[0] + q[0]) / 2 + dx, (p[1] + q[1]) / 2 + dy, text, ha="center", fontsize=24)

    def badge(x, y, n, text, colour):
        ax.text(x, y, str(n), ha="center", va="center", fontsize=22, color="white", weight="bold",
                bbox=dict(boxstyle="circle,pad=0.25", fc=colour, ec="none"))
        ax.text(x + 0.35, y, text, ha="left", va="center", fontsize=24, color=colour)

    ax.add_patch(Rectangle((0.9, 2.35), 14.6, 4.45, fill=False, ec=RED, lw=4))       # system
    ax.text(15.35, 6.25, "system", ha="right", fontsize=26, color=RED)
    box(1.6, 4.4, 1.6, 1.3, r"$\mathbf{m}$", edge=BLUE)
    box(4.6, 4.3, 3.6, 1.5, r"$w = \sum_i w_i(\mathbf{m})$", edge=RED)
    box(9.8, 4.3, 5.2, 1.5, r"$\mathbf{H}_\mathrm{eff} = -\frac{1}{\mu_0 M_\mathrm{s}}\,\frac{\delta E}{\delta \mathbf{m}}$")
    box(9.8, 2.65, 5.2, 1.3, r"$\frac{d\mathbf{m}}{dt} = f(\mathbf{H}_\mathrm{eff}, \mathbf{m})$", edge=GREEN)
    box(10.1, 0.25, 4.6, 1.5, r"$\mathbf{m} \leftarrow \mathbf{m} + \frac{d\mathbf{m}}{dt}\,\Delta t$",
        edge=ORANGE, lw=4)
    ax.text(9.8, 0.3, "driver: time integration", ha="right", fontsize=26, color=ORANGE)

    arrow((3.2, 5.05), (4.6, 5.05))
    arrow((8.2, 5.05), (9.8, 5.05))
    arrow((12.4, 4.3), (12.4, 3.95))
    arrow((12.4, 2.65), (12.4, 1.75), r"$\frac{d\mathbf{m}}{dt}$", dx=0.55, dy=-0.2)
    arrow((10.1, 1.0), (2.4, 1.0))
    arrow((2.4, 0.98), (2.4, 4.4), r"$\Delta \mathbf{m}$", dx=-0.75, dy=0.0)

    badge(1.25, 6.35, 1, "initial magnetisation", BLUE)
    badge(5.0, 6.35, 2, "energy equation", RED)
    badge(6.3, 3.3, 3, "dynamics equation", GREEN)
    fig.tight_layout(pad=0.2)
    fig.savefig(NOTEBOOKS / "llg-simulator.png", dpi=120, facecolor="white")


def sample():
    """Top view of the demo notebook's sample (nm), with the numbers used to define it."""
    from matplotlib.patches import FancyArrowPatch, Rectangle
    fig, ax = plt.subplots(figsize=(14, 6.2))
    ax.set_xlim(-14, 166); ax.set_ylim(-22, 62); ax.set_aspect("equal"); ax.axis("off")
    up, down = "#F3C9C9", "#A9CFF5"

    ax.add_patch(Rectangle((0, 0), 150, 50, fill=False, ec=LIGHT, lw=2, ls="--"))   # mesh region
    ax.add_patch(Rectangle((0, 15), 50, 20, fc=up, ec="none"))                     # narrow track
    ax.add_patch(Rectangle((50, 0), 100, 50, fc=up, ec="none"))                    # wide region
    ax.add_patch(Rectangle((30, 15), 10, 20, fc=down, ec="none"))                  # reversed domain
    ax.plot([0, 50, 50, 150, 150, 50, 50, 0, 0], [15, 15, 0, 0, 50, 50, 35, 35, 15], color=GREY, lw=3)
    ax.text(35, 25, "down", ha="center", va="center", fontsize=20, color=BLUE)
    ax.text(15, 27, "up", ha="center", va="center", fontsize=20, color=RED)
    ax.text(100, 25, "up", ha="center", va="center", fontsize=20, color=RED)
    ax.text(15, 7.5, "no material\n(Ms = 0)", ha="center", va="center", fontsize=17, color=GREY)
    ax.text(15, 42.5, "no material\n(Ms = 0)", ha="center", va="center", fontsize=17, color=GREY)
    ax.text(100, 42, "wide region", ha="center", fontsize=20, color=GREY)
    ax.text(15, 19, "narrow track", ha="center", va="center", fontsize=15, color=GREY)

    def dim(p, q, text, off, vertical=False):
        ax.add_patch(FancyArrowPatch(p, q, arrowstyle="<|-|>", mutation_scale=16, color=GREY, lw=1.5))
        x, y = (p[0] + q[0]) / 2, (p[1] + q[1]) / 2
        ax.text(x + (off if vertical else 0), y + (0 if vertical else off), text, fontsize=17,
                ha="center", va="center", rotation=90 if vertical else 0)

    dim((0, -5), (150, -5), "150 nm", -4)
    dim((0, -14), (30, -14), "30 nm", -4)
    dim((30, -14), (40, -14), "10 nm", -4)
    dim((0, 55), (50, 55), "50 nm", 4)
    dim((155, 0), (155, 50), "50 nm", 4, vertical=True)
    dim((-5, 0), (-5, 15), "15 nm", -4, vertical=True)
    dim((-5, 15), (-5, 35), "20 nm", -4, vertical=True)
    ax.plot([30, 30], [-16, 15], [40, 40], [-16, 15], color=GREY, lw=1, ls=":")
    ax.add_patch(FancyArrowPatch((58, 8), (80, 8), arrowstyle="-|>", mutation_scale=22, color=GREEN, lw=3))
    ax.text(82, 8, "current along +x (u)", va="center", fontsize=17, color=GREEN)
    ax.text(166, -18, "thickness 2 nm · cells 2 × 2 × 2 nm", ha="right", fontsize=17, color=GREY)
    fig.tight_layout(pad=0.2)
    fig.savefig(NOTEBOOKS / "sample.png", dpi=110, facecolor="white")


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    landscape(); cg(); eigen(); simulator(); sample()
    print("figures in", OUT)
