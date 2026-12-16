"""Figures for the driver slides (energy minimisation, conjugate gradient, eigenvalue solver).

Run: python slides/figures.py  -> slides/assets/fig/*.png (used by edit_deck.py)
"""
import pathlib

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402

OUT = pathlib.Path(__file__).resolve().parent / "assets" / "fig"
GREY, BLUE, RED, LIGHT = "#838686", "#007FFF", "#AD0000", "#D0D3D3"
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


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    landscape(); cg(); eigen()
    print("figures in", OUT)
