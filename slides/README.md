# Slides: how they are built

[`micromagnetics-iop2026.pptx`](micromagnetics-iop2026.pptx) is the lecture deck. It is the 2020 workshop deck,
[`slides.pptx`](slides.pptx) (kept unchanged), with small edits made by a script:

- obsolete slides removed (organisation, licence, survey) and Part 2 cut down to the package map,
  a short skeleton and the demo;
- factual fixes, current Ubermag API, and updated links and citations; Calibri everywhere;
- equations kept as editable PowerPoint math, rebuilt from LaTeX (via pandoc) one clean box each;
- an extended demagnetisation part, with a ring of twelve cubes that close their flux;
- every animation re-simulated in one style (spheres and 3D arrows, evenly paced, with a time
  axis). Chains show a view along the chain (all spins at one point) next to the exact side view.
  2D textures show a straight-down top view and the side row through the middle. Precession and
  damping get one clip each, and LLG one clip (LLG = precession + damping);
- six *combining energies* slides (no answers on the slides, no numbers, so they can be reordered),
  each starting from a random state: exchange with Zeeman, anisotropy, anisotropy + demag, DMI,
  demag (disk), and the 2D skyrmion case;
- dynamics beyond LLG (Zhang-Li, Slonczewski), and the drivers as separate algorithms on the same
  system: time integration, energy minimisation (conjugate gradient, initial state), eigenvalue
  solver, each with its own simulator diagram;
- a live-demo slide with a Binder QR code.

Later edits are made by hand in PowerPoint, so [`edit_deck.py`](edit_deck.py) is not run again (it would
undo them). [`patch_deck.py`](patch_deck.py) adds to the current deck in place instead: Part 0 (motivation),
the animated M(r, t) field, K_eff on the demagnetisation slide, the Ubermag website screenshot, the email and
profile link, "Why Ubermag?" and the closing slide.

[`figures.py`](figures.py) draws the static figures: the driver slides' figures in `assets/fig/` and the
demo notebook's `../notebooks/figures/llg-simulator.png` and `sample.png`.

All simulations are in [`sims/`](sims): `sims.py` defines each one (name, slide, energy terms,
sample, initial state), `data/<name>.npz` holds the recorded spins, and `<name>.mp4` is the
movie (with `<name>.poster.png` and `<name>.end.png`, its first and last frames).
`python slides/sims/sims.py list` prints what each one shows.
[`../dev/textures.ipynb`](../dev/textures.ipynb) runs similar energy combinations, with plots
instead of movies.

## Rebuild

From the repository root:

```bash
micromamba create -f slides/environment.yml -p .tools/env
# 1. simulate (OOMMF) and 2. render the movies; both accept names or prefixes, e.g. "13" or "chain"
micromamba run -p .tools/env python slides/sims/sims.py run
micromamba run -p .tools/env python slides/sims/sims.py render
# 3. figures, then the edits to the original deck (overwrites the hand edits, see above)
micromamba run -p .tools/env python slides/figures.py
micromamba run -p .tools/env python slides/edit_deck.py
micromamba run -p .tools/env python slides/patch_deck.py
slides/preview.sh   # PDF + contact sheets in slides/preview/ (LibreOffice)
```

To swap re-rendered clips into the current deck without touching anything else, see the docstring of
`patch_deck.py` (`--refresh`).
