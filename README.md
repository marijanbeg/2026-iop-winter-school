# Micromagnetic modelling and simulation

**IOP Magnetism Winter School 2026** · 18 December 2026, 09:20–10:05 · Marijan Beg (Imperial College London)

[![Binder](https://mybinder.org/badge_logo.svg)](https://mybinder.org/v2/gh/marijanbeg/2026-iop-winter-school/HEAD?urlpath=lab/tree/notebooks/micromagnetics-demo.ipynb)
[![Open in Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/marijanbeg/2026-iop-winter-school/blob/main/notebooks/micromagnetics-demo.ipynb)

## Run the notebooks: nothing to install

Click **Binder** above. It takes 1–2 minutes to start. If Binder is busy, use **Colab**: the first cell of
the notebook installs Ubermag and OOMMF, which takes about 1–2 minutes.

| notebook | what it does | runtime |
|---|---|---|
| [`notebooks/micromagnetics-demo.ipynb`](notebooks/micromagnetics-demo.ipynb) | **Live demo.** A domain-wall pair driven by a current into a wide region turns into a skyrmion (Y. Zhou and M. Ezawa, [Nat. Commun. 5, 4652 (2014)](https://doi.org/10.1038/ncomms5652)). | < 1 min |
| [`notebooks/textures.ipynb`](notebooks/textures.ipynb) | Energy competition, as in the lecture: it gives a uniform state, a domain wall, a vortex, spirals, and a skyrmion. | ~1 min |

## Run locally

```bash
conda env create -f binder/environment.yml   # or: mamba / micromamba
conda activate iop2026-micromagnetics
jupyter lab notebooks/
```

## Slides

`slides/micromagnetics-iop2026.pptx` is the lecture deck. It is the 2020 workshop deck,
`slides/slides.pptx` (kept unchanged), with small edits made by a script:

- obsolete slides removed (organisation, licence, survey) and Part 2 cut down to the package map,
  a short skeleton and the demo;
- factual fixes, current Ubermag API, and updated links and citations; Calibri everywhere;
- equations kept as editable PowerPoint math, rebuilt from LaTeX (via pandoc) one clean box each;
- an extended demagnetisation part, with a ring of twelve cubes that close their flux;
- every animation re-simulated in one style (spheres and 3D arrows, evenly paced, with a time
  axis). Chains show a view along the chain (all spins at one point) next to the exact side view.
  2D textures show a straight-down top view (up/down spins marked) and the side row through the
  middle. Precession and damping get one clip each, and LLG one clip (LLG = precession + damping);
- six *combining energies* slides (no answers on the slides, no numbers, so they can be reordered),
  each starting from a random state: exchange with Zeeman, anisotropy, anisotropy + demag, DMI,
  demag (disk), and the 2D skyrmion case;
- dynamics beyond LLG (Zhang-Li, Slonczewski), and the drivers as separate algorithms on the same
  system: time integration, energy minimisation (conjugate gradient, initial state), eigenvalue
  solver, each with its own simulator diagram (figures from `slides/figures.py`);
- a live-demo slide with a Binder QR code.

Later edits are made by hand in PowerPoint, so `edit_deck.py` is not run again (it would undo them).
`slides/patch_deck.py` adds to the current deck in place instead: Part 0 (motivation), the animated
M(r, t) field, K_eff on the demagnetisation slide and the Ubermag website screenshot.

All simulations are in `slides/sims/`: `sims.py` defines each one (name, slide, energy terms,
sample, initial state), `data/<name>.npz` holds the recorded spins, and `<name>.mp4` is the
movie (with `<name>.poster.png` and `<name>.end.png`, its first and last frames).
`python slides/sims/sims.py list` prints what each one shows.

To rebuild it:

```bash
micromamba create -f slides/environment.yml -p .tools/env
# 1. simulate (OOMMF) and 2. render the movies; both accept names or prefixes, e.g. "13" or "chain"
micromamba run -p .tools/env python slides/sims/sims.py run
micromamba run -p .tools/env python slides/sims/sims.py render
# 3. apply the edits to the original deck
micromamba run -p .tools/env python slides/figures.py
micromamba run -p .tools/env python slides/edit_deck.py
slides/preview.sh   # PDF + contact sheets in slides/preview/ (LibreOffice)
```

`notebooks/textures.ipynb` runs similar energy combinations for students, with plots instead of movies.

## More

- Ubermag documentation and examples: <https://ubermag.github.io>
- Questions: <https://github.com/ubermag/help>
- Citing Ubermag: M. Beg, M. Lang, and H. Fangohr, *IEEE Trans. Magn.* **58**, 7300205 (2022),
  [doi:10.1109/TMAG.2021.3078896](https://doi.org/10.1109/TMAG.2021.3078896)
