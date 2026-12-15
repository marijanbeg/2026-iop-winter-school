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
| [`notebooks/textures.ipynb`](notebooks/textures.ipynb) | The five *predict → reveal* rounds from the lecture: energy competition gives a uniform state, a domain wall, a vortex, spirals, and a skyrmion. | ~1 min |

## Run locally

```bash
conda env create -f binder/environment.yml   # or: mamba / micromamba
conda activate iop2026-micromagnetics
jupyter lab notebooks/
```

## Slides

`slides/micromagnetics-iop2026.pptx` is the lecture deck. It is the 2020 workshop deck,
`slides/slides.pptx` (kept unchanged), with small edits made by a script:

- obsolete slides removed (organisation, licence, survey);
- factual fixes, current Ubermag API, and updated links and citations;
- an extended demagnetisation part;
- five *"What will we get?"* predict → reveal rounds whose movies are rendered from the simulations in
  `notebooks/textures.ipynb`, in the style of the original clips;
- a live-demo slide with Binder and Colab QR codes.

To rebuild it:

```bash
micromamba create -f slides/environment.yml -p .tools/env
# 1. record the simulations: set RECORD = True in notebooks/textures.ipynb and run it (in notebooks/)
# 2. render the movies (top view, spheres + arrows)
micromamba run -p .tools/env python slides/render3d.py movies notebooks slides/assets/sims
# 3. apply the edits to the original deck
micromamba run -p .tools/env python slides/edit_deck.py
slides/preview.sh   # PDF + contact sheets in slides/preview/ (LibreOffice)
```

## More

- Ubermag documentation and examples: <https://ubermag.github.io>
- Questions: <https://github.com/ubermag/help>
- Citing Ubermag: M. Beg, M. Lang, and H. Fangohr, *IEEE Trans. Magn.* **58**, 7300205 (2022),
  [doi:10.1109/TMAG.2021.3078896](https://doi.org/10.1109/TMAG.2021.3078896)
