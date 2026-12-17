# Micromagnetic modelling and simulation

[Marijan Beg](https://github.com/marijanbeg)<sup>1</sup>

<sup>1</sup> *Department of Earth Science and Engineering, Imperial College London, London SW7 2AZ, UK*

Lecture at the **IOP Magnetism Winter School 2026** (18 December 2026).

[![Binder](https://mybinder.org/badge_logo.svg)](https://mybinder.org/v2/gh/marijanbeg/2026-iop-winter-school/HEAD?urlpath=lab/tree/notebooks/micromagnetics-demo.ipynb)

## Live demo

[`notebooks/micromagnetics-demo.ipynb`](notebooks/micromagnetics-demo.ipynb) builds the three ingredients of a
micromagnetic simulation one by one: the initial magnetisation, the energy equation and the dynamics equation.
It then relaxes the state, runs the time driver and lets you step through the result with a time slider.
A domain-wall pair, pushed by an electric current into a wide region, turns into a skyrmion
(Y. Zhou and M. Ezawa, [Nat. Commun. **5**, 4652 (2014)](https://doi.org/10.1038/ncomms5652)).

Click **Binder** above. There is nothing to install: it starts in 1–2 minutes, and the notebook runs in under a minute.

## Slides

[`slides/micromagnetics-iop2026.pptx`](slides/micromagnetics-iop2026.pptx) (PowerPoint, 26 MB, with animations).

## Run locally

**1. Install Miniconda** (skip if you already have `conda`):

- **Windows:** download and run the installer from
  <https://www.anaconda.com/docs/getting-started/miniconda/install>, then use the
  *Anaconda Prompt* for the commands below.
- **macOS / Linux:** in a terminal (on Intel Macs use `MacOSX-x86_64`, on Linux `Linux-x86_64` or `Linux-aarch64`):

  ```bash
  curl -O https://repo.anaconda.com/miniconda/Miniconda3-latest-MacOSX-arm64.sh
  bash Miniconda3-latest-MacOSX-arm64.sh     # accept the licence, answer "yes" to initialise conda
  ```

  Then close and reopen the terminal.

**2. Get this repository, create the environment and start JupyterLab** (or use *Code → Download ZIP* above):

```bash
git clone https://github.com/marijanbeg/2026-iop-winter-school.git
cd 2026-iop-winter-school
conda env create -f binder/environment.yml   # or: mamba / micromamba
conda activate iop2026-micromagnetics
jupyter lab notebooks/
```

## Learn more

- Ubermag documentation and examples: <https://ubermag.github.io>
- Questions: <https://github.com/ubermag/help>

## How to cite

1. M. Beg, M. Lang, and H. Fangohr. Ubermag: Towards more effective micromagnetic workflows.
   [*IEEE Transactions on Magnetics* **58**, 7300205](https://doi.org/10.1109/TMAG.2021.3078896) (2022).

2. M. Beg, R. A. Pepper, and H. Fangohr. User interfaces for computational science: A domain specific language for
   OOMMF embedded in Python. [*AIP Advances* **7**, 056025](https://doi.org/10.1063/1.4977225) (2017).

## Licence

BSD 3-Clause, see [LICENSE](LICENSE).
