"""Extract and prepare media from the original 2020 deck (slides/slides.pptx).

- copies the spin-chain mp4 animations and re-encodes the .mov clips to mp4,
- writes a poster frame (PNG) for every video,
- crops key figures from a high-resolution LibreOffice render of the old deck
  (the old figures are Keynote composites, so cropping is the faithful way to
  reuse them).

Run with the project environment (see README):

    python slides/prepare_assets.py

Requires LibreOffice (`libreoffice`) and `pdftoppm` (poppler) on PATH.
"""

import pathlib
import subprocess
import tempfile
import zipfile

import imageio_ffmpeg
from PIL import Image, ImageDraw

HERE = pathlib.Path(__file__).resolve().parent
OLD = HERE / "slides.pptx"
ASSETS = HERE / "assets"
VIDEO = ASSETS / "video"
IMG = ASSETS / "img"
FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()

# old media file -> new name
VIDEOS = {
    "media1.mp4": "zeeman.mp4",
    "media2.mp4": "uniaxial-easy-axis.mp4",
    "media3.mp4": "uniaxial-easy-plane.mp4",
    "media4.mp4": "cubic.mp4",
    "media5.mp4": "exchange.mp4",
    "media6.mp4": "dmi-bulk.mp4",
    "media7.mp4": "dmi-interfacial.mp4",
    "media8.mp4": "exchange-zeeman.mp4",
    "media9.mp4": "exchange-dmi.mp4",
    "media10.mov": "relaxation-2d.mp4",
    "media11.mov": "precession-side.mp4",
    "media12.mov": "precession-top.mp4",
    "media13.mov": "damping-top.mp4",
    "media14.mov": "damping-side.mp4",
    "media15.mov": "llg-side.mp4",
    "media16.mov": "llg-top.mp4",
}

# Crops from the old deck: name -> (slide number, (x0, y0, x1, y1) in inches on
# the 26.667 x 15 in Keynote slide, [boxes to paint white, same units]).
CROPS = {
    "sample-cube": (11, (16.8, 4.7, 24.2, 12.7), []),
    "fd-discretisation": (12, (3.0, 4.3, 24.0, 11.7), []),
    "field-cube": (13, (16.0, 4.2, 24.0, 12.7), []),
    "zeeman": (15, (16.8, 3.75, 25.0, 8.4), []),
    "uniaxial": (16, (17.3, 4.0, 26.66, 10.2), []),
    "exchange": (20, (15.4, 5.6, 25.0, 9.5), []),
    "dmi-bulk": (22, (14.4, 1.9, 25.6, 10.0), [(14.4, 1.9, 16.0, 3.4)]),
    "dmi-interfacial": (23, (14.4, 2.0, 25.6, 10.0), [(14.4, 2.0, 15.6, 3.3)]),
    "demag": (24, (14.7, 3.7, 22.8, 14.2), []),
    "exchange-zeeman": (25, (2.9, 2.3, 24.0, 9.8), [(2.9, 2.3, 14.0, 3.35)]),
    "exchange-dmi": (26, (2.9, 3.4, 25.5, 10.0), []),
    "precession": (30, (15.3, 3.0, 22.8, 8.7), [(15.3, 4.5, 16.75, 6.9)]),
    "damping": (31, (17.4, 2.8, 21.8, 8.5), [(17.4, 2.8, 18.95, 4.5), (17.4, 2.8, 18.05, 4.9), (17.4, 4.4, 18.3, 4.72), (18.2, 4.3, 18.6, 4.66)]),
}
DPI = 200


def run(*cmd):
    subprocess.run(cmd, check=True, capture_output=True)


def videos():
    VIDEO.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(OLD) as z, tempfile.TemporaryDirectory() as tmp:
        for old, new in VIDEOS.items():
            src = pathlib.Path(tmp) / old
            src.write_bytes(z.read(f"ppt/media/{old}"))
            encode(src, VIDEO / new, full_range=old.endswith(".mov"))
            print("video", new)


def encode(src, dst, full_range=False):
    """Re-encode to the plainest H.264 that every player decodes the same way.

    LibreOffice (GStreamer, possibly VA-API) stretched clips whose frame size is not a
    multiple of 16, so we: keep the width <= 1920, pad (not scale) with white to
    multiples of 16, force square pixels, yuv420p, Main profile, and drop audio.
    """
    vf = []
    if full_range:  # QuickTime .mov from Keynote are full-range (yuvj420p)
        vf.append("scale=in_range=full:out_range=tv")
    vf += [
        "scale='min(1920,iw)':-2:flags=lanczos",
        "pad=ceil(iw/16)*16:ceil(ih/16)*16:(ow-iw)/2:(oh-ih)/2:color=white",
        "setsar=1",
    ]
    run(FFMPEG, "-y", "-i", str(src), "-an", "-vf", ",".join(vf), "-c:v", "libx264",
        "-profile:v", "main", "-pix_fmt", "yuv420p", "-crf", "18", "-movflags", "+faststart", str(dst))


def normalise(folder):
    """Apply `encode` in place to every mp4 in folder (used for the simulation movies)."""
    for mp4 in sorted(folder.glob("*.mp4")):
        tmp = mp4.with_suffix(".tmp.mp4")
        encode(mp4, tmp)
        tmp.replace(mp4)
        print("normalised", mp4.name)


def posters(folder):
    """Write <name>.poster.png (first frame) and <name>.end.png (last frame) for every mp4."""
    for mp4 in sorted(folder.glob("*.mp4")):
        run(FFMPEG, "-y", "-i", str(mp4), "-frames:v", "1", str(mp4.with_suffix(".poster.png")))
        run(FFMPEG, "-y", "-sseof", "-0.1", "-i", str(mp4), "-update", "1", "-frames:v", "1",
            str(mp4.with_suffix(".end.png")))


def crops():
    IMG.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(OLD) as z:
        (IMG / "ubermag-logo.png").write_bytes(z.read("ppt/media/image1.png"))
        (IMG / "cones.jpeg").write_bytes(z.read("ppt/media/image2.jpeg"))
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        # LibreOffice from snap cannot read /tmp, so convert next to the source.
        pdf_dir = HERE / "_render"
        pdf_dir.mkdir(exist_ok=True)
        pdf = pdf_dir / "slides.pdf"
        if not pdf.exists():
            run("libreoffice", "--headless", "--convert-to", "pdf", "--outdir", str(pdf_dir), str(OLD))
        for name, (page, box, erase) in CROPS.items():
            run("pdftoppm", "-r", str(DPI), "-f", str(page), "-l", str(page), "-png",
                "-singlefile", str(pdf), str(tmp / "page"))
            im = Image.open(tmp / "page.png").convert("RGB")
            draw = ImageDraw.Draw(im)
            for x0, y0, x1, y1 in erase:
                draw.rectangle([x0 * DPI, y0 * DPI, x1 * DPI, y1 * DPI], fill="white")
            x0, y0, x1, y1 = (round(v * DPI) for v in box)
            im.crop((x0, y0, x1, y1)).save(IMG / f"{name}.png")
            print("crop", name)


def demo_preview():
    """Three snapshots of the demo (DW pair -> skyrmion) for the demo slide.

    Uses the data written by executing notebooks/micromagnetics-demo.ipynb.
    """
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import micromagneticdata as mdata
    import numpy as np

    drive = mdata.Data("dw_pair_conversion", dirname=str(HERE.parent / "notebooks"))[-1]
    for k, i in enumerate([0, 60, 199]):
        f = drive[i].sel("z")
        arr = f.array
        norm = np.linalg.norm(arr, axis=-1)
        mz = np.where(norm > 0, arr[..., 2] / np.where(norm > 0, norm, 1), np.nan).T
        fig, ax = plt.subplots(figsize=(6, 2), dpi=200)
        ax.imshow(mz, origin="lower", cmap="RdBu_r", vmin=-1, vmax=1, interpolation="bilinear")
        ax.axis("off")
        fig.savefig(ASSETS / "sims" / f"demo-{k}.png", bbox_inches="tight", pad_inches=0, transparent=True)
        plt.close(fig)
        print("demo preview", k)


if __name__ == "__main__":
    videos()
    normalise(ASSETS / "sims")
    posters(VIDEO)
    posters(ASSETS / "sims")
    crops()
    demo_preview()
