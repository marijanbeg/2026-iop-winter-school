"""Render Ubermag magnetisation fields as 3D spheres + arrows, in the style of the 2020 deck's clips.

Usage (from the repo root, in the .tools env):
    python slides/render3d.py frame <file>.omf out.png --n 11
    python slides/render3d.py movies notebooks slides/assets/sims [--only round5]

The movies need the OMF snapshots that notebooks/textures.ipynb writes with RECORD = True.
"""
import argparse
import json
import pathlib
import shutil
import subprocess
import tempfile

import discretisedfield as df
import numpy as np
import imageio_ffmpeg
import pyvista as pv

pv.OFF_SCREEN = True

SPHERE = "#8fb2d3"  # light blue of the old clips
ARROW = "#4a4d52"  # dark grey arrows
RED = "#c1272d"  # deck accent red
BG = "white"


def sample(field, n, rows=None):
    """Return points and unit vectors on a coarse in-plane grid (middle z layer), skipping empty cells."""
    f = field.sel("z") if field.mesh.n[2] > 1 else field
    pmin, pmax = np.array(f.mesh.region.pmin), np.array(f.mesh.region.pmax)
    size = pmax - pmin
    nx = n if size[0] >= size[1] else max(1, round(n * size[0] / size[1]))
    ny = n if size[1] >= size[0] else max(1, round(n * size[1] / size[0]))
    if rows is not None:
        ny = rows
    xs = pmin[0] + (np.arange(nx) + 0.5) * size[0] / nx
    ys = pmin[1] + (np.arange(ny) + 0.5) * size[1] / ny
    z = 0.5 * (pmin[2] + pmax[2]) if len(pmin) == 3 else None
    pts, vecs = [], []
    for x in xs:
        for y in ys:
            v = np.asarray(f((x, y)) if z is None else f((x, y, z)))
            nv = np.linalg.norm(v)
            if nv > 1e-6:
                pts.append((x, y, 0.0))
                vecs.append(v / nv)
    spacing = min(size[0] / nx, size[1] / ny)
    return np.array(pts) / spacing, np.array(vecs)  # coordinates in units of spacing


def scene(pts, vecs, shape=(1200, 1200), elevation=90, azimuth=0, zoom=1.75, radius=0.21, tint=False, length=0.85):
    pl = pv.Plotter(off_screen=True, window_size=shape)
    pl.set_background(BG)
    cloud = pv.PolyData(pts)
    cloud["v"] = vecs
    spheres = cloud.glyph(geom=pv.Sphere(radius=radius, theta_resolution=32, phi_resolution=32), orient=False, scale=False)
    arrow = pv.Arrow(start=(0, 0, 0), direction=(1, 0, 0), tip_length=0.38, tip_radius=0.13,
                     shaft_radius=0.045, scale=length, tip_resolution=32, shaft_resolution=24)
    arrows = cloud.glyph(geom=arrow, orient="v", scale=False)
    pl.add_mesh(spheres, color=SPHERE, smooth_shading=True, ambient=0.35, diffuse=0.7, specular=0.15)
    style = dict(smooth_shading=True, ambient=0.25, diffuse=0.8, specular=0.4, specular_power=20)
    if tint:  # grey for m_z >= 0, blending to the deck's red for m_z = -1
        cloud["c"] = np.clip(-vecs[:, 2], 0, 1)
        arrows = cloud.glyph(geom=arrow, orient="v", scale=False)
        pl.add_mesh(arrows, scalars="c", cmap=[ARROW, RED], clim=(0, 1), show_scalar_bar=False, **style)
    else:
        pl.add_mesh(arrows, color=ARROW, **style)
    pl.enable_anti_aliasing("ssaa")
    c = pts.mean(axis=0)
    pl.camera.focal_point = c
    r = np.ptp(pts[:, :2], axis=0).max() + 2
    el, az = np.radians(elevation), np.radians(azimuth)
    pl.camera.position = c + 2.4 * r * np.array([np.sin(az) * np.cos(el), -np.cos(az) * np.cos(el), np.sin(el)])
    pl.camera.up = (0, 1, 0) if elevation > 89 else (0, 0, 1)
    if elevation > 89:  # top view: orthographic, so arrow tips stay on their spheres
        pl.camera.position = c + np.array([0, 0, 10 * r])
        pl.enable_parallel_projection()
        pl.reset_camera(bounds=(*cloud.bounds[:4], -1.0, 1.0))
        pl.camera.parallel_scale = 0.5 * r + 0.3
    else:
        pl.camera.view_angle = 20
        pl.reset_camera(bounds=(*cloud.bounds[:4], -1.0, 1.0))
        pl.camera.zoom(zoom)
    return pl


def frame(path, out, n=15, **kw):
    pts, vecs = sample(df.Field.from_file(path), n)
    pl = scene(pts, vecs, **kw)
    pl.screenshot(out)
    pl.close()


def snapshots(sim_dir):
    """OMF snapshots of the last recorded relax() run: initial state, time steps, then the MinDriver minimum."""
    sim_dir = pathlib.Path(sim_dir)
    drives = sorted(sim_dir.glob("drive-*"), key=lambda p: int(p.name.split("-")[1]))
    info = [json.loads((d / "info.json").read_text()) for d in drives]
    k = max(i for i, x in enumerate(info) if x["driver"] == "TimeDriver")
    assert info[k + 1]["driver"] == "MinDriver", f"{sim_dir}: no MinDriver after the TimeDriver run"
    return ([drives[k] / "m0.omf"] + sorted(drives[k].glob("*Magnetization*.omf"))
            + sorted(drives[k + 1].glob("*Magnetization*.omf")))


# per-round look: grid size n (spins along the longer side) and camera; everything else shared
ROUNDS = {
    "round1": dict(n=11),
    "round2": dict(n=17, rows=1, elevation=20, zoom=2.9, shape=(1920, 560)),
    "round3": dict(n=11),
    "round4": dict(n=16),
    "round5": dict(n=11),
}


def movie(sim_dir, out, n=11, rows=None, fps=20, hold=(0.6, 1.8), shape=(1200, 1200), **kw):
    """Render every snapshot and encode an H.264 mp4 (frame size padded to multiples of 16)."""
    files = snapshots(sim_dir)
    with tempfile.TemporaryDirectory() as tmp:
        frames = []
        for i, f in enumerate(files):
            pts, vecs = sample(df.Field.from_file(f), n, rows)
            pl = scene(pts, vecs, shape=shape, **kw)
            frames.append(pathlib.Path(tmp) / f"f{i:04d}.png")
            pl.screenshot(frames[-1])
            pl.close()
        seq = [frames[0]] * int(hold[0] * fps) + frames + [frames[-1]] * int(hold[1] * fps)
        listing = pathlib.Path(tmp) / "list.txt"
        listing.write_text("".join(f"file '{f}'\nduration {1 / fps}\n" for f in seq))
        subprocess.run([imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-loglevel", "error", "-f", "concat", "-safe", "0",
                        "-i", str(listing), "-vf", "pad=ceil(iw/16)*16:ceil(ih/16)*16:(ow-iw)/2:(oh-ih)/2:color=white,"
                        "setsar=1,format=yuv420p", "-r", str(fps), "-c:v", "libx264", "-profile:v", "main",
                        "-crf", "18", "-movflags", "+faststart", "-an", str(out)], check=True)
        shutil.copy(frames[-1], pathlib.Path(out).with_suffix(".end.png"))
        shutil.copy(frames[0], pathlib.Path(out).with_suffix(".poster.png"))
    print(f"{out}: {len(files)} snapshots")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("what", choices=["frame", "movies"])
    ap.add_argument("src", help="frame: an OMF file; movies: the notebooks/ folder")
    ap.add_argument("out", help="frame: a PNG file; movies: output folder")
    ap.add_argument("--n", type=int, default=11)
    ap.add_argument("--only", nargs="*", default=list(ROUNDS))
    a = ap.parse_args()
    if a.what == "frame":
        frame(a.src, a.out, n=a.n)
    else:
        for name in a.only:
            movie(pathlib.Path(a.src) / name, pathlib.Path(a.out) / f"{name}.mp4", **ROUNDS[name])
