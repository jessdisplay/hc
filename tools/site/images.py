#!/usr/bin/env python3
"""Build the website's web-sized pictures from the masters.

The masters stay where they are (site/img/*.jpg, *.png and assets/). This
script is the only writer of site/img/w/. Run it from the repo root after a
master changes:

    python3 tools/site/images.py

Why: the page was shipping ten 1.5 MB PNGs and full-size JPEGs to phones.
WebP at two widths per picture cuts the page weight by about nine tenths
with no visible loss, and every <img> gets a real width and height so the
page does not jump while it loads.
"""
from pathlib import Path
import sys

import numpy as np
from PIL import Image

ROOT = Path(__file__).resolve().parents[2]
IMG = ROOT / "site" / "img"
OUT = IMG / "w"

# name, master, widths, options
PHOTOS = [
    ("hero", IMG / "hero-family-photo.jpg", [2600, 1400], {}),
    ("p-home", IMG / "p-home.jpg", [1800, 1000], {}),
    ("p-out", IMG / "p-out.jpg", [1800, 1000], {}),
    ("p-living", IMG / "p-living.jpg", [1800, 1000], {}),
    ("p-coord", IMG / "p-coord.jpg", [1800, 1000], {}),
    ("p-break", IMG / "p-break.jpg", [2600, 1400], {}),
    ("p-break-wide", IMG / "p-break-wide.jpg", [3168], {}),
    ("p-hero", IMG / "p-hero.jpg", [2600, 1400], {}),
    ("team", IMG / "team-photo.jpg", [1792, 1000], {}),
    ("making", IMG / "making.jpg", [2200, 1200], {}),
    # The doorway portrait carries a baked black border of about 12 px.
    ("vik", IMG / "vik-photo.jpg", [1364, 800], {"trim": 18}),
    # The cast is painted on cream paper with a deckled edge. Cut inside the
    # deckle and take the paper to white, so the page can lay it down with
    # multiply and no box shows.
    ("cast", IMG / "cast-staff.jpg", [1872, 1100],
     {"box": (64, 36, 1936, 1060), "paper": (252, 250, 238)}),
]

CUTOUTS = [
    ("gag-sheet-a", IMG / "gag-sheet-a.png", [1480, 900]),
    ("gag-sheet-b", IMG / "gag-sheet-b.png", [1480, 900]),
    ("gag-pull-a", IMG / "gag-pull-a.png", [1481, 900]),
    ("gag-pull-b", IMG / "gag-pull-b.png", [1481, 900]),
    ("gag-string-a", IMG / "gag-string-a.png", [1478, 900]),
    ("gag-string-b", IMG / "gag-string-b.png", [1478, 900]),
    ("gag-list-a", IMG / "gag-list-a.png", [1480, 900]),
    ("gag-list-b", IMG / "gag-list-b.png", [1480, 900]),
    ("gag-cord-a", IMG / "gag-cord-a.png", [1480, 900]),
    ("gag-cord-b", IMG / "gag-cord-b.png", [1480, 900]),
    ("sofa-a", IMG / "skit-5.png", [910]),
    ("sofa-b", IMG / "sofa-sip.png", [910]),
    ("vik-pose", IMG / "vik-pose.png", [520]),
    ("emblem", ROOT / "assets" / "emblem.png", [900, 360]),
]


def paper_to_white(im: Image.Image, paper) -> Image.Image:
    """Divide by the paper colour so bare paper becomes pure white."""
    a = np.asarray(im.convert("RGB")).astype(np.float32)
    a = np.clip(a / np.array(paper, dtype=np.float32), 0, 1)
    # The paper has grain. Lift everything that is nearly paper the rest of
    # the way to white, with a soft ramp so no painted edge is cut.
    m = a.min(axis=2, keepdims=True)
    t = np.clip((m - 0.86) / (0.965 - 0.86), 0, 1)
    t = t * t * (3 - 2 * t)
    a = a + (1 - a) * t
    return Image.fromarray((a * 255).round().astype(np.uint8), "RGB")


def fit(im: Image.Image, width: int) -> Image.Image:
    if im.width <= width:
        return im
    return im.resize((width, round(im.height * width / im.width)), Image.LANCZOS)


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    made = []
    for name, src, widths, opt in PHOTOS:
        if not src.exists():
            print(f"missing master: {src}", file=sys.stderr)
            return 1
        im = Image.open(src).convert("RGB")
        if "trim" in opt:
            t = opt["trim"]
            im = im.crop((t, t, im.width - t, im.height - t))
        if "box" in opt:
            im = im.crop(opt["box"])
        if "paper" in opt:
            im = paper_to_white(im, opt["paper"])
        for w in widths:
            out = OUT / f"{name}-{w}.webp"
            r = fit(im, w)
            r.save(out, "WEBP", quality=82, method=6)
            made.append((out, r.size))
    for name, src, widths in CUTOUTS:
        if not src.exists():
            print(f"missing master: {src}", file=sys.stderr)
            return 1
        im = Image.open(src).convert("RGBA")
        for w in widths:
            out = OUT / f"{name}-{w}.webp"
            r = fit(im, w)
            r.save(out, "WEBP", quality=80, alpha_quality=90, method=6)
            made.append((out, r.size))
    total = 0
    for out, size in made:
        b = out.stat().st_size
        total += b
        print(f"{out.relative_to(ROOT)}  {size[0]}x{size[1]}  {b // 1024} KB")
    print(f"{len(made)} files, {total // 1024} KB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
