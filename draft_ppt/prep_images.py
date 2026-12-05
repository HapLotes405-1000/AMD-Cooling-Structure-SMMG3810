# -*- coding: utf-8 -*-
"""Crop the panels used on slides out of the report and course-guide figures.

Panels are cropped on white gutters only; nothing inside a panel is cut.
    python prep_images.py
"""
import os

from PIL import Image

BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "assets")
DST = os.path.join(SRC, "gen")
os.makedirs(DST, exist_ok=True)

# (source, x0, y0, x1, y1, output) in pixels
CROPS = [
    # course guide Fig. 3, panel (b) only: section, flow fan -> sink -> CPU
    ("course/p4_img1_Image51.png", 690, 0, 1371, 561, "course_fig3b.png"),
    # report Fig. 4: (b) temperature slice, (c) velocity slice
    ("image5.png", 606, 0, 1166, 508, "slice_temp.png"),
    ("image5.png", 1166, 0, 1705, 508, "slice_vel.png"),
]


def main():
    for rel, x0, y0, x1, y1, name in CROPS:
        img = Image.open(os.path.join(SRC, rel)).convert("RGB")
        img.crop((x0, y0, x1, y1)).save(os.path.join(DST, name))
        print(name, (x1 - x0, y1 - y0))

    # report Fig. 3: three mesh views; split on the white gutters inside the
    # picture band (rows 40..440), below the titles and above the caption
    mesh = Image.open(os.path.join(SRC, "image4.png")).convert("L")
    w, h = mesh.size
    px = mesh.load()
    y0b, y1b = 40, 440
    col_ink = [sum(1 for y in range(y0b, y1b) if px[x, y] < 200) for x in range(w)]
    gutters, run = [], None
    for x, ink in enumerate(col_ink + [1]):
        if ink == 0 and run is None:
            run = x
        elif ink > 0 and run is not None:
            if x - run >= 30:
                gutters.append((run, x))
            run = None
    print("image4 size", (w, h), "gutters", gutters)
    panels = [(0, gutters[0][0]), (gutters[0][1], gutters[1][0]), (gutters[1][1], w)]
    colour = Image.open(os.path.join(SRC, "image4.png")).convert("RGB")
    for tag, (xa, xb) in zip("abc", panels):
        # picture band only: below the baked-in titles, above the baked-in caption
        colour.crop((xa, 34, xb, 446)).save(os.path.join(DST, "mesh_%s.png" % tag))
        print("mesh_%s.png" % tag, (xb - xa, 412))


if __name__ == "__main__":
    main()
