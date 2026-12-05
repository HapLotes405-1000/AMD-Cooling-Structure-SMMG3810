# -*- coding: utf-8 -*-
"""Extract the embedded figures of the course guide PDF into an empty folder.

    python -I extract_course_figs.py <course.pdf> <out_dir>
"""
import os
import sys

from pypdf import PdfReader
from PIL import Image

src, dst = sys.argv[1], sys.argv[2]
os.makedirs(dst, exist_ok=True)
reader = PdfReader(src)
for pi, page in enumerate(reader.pages, 1):
    try:
        images = list(page.images)
    except Exception as exc:      # noqa: BLE001 - report and continue
        print("page", pi, "image listing failed:", exc)
        continue
    for ii, img in enumerate(images, 1):
        name = os.path.join(dst, "p%d_img%d_%s" % (pi, ii, os.path.basename(img.name)))
        with open(name, "wb") as fh:
            fh.write(img.data)
        try:
            size = Image.open(name).size
        except Exception:         # noqa: BLE001
            size = "?"
        print("%s  %d bytes  %s" % (name, len(img.data), size))
