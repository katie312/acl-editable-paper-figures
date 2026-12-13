"""Inspect a single-figure PDF at its intended print width, without reporting text."""
import argparse
from collections import Counter
from statistics import median

import pymupdf


def inspect(page, width_mm, threshold):
    width_pt = width_mm * 72 / 25.4
    scale = width_pt / page.rect.width
    spans = [
        span for block in page.get_text("dict", flags=0)["blocks"]
        for line in block.get("lines", [])
        for span in line["spans"] if span["text"].strip()
    ]
    print(f"Page {page.number+1} at {width_mm:g} × {page.rect.height*scale*25.4/72:.1f} mm")
    if not spans:
        print("No extractable text. Inspect outlines and raster labels visually.")
        return
    sizes = [span["size"] * scale for span in spans]
    print(f"Text size in pt (min / median / max)  {min(sizes):.2f} / {median(sizes):.2f} / {max(sizes):.2f}")
    print("Fonts and span counts", dict(Counter(span["font"] for span in spans)))
    print(f"Spans below {threshold:g} pt", sum(size < threshold for size in sizes))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf")
    parser.add_argument("--width-mm", type=float, default=160)
    parser.add_argument("--threshold", type=float, default=7.5)
    args = parser.parse_args()
    if args.width_mm <= 0 or args.threshold <= 0:
        parser.error("Width and threshold must be positive.")
    with pymupdf.open(args.pdf) as document:
        for page in document:
            inspect(page, args.width_mm, args.threshold)
