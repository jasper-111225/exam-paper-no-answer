#!/usr/bin/env python3
"""
Impose an answer-free PDF onto A3 landscape sheets, two source pages side by side.

A3 landscape: 1190.55 x 841.90 pt (two A4 portrait pages fit exactly).
Source pages keep their original proportions; no scaling distortion.

Usage:
  python impose_a3.py input.pdf output.pdf [--gut 12] [--margin 8]
"""
import argparse

import fitz  # PyMuPDF

A3_W, A3_H = 1190.55, 841.90


def impose(src, dst, gut=12, margin=8):
    srcdoc = fitz.open(src)
    out = fitz.open()
    n = srcdoc.page_count
    pairs = [list(range(i, min(i + 2, n))) for i in range(0, n, 2)]

    colw = (A3_W - gut - 2 * margin) / 2
    for pair in pairs:
        page = out.new_page(width=A3_W, height=A3_H)
        slots = [
            fitz.Rect(margin, margin, margin + colw, A3_H - margin),
            fitz.Rect(margin + colw + gut, margin,
                      margin + 2 * colw + gut, A3_H - margin),
        ]
        for idx, pno in enumerate(pair):
            page.show_pdf_page(slots[idx], srcdoc, pno, keep_proportion=True)

    out.save(dst, garbage=4, deflate=True)
    print(f"saved: {dst} ({out.page_count} A3 sheets, {n} source pages)")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("dst")
    ap.add_argument("--gut", type=float, default=12, help="center gutter (pt)")
    ap.add_argument("--margin", type=float, default=8, help="outer margin (pt)")
    args = ap.parse_args()
    impose(args.src, args.dst, args.gut, args.margin)


if __name__ == "__main__":
    main()
