#!/usr/bin/env python3
"""
Strip answers from an exam PDF (PyMuPDF).

Two answer sources are handled:
  1. Fill-in blanks drawn as short horizontal underlines: the characters sitting
     above each underline are removed, the underline itself is restored.
  2. Solution blocks (working, formulas, phasor diagrams, conclusions,
     non-underlined answer matrices): explicit rectangles passed in config.

Config JSON example:

{
  "src": "input.pdf",
  "dst": "output.pdf",
  "blank_pages": [0, 1],
  "blank_filter": {"min_width": 18, "max_width": 160, "y_min": 150,
                   "x_min": 120, "x_max": 540},
  "redact_rects": [[2, 120, 244, 545, 273]],
  "redact_images": true,
  "title": {
    "rect": [190, 101, 500, 126],
    "fontfile": "C:/Windows/Fonts/simhei.ttf",
    "center_x": 343.15,
    "base_y": 120,
    "lines": [{"text": "《电路分析基础》", "size": 14.1},
              {"text": "考试试卷（A）卷", "size": 18.0}]
  }
}

Usage:
  python pdf_strip.py config.json          # build answer-free PDF
  python pdf_strip.py --dump src.pdf       # inspect blanks/spans before writing config
"""
import json
import sys
import pathlib

import fitz  # PyMuPDF

DEFAULT_FILTER = {"min_width": 18, "max_width": 160, "y_min": 150,
                  "x_min": 120, "x_max": 540}


def detect_blanks(page, flt):
    """Return list of (x0, y, x1, line_width) underline strokes."""
    blanks = []
    for dr in page.get_drawings():
        r = dr["rect"]
        if dr["type"] not in ("s", "f"):
            continue
        if r.height > 2.5 or r.width < flt["min_width"] or r.width > flt["max_width"]:
            continue
        if r.y0 < flt["y_min"] or r.x0 < flt["x_min"] or r.x1 > flt["x_max"]:
            continue
        blanks.append((r.x0, r.y0, r.x1, dr.get("width") or 0.5))
    return blanks


def blank_answer_chars(page, blanks):
    """Char rectangles whose center lies over a detected blank underline."""
    rects = []
    raw = page.get_text("rawdict")
    for block in raw["blocks"]:
        if block["type"] != 0:
            continue
        for line in block["lines"]:
            for span in line["spans"]:
                for ch in span["chars"]:
                    if not ch["c"].strip():
                        continue
                    x0, y0, x1, y1 = ch["bbox"]
                    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
                    for bx0, by, bx1, _ in blanks:
                        if bx0 - 3 <= cx <= bx1 + 3 and by - 17 <= cy <= by + 4:
                            rects.append(fitz.Rect(ch["bbox"]))
                            break
    return rects


def dump(src):
    doc = fitz.open(src)
    for pno, page in enumerate(doc):
        blanks = detect_blanks(page, DEFAULT_FILTER)
        print(f"--- page {pno + 1} ({page.rect.width:.0f}x{page.rect.height:.0f}), "
              f"blanks={len(blanks)}")
        for bx0, by, bx1, bw in blanks:
            print(f"  blank [{bx0:.1f},{by:.1f},{bx1:.1f}] w={bw}")
        for block in page.get_text("dict")["blocks"]:
            if block["type"] != 0:
                continue
            for line in block["lines"]:
                for span in line["spans"]:
                    t = span["text"].strip()
                    if t:
                        b = span["bbox"]
                        print(f"    [{b[0]:.1f},{b[1]:.1f},{b[2]:.1f},{b[3]:.1f}] "
                              f"{span['size']:.1f}pt {span['font']}: {t[:70]!r}")


def strip(cfg):
    src, dst = cfg["src"], cfg["dst"]
    doc = fitz.open(src)
    flt = {**DEFAULT_FILTER, **cfg.get("blank_filter", {})}
    blank_pages = cfg.get("blank_pages", list(range(doc.page_count)))

    blank_lines = {}
    for pno in blank_pages:
        page = doc[pno]
        blanks = detect_blanks(page, flt)
        blank_lines[pno] = blanks
        for rect in blank_answer_chars(page, blanks):
            page.add_redact_annot(rect, fill=(1, 1, 1))

    for pno, x0, y0, x1, y1 in cfg.get("redact_rects", []):
        doc[pno].add_redact_annot(fitz.Rect(x0, y0, x1, y1), fill=(1, 1, 1))

    title = cfg.get("title")
    if title:
        doc[0].add_redact_annot(fitz.Rect(*title["rect"]), fill=(1, 1, 1))

    image_mode = fitz.PDF_REDACT_IMAGE_REMOVE if cfg.get("redact_images", True) \
        else fitz.PDF_REDACT_IMAGE_NONE
    for page in doc:
        page.apply_redactions(images=image_mode)

    # Restore underlines (they were erased together with the answer text).
    for pno, blanks in blank_lines.items():
        page = doc[pno]
        for bx0, by, bx1, bw in blanks:
            page.draw_line(fitz.Point(bx0, by), fitz.Point(bx1, by),
                           color=(0, 0, 0), width=bw)

    if title:
        page = doc[0]
        fontfile = title.get("fontfile")
        if fontfile and pathlib.Path(fontfile).exists():
            fontname = "STRIP_TITLE"
            page.insert_font(fontname=fontname, fontfile=fontfile)
            fontobj = fitz.Font(fontfile=fontfile)
        else:
            fontname = "china-s"
            fontobj = fitz.Font("china-s")
        lines = title["lines"]
        widths = [fontobj.text_length(ln["text"], fontsize=ln["size"]) for ln in lines]
        total = sum(widths)
        x = title.get("center_x", doc[0].rect.width / 2) - total / 2
        base = title.get("base_y", 120)
        for ln, w in zip(lines, widths):
            page.insert_text((x, base), ln["text"], fontname=fontname,
                             fontsize=ln["size"], color=(0, 0, 0))
            x += w + 0.5

    doc.subset_fonts()
    doc.save(dst, garbage=4, deflate=True)
    print(f"saved: {dst}")


def main():
    if len(sys.argv) >= 2 and sys.argv[1] == "--dump":
        dump(sys.argv[2])
        return
    with open(sys.argv[1], encoding="utf-8") as f:
        strip(json.load(f))


if __name__ == "__main__":
    main()
