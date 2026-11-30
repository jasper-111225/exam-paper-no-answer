#!/usr/bin/env python3
"""
Strip answers from a .docx exam paper and lay it out as A3 landscape.

Answer removal rules (inspect the source first; adjust regex if the paper uses
other markers):
  * Paragraphs that are solution work: text starts with 解 / 【解】 / 答案 /
    【答案】 / 【解答】 / 【参考答案】 / 解析 / 【解析】 — whole paragraph deleted.
  * Inline answers: runs whose font underline is on (the answer typed on the
    blank line). Answer characters are replaced by spaces while the underline
    blank is kept.
  * Title words listed in `title_remove_words` (e.g. 答案) are deleted.

Config JSON:
{
  "src": "in.docx",
  "dst": "out.docx",
  "a3": true,
  "title_remove_words": ["答案"],
  "solution_prefixes": ["解", "【解】", "答案", "【答案】"]
}

Usage:
  python docx_strip.py config.json
"""
import json
import re
import sys

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.shared import Mm

DEFAULT_SOLUTION_PREFIXES = [
    "解", "【解】", "答案", "【答案】", "【解答】", "【参考答案】",
    "解析", "【解析】",
]


def make_sol_re(prefixes):
    # Match a paragraph whose text begins with one of the solution markers.
    alt = "|".join(re.escape(p) for p in prefixes)
    return re.compile(r"^\s*(?:" + alt + r")")


def iter_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p


def run_is_underlined(run):
    u = run.underline
    if u is None:  # inherits formatting; do not treat as answer
        return False
    if isinstance(u, bool):
        return u
    return u != 0


def blank_run(run):
    """Replace answer glyphs with spaces, keep the underline blank."""
    run.text = "".join(" " if not c.isspace() else c for c in run.text)


def main():
    with open(sys.argv[1], encoding="utf-8") as f:
        cfg = json.load(f)

    doc = Document(cfg["src"])
    sol_re = make_sol_re(cfg.get("solution_prefixes", DEFAULT_SOLUTION_PREFIXES))

    removed = 0
    for p in list(iter_paragraphs(doc)):
        text = p.text.strip()
        if sol_re.match(text):
            p._element.getparent().remove(p._element)
            removed += 1
            continue
        for run in p.runs:
            if run_is_underlined(run):
                blank_run(run)

    for word in cfg.get("title_remove_words", ["答案"]):
        for p in iter_paragraphs(doc):
            for run in p.runs:
                if word in run.text:
                    run.text = run.text.replace(word, "")

    if cfg.get("a3", True):
        for section in doc.sections:
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width = Mm(420)   # A3 landscape, 420 x 297 mm
            section.page_height = Mm(297)

    doc.save(cfg["dst"])
    print(f"saved: {cfg['dst']}; solution paragraphs removed: {removed}")


if __name__ == "__main__":
    main()
