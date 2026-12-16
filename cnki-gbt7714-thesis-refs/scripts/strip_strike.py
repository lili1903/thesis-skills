#!/usr/bin/env python3
"""Remove strikethrough (old text) runs to make a clean copy for checking.

Usage:
    python strip_strike.py --input marked.docx --out clean.docx
"""

import argparse

import docx


def strip_paragraph(par):
    for r in list(par.runs):
        if r.font.strike:
            r._r.getparent().remove(r._r)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True, help="marked docx")
    ap.add_argument("--out", required=True, help="clean docx")
    args = ap.parse_args()

    d = docx.Document(args.input)
    for p in d.paragraphs:
        strip_paragraph(p)
    for t in d.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    strip_paragraph(p)
    d.save(args.out)
    print(f"Saved clean copy: {args.out}")


if __name__ == "__main__":
    main()