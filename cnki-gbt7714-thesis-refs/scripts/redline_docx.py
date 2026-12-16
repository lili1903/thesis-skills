#!/usr/bin/env python3
"""Mark all textual changes between two DOCX files.

Old text: red (FF0000) + strikethrough.
New text: yellow highlight.
Unchanged text: original formatting.

Usage:
    python redline_docx.py --base original.docx --current revised.docx --out marked.docx

The script preserves citation fields (w:fldChar / w:instrText), bookmarks,
run fonts/sizes/superscripts, paragraph properties and table structure.
Extra rows appended to a table are highlighted yellow in full.
"""

import argparse
import copy
import difflib
import shutil

import docx
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor
from docx.text.run import Run
from lxml import etree


def is_strike_run(r_el):
    rpr = r_el.find(qn("w:rPr"))
    if rpr is None:
        return False
    st = rpr.find(qn("w:strike"))
    if st is None:
        return False
    return (st.get(qn("w:val")) or "").lower() not in ("0", "false", "off")


def get_rpr(r_el):
    rpr = r_el.find(qn("w:rPr"))
    return copy.deepcopy(rpr) if rpr is not None else None


class Tok:
    __slots__ = ("kind", "text", "rpr", "runs")

    def __init__(self, kind, text, rpr=None, runs=None):
        self.kind = kind
        self.text = text
        self.rpr = rpr
        self.runs = runs


def parse_paragraph(par, skip_strike=False, is_base=False):
    """Parse a paragraph into text chars and atomic field groups."""
    toks = []
    field_runs = []
    depth = 0

    for ch in list(par._p):
        if ch.tag != qn("w:r"):
            continue
        r = ch
        fc = r.find(qn("w:fldChar"))

        if depth > 0 or (fc is not None and fc.get(qn("w:fldCharType")) == "begin"):
            if not is_base and skip_strike and is_strike_run(r):
                continue
            field_runs.append(copy.deepcopy(r))
            if fc is not None:
                t = fc.get(qn("w:fldCharType"))
                if t == "begin":
                    depth += 1
                elif t == "end":
                    depth -= 1
            if depth == 0:
                vis = ""
                rpr = None
                for fr in field_runs:
                    txt = "".join(t.text or "" for t in fr.findall(qn("w:t")))
                    if txt:
                        vis += txt
                        if rpr is None:
                            rpr = get_rpr(fr)
                if vis.strip():
                    toks.append(Tok("f", vis, rpr, field_runs))
                field_runs = []
            continue

        if skip_strike and is_strike_run(r):
            continue

        txt = "".join(t.text or "" for t in r.findall(qn("w:t")))
        if not txt:
            if r.find(qn("w:tab")) is not None:
                txt = "\t"
            elif r.find(qn("w:br")) is not None:
                txt = "\n"
            else:
                continue

        rpr = get_rpr(r)
        for c in txt:
            toks.append(Tok("t", c, rpr))
    return toks


def clean_rpr(rpr, mode):
    if rpr is None:
        return None
    rp = copy.deepcopy(rpr)
    for tag in ("w:highlight", "w:strike", "w:strikeDouble"):
        el = rp.find(qn(tag))
        if el is not None:
            rp.remove(el)
    col = rp.find(qn("w:color"))
    if col is not None:
        val = (col.get(qn("w:val")) or "").upper()
        if val in ("FF0000", "AUTO") or mode != "eq":
            rp.remove(col)
    return rp


def style_run(r_el, mode):
    rpr = r_el.find(qn("w:rPr"))
    if rpr is not None:
        for tag in ("w:highlight", "w:strike", "w:strikeDouble"):
            el = rpr.find(qn(tag))
            if el is not None:
                rpr.remove(el)
        col = rpr.find(qn("w:color"))
        if col is not None and (col.get(qn("w:val")) or "").upper() in ("FF0000", "AUTO"):
            rpr.remove(col)

    run = Run(r_el, None)
    if mode == "del":
        run.font.color.rgb = RGBColor(0xFF, 0, 0)
        run.font.strike = True
    elif mode == "ins":
        run.font.highlight_color = WD_COLOR_INDEX.YELLOW


def make_text_run(seg, rpr, mode, par):
    r_el = OxmlElement("w:r")
    if rpr is not None:
        r_el.append(clean_rpr(rpr, mode))
    par._p.append(r_el)
    run = Run(r_el, par)
    run.text = seg
    style_run(r_el, mode)
    return r_el


def make_field_runs(field_runs, mode, par):
    for fr in field_runs:
        r = copy.deepcopy(fr)
        rpr = r.find(qn("w:rPr"))
        if rpr is not None:
            for tag in ("w:highlight", "w:strike", "w:strikeDouble"):
                el = rpr.find(qn(tag))
                if el is not None:
                    rpr.remove(el)
            col = rpr.find(qn("w:color"))
            if col is not None and (col.get(qn("w:val")) or "").upper() == "FF0000":
                rpr.remove(col)
        par._p.append(r)
        if r.find(qn("w:t")) is not None:
            style_run(r, mode)


def rebuild_paragraph(par, base_par):
    old_toks = parse_paragraph(base_par, skip_strike=False, is_base=True)
    new_toks = parse_paragraph(par, skip_strike=True, is_base=False)

    old_key = [(t.kind, t.text) for t in old_toks]
    new_key = [(t.kind, t.text) for t in new_toks]
    if old_key == new_key:
        return False

    bm_start = [copy.deepcopy(ch) for ch in par._p if ch.tag == qn("w:bookmarkStart")]
    bm_end = [copy.deepcopy(ch) for ch in par._p if ch.tag == qn("w:bookmarkEnd")]

    for ch in list(par._p):
        if ch.tag in (qn("w:r"), qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            par._p.remove(ch)

    ppr = par._p.find(qn("w:pPr"))
    insert_idx = 1 if ppr is not None else 0
    for b in bm_start:
        par._p.insert(insert_idx, b)
        insert_idx += 1

    sm = difflib.SequenceMatcher(None, old_key, new_key, autojunk=False)

    buf = []
    buf_rpr = None
    buf_mode = None

    def flush():
        nonlocal buf, buf_rpr, buf_mode
        if buf:
            make_text_run("".join(buf), buf_rpr, buf_mode, par)
            buf = []
            buf_rpr = None
            buf_mode = None

    def add_text(ch, rpr, mode):
        nonlocal buf, buf_rpr, buf_mode
        key = etree.tostring(rpr) if rpr is not None else b""
        if buf and buf_mode == mode and (
            etree.tostring(buf_rpr) if buf_rpr is not None else b""
        ) == key:
            buf.append(ch)
        else:
            flush()
            buf = [ch]
            buf_rpr = copy.deepcopy(rpr) if rpr is not None else None
            buf_mode = mode

    def emit_old(t):
        if t.kind == "t":
            add_text(t.text, t.rpr, "del")
        else:
            flush()
            make_text_run(t.text, t.rpr, "del", par)

    def emit_new(t, mode):
        if t.kind == "t":
            add_text(t.text, t.rpr, mode)
        else:
            flush()
            make_field_runs(t.runs, mode, par)

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for t in new_toks[j1:j2]:
                emit_new(t, "eq")
        elif tag == "delete":
            for t in old_toks[i1:i2]:
                emit_old(t)
        elif tag == "insert":
            for t in new_toks[j1:j2]:
                emit_new(t, "ins")
        elif tag == "replace":
            for t in old_toks[i1:i2]:
                emit_old(t)
            for t in new_toks[j1:j2]:
                emit_new(t, "ins")
    flush()

    for b in bm_end:
        par._p.append(b)
    return True


def highlight_paragraph(par):
    for run in par.runs:
        if run.text:
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", required=True, help="original docx")
    ap.add_argument("--current", required=True, help="revised docx")
    ap.add_argument("--out", required=True, help="output marked docx")
    args = ap.parse_args()

    shutil.copy2(args.current, args.out)
    base = docx.Document(args.base)
    d = docx.Document(args.out)

    changed_paras = 0
    for bp, cp in zip(base.paragraphs, d.paragraphs):
        if rebuild_paragraph(cp, bp):
            changed_paras += 1

    changed_cells = 0
    added_rows = 0
    for tb, tc in zip(base.tables, d.tables):
        for ri in range(min(len(tb.rows), len(tc.rows))):
            base_cells = tb.rows[ri].cells
            cur_cells = tc.rows[ri].cells
            for ci in range(min(len(base_cells), len(cur_cells))):
                if rebuild_paragraph(
                    cur_cells[ci].paragraphs[0], base_cells[ci].paragraphs[0]
                ):
                    changed_cells += 1
        for ri in range(len(tb.rows), len(tc.rows)):
            added_rows += 1
            for cell in tc.rows[ri].cells:
                for p in cell.paragraphs:
                    highlight_paragraph(p)

    d.save(args.out)
    print(
        f"Saved {args.out}\n"
        f"rebuilt paragraphs={changed_paras}, cells={changed_cells}, added rows={added_rows}"
    )


if __name__ == "__main__":
    main()