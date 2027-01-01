#!/usr/bin/env python3
'''
cells.py -- find or empty table cells that are covered on a build slide.

A build that reveals a table a piece at a time is often made by placing an
opaque rectangle over the parts that are not meant to be visible yet. That hides
them from the eye but not from a screen reader, which reads the whole finished table
on every slide of the build, saying the answer before the class is shown it.

Splitting the table apart would fix the text, but wreck the formatting.
Emptying the covered cells does the same job and leaves the cell, its fill, its
borders and the table geometry untouched. The slide looks identical, because
the covering rectangle is still on top of it either way.

This script has two main functions:

    detect   report cells whose rectangle is hidden behind an opaque shape
             drawn later in z-order
    blank    empty the listed cells, keeping paragraph properties so the text
             can be pasted back or re-typed in the same style

Usage:
    python3 cells.py detect deck.pptx
    python3 cells.py blank deck.pptx --slide 12 --cells '1,2;2,2' -o deck_fixed.pptx
    python3 cells.py blank deck.pptx --slide 12 --table 7 --cells '1,2' -o deck_fixed.pptx

A cover counts if it is a picture, a table or chart, or a shape with an opaque fill of
its own, from the theme or from its group (ooxml.is_opaque); a rectangle drawn as an
outline around a row does not (this signals the row is highlighted, not obscured).
If a slide has more than one table, give blank() the table id that detect() printed
(--table). Without -o, blank() changes the deck in place: not while it is open in PowerPoint,
and with a dated copy in _snapshots/ first (guard.py).

Detection is geometry, not judgment: it can only see that something opaque is
on top, not whether you meant it to be. Read the report before running blank.
Tables and covers inside groups are found too, placed on the slide through the
groups' scaling; a group's own fill (grpFill) counts for the shapes that use it.
Slides count from 1; rows and columns from 0, as detect prints them.
'''

import argparse, os, sys
from lxml import etree
from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import guard
import ooxml


# XML namespace for DrawingML: includes
# tables, text, position, size, fills, and transparency
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

# XML namespace for PresentationML: includes
# slide's shape tree, the frame that holds a table, shape names, ids, and styles
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'

# Note: In the below functions, these are referenced as {{{A}}} and {{{P}}}
# The tripled braces are f-string escaping

# Office Math (M): an equation's text (m:t). A14: the wrapper PowerPoint puts an equation in (a14:m).
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'

# A cell counts as covered when the shapes over it together hide at least this share of it.
COVER_FRAC = 0.75

# The shared answers (ooxml.py): a shape's box from its own transform, placed on the slide
# through its groups; whether a shape hides what is under it (an outline doesn't: its fill
# is on its line, not the shape).
_bbox = ooxml.own_box
_to_slide = ooxml.to_slide
_is_opaque_fill = ooxml.is_opaque


def cell_text(tc):
    '''A cell's text, equations included (a:t, and m:t inside an equation; an equation's
    fallback copy, in mc:Fallback, is left out so it isn't counted twice).'''
    fallback = '{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback'
    return ''.join(t.text or '' for t in tc.iter(f'{{{A}}}t', f'{{{M}}}t')
                   if not any(a.tag == fallback for a in t.iterancestors())).strip()


def _drawn(tree):
    '''The slide's shapes in drawing order (later ones on top), looking inside groups.'''
    out = []
    def go(node):
        for k in node:
            tag = k.tag.split('}')[1]
            if tag == 'AlternateContent':
                choice = k.find('{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice')
                if choice is not None:
                    go(choice)
            elif tag == 'grpSp':
                go(k)
            elif tag in ('sp', 'pic', 'graphicFrame', 'cxnSp', 'contentPart'):
                out.append(k)
    go(tree)
    return out


def _cell_boxes(frame):
    '''-> {(row, col): (x0, y0, x1, y1)} in slide coordinates, from the table's
    position plus its column widths and row heights.'''
    box = _bbox(frame)
    tbl = frame.find(f'.//{{{A}}}tbl')
    if box is None or tbl is None:
        return {}
    x0, y0 = box[0], box[1]
    grid = [int(c.get('w')) for c in tbl.findall(f'{{{A}}}tblGrid/{{{A}}}gridCol')]
    xs, acc = [], x0
    for w in grid:
        xs.append((acc, acc + w))
        acc += w
    out, y = {}, y0
    for r, row in enumerate(tbl.findall(f'{{{A}}}tr')):
        h = int(row.get('h'))
        for c, (cx0, cx1) in enumerate(xs):
            out[(r, c)] = _to_slide(frame, (cx0, y, cx1, y + h))
        y += h
    return out


def _covered(a, boxes):
    '''Share of box a (a cell) that the boxes (shapes) cover together, from 0 to 1.'''
    inside = [(max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3])) for b in boxes]
    inside = [b for b in inside if b[0] < b[2] and b[1] < b[3]]
    xs, ys = (sorted({b[k] for b in inside} | {b[k + 2] for b in inside}) for k in (0, 1))
    hidden = sum((x1 - x0) * (y1 - y0) for x0, x1 in zip(xs, xs[1:]) for y0, y1 in zip(ys, ys[1:])
                 if any(b[0] <= x0 and x1 <= b[2] and b[1] <= y0 and y1 <= b[3] for b in inside))
    area = (a[2] - a[0]) * (a[3] - a[1])
    return hidden / area if area else 0.0


def detect(deck):
    '''
    Primary function for detecting covered cells.
    Reports them for review; does not make any changes to the file.
    Returns [(slide, shape_id, row, col, text, frac)], where shape_id is the
    table's id (what blank takes as table_id) and frac is the share of the cell
    that the shapes over it hide.
    '''
    prs = Presentation(deck)
    found = []
    for n, slide in enumerate(prs.slides, start=1):
        # The slide's shapes, inside groups too, in z-order: later ones are drawn on top.
        tree = slide._element.find(f'.//{{{P}}}cSld/{{{P}}}spTree')
        kids = _drawn(tree)
        for i, kid in enumerate(kids):
            if kid.tag != f'{{{P}}}graphicFrame' or kid.find(f'.//{{{A}}}tbl') is None:
                continue                      # not a table
            boxes = _cell_boxes(kid)
            if not boxes:
                continue
            nv = kid.find(f'.//{{{P}}}cNvPr')
            # Opaque shapes drawn after the table, so on top of it.
            later = [k for k in kids[i + 1:] if _is_opaque_fill(k)]
            tbl = kid.find(f'.//{{{A}}}tbl')
            rows = tbl.findall(f'{{{A}}}tr')
            # A cell counts as covered when the shapes over it hide at least COVER_FRAC of it
            # and the cell has text to give away.
            covers = [_to_slide(k, _bbox(k)) for k in later if _bbox(k)]
            for (r, c), cb in sorted(boxes.items()):
                frac = _covered(cb, covers)
                if frac < COVER_FRAC:
                    continue
                tc = rows[r].findall(f'{{{A}}}tc')[c]
                text = cell_text(tc)
                if text:
                    found.append((n, nv.get('id'), r, c, text, round(frac, 2)))
    return found


def blank(deck, slide_no, cells, out=None, table_id=None):
    '''
    Primary function for removing content from covered cells.
    Saves to out, or overwrites deck if out is None (after a dated copy in _snapshots/;
    refused while the deck is open in PowerPoint).

    Empty the given (row, col) cells of a table on a slide: the table whose shape id
    detect reported, or the slide's only table. Text runs, fields, line breaks and equations
    are removed; each cell is read again afterwards, and if any text is left nothing is saved.
    slide_no counts from 1; cells are 0-indexed (row, col) pairs, all checked against the
    table before anything changes.
    '''
    prs = Presentation(deck)
    slide = ooxml.get_slide(prs, slide_no)
    frames = [f for f in slide._element.iter(f'{{{P}}}graphicFrame') if f.find(f'.//{{{A}}}tbl') is not None]
    if table_id is not None:
        frames = [f for f in frames if f.find(f'.//{{{P}}}cNvPr').get('id') == str(table_id)]
    if not frames:
        raise SystemExit(f'slide {slide_no}: no table' + (f' with id {table_id}' if table_id else ''))
    if len(frames) > 1:
        raise SystemExit(f'slide {slide_no} has {len(frames)} tables: give --table with the id detect printed')
    tbl = frames[0].find(f'.//{{{A}}}tbl')
    rows = tbl.findall(f'{{{A}}}tr')
    ncols = len(tbl.findall(f'{{{A}}}tblGrid/{{{A}}}gridCol'))
    bad = [(r, c) for r, c in cells if not (0 <= r < len(rows) and 0 <= c < ncols)]
    if bad:
        raise SystemExit(f'slide {slide_no}: no cell {bad}: rows are 0 to {len(rows) - 1}, '
                         f'columns 0 to {ncols - 1}; nothing written')
    done = []
    # Remove each cell's text runs, fields, line breaks and equations; keep its paragraphs, fill
    # and borders.
    for r, c in cells:
        tc = rows[r].findall(f'{{{A}}}tc')[c]
        was = cell_text(tc)
        for para in tc.iter(f'{{{A}}}p'):
            # Runs (a:r) and fields (a:fld, such as a date or slide number) carry text; an
            # equation sits in mc:AlternateContent (live math and its fallback run), or bare as
            # a14:m.
            for run in (para.findall(f'{{{A}}}r') + para.findall(f'{{{A}}}fld')
                        + para.findall('{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent')
                        + para.findall(f'{{{A14}}}m')):
                para.remove(run)
            for br in para.findall(f'{{{A}}}br'):
                para.remove(br)
            if para.find(f'{{{A}}}endParaRPr') is None:
                etree.SubElement(para, f'{{{A}}}endParaRPr').set('dirty', '0')
        if cell_text(tc):
            raise SystemExit(f'slide {slide_no}: cell ({r},{c}) still has text after blanking '
                             f'({cell_text(tc)!r}); nothing written')
        done.append((r, c, was))
    guard.save(prs, deck, out)
    return done


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('mode', choices=['detect', 'blank'])
    ap.add_argument('deck')
    ap.add_argument('--slide', type=int)
    ap.add_argument('--table', help='the table id that detect printed, if the slide has more than one table')
    ap.add_argument('--cells', help='r,c;r,c  (0-indexed)')
    ap.add_argument('-o', '--out', help='write the result here; without it the deck is changed in place')
    a = ap.parse_args()
    if a.mode == 'detect':
        for row in detect(a.deck):
            n, sid, r, c, text, frac = row
            print(f'slide {n:>3} table {sid:>5}  cell ({r},{c})  {frac:>4}  {text!r}')
    else:
        if a.slide is None or not a.cells:
            ap.error('blank needs --slide and --cells')
        try:
            cells = [tuple(int(v) for v in pair.split(',')) for pair in a.cells.split(';') if pair.strip()]
        except ValueError:
            cells = []
        if not cells or any(len(rc) != 2 for rc in cells):
            ap.error(f'--cells takes row,column pairs separated by semicolons, such as \'1,2;2,2\' (got {a.cells!r})')
        for r, c, was in blank(a.deck, a.slide, cells, a.out, a.table):
            print(f'emptied ({r},{c}): {was!r}')
        print('saved', a.out or a.deck)


if __name__ == '__main__':
    main()
