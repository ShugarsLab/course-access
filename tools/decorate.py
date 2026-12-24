#!/usr/bin/env python3
'''
decorate.py -- mark shapes decorative without deleting their alt text.

Ticking "Mark as decorative" in PowerPoint deletes the shape's alt text, and unticking it doesn't
bring the text back. In the file the two are separate (the flag is an extension on the shape, the
alt text its descr attribute), so this script sets or clears the flag and never touches the alt
text. A screen reader and the exported PDF skip a decorative shape either way; unmark returns a
shape to non-decorative with its description intact. Unmark with this script rather than in
PowerPoint: what PowerPoint does with the kept text is untested.

This script has three main functions:
    mark     set the decorative flag on the shapes named; their alt text stays in the file
    unmark   clear the flag; the alt text, never removed, is read again
    sweep    mark the pieces of every group that has a description

Usage:
    python3 decorate.py mark deck.pptx --slide 12 --ids 5,9
    python3 decorate.py unmark deck.pptx --slide 12 --ids 5
    python3 decorate.py sweep deck.pptx

Shape ids are the ones `alt_audit.py` and the other tools print; shapes inside groups count.
`sweep` marks the pieces of every group that has a description, other than pieces with text of
their own: the group's description already covers them, and a screen reader would otherwise read
the arrows and boxes a figure is made of after reading the figure.

Without -o, the deck is changed in place: not while it is open in PowerPoint, and with a dated
copy in `_snapshots/` first (`guard.py`).
'''

import argparse, os, sys
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import guard
import ooxml

# The decorative flag is an Office 2017 extension on a shape's cNvPr (its name, id and description):
#   <a:extLst><a:ext uri="{C183D7F6-...}"><adec:decorative val="1"/></a:ext></a:extLst>
# DEC_NS is the namespace of adec:decorative; DEC_URI names the extension that holds it.
DEC_NS = 'http://schemas.microsoft.com/office/drawing/2017/decorative'
DEC_URI = '{C183D7F6-B498-43B3-948B-1728B52AA6E4}'


_walk = ooxml.walk                       # every shape, inside groups too


def _is_group(shape):
    '''Whether a python-pptx shape is a group (p:grpSp).'''
    return ooxml.local(shape._element) == 'grpSp'


def _cnvpr(shape):
    '''The shape's cNvPr element (its id, name and description), or None.'''
    return ooxml.cnvpr(shape._element)


def _set_flag(cnvpr, on):
    '''Set or clear the decorative flag, touching only its own extension (PowerPoint keeps others
    there, such as a16:creationId) and never the description.'''
    ext_lst = cnvpr.find(qn('a:extLst'))
    if ext_lst is not None:
        for ext in ext_lst.findall(qn('a:ext')):
            if ext.get('uri') == DEC_URI:
                ext_lst.remove(ext)
    if not on:
        if ext_lst is not None and len(ext_lst) == 0:
            cnvpr.remove(ext_lst)
        return
    if ext_lst is None:
        ext_lst = etree.SubElement(cnvpr, qn('a:extLst'))
    ext = etree.SubElement(ext_lst, qn('a:ext'))
    ext.set('uri', DEC_URI)
    etree.SubElement(ext, '{%s}decorative' % DEC_NS).set('val', '1')


def is_decorative(cnvpr):
    '''Whether the flag is set (val="1" or "true"; "0" means explicitly not decorative).'''
    return ooxml.is_decorative(cnvpr)


def mark_in(slide, shape_ids, undo=False):
    '''Set (or with undo, clear) the flag on the shapes with these ids on an open slide.
    Returns [(id, description kept)] for the shapes found.'''
    wanted = {str(i) for i in shape_ids}
    done = []
    for sh in _walk(slide.shapes):
        c = _cnvpr(sh)
        if c is None or c.get('id') not in wanted:
            continue
        _set_flag(c, not undo)
        done.append((c.get('id'), c.get('descr')))
    return done


def mark(deck, slide_no, shape_ids, out=None, undo=False):
    '''
    Primary function for marking: sets (or with undo, clears) the flag on the shapes with these ids
    on one slide and saves the deck (to out, or in place through guard.py). slide_no counts from 1.
    If any id isn't found, nothing is written. Returns [(id, description kept)].
    '''
    prs = Presentation(deck)
    done = mark_in(ooxml.get_slide(prs, slide_no), shape_ids, undo)
    missing = {str(i) for i in shape_ids} - {d[0] for d in done}
    if missing:
        raise SystemExit(f'slide {slide_no}: no shape with id {sorted(missing)}; nothing written')
    guard.save(prs, deck, out)
    return done


def sweep_in(prs):
    '''Mark decorative the pieces of every described group (a group's own description covers
    them), leaving pieces that carry text. Returns [(slide, id)] newly marked.'''
    marked = []
    for n, slide in enumerate(prs.slides, 1):
        for sh in _walk(slide.shapes):
            if not _is_group(sh):
                continue
            g = _cnvpr(sh)
            if g is None or not (g.get('descr') or '').strip() or is_decorative(g):
                continue                          # no description of its own, or skipped itself
            for child in _walk(sh.shapes):
                if getattr(child, 'has_text_frame', False) and child.text_frame.text.strip():
                    continue                      # carries text, which reads on its own
                c = _cnvpr(child)
                if c is None or is_decorative(c):
                    continue
                _set_flag(c, True)
                marked.append((n, c.get('id')))
    return marked


def sweep_group_children(deck, out=None):
    '''
    Primary function for the sweep: runs sweep_in() over the whole deck and saves it (to out, or in
    place through guard.py) if anything was marked. Returns [(slide, id)] newly marked.
    '''
    prs = Presentation(deck)
    marked = sweep_in(prs)
    if marked:
        guard.save(prs, deck, out)
    return marked


def main():
    ap = argparse.ArgumentParser(description='Mark shapes decorative without losing their alt text.')
    ap.add_argument('mode', choices=['mark', 'unmark', 'sweep'])
    ap.add_argument('deck')
    ap.add_argument('--slide', type=int)
    ap.add_argument('--ids', help='comma-separated shape ids')
    ap.add_argument('-o', '--out', help='write the result here; without it the deck is changed in place')
    a = ap.parse_args()
    if a.mode == 'sweep':
        marked = sweep_group_children(a.deck, a.out)
        for n, sid in marked:
            print(f'slide {n:>3}  shape {sid}')
        print(f'{len(marked)} piece(s) of described groups marked decorative'
              + ('' if marked else '; nothing written'))
        return
    if a.slide is None or not a.ids:
        ap.error(f'{a.mode} needs --slide and --ids')
    ids = [i.strip() for i in a.ids.split(',') if i.strip()]
    done = mark(a.deck, a.slide, ids, a.out, undo=a.mode == 'unmark')
    print(f'slide {a.slide}: {"un-marked" if a.mode == "unmark" else "marked decorative"} '
          f'{len(done)} shape(s): {[d[0] for d in done]}')
    kept = [d[0] for d in done if d[1]]
    if kept:
        print(f'   alt text kept on {kept}')


if __name__ == '__main__':
    main()
