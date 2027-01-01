#!/usr/bin/env python3
'''
title_first.py -- put each slide's title first in reading order, without a picture covering it.

A slide's reading order is also its drawing order, so moving the title first moves it to the back,
and anything drawn under the title that overlaps it is then drawn over it. For a plain picture whose
top strip sat behind the title's filled bar, the script crops that strip off (raising the picture's
top crop by the same share of its height, moving its top down and shortening it), so the slide
looks the same. A group is judged by its pieces, and an outline around the title, such as a frame
drawn around the whole slide, hides nothing. A slide where anything else would end up over the title
is left as it is and listed, for a fix by hand: `order.py check` keeps flagging it.

Usage:
    python3 title_first.py deck.pptx [-o out.pptx] [--slide 5] [--dry-run]

It writes a new file (-o, or <deck>_titlefirst.pptx), never over an existing one, and writes nothing
with --dry-run or when no title needs moving. Slides with no title placeholder are listed
(`make_title.py` makes one); hidden slides are changed too, since a posted PowerPoint carries them,
and marked.

It crops only a rectangular picture that isn't rotated, flipped top to bottom, tiled or inset, whose
top edge and sides lie within the title's box (to within TOLERANCE of the slide's size) and which
reaches below it. Positions are as drawn: a placeholder with none of its own takes its layout's or
master's, and a rotated shape counts the whole area it turns through (drawn_box()); a shape whose
position can't be worked out leaves the slide as it is. The title's box and fill are looked up on
the slide, then on the layout's and master's title placeholders (see fix() below). A title with
no fill, or one less than MIN_OPACITY opaque, didn't hide the strip, so such a slide is left as it
is. A bar that is opaque enough but
still see-through is cropped and noted, since the bar now shows the slide background where the
strip used to show faintly.
'''
import argparse, math, os, sys
from lxml import etree
from pptx import Presentation
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import contrast, ooxml
from ooxml import A, P, local

# The elements a shape tree draws, and the fills a shape's spPr can set.
DRAWN = ('sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp', 'contentPart', 'AlternateContent')
FILLS = ('noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill')
TOLERANCE = 0.002          # share of the slide's width or height counted as "at the edge"
MIN_OPACITY = 0.8          # a bar more see-through than this is not treated as hiding the strip


def placeholder_of(el):
    '''A shape's placeholder as (type, idx), the type 'body' when unset; None if it isn't one.'''
    p = el.find('.//' + P + 'nvPr/' + P + 'ph')
    return None if p is None else (p.get('type', 'body'), p.get('idx'))


def is_title(el):
    '''Whether a shape is a title placeholder (title or ctrTitle).'''
    ph = placeholder_of(el) if el is not None and local(el) == 'sp' else None
    return ph is not None and ph[0] in ('title', 'ctrTitle')


def name(el):
    '''The shape as the report names it: its tag, id and name (pic 5 'Picture 4').'''
    c = ooxml.cnvpr(el)
    return f'{local(el)} {c.get("id")} {c.get("name")!r}' if c is not None else local(el)


def sources(slide):
    '''The layout's and master's title placeholders, nearest first.'''
    out = []
    for part in (slide.slide_layout, slide.slide_layout.slide_master):
        out += [sp for sp in part.shapes._spTree.iter(P + 'sp') if is_title(sp)][:1]
    return out


def drawn_box(el, slide):
    '''The box (x, y, w, h) on the slide that a shape covers as drawn: its own position, or for a
    placeholder with none its layout's or master's (contrast.box()), widened to hold the shape when
    it is rotated. None if its position can't be worked out.'''
    b = contrast.box(el, slide)
    xf = el.find(P + 'spPr/' + A + 'xfrm')
    if xf is None: xf = el.find(P + 'grpSpPr/' + A + 'xfrm')
    rot = int(xf.get('rot', '0')) / 60000 if xf is not None else 0
    if b is None or rot % 180 == 0: return b
    x, y, w, h = b
    c, s = abs(math.cos(math.radians(rot))), abs(math.sin(math.radians(rot)))
    nw, nh = w * c + h * s, w * s + h * c
    return x + (w - nw) / 2, y + (h - nh) / 2, nw, nh


def title_fill(title, slide):
    '''(the fill element, its opacity) the title draws with, or (None, 0) if it has none.'''
    for el in [title] + sources(slide):
        sppr = el.find(P + 'spPr')
        if sppr is None: continue
        f = next((sppr.find(A + k) for k in FILLS if sppr.find(A + k) is not None), None)
        if f is None: continue
        if local(f) == 'noFill': return None, 0
        alpha = f.find('.//' + A + 'alpha')
        return f, (int(alpha.get('val')) / 100000 if alpha is not None else 1.0)
    return None, 0


def overlaps(a, b):
    '''Whether boxes a and b, each (x, y, w, h), overlap.'''
    return a[0] < b[0] + b[2] and b[0] < a[0] + a[2] and a[1] < b[1] + b[3] and b[1] < a[1] + a[3]


def frames(el, b, bar):
    '''Whether the shape is only an outline around the title: a rectangle, its corners rounded or
    not, with no fill, text or effects, whose line passes outside the title's box all the way
    round. Drawn over the title, it hides nothing.'''
    sppr = el.find(P + 'spPr') if local(el) == 'sp' else None
    geom = sppr.find(A + 'prstGeom') if sppr is not None else None
    if geom is None or geom.get('prst') not in ('rect', 'roundRect'): return False
    if sppr.find(A + 'noFill') is None or any(len(e) for e in sppr.iter(A + 'effectLst')):
        return False
    if any((t.text or '').strip() for t in el.iter(A + 't')): return False
    if sppr.find(A + 'xfrm') is None or sppr.find(A + 'xfrm').get('rot', '0') != '0': return False
    ln = sppr.find(A + 'ln')
    line = int(ln.get('w', '9525')) if ln is not None else 9525
    short, turn = min(b[2], b[3]), 0
    if geom.get('prst') == 'roundRect':
        guide = geom.find('.//' + A + 'gd')
        try: share = int(guide.get('fmla').split()[-1]) if guide is not None else 16667
        except ValueError: return False
        turn = short * min(max(share, 0), 50000) / 100000
    for x, side in ((bar[0], 1), (bar[0] + bar[2], -1)):
        for y, end in ((bar[1], 1), (bar[1] + bar[3], -1)):
            in_x = (x - b[0]) if side == 1 else (b[0] + b[2] - x)
            in_y = (y - b[1]) if end == 1 else (b[1] + b[3] - y)
            if min(in_x, in_y) < line: return False
            if in_x < turn and in_y < turn and math.hypot(turn - in_x, turn - in_y) > turn - line:
                return False                        # in the corner that the curve cuts off
    return True


def clear_of(el, slide, bar):
    '''Whether nothing in the shape would hide any of the title. A group is judged by its pieces,
    since its own box can cover a title that none of them touches; a turned group isn't looked
    into. A piece whose position can't be worked out counts as hiding it.'''
    b = drawn_box(el, slide)
    if b is None: return False
    if local(el) == 'grpSp':
        xf = el.find(P + 'grpSpPr/' + A + 'xfrm')
        if xf is not None and xf.get('rot', '0') != '0': return not overlaps(b, bar)
        return all(clear_of(c, slide, bar) for c in el if local(c) in DRAWN)
    return not overlaps(b, bar) or frames(el, b, bar)


def croppable(pic, pbox, bar, tol_x, tol_y):
    '''Why the picture can't be cropped, or '' if it can.'''
    if local(pic) != 'pic': return 'not a picture'
    x = pic.find(P + 'spPr/' + A + 'xfrm')
    if x is not None and (x.get('rot', '0') != '0' or x.get('flipV') in ooxml.TRUE):
        return 'rotated or flipped top to bottom'
    geom = pic.find(P + 'spPr/' + A + 'prstGeom')
    if (pic.find(P + 'spPr/' + A + 'custGeom') is not None
            or (geom is not None and geom.get('prst') != 'rect')):
        return 'not a rectangle'
    fr = pic.find(P + 'blipFill/' + A + 'stretch/' + A + 'fillRect')
    if pic.find(P + 'blipFill/' + A + 'tile') is not None or (fr is not None and len(fr.attrib)):
        return 'tiled or inset image'
    px, py, pw, ph = pbox
    bx, by, bw, bh = bar
    if px < bx - tol_x or px + pw > bx + bw + tol_x:
        return 'wider than the title bar, so its top strip shows beside the bar'
    if py < by - tol_y:
        return 'starts above the title bar'
    if py + ph <= by + bh:
        return 'lies within the title bar'
    return ''


def crop_top(pic, pbox, bar):
    '''Crop off the strip of the picture behind the bar: raise its top crop and move its top edge
    down. Returns (old top crop, new top crop) in percent, and the strip's height in points.'''
    overlap = bar[1] + bar[3] - pbox[1]
    bf = pic.find(P + 'blipFill')
    src = bf.find(A + 'srcRect')
    if src is None:
        src = etree.Element(A + 'srcRect')
        bf.insert(list(bf).index(bf.find(A + 'blip')) + 1, src)
    t, b = int(src.get('t', '0')), int(src.get('b', '0'))
    new_t = t + round(overlap / pbox[3] * (100000 - t - b))
    src.set('t', str(new_t))
    x = pic.find(P + 'spPr/' + A + 'xfrm')
    x.find(A + 'off').set('y', str(pbox[1] + overlap))
    x.find(A + 'ext').set('cy', str(pbox[3] - overlap))
    return t / 1000, new_t / 1000, overlap / 12700


def fix(slide, label, dry, prs):
    '''Move the slide's title first (unless dry) and crop each picture that would then cover it;
    if anything else would cover it, leave the slide as it is. Returns (moved, the report's lines
    for the slide).'''
    tree = slide.shapes._spTree
    drawn = [c for c in tree if local(c) in DRAWN]
    # A title with an equation in it sits in a wrapper, which is what moves.
    place = next((c for c in drawn if is_title(ooxml.unwrap(c))), None)
    if place is None:
        return False, [f'{label}: no title placeholder (make_title.py makes one)']
    if drawn[0] is place:
        return False, []
    title = ooxml.unwrap(place)
    bar = contrast.box(title, slide)
    fill, opacity = title_fill(title, slide)
    tol_x, tol_y = prs.slide_width * TOLERANCE, prs.slide_height * TOLERANCE
    crops, blocked = [], []
    if bar is None:
        return False, [f'{label}: title not moved: its position couldn\'t be worked out; '
                       'put it first by hand and check it stays visible']
    for el in drawn[:drawn.index(place)]:
        covers = drawn_box(el, slide)
        if covers is None:
            blocked.append(f'{name(el)} (its position couldn\'t be worked out)'); continue
        if clear_of(el, slide, bar): continue
        b = contrast.box(el, slide)
        why = croppable(el, b, bar, tol_x, tol_y)
        if not why and fill is None: why = 'the title has no fill, so its top strip was visible'
        if not why and opacity < MIN_OPACITY: why = f'the title bar is {opacity:.0%} opaque'
        if why: blocked.append(f'{name(el)} ({why})')
        else: crops.append((el, b))
    if blocked:
        return False, [f'{label}: title not moved: it would be drawn under ' + '; '.join(blocked)
                       + '; put it first by hand and check it stays visible']
    out = [f'{label}: title moved first, ahead of {drawn.index(place)} object(s)']
    for el, b in crops:
        if dry:
            out.append(f'  would crop {name(el)} at the top'); continue
        old, new, pts = crop_top(el, b, bar)
        note = f'; the bar is {opacity:.0%} opaque, so check the bar by eye' if opacity < 1 else ''
        out.append(f'  cropped {name(el)}: top moved down {pts:.1f} pt, top crop '
                   f'{old:.1f}% -> {new:.1f}%{note}')
    if not dry:
        tree.remove(place)
        tree.insert(list(tree).index(drawn[0]), place)
    return True, out


def main():
    ap = argparse.ArgumentParser(description="Put each slide's title first in reading order, "
                                             'cropping a picture that would cover it.')
    ap.add_argument('deck')
    ap.add_argument('-o', '--out', help='the file to write (default <deck>_titlefirst.pptx)')
    ap.add_argument('--slide', type=int, help='only this slide (counted from 1)')
    ap.add_argument('--dry-run', action='store_true', help='report only; write nothing')
    a = ap.parse_args()
    out = a.out or os.path.splitext(a.deck)[0] + '_titlefirst.pptx'
    if not a.dry_run and os.path.exists(out): sys.exit(f'{out} exists; refusing to overwrite')
    prs = Presentation(a.deck)
    if a.slide is not None: ooxml.get_slide(prs, a.slide)     # stops if there is no such slide
    moved = 0
    for n, slide in enumerate(prs.slides, 1):
        if a.slide is not None and n != a.slide: continue
        label = f'slide {n}' + (' (hidden)' if ooxml.is_hidden(slide) else '')
        did, lines = fix(slide, label, a.dry_run, prs)
        moved += did
        for line in lines: print(line)
    if a.dry_run or not moved:
        print(f'{"dry run: " if a.dry_run else ""}{moved} slide(s) to change; nothing written')
        return
    prs.save(out)
    print(f'wrote {out}: title moved first on {moved} slide(s)')


if __name__ == '__main__':
    main()
