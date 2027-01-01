#!/usr/bin/env python3
'''
order.py -- check a deck's reading order, and record it so a later pass can see what changed.

A slide's reading order is the order of its objects in the file, which is also their drawing
order: PowerPoint's Reading Order Pane shows it and lets it be changed. Nothing in the file records
what the order used to be, so a pass made by hand in the pane leaves no trace unless it is written
down first. It never changes the deck.

This script has four main functions:
    check      list the slides that break the title-first or left-to-right rules, or read text
               before what sits above it (stage 4)
    snapshot   write every slide's reading order to a CSV (never over an existing one, unless --force)
    diff       say what moved, was added or was removed between a snapshot and the deck now
               (or between two snapshots)
    covered    list text that a picture or a filled shape covers now but didn't in an earlier copy
               of the deck: moving an object later in the reading order also draws it on top

Usage:
    python3 order.py check lecture.pptx
    python3 order.py snapshot lecture.pptx [-o before.csv]
    python3 order.py diff before.csv lecture.pptx
    python3 order.py diff before.csv after.csv
    python3 order.py covered before.pptx after.pptx

Decorative objects are skipped by a screen reader, so `check` leaves them out. The other rules in
stage 4 (a header before its body, the order the lecture tells it) need a person.
'''

import argparse, csv, os, sys
from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import contrast, ooxml

# XML namespaces, written in full before a tag (P + 'cNvPr'). PresentationML (P): the slide's shape
# tree, shape names and ids (cNvPr), placeholders (ph), the deck's slide ids (sldId). DrawingML (A):
# text runs (a:t), positions and sizes (xfrm), tables (tbl).
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
FIELDS = ['slide', 'slide_id', 'pos', 'shape_id', 'kind', 'name', 'has_text', 'has_alt', 'decorative']

# Side by side: tops and heights within this share of the slide's height.
PANEL_TOLERANCE = 0.05

# Same column: text boxes sharing at least this share of the narrower one's width.
COLUMN_OVERLAP = 0.6


# Text counts as covered when at least this share of its words is under one object.
COVERED = 0.1


# The shared answers (ooxml.py): an element's tag without its namespace; its cNvPr (id, name,
# description); the decorative flag.
_local = ooxml.local
_cnvpr = ooxml.cnvpr
_decorative = ooxml.is_decorative


def _kind(el):
    '''A plain name for the object: title, shape, picture, group, table, chart, connector, equation.'''
    if _local(el) == 'AlternateContent' and _kind(ooxml.unwrap(el)) == 'title':
        return 'title'                                      # a title with an equation in it
    tag = _local(el)
    if tag == 'graphicFrame':
        return 'table' if el.find('.//' + A + 'tbl') is not None else 'chart'
    if tag == 'sp' and el.find('.//' + P + 'ph') is not None and \
            el.find('.//' + P + 'ph').get('type') in ('title', 'ctrTitle'):
        return 'title'
    return {'sp': 'shape', 'pic': 'picture', 'grpSp': 'group', 'cxnSp': 'connector',
            'AlternateContent': 'equation'}.get(tag, tag)


def _box(el):
    '''(x, y, width, height) on the slide, in EMU, from the object's own transform; None if none.'''
    b = ooxml.own_box(el)
    return (b[0], b[1], b[2] - b[0], b[3] - b[1]) if b else None


def objects(slide):
    '''The slide's top-level objects in reading order.'''
    tree = slide._element.find(P + 'cSld/' + P + 'spTree')
    return [el for el in tree if _local(el) not in ('nvGrpSpPr', 'grpSpPr') and _cnvpr(el) is not None]


def rows(deck):
    '''One row per top-level object on every slide, in reading order: the snapshot's columns
    (FIELDS). Slides count from 1; pos counts from 1 within a slide.'''
    prs = Presentation(deck)
    ids = [s.get('id') for s in prs.part._element.iter(P + 'sldId')]
    out = []
    for n, slide in enumerate(prs.slides, 1):
        for pos, el in enumerate(objects(slide), 1):
            c = _cnvpr(el)
            text = ''.join(t.text or '' for t in el.iter(A + 't')).strip()
            out.append({'slide': n, 'slide_id': ids[n - 1] if n <= len(ids) else '', 'pos': pos,
                        'shape_id': c.get('id'), 'kind': _kind(el), 'name': (c.get('name') or '')[:60],
                        'has_text': 'y' if text else '', 'has_alt': 'y' if (c.get('descr') or '').strip() else '',
                        'decorative': 'y' if _decorative(c) else ''})
    return out


def _is_above(b, a):
    '''Whether box b ends above the top of box a, in the same column.'''
    shared = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    return b[1] + b[3] <= a[1] and shared >= COLUMN_OVERLAP * min(a[2], b[2]) > 0


def check(deck):
    '''
    Primary function for check: the slides that break stage 4's rules. Reports only; does
    not change the file. Returns [(slide, problem)], slides counted from 1; a hidden slide is
    checked too, since a posted PowerPoint carries it, and its problems marked "(hidden slide)".
      title first     the title is not the first object read (decorative ones left out), or the
                      slide's title sits inside a group;
      left to right   two pictures, groups, tables or charts side by side (tops and heights within
                      PANEL_TOLERANCE of the slide's height of each other, not overlapping) are read
                      right before left;
      top to bottom   a text box is read before one that sits wholly above it in the same column
                      (COLUMN_OVERLAP): answers before their question. One pair is named for each
                      slide, as a place to look: a build can mean it on purpose.
    '''
    prs = Presentation(deck)
    height = prs.slide_height
    found = []
    for n, slide in enumerate(prs.slides, 1):
        start = len(found)
        objs = [el for el in objects(slide) if not _decorative(_cnvpr(el))]
        titles = [el for el in objs if _kind(el) == 'title']
        tree = slide._element.find(P + 'cSld/' + P + 'spTree')
        grouped = [ph for ph in tree.iter(P + 'ph') if ph.get('type') in ('title', 'ctrTitle')
                   and any(_local(a) == 'grpSp' for a in ph.iterancestors())]
        if grouped:
            found.append((n, 'the title is inside a group'))
        elif titles and objs[0] is not titles[0]:
            first = objs[0]
            words = ''.join(t.text or '' for t in first.iter(A + 't')).strip()[:40]
            found.append((n, f'read before the title: {_kind(first)} {_cnvpr(first).get("id")}'
                             + (f' {words!r}' if words else '')))
        panels = [(i, el, _box(el)) for i, el in enumerate(objs)
                  if _local(el) in ('pic', 'grpSp', 'graphicFrame') and _box(el)]
        for i, a, ba in panels:
            for j, b, bb in panels:
                if j <= i:
                    continue
                side_by_side = (abs(ba[1] - bb[1]) <= PANEL_TOLERANCE * height
                                and abs(ba[3] - bb[3]) <= PANEL_TOLERANCE * height
                                and (ba[0] + ba[2] <= bb[0] or bb[0] + bb[2] <= ba[0]))
                if side_by_side and ba[0] > bb[0]:        # a is read first but sits to the right
                    found.append((n, f'right before left: {_kind(a)} {_cnvpr(a).get("id")} is read before '
                                     f'{_kind(b)} {_cnvpr(b).get("id")}, to its left'))
        texts = [(el, _box(el), ' '.join(''.join(t.text or '' for t in el.iter(A + 't')).split()))
                 for el in objs if _local(el) == 'sp' and _kind(el) != 'title' and _box(el)]
        texts = [t for t in texts if t[2]]
        above = [(a, b) for i, a in enumerate(texts) for b in texts[i + 1:]
                 if _is_above(b[1], a[1])]
        if above:
            (a, _, wa), (b, _, wb) = above[0]
            more = f' ({len(above) - 1} more like it)' if len(above) > 1 else ''
            named = lambda el, words: f'shape {_cnvpr(el).get("id")} {words[:30]!r}'
            found.append((n, f'below before above: {named(a, wa)} is read before {named(b, wb)}, '
                             f'above it in the same column{more}'))
        if ooxml.is_hidden(slide):
            found[start:] = [(m, f'{p} (hidden slide)') for m, p in found[start:]]
    return found


def snapshot(deck, out_path):
    '''Primary function for snapshot: write rows() to a CSV. Returns the number of objects written.'''
    r = rows(deck)
    with open(out_path, 'w', newline='', encoding='utf-8') as fh:
        w = csv.DictWriter(fh, fieldnames=FIELDS)
        w.writeheader()
        w.writerows(r)
    return len(r)


def _load(path):
    '''Rows from a snapshot CSV, or straight from a deck (.pptx).'''
    if path.lower().endswith('.pptx'):
        return rows(path)
    with open(path, newline='', encoding='utf-8') as fh:
        return list(csv.DictReader(fh))


def diff(before, after):
    '''Primary function for diff: [(slide label, [line, ...])] for slides whose objects or their
    order changed ("moved 4 -> 1  title 'Title 1'", added, removed). Slides are matched by their id
    in the deck, so a slide added or moved between the two doesn't throw off the rest. Stops if a
    snapshot has no slide_id column (not one this script wrote).'''
    if any('slide_id' not in r for r in before + after):
        sys.exit('order.py: a snapshot has no slide_id column; take both with this script\'s snapshot command')
    def by_slide(rs):
        d = {}
        for r in rs:
            key = r.get('slide_id') or f"n{r['slide']}"
            d.setdefault(key, []).append(r)
        for v in d.values():
            v.sort(key=lambda r: int(r['pos']))
        return d
    if not all(r.get('slide_id') for r in before + after):
        for r in before + after:
            r['slide_id'] = ''
    b, a = by_slide(before), by_slide(after)
    report = []
    for key in sorted(set(b) | set(a), key=lambda k: int((a.get(k) or b.get(k))[0]['slide'])):
        bl, al = b.get(key, []), a.get(key, [])
        label = f"slide {al[0]['slide']}" if al else f"slide {bl[0]['slide']} (before)"
        if not al:
            report.append((label, ['  slide removed']))
            continue
        if not bl:
            report.append((label, ['  slide added']))
            continue
        if int(bl[0]['slide']) != int(al[0]['slide']):      # a CSV holds text, a deck numbers
            label += f" (was {bl[0]['slide']})"
        bid, aid = [r['shape_id'] for r in bl], [r['shape_id'] for r in al]
        if bid == aid:
            continue
        name = {r['shape_id']: f"{r['kind']} {r['name']!r}" for r in bl + al}
        lines = [f'  removed   {name[s]}' for s in bid if s not in aid]
        lines += [f'  added     {name[s]}' for s in aid if s not in bid]
        was = {r['shape_id']: int(r['pos']) for r in bl}
        lines += [f"  moved     {was[r['shape_id']]} -> {r['pos']}  {name[r['shape_id']]}"
                  for r in al if r['shape_id'] in was and was[r['shape_id']] != int(r['pos'])]
        report.append((label, lines))
    return report


def _drawn_box(el, slide):
    '''(x, y, width, height) of an object as drawn: one turned on its side (closer to a quarter turn
    than to upright) has its width and height exchanged about its middle.'''
    b = contrast.box(el, slide)
    xf = el.find(P + 'spPr/' + A + 'xfrm')
    if b is None or xf is None or not 45 < int(xf.get('rot', '0')) / 60000 % 180 < 135: return b
    x, y, w, h = b
    return x + (w - h) / 2, y + (h - w) / 2, h, w


def _turn(el):
    '''How an object's words are turned: the object's rotation, in degrees clockwise from 0 to 360,
    and the direction of the text inside it ('horz' unless it is a sideways label).'''
    xf = el.find(P + 'spPr/' + A + 'xfrm')
    props = el.find(P + 'txBody/' + A + 'bodyPr')
    turned = int(xf.get('rot', '0')) / 60000 % 360 if xf is not None else 0
    return turned, props.get('vert', 'horz') if props is not None else 'horz'


def _words_box(el, slide):
    '''About where an object's words are drawn, as (x, y, width, height), turned with the object to
    the nearest quarter turn. A sideways label (text turned inside its box) counts its whole box.'''
    whole = contrast.box(el, slide)
    turned, vert = _turn(el)
    if vert != 'horz': return _drawn_box(el, slide)
    area, quarters = _level_words_box(el, slide), round(turned / 90) % 4
    if area is None or not quarters: return area
    # The words' middle turns about the object's middle.
    x, y, w, h = area
    mx, my = whole[0] + whole[2] / 2, whole[1] + whole[3] / 2
    dx, dy = x + w / 2 - mx, y + h / 2 - my
    for _ in range(quarters): dx, dy, w, h = -dy, dx, h, w
    return mx + dx - w / 2, my + dy - h / 2, w, h


def _level_words_box(el, slide):
    '''_words_box() before any turn: narrowed across to the longest line (contrast.text_box()), and
    down to its lines, when it says where in the box they sit. A table counts its whole box.'''
    b = contrast.box(el, slide)
    body = el.find(P + 'txBody')
    if b is None or body is None: return b
    inherited = contrast.styles_for(el, slide) if el.tag == P + 'sp' else []
    x, y, w, h = contrast.text_box(b, body, el, inherited)
    tall = 0
    for para in body.iter(A + 'p'):
        runs = [(contrast.size_bold(r, para, inherited, body)[0],
                 ''.join(t.text or '' for t in r.iter() if _local(t) == 't'))
                for r in para.iter() if _local(r) == 'r']
        size = max([z for z, _ in runs], default=18)
        across = sum(12700 * z * contrast.text_width(t) for z, t in runs)
        breaks = sum(1 for _ in para.iter(A + 'br'))
        tall += 1.2 * 12700 * size * (max(1, -(-across // max(b[2], 1))) + breaks)
    props = body.find(A + 'bodyPr')
    anchor = props.get('anchor') if props is not None else None
    if anchor is None and ooxml.is_placeholder(el) or tall >= h: return x, y, w, h
    top = {'ctr': y + (h - tall) / 2, 'b': y + h - tall}.get(anchor, y)
    return x, top, w, tall


def _covers(slide):
    '''{(id of the object with the text, id of the object over it): (share of the words covered, the
    text, what covers it)} for one slide, pieces of groups included.'''
    scheme = contrast.theme_colors(slide)
    items = contrast.drawn(slide.shapes._spTree, scheme, slide.part)
    out = {}
    for i, (el, _, _) in enumerate(items):
        words = ' '.join(''.join(t.text or '' for t in el.iter() if _local(t) == 't').split())
        c = _cnvpr(el)
        area = _words_box(el, slide) if words and c is not None else None
        if not area: continue
        for over, group_fill, part in items[i + 1:]:
            what = _kind(over)
            fill = contrast.shape_fill(over, scheme, group_fill, part, slide)[0]
            if what != 'picture' and fill in (None, 'none'): continue
            ub, oc = _drawn_box(over, slide), _cnvpr(over)
            if ub is None or oc is None: continue
            share = contrast.covered(area, ub)
            if share >= COVERED:
                out[c.get('id'), oc.get('id')] = share, words, f'{what} {oc.get("id")}'
    return out


def covered(before, after):
    '''
    Primary function for covered: text that a picture or a filled shape is drawn over in the deck
    after, and wasn't in the deck before, as [(slide in after, text, what covers it, share)]. A
    callout placed over text on purpose is in both decks, so it isn't listed. Slides are matched by
    their ids and objects by theirs; a slide only in after is left out. The words' place is an
    estimate, so each line is a place to look at in a render, not a verdict: a picture with a clear
    background may hide nothing. Reports only; does not change either deck.
    '''
    old = {s.slide_id: s for s in Presentation(before).slides}
    found = []
    for n, slide in enumerate(Presentation(after).slides, 1):
        if slide.slide_id not in old: continue
        was = _covers(old[slide.slide_id])
        for key, (share, words, what) in _covers(slide).items():
            if key not in was: found.append((n, words, what, share))
    return found


def not_compared(before, after):
    '''What covered() can't judge in the deck after: (slides with no match in the deck before,
    slides with text at a slant), counted from 1.'''
    old = {s.slide_id for s in Presentation(before).slides}
    new, slanted = [], []
    for n, slide in enumerate(Presentation(after).slides, 1):
        if slide.slide_id not in old: new.append(n); continue
        for el in slide.shapes._spTree.iter(P + 'sp'):
            off = _turn(el)[0] % 90
            if min(off, 90 - off) > 10 and any((t.text or '').strip() for t in el.iter(A + 't')):
                slanted.append(n); break
    return new, slanted


def main():
    ap = argparse.ArgumentParser(description='Check reading order, or record it and see what changed.')
    ap.add_argument('mode', choices=['check', 'snapshot', 'diff', 'covered'])
    ap.add_argument('first', help='the deck (check, snapshot), or the earlier CSV or deck (diff, '
                                       'covered: decks only)')
    ap.add_argument('second', nargs='?',
                    help='diff: the later CSV or deck; covered: the later deck')
    ap.add_argument('-o', '--out', help='snapshot: the CSV to write (default <deck>_order.csv)')
    ap.add_argument('--force', action='store_true', help='snapshot: replace an existing CSV')
    a = ap.parse_args()
    if a.mode == 'check':
        found = check(a.first)
        for n, why in found:
            print(f'slide {n:>3}  {why}')
        print(f'{len({n for n, _ in found})} slide(s) to look at' if found else 'no reading-order problems found')
        return
    if a.mode == 'snapshot':
        out = a.out or os.path.splitext(a.first)[0] + '_order.csv'
        ooxml.check_output(out, [a.first])
        if os.path.exists(out) and not a.force:
            ap.error(f'{out} exists: it may be the "before" snapshot to compare with; '
                     'name another file with -o, or pass --force to replace it')
        print(f'{snapshot(a.first, out)} objects -> {out}')
        return
    if not a.second:
        ap.error(f'{a.mode} needs two files: the earlier CSV (or deck) and the later one'
                 if a.mode == 'diff'
                 else 'covered needs two decks: the untouched copy and the later one')
    if a.mode == 'covered':
        found = covered(a.first, a.second)
        for n, words, what, share in found:
            print(f'slide {n:>3}  {what} now covers about {share:.0%} of {words[:40]!r}')
        print(f'{len({n for n, *_ in found})} slide(s) to look at' if found
              else 'no text newly covered')
        new, slanted = not_compared(a.first, a.second)
        said = lambda ns: 'slide(s) ' + ', '.join(map(str, ns))
        if new: print(f'not checked: {said(new)}, not in the earlier copy')
        if slanted: print(f'estimated only: {said(slanted)}, with text at a slant')
        return
    report = diff(_load(a.first), _load(a.second))
    for label, lines in report:
        print(f'--- {label}')
        for line in lines:
            print(line)
    print(f'\n{len(report)} slide(s) changed' if report else 'reading order unchanged')


if __name__ == '__main__':
    main()
