#!/usr/bin/env python3
'''
order.py -- check a deck's reading order, and record it so a later pass can see what changed.

A slide's reading order is the order of its objects in the file, which is also their drawing
order: PowerPoint's Reading Order Pane shows it and lets it be changed. Nothing in the file records
what the order used to be, so a pass made by hand in the pane leaves no trace unless it is written
down first. It never changes the deck.

This script has three main functions:
    check      list the slides that break the title-first or left-to-right rules, or read text
               before what sits above it (stage 4)
    snapshot   write every slide's reading order to a CSV (never over an existing one, unless --force)
    diff       say what moved, was added or was removed between a snapshot and the deck now
               (or between two snapshots)

Usage:
    python3 order.py check lecture.pptx
    python3 order.py snapshot lecture.pptx [-o before.csv]
    python3 order.py diff before.csv lecture.pptx
    python3 order.py diff before.csv after.csv

Decorative objects are skipped by a screen reader, so `check` leaves them out. The other rules in
stage 4 (a header before its body, the order the lecture tells it) need a person.
'''

import argparse, csv, os, sys
from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml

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


# The shared answers (ooxml.py): an element's tag without its namespace; its cNvPr (id, name,
# description); the decorative flag.
_local = ooxml.local
_cnvpr = ooxml.cnvpr
_decorative = ooxml.is_decorative


def _kind(el):
    '''A plain name for the object: title, shape, picture, group, table, chart, connector, equation.'''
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


def main():
    ap = argparse.ArgumentParser(description='Check reading order, or record it and see what changed.')
    ap.add_argument('mode', choices=['check', 'snapshot', 'diff'])
    ap.add_argument('first', help='the deck (check, snapshot), or the earlier CSV or deck (diff)')
    ap.add_argument('second', nargs='?', help='diff: the later CSV or deck')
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
        ap.error('diff needs two files: the earlier CSV (or deck) and the later one')
    report = diff(_load(a.first), _load(a.second))
    for label, lines in report:
        print(f'--- {label}')
        for line in lines:
            print(line)
    print(f'\n{len(report)} slide(s) changed' if report else 'reading order unchanged')


if __name__ == '__main__':
    main()
