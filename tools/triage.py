#!/usr/bin/env python3
'''
triage.py -- list the slides that need a structural fix before anything is described (stage 1).

Stage 1 of the slides chapter settles what objects exist (builds split, figures grouped, titles
made real) before anything is described, since each of those changes what there is to describe.
This lists the slides to look at. It reports; it changes nothing.

Usage:
    python3 triage.py lecture.pptx [--csv out.csv]

Three checks (see the functions named for how each decides):

  SPLIT   A build (animation) whose later steps cover earlier content. The PDF shows each slide
          in its final state, so whatever a later step covers is never seen there: split the
          build into slides. Found by geometry: an opaque shape that arrives later in the build,
          and is drawn on top, covers most of an earlier shape that carries content (text, a
          picture, a group, a table, an equation), or several such shapes together cover part of
          it (a reveal made of covers). An opaque shape that animates away counts even when it
          is small, since it was put there to hide something, and the PDF still draws it. A table
          revealed under covers is listed too; there, `cells.py` empties the covered cells instead
          of splitting. (occlusions())
  GROUP   Four or more loose pictures (not grouped, not decorative): likely the pieces of a
          figure, to be grouped so the figure gets one description (`group.py`). (loose_pictures())
  TITLE   No title, an empty one, a title inside a group, or one marked decorative (often a flag
          carried over from an earlier deck): the slide gets no heading in the PDF until its title
          is a real title placeholder of its own, and readable. (title_problem())

Hidden slides are checked too, since a posted PowerPoint carries them, and marked "(hidden)".
Each finding is a place to look, not a verdict: a later shape that covers an earlier one on
purpose (a callout over a picture) is listed too.
'''
import argparse, csv, os, re, sys, zipfile
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from contrast import inside_outline, slide_ranges
import ooxml

# XML namespaces. PresentationML (p): the slide's shape tree, placeholders, shape names and ids
# (cNvPr), and the slide's animations (timing). DrawingML (a): positions and sizes (xfrm), fills,
# text, tables. NS is for find() with prefixes ('p:spPr'); A and P write a tag in full (A + 't').
NS = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
A = '{%s}' % NS['a']
P = '{%s}' % NS['p']

# A later shape covering at least this share of an earlier one hides it.
OCCLUSION = 0.55
# Two or more separate covers: a reveal sequence, flagged at a much smaller share (a table's cells
# are a fraction of its box, so covering three cells can be a third of the frame).
PARTIAL = 0.20
# Covers smaller than this share of the slide (arrows, dots) are ignored, unless they animate away.
MIN_COVER = 0.01
# A cover that animates away was made to hide something: it is listed from this share of the
# earlier shape, enough to leave out one that only touches its edge.
EXIT_COVER = 0.05
# How the report marks such a cover.
LEAVES = ' (animated away, but drawn in the PDF)'
# GROUP: this many loose pictures on a slide.
LOOSE_PICTURES = 4
# TITLE: the reason given for a title with the decorative flag.
DECORATIVE_TITLE = 'title marked decorative'

# The shared answers (ooxml.py): an element's tag without its namespace; its cNvPr (id, name,
# description); the decorative flag; its box from its own transform, and that box placed on the
# slide through its groups; whether it hides what is under it (a picture, a table or chart, or a
# fill of its own, its group's or the theme's at 90% opacity or more; not a text box or an outline).
_local = ooxml.local
_cnvpr = ooxml.cnvpr
_decorative = ooxml.is_decorative
box = ooxml.own_box
to_slide = ooxml.to_slide
opaque = ooxml.is_opaque


def cover_boxes(el):
    '''Where el hides what is under it, as (box on the slide, element): its own box if it is opaque;
    for a group, those of its opaque pieces (a group of outlines hides nothing). A freeform hides
    only inside its outline (a curve drawn as a filled shape covers little of its box).'''
    if _local(el) == 'grpSp':
        out = []
        for ch in el:
            if _local(ch) in ('sp', 'pic', 'graphicFrame', 'grpSp'):
                out += cover_boxes(ch)
        return out
    b = box(el)
    return [(to_slide(el, b), el)] if b is not None and opaque(el) else []


def carries_content(el):
    '''Text, a picture, a group, a table or chart, an equation, or a shape with a description.'''
    if _local(el) in ('pic', 'grpSp', 'graphicFrame', 'AlternateContent'):
        return True
    if ''.join(t.text or '' for t in el.iter(A + 't')).strip():
        return True
    c = _cnvpr(el)
    return c is not None and len((c.get('descr') or '').strip()) >= 15


def build_order(slide):
    '''Shape ids in the order the build first animates each one (a shape animated again later
    keeps its first place); shapes with no animation are on screen from the start. Exit effects
    count as well as entrances: a reveal is often made of covers that exit one by one, and the
    PDF draws every cover, so the content under them is hidden there either way.'''
    seen, order = set(), []
    timing = slide.find('p:timing', NS)
    if timing is not None:
        for t in timing.iter(P + 'spTgt'):
            sid = t.get('spid')
            if sid not in seen:
                seen.add(sid)
                order.append(sid)
    return order


def exiting(slide):
    '''Ids of the shapes that animate away and don't come back: those whose last entrance or exit
    is an exit. An effect on part of a shape's text (txEl) says nothing about the shape.'''
    last = {}
    timing = slide.find('p:timing', NS)
    if timing is not None:
        for effect in timing.iter(P + 'cTn'):
            if effect.get('presetClass') in ('entr', 'exit'):
                for t in effect.iter(P + 'spTgt'):
                    if t.find('p:txEl', NS) is None:
                        last[t.get('spid')] = effect.get('presetClass')
    return {sid for sid, what in last.items() if what == 'exit'}


def covered_share(target, covers, grid=24):
    '''Share of the target box under the covers ((box, element) pairs), by sampling a grid.'''
    x0, y0, x1, y1 = target
    if x1 <= x0 or y1 <= y0:
        return 0.0
    hit = 0
    for gx in range(grid):
        px = x0 + (x1 - x0) * (gx + 0.5) / grid
        for gy in range(grid):
            py = y0 + (y1 - y0) * (gy + 0.5) / grid
            if any(c[0] <= px <= c[2] and c[1] <= py <= c[3] and inside_outline(el, (c[0], c[1], c[2] - c[0], c[3] - c[1]), px, py)
                   for c, el in covers):
                hit += 1
    return hit / (grid * grid)


def _kind(el):
    '''A plain name for the element, for the report: picture, group, table, chart, equation, text.'''
    tag = _local(el)
    if tag == 'graphicFrame':
        return 'table' if el.find('.//a:tbl', NS) is not None else 'chart'
    return {'pic': 'picture', 'grpSp': 'group', 'AlternateContent': 'equation',
            'cxnSp': 'connector'}.get(tag, 'text' if ''.join(t.text or '' for t in el.iter(A + 't')).strip()
                                      else 'shape')


def _label(el):
    '''How the report names an element: its kind, id and name ("picture 12 'Image 3'").'''
    c = _cnvpr(el)
    return f'{_kind(el)} {c.get("id")} {(c.get("name") or "")[:24]!r}' if c is not None else _kind(el)


def occlusions(slide, slide_area):
    '''SPLIT: [(covered, covers, share)] for content a later build step hides.

    An earlier shape that carries content is hidden when shapes that come on later in the build,
    are drawn on top of it and are opaque cover at least OCCLUSION of it, or two or more of them
    together cover at least PARTIAL of it. It is hidden too when those that animate away cover at
    least EXIT_COVER of it, whenever they came on and however small they are. Other shapes too
    small to hide anything are left out.'''
    tree = slide.find('p:cSld/p:spTree', NS)
    shapes = [el for el in tree if _local(el) not in ('nvGrpSpPr', 'grpSpPr') and _cnvpr(el) is not None]
    order = build_order(slide)
    if not order:
        return []
    rank = {sid: i for i, sid in enumerate(order)}
    z = {id(el): i for i, el in enumerate(shapes)}         # drawing order: later is on top
    leaving = exiting(slide)
    out = []
    # For each earlier shape that carries content, collect what later, opaque shapes on top of it
    # cover, then measure how much of it they cover together.
    for early in shapes:
        b = box(early)
        ec = _cnvpr(early)
        if b is None or _decorative(ec) or not carries_content(early):
            continue
        er = rank.get(ec.get('id'), -1)
        covers, names = [], []
        gone, gone_names = [], []              # those that animate away
        for late in shapes:
            lb = box(late)
            lc = _cnvpr(late)
            if late is early or lb is None or z[id(late)] < z[id(early)]:
                continue
            leaves = lc.get('id') in leaving
            if rank.get(lc.get('id'), -1) <= er and not leaves:
                continue                       # on screen no later than the earlier shape
            hides = cover_boxes(late)
            large = [(c, el) for c, el in hides
                     if (c[2] - c[0]) * (c[3] - c[1]) / slide_area >= MIN_COVER]
            if large and rank.get(lc.get('id'), -1) > er:
                covers += large
                names.append(_label(late))
            if leaves and hides:
                gone += hides
                gone_names.append(_label(late))
        share = covered_share(b, covers) if covers else 0
        if share >= OCCLUSION or (len(names) >= 2 and share >= PARTIAL):
            out.append((_label(early), names[0] if len(names) == 1 else f'{len(names)} shapes', share))
            continue
        share = covered_share(b, gone) if gone else 0
        if share >= EXIT_COVER:
            by = gone_names[0] if len(gone_names) == 1 else f'{len(gone_names)} shapes'
            out.append((_label(early), by + LEAVES, share))
    return out


def loose_pictures(slide):
    '''GROUP: how many pictures sit loose on the slide (not in a group, not decorative).'''
    tree = slide.find('p:cSld/p:spTree', NS)
    return sum(1 for el in tree if _local(el) == 'pic' and not _decorative(_cnvpr(el)))


def title_problem(slide):
    '''TITLE: None, or why the slide has no usable title.'''
    tree = slide.find('p:cSld/p:spTree', NS)
    titles = [ph for ph in tree.iter(P + 'ph') if ph.get('type') in ('title', 'ctrTitle')]
    if not titles:
        return 'no title placeholder'
    decorative = False
    for ph in titles:
        sp = ph.getparent().getparent().getparent()          # p:ph < p:nvPr < p:nvSpPr < p:sp
        text = ''.join(t.text or '' for t in sp.iter() if _local(t) == 't').strip()
        holder = sp.getparent()
        if _local(holder) == 'Fallback': continue       # the picture kept beside an equation
        if _local(holder) == 'Choice': holder = holder.getparent().getparent()
        if holder is not tree:
            return 'title inside a group'
        if text and not _decorative(_cnvpr(sp)):
            return None
        decorative = decorative or bool(text)
    return DECORATIVE_TITLE if decorative else 'empty title'


def triage(path):
    '''
    Primary function: run the three checks on every slide of one deck. Reports only; does not
    change the file. Returns one dict per slide, numbered from 1 in the presentation's order:
    {slide, hidden, split (occlusions()), loose (the number of loose pictures), title
    (title_problem()), animated (the number of shapes the build brings on)}. Hidden slides are
    checked too, since a posted PowerPoint carries them, and marked.
    '''
    z = zipfile.ZipFile(path)
    pres = etree.fromstring(z.read('ppt/presentation.xml'))
    sz = pres.find('p:sldSz', NS)
    slide_area = int(sz.get('cx')) * int(sz.get('cy'))
    names = sorted((n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)),
                   key=lambda n: int(re.search(r'(\d+)', n).group(1)))
    # Slide order is the presentation's list, not the file numbers.
    rels = etree.fromstring(z.read('ppt/_rels/presentation.xml.rels'))
    target = {r.get('Id'): 'ppt/' + r.get('Target').lstrip('/').replace('ppt/', '', 1) for r in rels}
    R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    ordered = [target[s.get(R)] for s in pres.iter(P + 'sldId') if s.get(R) in target]
    names = [n for n in ordered if n in names] or names
    rows = []
    for i, name in enumerate(names, 1):
        slide = etree.fromstring(z.read(name))
        rows.append({'slide': i, 'hidden': ooxml.is_hidden(slide),
                     'split': occlusions(slide, slide_area),
                     'loose': loose_pictures(slide),
                     'title': title_problem(slide),
                     'animated': len(build_order(slide))})
    return rows


def report(path, rows):
    '''Print the counts, then each check's slides.'''
    hidden = [r['slide'] for r in rows if r['hidden']]
    split = [r for r in rows if r['split']]
    group = [r for r in rows if r['loose'] >= LOOSE_PICTURES]
    title = [r for r in rows if r['title']]
    marked = f' ({len(hidden)} hidden, checked and marked)' if hidden else ''
    print(f'{path}: {len(rows)} slides{marked}')
    def count(rs):
        h = sum(r['hidden'] for r in rs)
        return f'{len(rs)}' + (f' ({h} hidden)' if h else '')
    print(f'  SPLIT {count(split)}, GROUP {count(group)}, TITLE {count(title)}')
    mark = lambda r: ' (hidden)' if r['hidden'] else ''
    if split:
        print('\nSPLIT: a later build step covers earlier content')
        for r in split:
            print(f'  slide {r["slide"]:>3}{mark(r)}  ({r["animated"]} animated)')
            for covered, by, share in r['split'][:4]:
                hint = '  (a table: cells.py instead?)' if covered.startswith('table') else ''
                verb = 'cover' if re.match(r'\d+ shapes', by) else 'covers'
                print(f'      {by} {verb} {share * 100:.0f}% of {covered}{hint}')
            if len(r['split']) > 4:
                print(f'      and {len(r["split"]) - 4} more')
    if group:
        print('\nGROUP: loose pictures, perhaps the pieces of one figure')
        for r in group:
            print(f'  slide {r["slide"]:>3}{mark(r)}  {r["loose"]} loose pictures')
    if title:
        print('\nTITLE: no heading for this slide')
        for r in title:
            if r['title'] != DECORATIVE_TITLE:
                print(f'  slide {r["slide"]:>3}{mark(r)}  {r["title"]}')
        flagged = [r['slide'] for r in title if r['title'] == DECORATIVE_TITLE]
        if flagged:                                    # often many, so on one line
            print(f'  {DECORATIVE_TITLE}, so no heading in the PDF (decorate.py unmark): slide'
                  f'{"s" if len(flagged) > 1 else ""} {slide_ranges(flagged, hidden)}')
    if hidden:
        print(f'\nhidden (left out of the exported PDF, but in a posted PowerPoint): '
              f'{", ".join(map(str, hidden))}')


def main():
    ap = argparse.ArgumentParser(description='List slides that need a structural fix (stage 1).')
    ap.add_argument('deck')
    ap.add_argument('--csv', help='also write one row per slide here')
    a = ap.parse_args()
    if a.csv:
        ooxml.check_output(a.csv, [a.deck])
    rows = triage(a.deck)
    report(a.deck, rows)
    if a.csv:
        with open(a.csv, 'w', newline='', encoding='utf-8') as fh:
            w = csv.writer(fh)
            w.writerow(['slide', 'hidden', 'split', 'animated', 'loose_pictures', 'title'])
            for r in rows:
                w.writerow([r['slide'], 'y' if r['hidden'] else '',
                            '; '.join(f'{b} cover {s * 100:.0f}% of {c}' for c, b, s in r['split']),
                            r['animated'], r['loose'], r['title'] or ''])
        print(f'\nwrote {a.csv}')


if __name__ == '__main__':
    main()
