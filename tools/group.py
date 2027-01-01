#!/usr/bin/env python3
'''
group.py -- group a figure's pieces so it carries one description, or dissolve a group.

A figure drawn from many pieces should be read as one figure, so its pieces are grouped and the
group carries the description (stage 1 of the slides chapter). PowerPoint does this in two clicks;
a script or an assistant working on the file has to get the details right, which this does.

This script has two main functions:
    group     put the shapes named into one new group, with a description or marked decorative
    ungroup   dissolve the groups named, putting their pieces back on the slide where they appear

Usage:
    python3 group.py group deck.pptx --slide 12 --ids 5,6,9 --alt "Bar chart of ..."
    python3 group.py group deck.pptx --slide 12 --ids 5,6 --decorative
    python3 group.py ungroup deck.pptx --slide 12 --ids 14

Shape ids are the ones `alt_audit.py` and the other tools print; `group` takes shapes at the top
level of the slide. What this does that a simple version would not:
  * The group goes where its lowest piece was in the drawing order, so nothing that was on top of
    the pieces ends up under them (drawing order is also reading order). A shape that sat between
    the pieces in that order ends up on top of the whole group, and is read after it; the script
    names any such shape, to check on the slide.
  * Pieces keep their drawing order, whatever order the ids are given in, and their places: the
    group's child coordinates equal its own, and `ungroup` maps each piece back through a scaled
    group's coordinates, equations' fallback pictures included.
  * `ungroup` copies the group's fill down to pieces that use it (grpFill); dissolved, they would
    otherwise lose it.
  * A build (animation) on a piece being grouped, or on a group being dissolved, stops the script,
    since PowerPoint can't animate a piece inside a group and drops every animation on a slide whose
    build points at a shape that is gone. `--drop-builds` removes just those builds; to keep one,
    move it in PowerPoint's Animation Pane instead.
  * A rotated or flipped group is refused for `ungroup`: dissolve it in PowerPoint.
  * A placeholder (the title, a body) is refused for `group`: it would lose its place as the
    slide's title or text, and the slide its heading.
  * A group with a description is refused for `ungroup` unless --drop-description is given, since
    the description goes with the group; the script then prints it, and names any pieces marked
    decorative (a figure's pieces usually are, after `decorate.py sweep`), which would leave the
    figure with nothing a screen reader reads.

Without -o, the deck is changed in place: not while it is open in PowerPoint, and with a dated copy
in `_snapshots/` first (`guard.py`). Render the slide afterwards and compare it with the copy.
'''

import argparse, copy, os, sys
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import guard
import ooxml

# XML namespaces, for find() with prefixes ('a:xfrm'). qn('p:cNvPr') writes the same tag in full.
# DrawingML (a): positions and sizes (xfrm), fills, text. PresentationML (p): the slide's shape tree,
# shape names and ids (cNvPr), groups (grpSp), and the slide's animations (timing).
NS = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'}


def _shapes_by_id(spTree):
    '''{shape id: element} for the slide's top-level shapes (groups count as one shape).'''
    out = {}
    for child in spTree:
        tag = etree.QName(child).localname
        if tag in ('nvGrpSpPr', 'grpSpPr'):
            continue
        nv = ooxml.cnvpr(child)
        if nv is not None:
            out[nv.get('id')] = child
    return out


# (x0, y0, x1, y1) on the slide, in EMU, from the shape's own transform (a table's is p:xfrm).
_extent = ooxml.own_box


def animated_ids(slide_el):
    '''Ids of the shapes a build (animation) on the slide points at.'''
    t = slide_el.find(qn('p:timing'))
    return {e.get('spid') for e in t.iter(qn('p:spTgt'))} if t is not None else set()


def drop_builds(slide_el, ids):
    '''Remove the animation effects that target any of ids.

    PowerPoint cannot animate a shape that sits inside a group, so grouping an
    animated piece means its build has to go. This removes only the effects on
    those shapes, prunes click groups left empty, and drops the whole timing
    tree only if nothing is left. An effect that also animates another shape
    stops the script (split it in the Animation Pane first), since removing it
    would take that shape's build too. Returns the number of effects removed.
    '''
    ids = {str(i) for i in ids}
    t = slide_el.find(qn('p:timing'))
    if t is None:
        return 0
    removed = 0
    for ctn in list(t.iter(qn('p:cTn'))):
        if ctn.get('presetClass') is None:
            continue
        par = ctn.getparent()
        targets = {e.get('spid') for e in par.iter(qn('p:spTgt'))}
        if targets & ids and not targets <= ids:
            raise SystemExit(f'an animation effect moves shapes {sorted(targets & ids)} together with {sorted(targets - ids)}; '
                             'split it in PowerPoint\'s Animation Pane first; nothing written')
        if targets and targets <= ids and par.getparent() is not None:
            par.getparent().remove(par)
            removed += 1
    # The build list: paragraph builds (bldP), and charts, diagrams and objects (bldGraphic and others).
    for lst in t.iter(qn('p:bldLst')):
        for bld in list(lst):
            if bld.get('spid') in ids:
                lst.remove(bld)
    changed = True
    while changed:                      # prune containers emptied above
        changed = False
        for lst in list(t.iter(qn('p:childTnLst'))):
            if len(lst) == 0:
                holder = lst.getparent().getparent()        # the p:par / p:seq around it
                if etree.QName(holder).localname == 'par' and holder.getparent() is not None:
                    holder.getparent().remove(holder)
                    changed = True
    main_seq = [c for c in t.iter(qn('p:cTn')) if c.get('nodeType') == 'mainSeq']
    steps = main_seq[0].find(qn('p:childTnLst')) if main_seq else None
    if steps is None or not len(steps):
        slide_el.remove(t)
    return removed


def group_in(slide, shape_ids, alt=None, name='Group', decorative=False, allow_drop_builds=False):
    '''Group shapes on an already-open slide. See group() for the file-level call.'''
    spTree = slide.shapes._spTree
    by_id = _shapes_by_id(spTree)
    shape_ids = [str(i) for i in shape_ids]
    missing = [i for i in shape_ids if i not in by_id]
    if missing:
        raise SystemExit(f'no shape with id {missing}')
    placeholders = [i for i in shape_ids if ooxml.is_placeholder(by_id[i])]
    if placeholders:
        raise SystemExit(f'shapes {placeholders} are placeholders (a title or body); grouping one would take '
                         'it out of its slot, and a title out of the slide\'s heading')
    anim = animated_ids(slide._element) & set(shape_ids)
    dropped = 0
    if anim:
        if not allow_drop_builds:
            raise SystemExit(f'shapes {sorted(anim)} are animated; grouping would break their builds '
                             '(pass --drop-builds to remove those builds)')
        # a group's descendants can be animated targets too
        inner = {c.get('id') for i in shape_ids for c in by_id[i].iter(qn('p:cNvPr'))}
        dropped = drop_builds(slide._element, inner)

    # The group's box is the smallest box around its pieces.
    children = list(spTree)
    targets = sorted((by_id[i] for i in dict.fromkeys(shape_ids)), key=children.index)
    boxes = [b for b in (_extent(t) for t in targets) if b]
    if not boxes:
        raise SystemExit('none of those shapes have a position')
    ox, oy = min(b[0] for b in boxes), min(b[1] for b in boxes)
    cx, cy = max(b[2] for b in boxes) - ox, max(b[3] for b in boxes) - oy

    insert_at = min(children.index(t) for t in targets)   # preserve paint order
    # Shapes between the pieces in the drawing order end up above the whole group: say which.
    last = max(children.index(t) for t in targets)
    between = [ooxml.cnvpr(c).get('id') for c in children[insert_at:last + 1]
               if c not in targets and ooxml.cnvpr(c) is not None]
    if between:
        print(f'note: shapes {between} sat between the pieces in the drawing order; they now sit above the '
              'group and are read after it. Check the slide, and the reading order.')
    max_id = max(int(e.get('id')) for e in spTree.iter(qn('p:cNvPr')))

    # Build the group: its name, description and decorative flag (nvGrpSpPr), then its transform
    # (grpSpPr), whose child offset and extent equal its own, so every piece stays where it is.
    grp = etree.Element(qn('p:grpSp'))
    nv = etree.SubElement(grp, qn('p:nvGrpSpPr'))
    cnvpr = etree.SubElement(nv, qn('p:cNvPr'))
    cnvpr.set('id', str(max_id + 1))
    cnvpr.set('name', name)
    if alt:
        cnvpr.set('descr', alt)
    if decorative:
        ext_lst = etree.SubElement(cnvpr, qn('a:extLst'))
        ext = etree.SubElement(ext_lst, qn('a:ext'))
        ext.set('uri', '{C183D7F6-B498-43B3-948B-1728B52AA6E4}')
        dec = etree.SubElement(ext, '{http://schemas.microsoft.com/office/drawing/2017/decorative}decorative')
        dec.set('val', '1')
    etree.SubElement(nv, qn('p:cNvGrpSpPr'))
    etree.SubElement(nv, qn('p:nvPr'))

    gsp = etree.SubElement(grp, qn('p:grpSpPr'))
    xfrm = etree.SubElement(gsp, qn('a:xfrm'))
    for tag, a, b, va, vb in (('a:off', 'x', 'y', ox, oy),
                              ('a:ext', 'cx', 'cy', cx, cy),
                              ('a:chOff', 'x', 'y', ox, oy),
                              ('a:chExt', 'cx', 'cy', cx, cy)):
        el = etree.SubElement(xfrm, qn(tag))
        el.set(a, str(va))
        el.set(b, str(vb))

    # Put the group where its lowest piece was, then move the pieces into it, in order.
    spTree.insert(insert_at, grp)
    for t in targets:
        grp.append(t)          # reparent, order preserved
    return cnvpr.get('id'), (ox, oy, cx, cy), insert_at, dropped


def _child_xfrms(el):
    '''The transform(s) that position one child of a group, including both
    branches of an mc:AlternateContent (the live equation and its fallback picture).'''
    tag = etree.QName(el).localname
    if tag == 'AlternateContent':
        out = []
        for branch in el:
            for inner in branch:
                out += _child_xfrms(inner)
        return out
    paths = {'grpSp': 'p:grpSpPr/a:xfrm', 'graphicFrame': 'p:xfrm'}.get(tag, 'p:spPr/a:xfrm')
    x = el.find(paths, NS)
    return [x] if x is not None else []


def _on_its_side(xfrm):
    '''Whether a shape is turned closer to 90 or 270 degrees than to 0 or 180. Its width then runs
    down the slide, and PowerPoint stretches it by the group's vertical scale, not the other.'''
    return 45 <= int(xfrm.get('rot', '0')) / 60000 % 180 < 135


FILLS = ('noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill')


def fill_down(grp):
    '''Give the group's own fill to each piece that uses it (grpFill), before the group is
    dissolved. A group with no fill gives none (noFill). Where the group itself uses its parent
    group's fill, its pieces keep grpFill, which then points at that parent. Returns the number
    of pieces changed.'''
    gpr = grp.find(qn('p:grpSpPr'))
    own = next((c for c in gpr if etree.QName(c).localname in FILLS), None) if gpr is not None else None
    if own is not None and etree.QName(own).localname == 'grpFill' and \
            etree.QName(grp.getparent()).localname == 'grpSp':
        return 0
    n = 0
    for kid in grp:
        tag = etree.QName(kid).localname
        pieces = [kid]
        if tag == 'AlternateContent':                  # an equation: both branches
            pieces = [inner for branch in kid for inner in branch]
        for piece in pieces:
            pr = piece.find(qn('p:grpSpPr') if etree.QName(piece).localname == 'grpSp' else qn('p:spPr'))
            if pr is None:
                continue
            for c in list(pr):
                if c.tag == qn('a:grpFill'):
                    keep = own is not None and etree.QName(own).localname not in ('grpFill',)
                    pr.replace(c, copy.deepcopy(own) if keep else etree.Element(qn('a:noFill')))
                    n += 1
    return n


def ungroup_in(slide, group_id, allow_drop_builds=False, drop_description=False):
    '''Dissolve a group, putting its children back on the slide where they appear now.

    Children of a group are positioned in the group's child coordinate space, so each
    child's offset and size are mapped through off/ext and chOff/chExt. A child turned on
    its side (_on_its_side()) has its width and height stretched the other way round, about
    its center, as PowerPoint draws it. The children
    take the group's place in the shape tree, so paint and reading order are kept.
    A build on the group itself is removed (it would point at a shape that no longer
    exists); pass allow_drop_builds to accept that. A group with a description is refused
    unless drop_description is given; then the description it loses is printed, with any
    pieces marked decorative, which would be left with nothing a screen reader reads.
    '''
    spTree = slide.shapes._spTree
    grp = next((g for g in spTree.iter(qn('p:grpSp'))
                if g.find(qn('p:nvGrpSpPr') + '/' + qn('p:cNvPr')).get('id') == str(group_id)), None)
    if grp is None:
        raise SystemExit(f'no group with id {group_id}')
    descr = (ooxml.cnvpr(grp).get('descr') or '').strip()
    if descr and not drop_description:
        raise SystemExit(f'group {group_id} has a description, which would be lost: "{descr[:80]}". '
                         'Pass --drop-description to dissolve it anyway (then describe the pieces).')
    gx = grp.find(qn('p:grpSpPr') + '/' + qn('a:xfrm'))
    if gx is None or any(gx.find(qn(f'a:{k}')) is None for k in ('off', 'ext', 'chOff', 'chExt')):
        raise SystemExit('the file doesn\'t say where this group is: ungroup it in PowerPoint '
                         'instead')
    if gx.get('rot', '0') != '0' or any(gx.get(k) in ooxml.TRUE for k in ('flipH', 'flipV')):
        raise SystemExit('rotated or flipped group: ungroup it in PowerPoint instead')
    get = lambda tag, a: int(gx.find(qn(tag)).get(a))
    ox, oy, ex, ey = get('a:off', 'x'), get('a:off', 'y'), get('a:ext', 'cx'), get('a:ext', 'cy')
    cox, coy, cex, cey = get('a:chOff', 'x'), get('a:chOff', 'y'), get('a:chExt', 'cx'), get('a:chExt', 'cy')
    sx, sy = ex / cex if cex else 1.0, ey / cey if cey else 1.0
    dropped = 0
    if str(group_id) in animated_ids(slide._element):
        if not allow_drop_builds:
            raise SystemExit(f'group {group_id} is animated; pass allow_drop_builds')
        dropped = drop_builds(slide._element, {str(group_id)})
    parent = grp.getparent()
    at = list(parent).index(grp)
    kids = [c for c in grp if c.tag not in (qn('p:nvGrpSpPr'), qn('p:grpSpPr'))]
    if descr:
        print(f'group {group_id}: its description is dropped with it: "{descr}"')
        dec = [ooxml.cnvpr(k).get('id') for k in kids if ooxml.is_decorative(k)]
        if dec:
            print(f'   pieces marked decorative: {dec}; a screen reader now reads nothing for them '
                  '(decorate.py unmark, or describe them)')
    filled = fill_down(grp)
    if ooxml.cnvpr(grp).get('hidden') in ooxml.TRUE:        # turned off: so are its pieces
        for k in kids:
            for c in k.iter(qn('p:cNvPr')): c.set('hidden', '1')
    # Map each piece from the group's child coordinates to the slide's.
    for k in kids:
        for x in _child_xfrms(k):
            off, ext = x.find(qn('a:off')), x.find(qn('a:ext'))
            if off is not None and ext is not None and _on_its_side(x):
                w, h = int(ext.get('cx')), int(ext.get('cy'))
                midx = ox + (int(off.get('x')) + w / 2 - cox) * sx
                midy = oy + (int(off.get('y')) + h / 2 - coy) * sy
                off.set('x', str(round(midx - w * sy / 2)))
                off.set('y', str(round(midy - h * sx / 2)))
                ext.set('cx', str(round(w * sy)))
                ext.set('cy', str(round(h * sx)))
                continue
            if off is not None:
                off.set('x', str(round(ox + (int(off.get('x')) - cox) * sx)))
                off.set('y', str(round(oy + (int(off.get('y')) - coy) * sy)))
            if ext is not None:
                ext.set('cx', str(round(int(ext.get('cx')) * sx)))
                ext.set('cy', str(round(int(ext.get('cy')) * sy)))
    # The pieces take the group's place in the drawing (and reading) order.
    parent.remove(grp)
    for i, k in enumerate(kids):
        parent.insert(at + i, k)
    return len(kids), dropped, filled


def group(deck, slide_no, shape_ids, alt=None, name='Group', out=None,
          decorative=False, allow_drop_builds=False):
    '''
    Primary function for grouping: puts the shapes with these ids on one slide into a new group and
    saves the deck (to out, or in place through guard.py). slide_no counts from 1.
    Returns (the group's id, its box (x, y, width, height) in EMU, its place in the drawing order,
    the number of builds removed).
    '''
    prs = Presentation(deck)
    gid, box, at, dropped = group_in(ooxml.get_slide(prs, slide_no), shape_ids, alt, name,
                                     decorative, allow_drop_builds)
    guard.save(prs, deck, out)
    return gid, box, at, dropped


def ungroup(deck, slide_no, group_ids, out=None, allow_drop_builds=False, drop_description=False):
    '''
    Primary function for dissolving groups: dissolves the groups with these ids on one slide, in
    order, and saves the deck (to out, or in place through guard.py). slide_no counts from 1.
    A described group is refused unless drop_description (ungroup_in()); if any group is refused
    or not found, nothing is written.
    Returns [(group id, pieces put back, builds removed, pieces given the group's fill)].
    '''
    prs = Presentation(deck)
    slide = ooxml.get_slide(prs, slide_no)
    done = [(gid,) + ungroup_in(slide, gid, allow_drop_builds, drop_description) for gid in group_ids]
    guard.save(prs, deck, out)
    return done


def main():
    ap = argparse.ArgumentParser(description="Group a figure's pieces under one description, or dissolve a group.")
    ap.add_argument('mode', choices=['group', 'ungroup'])
    ap.add_argument('deck')
    ap.add_argument('--slide', type=int, required=True)
    ap.add_argument('--ids', required=True, help='comma-separated shape ids (for ungroup, group ids)')
    ap.add_argument('--alt', help='the group\'s description')
    ap.add_argument('--name', default='Group', help='the group\'s name in the Selection Pane')
    ap.add_argument('--decorative', action='store_true', help='mark the new group decorative')
    ap.add_argument('--drop-builds', action='store_true',
                    help='remove builds on the shapes involved (PowerPoint cannot animate inside a group)')
    ap.add_argument('--drop-description', action='store_true',
                    help='ungroup: dissolve a group even though its description is lost with it')
    ap.add_argument('-o', '--out', help='write the result here; without it the deck is changed in place')
    a = ap.parse_args()
    ids = [i.strip() for i in a.ids.split(',') if i.strip()]
    if a.mode == 'group':
        gid, box, at, dropped = group(a.deck, a.slide, ids, a.alt, a.name, a.out,
                                      a.decorative, a.drop_builds)
        print(f'slide {a.slide}: grouped {len(ids)} shapes as id {gid}, at position {at} in the '
              f'drawing order' + (f'; {dropped} build(s) removed' if dropped else ''))
    else:
        for gid, n, dropped, filled in ungroup(a.deck, a.slide, ids, a.out, a.drop_builds, a.drop_description):
            print(f'slide {a.slide}: dissolved group {gid} into {n} shapes'
                  + (f'; its fill copied to {filled}' if filled else '')
                  + (f'; {dropped} build(s) removed' if dropped else ''))


if __name__ == '__main__':
    main()
