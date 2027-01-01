#!/usr/bin/env python3
'''
post_copy.py -- make a copy of a finished deck to post as a PowerPoint file (Ship, step 7).

A deck kept for teaching has builds, callout boxes kept grouped for those builds, and objects with
the names PowerPoint gave them ("Rounded Rectangle 186"). That suits the lecture, and the exported
PDF, which reads a group's text as text. A student who opens the PowerPoint file itself meets them
differently: a build hides content until a click in Slide Show, Check Accessibility lists a group
with no description as missing alt text and a screen reader has to step into it, and a screen
reader reads an object's name aloud. This script makes the copy to post: it removes every
animation and transition, dissolves each group of text that has no description and isn't
decorative (a callout box), listing each by slide, gives every object a short name, and removes
comments. Screen readers read speaker notes too, but only the instructor knows which are meant for
students, so the slides with notes are listed; --drop-notes removes them, with everything their
notes pages hold (a link's target too). An animated GIF would keep moving for anyone who opens
the file, so each is listed, to be made a still picture, and so is each video that isn't online.
With the builds gone, an object that a build took off the slide stays on it, and may cover
something; an object turned off in the Selection Pane can be turned on again; and a chart carries
the workbook it was made from. Each of these is listed too, to check. A hidden slide is left out of
the exported PDF but stays in a posted PowerPoint file, where a student can open it (an answer key,
say), so a deck with hidden slides is copied only once the instructor has chosen: --hidden keep, or
--hidden drop, which removes them. Without a choice, the script lists the hidden slides and writes
nothing.

Usage:
    python3 post_copy.py deck.pptx [-o out.pptx] [--drop-notes] [--hidden keep|drop]

It writes a new file (-o, or <deck>_post.pptx), never over an existing one. Run it on the finished
teaching copy, after `review_notes.py clear`, and check the reading order again afterwards
(`order.py check`): a dissolved group's pieces take its place in the order. Slides are numbered as
in the deck; where removing a hidden slide moves one, its number in the copy is printed too.

Groups are dissolved with `group.py`'s ungroup_in(), which keeps each piece where it appears and
copies the group's fill down to pieces that use it. A group with a description (a figure), one
marked decorative, and one with no text in it are kept, the last listed, since a figure's group
with no description needs one; a rotated or flipped group is kept and listed too, for PowerPoint to
dissolve. Objects are named by kind and numbered on each slide (see short_name()). Comments are
removed with the parts that hold them, in both formats PowerPoint writes (see drop_comments()).
PowerPoint also stores every slide's title in the file's properties, hidden slides included, so that
list is removed too (see stored_titles()); PowerPoint writes it again when the file is next saved.
'''
import argparse, os, sys
from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import group, ooxml
from alt_audit import animated_gifs, videos
from ooxml import A, P, MC, local

# Relationship types (their endings) of the parts that hold comments: a slide's comments, in the
# older format and in PowerPoint's threaded format, and the presentation's lists of their authors.
SLIDE_COMMENTS = ('/comments',)
AUTHORS = ('/commentAuthors', '/authors')
# The relationships namespace, for the r:id with which a slide's XML points at its comments.
R_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
# The elements a shape tree draws that get a short name.
NAMED = (P + 'sp', P + 'pic', P + 'grpSp', P + 'graphicFrame', P + 'cxnSp')


# ---------------------------------------------------------------- animations and comments
def drop_animations(slide_el):
    '''Remove the slide's animations (timing) and transition, PowerPoint's own and the one it wraps
    for newer versions (mc:AlternateContent). Returns (animations removed, transition removed).'''
    anim = slide_el.find(P + 'timing')
    if anim is not None: slide_el.remove(anim)
    trans = [t for t in slide_el.findall(P + 'transition')]
    trans += [m for m in slide_el.findall(MC + 'AlternateContent')
              if m.find('.//' + P + 'transition') is not None]
    for t in trans: slide_el.remove(t)
    return anim is not None, bool(trans)


def drop_rels(part, endings):
    '''Remove part's relationships whose type ends with one of endings, and any element in its XML
    that points at one (a slide's extension naming its threaded comments). Returns how many.'''
    gone = [rid for rid, rel in part.rels.items() if rel.reltype.endswith(endings)]
    if not gone: return 0
    el = part._element
    for ref in [e for e in el.iter() if e.get(R_ID) in gone]:
        ext = next((a for a in ref.iterancestors() if local(a) == 'ext'), ref)
        holder = ext.getparent()
        holder.remove(ext)
        if local(holder) == 'extLst' and not len(holder):
            holder.getparent().remove(holder)
    for rid in gone: part.rels.pop(rid)
    return len(gone)


def drop_comments(prs):
    '''Remove every comment: the relationships from each slide to its comments, in either format,
    and from the presentation to the comment authors. A part no relationship points at is left out
    when the file is saved. Returns the slides that had comments, counted from 1.'''
    had = [n for n, s in enumerate(prs.slides, 1) if drop_rels(s.part, SLIDE_COMMENTS)]
    drop_rels(prs.part, AUTHORS)
    return had


# ---------------------------------------------------------------- groups
def has_text(el):
    '''Whether any text in a shape or group (an equation's included) is more than spaces.'''
    return any((t.text or '').strip() for t in el.iter() if local(t) == 't')


def dissolve(slide):
    '''Dissolve the slide's groups of text that have no description and aren't decorative or turned
    off in the Selection Pane, those inside them too once they are on the slide. Returns ([ids dissolved], [(id, why kept)]).'''
    done, kept, tried = [], [], set()
    while True:
        todo = None
        for el in slide.shapes._spTree:
            if local(el) != 'grpSp': continue
            c = ooxml.cnvpr(el)
            gid = c.get('id')
            if (gid in tried or (c.get('descr') or '').strip() or ooxml.is_decorative(el)
                    or c.get('hidden') in ooxml.TRUE): continue
            tried.add(gid)
            if not has_text(el):
                kept.append((gid, 'no text and no description'))
                continue
            todo = el; break
        if todo is None: return done, kept
        gid = ooxml.cnvpr(todo).get('id')
        try:
            group.ungroup_in(slide, int(gid))
            done.append(gid)
        except SystemExit as stop:                 # rotated or flipped: PowerPoint dissolves it
            kept.append((gid, str(stop.code)))


# ---------------------------------------------------------------- names
def left_in(slide):
    '''What a posted copy of this slide holds that the class didn't see, looked for before its
    animations are removed: (objects a build takes off the slide, objects turned off in the
    Selection Pane, each by name and id; whether a chart on it carries its workbook).'''
    named = lambda el: f'{ooxml.cnvpr(el).get("name")!r} (id {ooxml.cnvpr(el).get("id")})'
    timing, leaves = slide._element.find(P + 'timing'), set()
    for step in timing.iter(P + 'cTn') if timing is not None else ():
        if step.get('presetClass') == 'exit':
            leaves |= {t.get('spid') for t in step.getparent().iter(P + 'spTgt')}
    taken = [named(sh._element) for sh in ooxml.walk(slide.shapes) if str(sh.shape_id) in leaves]
    charts = [r.target_part for r in slide.part.rels.values()
              if not r.is_external and r.reltype == RT.CHART]
    book = any(r.reltype == RT.PACKAGE for c in charts for r in c.rels.values())
    return taken, [named(el) for el in ooxml.unseen(slide)], book


def kind(el):
    '''What an object is, as its short name says: Title, Text, Shape, Picture, Table, Chart,
    Object, Line or Group.'''
    tag = local(el)
    if tag == 'sp':
        ph = el.find('./' + P + 'nvSpPr/' + P + 'nvPr/' + P + 'ph')
        if ph is not None and ph.get('type') in ('title', 'ctrTitle'): return 'Title'
        return 'Text' if has_text(el) else 'Shape'
    if tag == 'graphicFrame':
        data = el.find('.//' + A + 'graphicData')
        uri = data.get('uri', '') if data is not None else ''
        return 'Table' if uri.endswith('/table') else 'Chart' if 'chart' in uri else 'Object'
    return {'pic': 'Picture', 'cxnSp': 'Line', 'grpSp': 'Group'}[tag]


def short_name(slide):
    '''Name every object on the slide by its kind, numbered in drawing order ("Text 3",
    "Picture 1"); the title is "Title". A shape's fallback copy for older versions of PowerPoint
    (mc:Fallback) is left as it is, since PowerPoint shows the live one. Returns how many objects
    were named.'''
    count, named = {}, 0
    for el in slide.shapes._spTree.iter(*NAMED):
        if any(local(a) == 'Fallback' for a in el.iterancestors()): continue
        c = ooxml.cnvpr(el)
        if c is None: continue
        k = kind(el)
        if k == 'Title' and 'Title' not in count:
            count['Title'] = 1; c.set('name', 'Title')
        else:
            count[k] = count.get(k, 0) + 1
            c.set('name', f'{k} {count[k]}')
        named += 1
    return named


# ---------------------------------------------------------------- the deck
def notes_slides(prs):
    '''The slides with speaker notes that are more than spaces, counted from 1. A notes page
    without a text box for notes has none.'''
    return [n for n, s in enumerate(prs.slides, 1)
            if s.has_notes_slide and s.notes_slide.notes_text_frame is not None
            and s.notes_slide.notes_text_frame.text.strip()]


def drop_notes_pages(prs):
    '''Remove every slide's notes page, with all it holds (its text, and the target of any link in
    it). Returns the slides that had one, counted from 1.'''
    dropped = []
    for n, slide in enumerate(prs.slides, 1):
        rids = [rid for rid, rel in slide.part.rels.items() if rel.reltype.endswith('/notesSlide')]
        for rid in rids: slide.part.drop_rel(rid)
        if rids: dropped.append(n)
    return dropped


def hidden_slides(prs):
    '''The hidden slides, counted from 1.'''
    return [n for n, s in enumerate(prs.slides, 1) if ooxml.is_hidden(s._element)]


P14 = '{http://schemas.microsoft.com/office/powerpoint/2010/main}'


def drop_slides(prs, numbers):
    '''Remove the slides numbered (from 1) in numbers, with the parts only they use, and every
    pointer to them: a link on another slide or its notes (a button that jumps to an answer key),
    an entry in a custom show, an entry in a section. Returns [(slide, object name)] for each link
    taken off. Stops, before anything is written, if any other part of the file still points at a
    removed slide.'''
    slides = list(prs.slides)
    gone = {slides[n - 1].part for n in numbers}
    gone_ids = {str(slides[n - 1].slide_id) for n in numbers}
    links = []
    for k, s in enumerate(slides, 1):
        if k in numbers: continue
        parts = [s.part] + ([s.notes_slide.part] if s.has_notes_slide else [])
        for part in parts:
            to_gone = [r for r, rel in part.rels.items()
                       if not rel.is_external and rel.target_part in gone]
            for rid in to_gone:
                for el in [e for e in part._element.iter() if e.get(R_ID) == rid]:
                    kinds = ('sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp')
                    owner = next((a for a in el.iterancestors() if local(a) in kinds), None)
                    cnv = owner.find('.//' + P + 'cNvPr') if owner is not None else None
                    links.append((k, cnv.get('name') if cnv is not None else 'an object'))
                    el.getparent().remove(el)
                part.drop_rel(rid)
    pres = prs.part._element
    rids = {r for r, rel in prs.part.rels.items()
            if not rel.is_external and rel.target_part in gone}
    for sld in list(pres.iter(P + 'sld')):               # custom shows list their slides
        if sld.get(R_ID) in rids: sld.getparent().remove(sld)
    for sid in list(pres.iter(P14 + 'sldId')):           # sections list their slides by id
        if sid.get('id') in gone_ids: sid.getparent().remove(sid)
    ids = prs.slides._sldIdLst
    for n in sorted(numbers, reverse=True):
        sld = ids[n - 1]
        rid = sld.rId
        ids.remove(sld)
        prs.part.drop_rel(rid)
    for part in prs.part.package.iter_parts():
        for rel in part.rels.values():
            if not rel.is_external and rel.target_part in gone:
                sys.exit(f'{part.partname} still points at a hidden slide to remove; take the '
                         'link off in PowerPoint, or keep the hidden slides (--hidden keep). '
                         'Nothing was written.')
    return links


EP = '{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}'


def stored_titles(prs, first_removed=False):
    '''Take the list of slide titles out of the file's properties (docProps/app.xml), and set its
    counts of slides, hidden slides and notes pages to the copy's. PowerPoint stores every slide's
    title there, and a removed slide's (an answer, say) would stay. With first_removed, the file's
    thumbnail goes too, since it is a picture of the first slide.'''
    package = prs.part.package
    try: props = package.part_related_by(RT.EXTENDED_PROPERTIES)
    except KeyError: props = None
    if props is not None:
        root = etree.fromstring(props.blob)
        for name in ('HeadingPairs', 'TitlesOfParts'):
            for el in root.findall(EP + name): root.remove(el)
        counts = {'Slides': len(prs.slides), 'HiddenSlides': len(hidden_slides(prs)),
                  'Notes': sum(s.has_notes_slide for s in prs.slides)}
        for name, count in counts.items():
            for el in root.findall(EP + name): el.text = str(count)
        props._blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    if first_removed:
        for rid in [r for r, rel in package._rels.items() if rel.reltype == RT.THUMBNAIL]:
            package.drop_rel(rid)


def post_copy(deck, out, drop_notes=False, hidden=None):
    '''
    Primary function: write the copy to post to out, and print what changed. On every slide,
    hidden ones too, since a posted file carries them: the animations and transition are removed
    (drop_animations()), the groups of text with no description are dissolved (dissolve()), and
    every object is given a short name (short_name()); then the comments are removed
    (drop_comments()), and the slide titles stored in the file's properties
    (stored_titles()). Speaker notes are listed, or their pages removed with drop_notes, and
    animated GIFs and the videos that aren't online are listed (animated_gifs(), videos()), since
    choosing the frame takes a look; a video that is a link to a website stays. Hidden
    slides are kept (hidden='keep') or removed ('drop'); with hidden slides and no choice, the
    script stops before writing anything. Slide numbers printed are the deck's own, with the copy's
    beside them where removing a hidden slide changes them. Returns the counts printed.
    '''
    prs = Presentation(deck)
    hid = hidden_slides(prs)
    if hid and hidden not in ('keep', 'drop'):
        sys.exit(f'hidden slide(s) {", ".join(map(str, hid))}: left out of the exported PDF, but a '
                 'posted PowerPoint file carries them, and a student can open them. Ask the '
                 'instructor, then run again with --hidden keep or --hidden drop. Nothing was '
                 'written.')
    gone = hid if hidden == 'drop' else []
    def said(n, word='slide '):
        '''A slide's number, and its number in the copy where that differs.'''
        now = n - sum(h < n for h in gone)
        return f'{word}{n}' if now == n else f'{word}{n} ({word}{now} in this copy)'
    inside = {n: left_in(s) for n, s in enumerate(prs.slides, 1) if n not in gone}
    totals = {'animations': 0, 'transitions': 0, 'groups': 0, 'named': 0}
    dissolved = []                     # (slide, [group ids])
    for n, slide in enumerate(prs.slides, 1):
        a, t = drop_animations(slide._element)
        totals['animations'] += a; totals['transitions'] += t
        done, kept = dissolve(slide)
        totals['groups'] += len(done)
        if done and n not in gone: dissolved.append((n, done))
        for gid, why in kept if n not in gone else ():
            print(f'{said(n)}: group {gid} kept: {why}')
        totals['named'] += short_name(slide)
    gifs = [(n, name) for n, name, _ in animated_gifs(prs) if n not in gone]
    played = [(n, name + (f' ({url})' if url else '')) for n, _, name, _, url in videos(prs)
              if n not in gone and not url.startswith('http')]
    # A removed slide's comments and notes go with it, so only the other slides are listed.
    commented = [n for n in drop_comments(prs) if n not in gone]
    notes = [n for n in notes_slides(prs) if n not in gone]
    if drop_notes:
        drop_notes_pages(prs)
    links = drop_slides(prs, hid) if hid and hidden == 'drop' else []
    stored_titles(prs, first_removed=1 in gone)
    prs.save(out)
    on = lambda sl: ', '.join(said(n, '') for n in sl)
    print(f'wrote {out}: animations removed on {totals["animations"]} slides, transitions '
          f'on {totals["transitions"]}; {totals["groups"]} groups dissolved; '
          f'{totals["named"]} objects named'
          + (f'; comments removed on slide(s) {on(commented)}' if commented else ''))
    if notes and drop_notes:
        print(f'speaker notes removed on slide(s) {on(notes)}')
    elif notes:
        print(f'speaker notes on slide(s) {on(notes)}: screen readers read them; check that '
              'they are meant for students (--drop-notes removes them)')
    if hid:
        print(f'hidden slide(s) {", ".join(map(str, hid))} ' + ('removed' if hidden == 'drop' else
              'kept: a student who opens the file can see them'))
    if gifs:
        print(f'animated GIFs on slide(s) {on(sorted({n for n, _ in gifs}))}: each still moves in '
              'this copy; before posting, replace it with a still picture that shows its point:')
        for n, name in gifs: print(f'  {said(n)}: {name}')
    if played:
        print(f'videos that aren\'t online, on slide(s) {on(sorted({n for n, _ in played}))}: '
              'before posting, replace each with a still picture:')
        for n, name in played: print(f'  {said(n)}: {name}')
    for k, what in ((0, 'objects that a build took off the slide, and that now stay on it: check '
                        'that none covers something'),
                    (1, 'objects turned off in the Selection Pane, which a student can turn on: '
                        'delete any they shouldn\'t see')):
        if any(found[k] for found in inside.values()): print(f'{what}:')
        for n, found in inside.items():
            if found[k]: print(f'  {said(n)}: {", ".join(found[k])}')
    books = [n for n, found in inside.items() if found[2]]
    if books:
        print(f'charts that carry their workbook, on slide(s) {on(books)}: a student can open its '
              'data; if they shouldn\'t, replace the chart with a picture and its description')
    for n, name in links:
        print(f'{said(n)}: the link on {name} to a removed slide was taken off')
    if dissolved:                      # a figure with text labels and no description looks the same
        print('groups dissolved, by slide; check that none was a figure missing its description:')
        for n, ids in dissolved: print(f'  {said(n)}: {", ".join(ids)}')
    if totals['groups']:
        print(f'check the reading order again: python3 order.py check {out}')
    return dict(totals, comments=commented, notes=notes, hidden=hid, gifs=gifs, videos=played)


def main():
    ap = argparse.ArgumentParser(
        description='Make a copy of a finished deck to post as a PowerPoint file.')
    ap.add_argument('deck')
    ap.add_argument('-o', '--out', help='the copy to write (default: <deck>_post.pptx)')
    ap.add_argument('--drop-notes', action='store_true', help='remove the speaker notes too')
    ap.add_argument('--hidden', choices=['keep', 'drop'],
                    help='keep or remove hidden slides; needed when the deck has any')
    a = ap.parse_args()
    out = a.out or os.path.splitext(a.deck)[0] + '_post.pptx'
    if os.path.exists(out):
        sys.exit(f'{out} exists; refusing to overwrite')
    post_copy(a.deck, out, a.drop_notes, a.hidden)


if __name__ == '__main__':
    main()
