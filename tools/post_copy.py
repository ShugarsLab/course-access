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
students, so the slides with notes are listed; --drop-notes removes them.

Usage:
    python3 post_copy.py deck.pptx [-o out.pptx] [--drop-notes]

It writes a new file (-o, or <deck>_post.pptx), never over an existing one. Run it on the finished
teaching copy, after `review_notes.py clear`, and check the reading order again afterwards
(`order.py check`): a dissolved group's pieces take its place in the order.

Groups are dissolved with `group.py`'s ungroup_in(), which keeps each piece where it appears and
copies the group's fill down to pieces that use it. A group with a description (a figure), one
marked decorative, and one with no text in it are kept, the last listed, since a figure's group
with no description needs one; a rotated or flipped group is kept and listed too, for PowerPoint to
dissolve. Objects are named by kind and numbered on each slide (see short_name()). Comments are
removed with the parts that hold them, in both formats PowerPoint writes (see drop_comments()).
'''
import argparse, os, sys
from pptx import Presentation
import group, ooxml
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
    '''Dissolve the slide's groups of text that have no description and aren't decorative, those
    inside them too once they are on the slide. Returns ([ids dissolved], [(id, why kept)]).'''
    done, kept, tried = [], [], set()
    while True:
        todo = None
        for el in slide.shapes._spTree:
            if local(el) != 'grpSp': continue
            c = ooxml.cnvpr(el)
            gid = c.get('id')
            if gid in tried or (c.get('descr') or '').strip() or ooxml.is_decorative(el): continue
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
    '''The slides with speaker notes that are more than spaces, counted from 1.'''
    return [n for n, s in enumerate(prs.slides, 1)
            if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip()]


def post_copy(deck, out, drop_notes=False):
    '''
    Primary function: write the copy to post to out, and print what changed. On every slide,
    hidden ones too, since a posted file carries them: the animations and transition are removed
    (drop_animations()), the groups of text with no description are dissolved (dissolve()), and
    every object is given a short name (short_name()); then the comments are removed
    (drop_comments()). Speaker notes are listed, or removed with drop_notes. Returns the counts
    printed.
    '''
    prs = Presentation(deck)
    totals = {'animations': 0, 'transitions': 0, 'groups': 0, 'named': 0}
    dissolved = []                     # (slide, [group ids])
    for n, slide in enumerate(prs.slides, 1):
        a, t = drop_animations(slide._element)
        totals['animations'] += a; totals['transitions'] += t
        done, kept = dissolve(slide)
        totals['groups'] += len(done)
        if done: dissolved.append((n, done))
        for gid, why in kept:
            print(f'slide {n}: group {gid} kept: {why}')
        totals['named'] += short_name(slide)
    commented = drop_comments(prs)
    notes = notes_slides(prs)
    if drop_notes:
        for n in notes: prs.slides[n - 1].notes_slide.notes_text_frame.text = ''
    prs.save(out)
    on = lambda sl: ', '.join(map(str, sl))
    print(f'wrote {out}: animations removed on {totals["animations"]} slides, transitions '
          f'on {totals["transitions"]}; {totals["groups"]} groups dissolved; '
          f'{totals["named"]} objects named'
          + (f'; comments removed on slide(s) {on(commented)}' if commented else ''))
    if notes and drop_notes:
        print(f'speaker notes removed on slide(s) {on(notes)}')
    elif notes:
        print(f'speaker notes on slide(s) {on(notes)}: screen readers read them; check that '
              'they are meant for students (--drop-notes removes them)')
    if dissolved:                      # a figure with text labels and no description looks the same
        print('groups dissolved, by slide; check that none was a figure missing its description:')
        for n, ids in dissolved: print(f'  slide {n}: {", ".join(ids)}')
    if totals['groups']:
        print(f'check the reading order again: python3 order.py check {out}')
    return dict(totals, comments=commented, notes=notes)


def main():
    ap = argparse.ArgumentParser(
        description='Make a copy of a finished deck to post as a PowerPoint file.')
    ap.add_argument('deck')
    ap.add_argument('-o', '--out', help='the copy to write (default: <deck>_post.pptx)')
    ap.add_argument('--drop-notes', action='store_true', help='remove the speaker notes too')
    a = ap.parse_args()
    out = a.out or os.path.splitext(a.deck)[0] + '_post.pptx'
    if os.path.exists(out):
        sys.exit(f'{out} exists; refusing to overwrite')
    post_copy(a.deck, out, a.drop_notes)


if __name__ == '__main__':
    main()
