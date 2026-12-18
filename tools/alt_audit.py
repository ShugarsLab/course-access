#!/usr/bin/env python3
'''
alt_audit.py —- triage the alt text on every picture in a .pptx deck.

Why this exists: alt-text fields that contain uninformative content (a file
name, the word 'Image') are counted as complete by checkers that only ask
whether alt text exists. This script checks whether it is *useful*. It sorts
every picture's alt text into real descriptions, file names, generic labels,
text too short to describe a figure, and empty; counts pictures already marked
decorative, or covered by their group's description, separately; estimates how
many of the rest need a real description and how many are possibly decorative;
and prints a worklist by slide. Every verdict is a lead to check on the slide:
a small picture can carry meaning, and a long description can still be wrong.
It also lists any description, on a picture, shape or group, that still starts
with a review label ("[a] "), which a screen reader would read aloud (see
labels_left()), and the other objects Check Accessibility will list as missing
alt text, sorted by what to do about each, with the number it should list in all
(see undescribed()). It reports; it doesn't change the deck.

How it decides (see audit() below):
  1. Each picture gets a verdict from its alt text (classify()), unless it is
     already marked decorative, or sits in a group that is described or
     decorative (the group's description covers it).
  2. A picture already shown earlier in the same build (the same image on an
     earlier slide of a run with the same title) is a repeat: possibly
     decorative, since the first slide carries the description.
  3. Otherwise it is *possibly decorative* if it is small (under SIZE_FLOOR of
     the slide) or the same image appears in more than REPEAT_CEIL places in
     the deck (a logo, an icon), counting each build once.
  4. The action combines these: a real description, a decorative flag already
     set, or a described group is 'ok'; otherwise a repeat or a possibly
     decorative picture is 'possibly-decorative', and anything else
     'NEEDS-DESCRIPTION'.

The other objects are those directly on a slide, not inside a group, with no
description and no decorative flag: a shape or line with no text, a group, and a
chart or diagram. Text boxes, tables, placeholders and pieces inside a group
aren't listed, since Check Accessibility doesn't list them. Groups are sorted by
whether they hold text and have a build (see kind_of()). On the decks it was
compared with, the count matched Check Accessibility's; charts and diagrams, and
hidden slides, haven't been compared yet.

Usage:
    python3 alt_audit.py deck.pptx [deck2.pptx ...]
    python3 alt_audit.py --csv findings.csv deck.pptx
'''

import argparse, csv, hashlib, os, re, sys, collections

try:
    from pptx import Presentation
except ImportError:
    sys.exit('python-pptx required:  pip3 install python-pptx')

import ooxml

FILE_EXT   = re.compile(r'\.(png|jpe?g|gif|tiff?|pdf|mov|svg|heic|emf|wmf)$', re.I)
# A screenshot's file name ("Screen Shot 2022-04-09 at 10.32.11", "Screenshot", "Pasted Graphic 3"),
# not a description that starts with the word ("Screenshot of the penguins data set ...").
SCREENSHOT = re.compile(r'^(?:(?:screen\s?shot|screenshot)(?:[\s_-]*\d|\s*$)|pasted(?:[\s_-]*(?:image|graphic|movie|file))?[\s_-]*\d*\s*$)', re.I)
GENERIC    = re.compile(
    r'^(image|picture|graphic|photo|shape|line|object|equation|content placeholder'
    r'|pasted[- ]?(image|movie|file))([ _-]?\d+)?$', re.I)
REPEATWORD = re.compile(r'^(\w+)( \1)+$', re.I)      # e.g. 'Line Line'
# A review label left at the start of a description: '[a] ', '[b2] ' (review_notes.py's labels).
LABEL      = re.compile(r'^\[[a-z]\d*\]\s*')

# A figure smaller than this fraction of the slide is possibly decorative.
SIZE_FLOOR = 0.03
# An identical image in more than this many places (each build counted once) is possibly branding.
REPEAT_CEIL = 3
# Shorter than this is too terse to describe a quantitative figure.
MIN_USEFUL_LEN = 15


def classify(alt, shape_name):
    '''Step 1: a verdict from the alt text alone. Checked in this order, first match wins:
    MISSING (empty), FILENAME (ends in .png etc., or a screenshot's name: "Screen Shot 2022-04-09 at
    10.32.11"), GENERIC
    ("Image", "Picture 3", "Line Line"), ECHOES_NAME (same as the shape's name in the
    Selection Pane), TOO_SHORT (under MIN_USEFUL_LEN characters), else SUBSTANTIVE.
    (Pictures already marked decorative get DECORATIVE in audit() and never reach this.)'''
    alt = (alt or '').strip()
    if not alt:
        return 'MISSING'
    if FILE_EXT.search(alt) or SCREENSHOT.match(alt):
        return 'FILENAME'
    if GENERIC.match(alt) or REPEATWORD.match(alt):
        return 'GENERIC'
    if alt.lower() == (shape_name or '').strip().lower():
        return 'ECHOES_NAME'
    if len(alt) < MIN_USEFUL_LEN:
        return 'TOO_SHORT'
    return 'SUBSTANTIVE'


def alt_of(shape):
    '''A shape's alt text (its cNvPr's descr), or None.'''
    c = ooxml.cnvpr(shape._element)
    return c.get('descr') if c is not None else None


def marked_decorative(shape):
    '''True if the picture already carries PowerPoint's decorative flag.'''
    return ooxml.is_decorative(shape._element)


def is_picture(shape):
    '''A picture, including one in a picture placeholder (python-pptx reports those as PLACEHOLDER).'''
    return shape._element.tag.endswith('}pic')


walk = ooxml.walk                         # every shape, descending into groups


def covering_group(shape):
    '''The group whose description, or decorative flag, covers this shape (the outermost such
    group), or None.'''
    found = None
    for anc in shape._element.iterancestors():
        if ooxml.local(anc) != 'grpSp':
            continue
        c = ooxml.cnvpr(anc)
        if ooxml.is_decorative(anc) or classify(c.get('descr') if c is not None else '', '') == 'SUBSTANTIVE':
            found = anc
    return found


def _title(slide):
    '''A slide's title, normalized, for telling which slides make up one build.'''
    t = slide.shapes.title
    return ' '.join(t.text_frame.text.split()).lower() if t is not None and t.has_text_frame else ''


def audit(path):
    '''One record per picture: its verdict (step 1), whether it repeats an earlier slide of
    its build (step 2) or is possibly decorative (step 3), and the action that follows
    (step 4). Two passes, because a repeat can only be counted once every picture in the
    deck has been seen. Slides count from 1.'''
    prs = Presentation(path)
    slide_area = prs.slide_width * prs.slide_height
    records = []
    places = collections.defaultdict(set)        # image -> the builds it appears in
    first_in_run = {}                            # (build, image) -> the slide it first appears on

    # First pass: every picture on every slide, including pictures inside groups. A build is a
    # run of consecutive slides with the same title (untitled slides each stand alone).
    run, prev_title = 0, None
    for index, slide in enumerate(prs.slides, 1):
        title = _title(slide)
        if not title or title != prev_title:
            run += 1
        prev_title = title
        for shape in walk(slide.shapes):
            if not is_picture(shape):
                continue
            # A short fingerprint of the image file, to count repeats across the deck.
            try:
                digest = hashlib.md5(shape.image.blob).hexdigest()[:8]
            except Exception:
                digest = f'?{index}-{shape.shape_id}'   # a linked or unreadable image: never a repeat
            places[digest].add(run)
            first = first_in_run.setdefault((run, digest), index)
            # Share of the slide the picture covers (0.03 = 3%).
            try:
                size = (shape.width * shape.height) / slide_area
            except Exception:
                size = 0.0
            # Step 1: a decorative flag already set wins, then a group's description or flag;
            # otherwise judge the alt text.
            if marked_decorative(shape):
                verdict = 'DECORATIVE'
            elif covering_group(shape) is not None:
                verdict = 'IN_GROUP'
            else:
                verdict = classify(alt_of(shape), shape.name)
            records.append({
                'slide': index,
                'hidden': ooxml.is_hidden(slide),
                'shape': shape.name,
                'hash': digest,
                'size': size,
                'alt': (alt_of(shape) or '').strip(),
                'verdict': verdict,
                'repeat_of': first if first != index else None,
                # directly on the slide, not inside a group (as Check Accessibility counts)
                'top': not any(ooxml.local(a) == 'grpSp' for a in shape._element.iterancestors()),
            })

    # Second pass, once every repeat has been counted.
    for record in records:
        # Steps 2 and 3: a repeat within a build; small; or in more than REPEAT_CEIL builds.
        if record['repeat_of']:
            record['why'] = f'a repeat of slide {record["repeat_of"]}'
        elif record['size'] < SIZE_FLOOR:
            record['why'] = f'small: {record["size"] * 100:.0f}% of the slide'
        elif len(places[record['hash']]) > REPEAT_CEIL:
            record['why'] = f'the same image in {len(places[record["hash"]])} places'
        else:
            record['why'] = ''
        record['decorative'] = bool(record['why'])
        # Step 4: the action. A real description, an existing decorative flag or a covering
        # group is left alone, even on a small or repeated picture; the rest need a decision.
        if record['verdict'] in ('SUBSTANTIVE', 'DECORATIVE', 'IN_GROUP'):
            record['action'] = 'ok'
        elif record['decorative']:
            record['action'] = 'possibly-decorative'
        else:
            record['action'] = 'NEEDS-DESCRIPTION'
    return records


def labels_left(path):
    '''Every description that starts with a review label, on any picture, shape or group:
    [(slide, shape name, description)]. The labels identify objects during the review; they
    belong in object names and notes, never in the description itself. Listed, not removed: a
    description could start with a bracketed letter on purpose.'''
    out = []
    for index, slide in enumerate(Presentation(path).slides, 1):
        for shape in walk(slide.shapes):
            alt = (alt_of(shape) or '').strip()
            if LABEL.match(alt):
                out.append((index, shape.name, alt))
    return out


# ---------------------------------------------------------------- other objects
# What to do about each kind of object undescribed() lists, as the report says it.
KINDS = {
    'shape': ('shapes or lines with no text',
              'mark them decorative, or describe one that points at something'),
    'build': ('groups of text kept for a build',
              'expected, since a description would hide the text in the PDF'),
    'callout': ('groups of text with no build',
                'ungroup a callout box (stage 1); describe a figure whose labels are text'),
    'figure': ('groups with no text', 'describe each figure, or mark it decorative'),
    'chart': ('charts or diagrams', 'describe them'),
}


def has_text(el):
    '''Whether any text in an object (an equation's included) is more than spaces.'''
    return any((t.text or '').strip() for t in el.iter() if ooxml.local(t) == 't')


def animated(slide_el):
    '''The ids of the shapes a build (animation) on the slide points at.'''
    timing = slide_el.find(ooxml.P + 'timing')
    return ({t.get('spid') for t in timing.iter(ooxml.P + 'spTgt')}
            if timing is not None else set())


def kind_of(el, builds):
    '''What an undescribed object is, as a key of KINDS: a shape or line with no text, a group
    (of text with a build, of text without one, or with no text: a figure), or a chart or
    diagram. None for anything Check Accessibility doesn't list: text, tables, placeholders.'''
    tag = ooxml.local(el)
    if tag in ('sp', 'cxnSp'):
        return None if ooxml.is_placeholder(el) or has_text(el) else 'shape'
    if tag == 'grpSp':
        if not has_text(el): return 'figure'
        return 'build' if ooxml.cnvpr(el).get('id') in builds else 'callout'
    if tag == 'graphicFrame':
        data = el.find('.//' + ooxml.A + 'graphicData')
        return None if data is not None and data.get('uri', '').endswith('/table') else 'chart'
    return None                                   # pictures are audit()'s


def undescribed(path):
    '''The objects other than pictures that Check Accessibility lists as missing alt text: on
    each slide, those directly on it with no description and no decorative flag, by kind
    (kind_of()). [(slide, hidden, kind, shape id, name)]; slides count from 1.'''
    out = []
    for n, slide in enumerate(Presentation(path).slides, 1):
        builds = animated(slide._element)
        for el in slide.shapes._spTree:
            el = ooxml.unwrap(el)
            c = ooxml.cnvpr(el) if el is not None else None
            if c is None or (c.get('descr') or '').strip() or ooxml.is_decorative(el):
                continue
            k = kind_of(el, builds)
            if k:
                out.append((n, ooxml.is_hidden(slide), k, c.get('id'), c.get('name') or ''))
    return out


def report_undescribed(records, found):
    '''Print the other objects by kind and by slide, and the number Check Accessibility should
    list as missing alt text: these, and the pictures directly on a slide with no description
    and no decorative flag.'''
    pictures = sum(1 for r in records if r['verdict'] == 'MISSING' and r['top'])
    print(f'  -> Check Accessibility should list {len(found) + pictures} as missing alt text '
          f'({pictures} pictures, {len(found)} other objects)')
    if not found:
        return
    print('\n  OTHER OBJECTS WITH NO DESCRIPTION')
    for k, (what, todo) in KINDS.items():
        rows = [f for f in found if f[2] == k]
        if not rows:
            continue
        print(f'    {what} ({len(rows)}): {todo}')
        by_slide = collections.defaultdict(list)
        for slide, hidden, _, sid, _ in rows:
            by_slide[(slide, hidden)].append(sid)
        for (slide, hidden), ids in sorted(by_slide.items()):
            print(f"      slide {slide:>3}{' (hidden)' if hidden else ''}  ids {', '.join(ids)}")


def report(path, records):
    '''Print the counts by verdict, the two totals that need work, and a worklist by slide.'''
    counts = collections.Counter(r['verdict'] for r in records)
    todo = [r for r in records if r['action'] == 'NEEDS-DESCRIPTION']
    decor = [r for r in records if r['action'] == 'possibly-decorative']

    print(f'\n{os.path.basename(path)}')
    other = counts.get('TOO_SHORT', 0) + counts.get('ECHOES_NAME', 0)
    print(f'  {len(records)} images: '
          f"{counts.get('SUBSTANTIVE', 0)} described, "
          f"{counts.get('DECORATIVE', 0)} marked decorative, "
          f"{counts.get('IN_GROUP', 0)} covered by their group's description, "
          f"{counts.get('FILENAME', 0)} filename, "
          f"{counts.get('GENERIC', 0)} generic, "
          f"{other} too short or the shape's name, "
          f"{counts.get('MISSING', 0)} empty")
    on_hidden = lambda rs: (f' ({sum(r["hidden"] for r in rs)} on hidden slides)'
                            if any(r['hidden'] for r in rs) else '')
    print(f'  -> {len(todo)} need a real description{on_hidden(todo)}; '
          f'{len(decor)} possibly decorative{on_hidden(decor)} (check each on its slide)')

    for heading, rows in (('WORKLIST: needs a description', todo), ('POSSIBLY DECORATIVE (check)', decor)):
        if not rows:
            continue
        print(f'\n  {heading}')
        for record in sorted(rows, key=lambda r: r['slide']):
            current = record['alt'] or '(empty)'
            hidden = ' (hidden)' if record['hidden'] else ''
            print(f"    slide {record['slide']:>3}{hidden}  {record['size']*100:>4.0f}% of slide  "
                  f"currently: {current[:50]!r}" + (f"  ({record['why']})" if record['why'] else ''))


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('decks', nargs='+')
    parser.add_argument('--csv', help='write all findings to this CSV')
    args = parser.parse_args()
    if args.csv:
        ooxml.check_output(args.csv, args.decks)

    everything = []
    for deck in args.decks:
        records = audit(deck)          # a record per picture
        for record in records:
            record['deck'] = os.path.basename(deck)
        report(deck, records)          # print the summary and worklist
        report_undescribed(records, undescribed(deck))   # the other objects, and the total
        left = labels_left(deck)       # review labels still at the start of a description
        if left:
            print(f'\n  REVIEW LABELS LEFT IN DESCRIPTIONS ({len(left)}): remove each label')
            for slide, name, alt in left:
                print(f'    slide {slide:>3}  {name[:30]!r}  {alt[:50]!r}')
        everything.extend(records)

    # Optionally, every picture's record from every deck, for sorting in a spreadsheet.
    if args.csv:
        with open(args.csv, 'w', newline='', encoding='utf-8') as handle:
            fields = ['deck', 'slide', 'hidden', 'shape', 'size', 'verdict', 'decorative', 'why',
                      'action', 'alt']
            writer = csv.DictWriter(handle, fieldnames=fields, extrasaction='ignore')
            writer.writeheader()
            writer.writerows(everything)
        print(f'\nWrote {len(everything)} rows to {args.csv}')


if __name__ == '__main__':
    main()
