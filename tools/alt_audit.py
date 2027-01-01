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
(see undescribed()), and real tables that have alt text (described_tables()). And it lists
descriptions of lines, arrows and circles that name the drawing rather than its meaning
(describe_the_drawing()), and decorative boxes that single out part of a table or of code
(highlight_boxes()), and animated GIFs, which a picture sheet or a PDF shows as one still frame
(animated_gifs()), and videos (videos()), and lines whose bullet is a picture (picture_bullets()),
and tables with no header row (headerless_tables()). And it prints each description that leads into
the words after it as one sentence (lead_ins()), so that two swapped ones show. It reports; it
doesn't change the deck. It also lists the shapes that the count leaves out because they are inside
a group kept for a build, which the PDF has as figures with no description (inside_groups()).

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
description and no decorative flag: a shape or line with no text, a group, a
chart or diagram, and a text box filled with a picture or texture. Other text
boxes, tables, placeholders and pieces inside a group aren't listed, since
Check Accessibility doesn't list them. Groups are sorted by
whether they hold text and have a build (see kind_of()). On the decks it was
compared with, the count matched Check Accessibility's; charts and diagrams, and
hidden slides, haven't been compared yet.

Usage:
    python3 alt_audit.py deck.pptx [deck2.pptx ...]
    python3 alt_audit.py --csv findings.csv deck.pptx
'''

import argparse, csv, hashlib, io, os, re, sys, collections

try:
    from pptx import Presentation
    from pptx.oxml.ns import qn
    from PIL import Image
except ImportError:
    sys.exit('python-pptx required:  pip3 install python-pptx')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml

FILE_EXT   = re.compile(r'\.(png|jpe?g|gif|tiff?|pdf|mov|svg|heic|emf|wmf)$', re.I)
# A screenshot's file name ("Screen Shot 2022-04-09 at 10.32.11", "Screenshot", "Pasted Graphic 3"),
# not a description that starts with the word ("Screenshot of the penguins data set ...").
SCREENSHOT = re.compile(r'^(?:(?:screen\s?shot|screenshot)(?:[\s_-]*\d|\s*$)|pasted(?:[\s_-]*(?:image|graphic|movie|file))?[\s_-]*\d*\s*$)', re.I)
GENERIC    = re.compile(
    r'^(image|picture|graphic|photo|shape|line|object|equation|content placeholder'
    r'|pasted[- ]?(image|movie|file)|fig(ure)?\.?|chart|graph|diagram|table)'
    r'([ _-]?\d+([.-]\d+)?[a-z]?)?$', re.I)
# PowerPoint's own draft of a description, which nobody has checked (once someone has, they take
# this sentence out).
AUTO_ALT   = re.compile(r'(?:description automatically generated|ai-generated content may be'
                        r' incorrect)', re.I)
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
    10.32.11"), GENERIC ("Image", "Picture 3", "Line Line", or PowerPoint's own draft, such as
    "A graph ... Description automatically generated"), ECHOES_NAME (same as the shape's name in the
    Selection Pane), TOO_SHORT (under MIN_USEFUL_LEN characters), else SUBSTANTIVE.
    (Pictures already marked decorative get DECORATIVE in audit() and never reach this.)'''
    alt = (alt or '').strip()
    if not alt:
        return 'MISSING'
    if FILE_EXT.search(alt) or SCREENSHOT.match(alt):
        return 'FILENAME'
    if GENERIC.match(alt) or REPEATWORD.match(alt) or AUTO_ALT.search(alt):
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
    return ' '.join(ooxml.title_text(slide).split()).lower()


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
                own = ooxml.own_box(shape._element)
                if own is None: size = shape.width * shape.height / slide_area
                else:                       # as shown: a scaled group draws it larger or smaller
                    x0, y0, x1, y1 = ooxml.to_slide(shape._element, own)
                    size = abs((x1 - x0) * (y1 - y0)) / slide_area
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


# ---------------------------------------------------------------- lines, arrows and circles
# Words for the drawing itself, or for text by where it is, rather than for what the mark means.
DRAWING_RE = re.compile(r'\b(?:arrows?|circle[sd]?|underlin\w+|lines?(?!\s+(?:\d|of\s+code))'
                        r'|(?:next|previous|following|this|that)\s+label)\b', re.I)
MARK_RE = re.compile(r'arrow|line|connector|brace|bracket|ellipse|donut', re.I)      # shape types


def is_mark(el):
    '''Whether an object is a drawn mark with no text: a line, arrow, circle or bracket, or a group
    of only these.'''
    if ooxml.local(el) == 'grpSp':
        parts = [c for c in el if ooxml.local(c) in ('sp', 'cxnSp', 'grpSp', 'pic', 'graphicFrame')]
        return bool(parts) and all(is_mark(c) for c in parts)
    if ooxml.local(el) not in ('sp', 'cxnSp') or has_text(el):
        return False
    shape = el.find('.//' + ooxml.A + 'prstGeom')
    if ooxml.local(el) == 'cxnSp':
        return True
    return shape is not None and MARK_RE.search(shape.get('prst')) is not None


def describe_the_drawing(path):
    '''Descriptions on lines, arrows and circles that name the drawing ("An arrow points from the
    symbol to the next label") rather than what it means ("v sub i means"): [(slide, hidden, shape
    id, description)]. Listed to look at, not as errors: a path diagram's arrow may be right.'''
    out = []
    for n, slide in enumerate(Presentation(path).slides, 1):
        for shape in walk(slide.shapes):
            el, alt = shape._element, (alt_of(shape) or '').strip()
            if (DRAWING_RE.search(alt) and is_mark(el) and not marked_decorative(shape)
                    and covering_group(shape) is None):
                out.append((n, ooxml.is_hidden(slide), str(shape.shape_id), alt))
    return out


MONO_RE = re.compile(r'mono|code|courier|consol|menlo|monaco', re.I)


def box_of(shape):
    '''(left, top, right, bottom) of an object directly on a slide, or None.'''
    if None in (shape.left, shape.top, shape.width, shape.height):
        return None
    return shape.left, shape.top, shape.left + shape.width, shape.top + shape.height


def outline_only(el):
    '''Whether a shape is a drawn outline with nothing inside: a line around it, and no fill of its
    own or from its style.'''
    props = el.find(ooxml.P + 'spPr')
    line = props.find(ooxml.A + 'ln') if props is not None else None
    if line is None or line.find(ooxml.A + 'noFill') is not None:
        return False
    if props.find(ooxml.A + 'noFill') is not None:
        return True
    fills = [props.find(ooxml.A + f) for f in ('solidFill', 'gradFill', 'blipFill', 'pattFill')]
    ref = el.find(ooxml.P + 'style/' + ooxml.A + 'fillRef')
    return all(f is None for f in fills) and (ref is None or ref.get('idx') == '0')


def highlight_boxes(path):
    '''Decorative outlines (a box or circle with no fill) drawn over part of a table or of code:
    [(slide, hidden, shape id, 'a table' or 'code')]. What one singles out is often the point of the
    slide, and decorative means a listener never hears of it. A box with a fill hides cells
    instead (cells.py).'''
    out = []
    for n, slide in enumerate(Presentation(path).slides, 1):
        targets = []
        for shape in slide.shapes:
            if box_of(shape) is None:           # a repeated table may itself be decorative
                continue
            fonts = [f.get('typeface', '') for f in shape._element.iter(ooxml.A + 'latin')]
            if getattr(shape, 'has_table', False) and shape.has_table:
                targets.append((box_of(shape), 'a table'))
            elif shape.has_text_frame and fonts and all(MONO_RE.search(f) for f in fonts):
                targets.append((box_of(shape), 'code'))
        for shape in slide.shapes:
            el = shape._element
            kind = el.find(ooxml.P + 'spPr/' + ooxml.A + 'prstGeom')
            if (not marked_decorative(shape) or has_text(el) or kind is None or not outline_only(el)
                    or not re.search(r'rect|ellipse', kind.get('prst'), re.I) or not box_of(shape)):
                continue
            a = box_of(shape)
            for b, what in targets:
                wide = min(a[2], b[2]) - max(a[0], b[0])
                high = min(a[3], b[3]) - max(a[1], b[1])
                if wide > 0 and high > 0 and high < 0.9 * (b[3] - b[1]):
                    out.append((n, ooxml.is_hidden(slide), str(shape.shape_id), what))
                    break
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
    'ink': ('drawings or handwriting made with a pen', 'describe them'),
    'textured': ('text boxes filled with a picture or texture',
                 'expected: PowerPoint counts the fill as a picture, but the PDF reads the text. '
                 'Don\'t let its Quick Fix mark one decorative unless its words can go'),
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
    (of text with a build, of text without one, or with no text: a figure), a chart or
    diagram, or a text box filled with a picture. None for anything Check Accessibility doesn't
    list: other text, tables, placeholders.'''
    tag = ooxml.local(el)
    if tag in ('sp', 'cxnSp'):
        if ooxml.is_placeholder(el): return None
        if not has_text(el): return 'shape'
        return 'textured' if el.find(ooxml.P + 'spPr/' + ooxml.A + 'blipFill') is not None else None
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
            k = 'ink' if ooxml.is_ink(el) else kind_of(el, builds)
            if k:
                out.append((n, ooxml.is_hidden(slide), k, c.get('id'), c.get('name') or ''))
    return out


def inside_groups(path):
    '''Shapes and lines with no text, no description and no decorative flag, inside a group kept for
    a build: [(slide, hidden, shape id, name, the group's id)]. Check Accessibility lists the
    group alone, but the PDF has each of these as a figure with no description.'''
    out = []
    for n, slide in enumerate(Presentation(path).slides, 1):
        builds = animated(slide._element)
        def look(group, top):
            for child in group:
                el = ooxml.unwrap(child)
                c = ooxml.cnvpr(el) if el is not None else None
                if (c is None or ooxml.local(el) not in ('sp', 'cxnSp', 'grpSp')
                        or (c.get('descr') or '').strip() or ooxml.is_decorative(el)): continue
                if ooxml.local(el) == 'grpSp' and has_text(el): look(el, top)
                elif not has_text(el) and not ooxml.is_placeholder(el):
                    out.append((n, ooxml.is_hidden(slide), c.get('id'), c.get('name') or '', top))
        for el in slide.shapes._spTree:
            el = ooxml.unwrap(el)
            c = ooxml.cnvpr(el) if el is not None and ooxml.local(el) == 'grpSp' else None
            if (c is not None and not (c.get('descr') or '').strip()
                    and not ooxml.is_decorative(el) and kind_of(el, builds) == 'build'):
                look(el, c.get('id'))
    return out


def described_tables(path):
    '''Real tables with alt text: [(slide, hidden, shape id, alt text)]. PowerPoint can export such a
    table to PDF as a picture, with no rows or cells for a screen reader.'''
    out = []
    for n, slide in enumerate(Presentation(path).slides, 1):
        for el in slide._element.iter(qn('p:graphicFrame')):
            c = ooxml.cnvpr(el)
            alt = (c.get('descr') or '').strip() if c is not None else ''
            if alt and any(True for _ in el.iter(qn('a:tbl'))):
                out.append((n, ooxml.is_hidden(slide), c.get('id'), alt))
    return out


def headerless_tables(path):
    '''Tables with no header row marked, which Check Accessibility lists as missing one: [(slide,
    hidden, shape id, the first row's text)]. A table marked decorative isn't listed, but one in a
    decorative group is, as in PowerPoint.'''
    out = []
    for n, slide in enumerate(Presentation(path).slides, 1):
        for el in slide._element.iter(qn('p:graphicFrame')):
            tbl = el.find('.//' + qn('a:tbl'))
            if tbl is None or ooxml.is_decorative(el): continue
            props = tbl.find(qn('a:tblPr'))
            if props is not None and props.get('firstRow') in ooxml.TRUE: continue
            row = tbl.find(qn('a:tr'))
            cells = [''.join(t.text or '' for t in c.iter(qn('a:t'))).strip()
                     for c in (row.findall(qn('a:tc')) if row is not None else [])]
            out.append((n, ooxml.is_hidden(slide), ooxml.cnvpr(el).get('id'), ' | '.join(cells)))
    return out


# A description that runs on into the words after it: it ends in a verb ("v sub i means", "The square
# root in the denominator is the"), or belongs to a drawn mark and has no full stop.
LEADS_ON = re.compile(r'\b(?:means?|is|are|equals|labell?ed|called|shows?|gives?)(?: (?:the|an?))?$',
                      re.I)


def lead_ins(path):
    '''Descriptions that lead into the words read after them, as [(slide, hidden, shape id, the
    description, those words)], in reading order. A swapped pair ("x sub i means" / "Mean of x")
    passes every other check, and shows when the two are read together.'''
    out = []
    for n, slide in enumerate(Presentation(path).slides, 1):
        read = []                               # (shape id, description or None, text or None)
        def look(box):
            for child in box:
                el = ooxml.unwrap(child)
                if el is None or ooxml.local(el) not in ('sp', 'cxnSp', 'pic', 'grpSp',
                                                         'graphicFrame'): continue
                if ooxml.is_decorative(el): continue
                c = ooxml.cnvpr(el)
                alt = ' '.join((c.get('descr') or '').split())
                if alt:
                    on = LEADS_ON.search(alt) or is_mark(el) and not re.search(r'[.!?]$', alt)
                    read.append((c.get('id'), alt if on else None, None)); continue
                if ooxml.local(el) == 'grpSp': look(el); continue
                text = ' '.join(' '.join(t.text or '' for t in p.iter() if ooxml.local(t) == 't')
                                for p in el.iter(qn('a:p')))
                if text.strip(): read.append((c.get('id'), None, ' '.join(text.split())))
        look(slide.shapes._spTree)
        for (sid, alt, _), after in zip(read, read[1:] + [('', None, '(nothing after it)')]):
            if alt:
                out.append((n, ooxml.is_hidden(slide), sid, alt,
                            after[2] or '(another description)'))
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


def animated_gifs(prs):
    '''The animated GIFs shown on the slides, as (slide counted from 1, object name, object id): a
    picture, or a shape filled with one. A GIF with one frame is a still picture already; one that
    can't be read is listed, to be looked at.'''
    found = []
    for n, slide in enumerate(prs.slides, 1):
        for el in slide.shapes._spTree.iter(qn('p:pic'), qn('p:sp')):
            blip = el.find('.//' + qn('a:blip'))
            rel = slide.part.rels.get(blip.get(qn('r:embed'))) if blip is not None else None
            if rel is None or rel.is_external: continue
            blob = rel.target_part.blob
            if blob[:4] != b'GIF8': continue
            try:
                with Image.open(io.BytesIO(blob)) as image:
                    moves = getattr(image, 'n_frames', 1) > 1
            except (OSError, EOFError, SyntaxError, ValueError):
                moves = True
            if moves:
                c = ooxml.cnvpr(el)
                found.append((n, c.get('name') or 'a picture', c.get('id')))
    return found


def videos(prs):
    '''The videos on the slides, as (slide counted from 1, hidden, object name, object id, its web
    address, 'a file outside the deck' for a link to one, or '' for one stored in the deck). A PDF
    shows each as a still picture.'''
    found = []
    for n, slide in enumerate(prs.slides, 1):
        for el in slide.shapes._spTree.iter(qn('p:pic')):
            video = el.find(qn('p:nvPicPr') + '/' + qn('p:nvPr') + '/' + qn('a:videoFile'))
            if video is None: continue
            rel = slide.part.rels.get(video.get(qn('r:link')))
            url = rel.target_ref if rel is not None and rel.is_external else ''
            if url and not re.match(r'https?:', url): url = 'a file outside the deck'
            c = ooxml.cnvpr(el)
            found.append((n, ooxml.is_hidden(slide), c.get('name') or 'a video', c.get('id'),
                          url))
    return found


def picture_bullets(prs):
    '''Lines of text whose bullet is a picture, set on the line or in its text box, as (slide
    counted from 1, hidden, object id, the picture's file name in the deck, the line's text). A
    bullet can't hold a description, so a check mark beside the right answer reaches no listener. A
    picture bullet that comes from the slide's layout looks the same on every line, and isn't
    listed. In a table, the object is the table, and the file name says which cell.'''
    found = []
    for n, slide in enumerate(prs.slides, 1):
        bodies = [(el, el.find(qn('p:txBody')), '') for el in slide.shapes._spTree.iter(qn('p:sp'))]
        for el in slide.shapes._spTree.iter(qn('p:graphicFrame')):
            bodies += [(el, tc.find(qn('a:txBody')), f', table row {i}, column {j}')
                       for i, tr in enumerate(el.iter(qn('a:tr')), 1)
                       for j, tc in enumerate(tr.findall(qn('a:tc')), 1)]
        for el, body, cell in bodies:
            if body is None: continue
            styles = body.find(qn('a:lstStyle'))
            for para in body.iter(qn('a:p')):
                text = ''.join(t.text or '' for t in para.iter() if ooxml.local(t) == 't').strip()
                if not text: continue
                props = para.find(qn('a:pPr'))
                level = int(props.get('lvl', '0')) + 1 if props is not None else 1
                boxed = styles.find(qn(f'a:lvl{level}pPr')) if styles is not None else None
                bullets = [b for p in (props, boxed) if p is not None for b in p
                           if ooxml.local(b) in ('buNone', 'buChar', 'buAutoNum', 'buBlip')]
                if not bullets or ooxml.local(bullets[0]) != 'buBlip': continue
                blip = bullets[0].find(qn('a:blip'))
                rel = slide.part.rels.get(blip.get(qn('r:embed'))) if blip is not None else None
                name = ('a linked picture' if rel is None or rel.is_external
                        else os.path.basename(str(rel.target_part.partname)))
                found.append((n, ooxml.is_hidden(slide), ooxml.cnvpr(el).get('id'), name + cell,
                              text))
    return found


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
        pieces = inside_groups(deck)        # what the count above leaves out, and the PDF doesn't
        if pieces:
            print(f'\n  UNDESCRIBED SHAPES INSIDE THOSE GROUPS ({len(pieces)}): Check Accessibility '
                  'doesn\'t list them, but each is a figure with no description in the PDF. Mark a '
                  'background or an outline decorative, and describe an arrow that points at '
                  'something')
            by_slide = collections.defaultdict(list)
            for slide, hidden, sid, name, _ in pieces: by_slide[(slide, hidden)].append((sid, name))
            for (slide, hidden), found in by_slide.items():
                print(f"    slide {slide:>3}{' (hidden)' if hidden else ''}  ids "
                      + ', '.join(f'{sid} ({name[:20]})' for sid, name in found))
        tables = described_tables(deck)     # real tables PowerPoint may export as pictures
        if tables:
            print(f'\n  REAL TABLES WITH ALT TEXT ({len(tables)}): empty it, or the PDF may hold a '
                  'picture instead of a table (keep it only where the table just shows an idea)')
            for slide, hidden, sid, alt in tables:
                print(f"    slide {slide:>3}{' (hidden)' if hidden else ''}  id {sid}  {alt[:50]!r}")
        bare = headerless_tables(deck)
        if bare:
            print(f'\n  TABLES WITH NO HEADER ROW ({len(bare)}): Check Accessibility should list '
                  'each. Mark the header row, unless the first row is data, as in a vector or '
                  'matrix')
            for slide, hidden, sid, row in bare:
                print(f"    slide {slide:>3}{' (hidden)' if hidden else ''}  id {sid}  "
                      f'it starts {row[:50]!r}')
        leads = lead_ins(deck)              # descriptions read together with what follows
        if leads:
            print(f'\n  DESCRIPTIONS THAT LEAD INTO THE NEXT WORDS ({len(leads)}): read each as '
                  'one sentence')
            for slide, hidden, sid, alt, after in leads:
                print(f"    slide {slide:>3}{' (hidden)' if hidden else ''}  id {sid}  "
                      f'{alt[-80:]} / {after[:60]}')
        left = labels_left(deck)       # review labels still at the start of a description
        if left:
            print(f'\n  REVIEW LABELS LEFT IN DESCRIPTIONS ({len(left)}): remove each label')
            for slide, name, alt in left:
                print(f'    slide {slide:>3}  {name[:30]!r}  {alt[:50]!r}')
        drawn = describe_the_drawing(deck)     # what an arrow looks like, not what it means
        if drawn:
            print(f'\n  LINES, ARROWS AND CIRCLES DESCRIBED AS DRAWINGS ({len(drawn)}): check '
                  'each; say what it means ("v sub i means") rather than how it looks')
            for slide, hidden, sid, alt in drawn:
                where = f"slide {slide:>3}{' (hidden)' if hidden else ''}"
                print(f'    {where}  id {sid}  {alt[:80]!r}')
        boxes = highlight_boxes(deck)         # a row singled out, for the eye only
        if boxes:
            print(f'\n  HIGHLIGHT BOXES MARKED DECORATIVE ({len(boxes)}): each singles out part of '
                  'a table or of code; if that is the point of the slide, describe the box '
                  '("The row for Northridge: standard error 0.0255")')
            for slide, hidden, sid, what in boxes:
                print(f"    slide {slide:>3}{' (hidden)' if hidden else ''}  id {sid}  over {what}")
        gifs = animated_gifs(Presentation(deck))
        if gifs:
            print(f'\n  ANIMATED GIFS ({len(gifs)}): the PDF shows one frame, likely the first, '
                  'and so does the picture sheet; open each and check that frame shows its point')
            for slide, name, sid in gifs:
                print(f'    slide {slide:>3}  id {sid}  {name[:30]!r}')
        played = videos(Presentation(deck))
        if played:
            print(f'\n  VIDEOS ({len(played)}): the PDF shows each as a still picture; its '
                  'description should name the video and say why it is in the lecture')
            for slide, hidden, name, sid, url in played:
                where = f"slide {slide:>3}{' (hidden)' if hidden else ''}  id {sid}"
                print(f"    {where}  {name[:30]!r}  {url or 'stored in the deck'}")
        bullets = picture_bullets(Presentation(deck))
        if bullets:
            print(f'\n  PICTURE BULLETS ({len(bullets)}): a bullet can\'t hold a description, so '
                  'if the picture says something (a check mark by the right answer), it has to be '
                  'said in words')
            lines = collections.defaultdict(list)       # one entry per slide and picture
            for slide, hidden, _, name, text in bullets:
                lines[(slide, hidden, name)].append(text)
            for (slide, hidden, name), texts in lines.items():
                more = f' and {len(texts) - 1} more' if len(texts) > 1 else ''
                print(f"    slide {slide:>3}{' (hidden)' if hidden else ''}  {name}  "
                      f'{texts[0][:40]!r}{more}')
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
