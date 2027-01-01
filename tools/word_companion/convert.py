'''convert.py -- the conversion to a Word companion, run by convert() in ordered steps:
    0   check_paths, choose_settings   the paths checked before anything is written; the settings
    1   visible_slides                 the slides to convert
    2   document_title                 the document's title
    3   SlideWriter                    section headings from the agenda slides
    4   SlideWriter.write_slide        converter for each slide
    5   document_passes                passes over the whole document
    6   save                           the Word document and the generated copy
    7   report                         the report and the change list

A slide or a pass that fails is undone (snapshot, restore), skipped, and flagged.'''

import copy, csv, os, re, shutil, traceback, zipfile
from collections import Counter
from pptx import Presentation
from pptx.exc import PackageNotFoundError
from docx.oxml.ns import qn
from docx.shared import Pt
import guard, ooxml
from guard import lock_files
from . import context as ctx
from .settings import Settings, find_house_style, read_house_style
from .common import SKIP_PH, clean_text, clean_title, clip, descr, is_decorative, local, ph_info
from .common import SHAPE, q, stats_inc, unwrap
from .passes import add_code_markers, equation_pass, keep_spaces, letter_case_pass, list_pass
from .passes import number_pass, paren_pass, signs_pass, symbol_key_pass, tidy_spacing
from .output_tables import output_tables
from .document import Notes, classify_alt, figure_content, flush_number, flush_symbol
from .text import flush_label, key_text, para_key
from .equation_groups import has_omath
from .mathtext import math_words
from .headings import agenda_items, agenda_plan, close_titles, front_matter, is_title_slide
from .headings import join_lines, plain_boxes, same_words, slide_heading, title_slide_lines
from .tables import carry_notes, drop_filled_tables, drop_step_lines, grid_table, keep_rows_whole
from .tables import looks_like_grid
from .tables import point_to_filled_tables, related, table_axes, table_data, table_notes
from .labels import collect_figures, place_trailing_narration, touched
from .walk import drop_named_symbol, walk

SKIPPED_LINE = 'This slide could not be converted; check it in the slides or the PDF.'

class ConversionError(Exception):
    '''The converter could not read an input or write an output.

    Raised before conversion if:
    - The deck or house style is missing or unreadable.
    - The deck has no slides to convert.
    - An output folder is missing or not writable.
    - An output is open in another program.
    - An output would overwrite the deck, house style, or another output.

    Also raised if an output cannot be saved after conversion.
    '''

def convert(deck, out=None, changes=None, settings=None, house_style='auto'):
    '''Convert a deck. Each call starts a new document and review list, so it can be called again.
        out          write only this .docx (no copy in _snapshots/)
        changes      where to write the change list (default: beside the generated copy)
        settings     a Settings to use as it is
        house_style  otherwise, a filled-in house style to read: 'auto' for the nearest
                     house-style.md (find_house_style), None or 'none' for the built-in values

    Returns a list of slides and conversion steps that could not be completed. Each is also
    recorded in the review list. Returns an empty list if nothing was skipped. Raises
    ConversionError if an input cannot be read or an output cannot be written.'''

    # 0. The paths, checked before anything is written; then the settings: given, read from the
    #    course's house style, or the built-in values.
    check_paths(deck, house_style_path(deck, settings, house_style), output_paths(deck, out, changes))
    ctx.S = choose_settings(deck, settings, house_style)
    ctx.review.clear(); ctx.review.extend(ctx.S.read_flags)
    prs = open_deck(deck)
    base = os.path.splitext(deck)[0]

    # 1. The slides to convert: hidden slides are skipped and not numbered, as in the PDF.
    slides = visible_slides(prs)
    if not slides: raise ConversionError(f'the deck has no slides to convert (none, or all hidden): {deck}')

    # 2. The document's title: the deck's Title property, else the title slide's "Week N" line.
    ts = slides[0] if slides and is_title_slide(slides[0]) else None
    title = document_title(prs, ts, base)
    ctx.notes = Notes(title)
    if ts is not None and not ctx.S.SLIDE_HEADINGS: front_matter(ts, title)   # else under the title slide's heading

    # 3. Section headings come from repeated agenda slides (S.AGENDA_RE); see agenda_plan().
    writer = SlideWriter(slides, ts, title)

    # 4. Each slide in turn: its heading, then its shapes in reading order (walk), then any
    #    narration left over; a build that only adds to the slide before shares its heading.
    for i, s in enumerate(slides): writer.write_slide(i, s)

    # 5. Passes over the whole document: output as tables, code markers, spacing, numbers.
    document_passes(writer.failures)
    links_lost(slides); slide_links(slides)

    # 6. Save: the generated copy in _snapshots/, and <deck>.docx unless an edited one exists.
    # 7. Report: what was read, counted, flagged and changed; printed, and saved beside the copy.
    try:
        saved = save(deck, base, out)
        report(deck, saved, changes, writer.failures)
    except OSError as e:
        raise ConversionError(f'could not write {e.filename or "an output"}: {e.strerror or e}') from e
    return [what for what, _ in writer.failures]

def house_style_path(deck, settings, house_style):
    '''The house-style file convert() will read, or None (settings given, or none asked for).'''
    if settings is not None or house_style in (None, 'none'): return None
    return find_house_style(deck) if house_style == 'auto' else house_style

def output_paths(deck, out, changes):
    '''Return the paths of the converter's possible outputs, keyed by their purpose.'''
    if out:
        stem = os.path.splitext(out)[0]
        return {'the Word document': out, 'the report': stem + '_report.txt',
                'the change list': changes or stem + '_changes.csv'}
    base = os.path.splitext(deck)[0]
    gen = os.path.join(os.path.dirname(os.path.abspath(deck)), '_snapshots', os.path.basename(base) + '_generated.docx')
    stem = os.path.splitext(gen)[0]
    paths = {'the generated copy': gen, 'the Word document': base + '.docx', 'the report': stem + '_report.txt',
             'the change list': changes or stem + '_changes.csv'}
    if os.path.exists(paths['the Word document']): del paths['the Word document']   # an edited one is kept (save)
    return paths

def same_file(a, b):
    '''Whether two paths name one file: the same real path (a link or alias counts), or, for files
    that exist, the same file on disk (a hard link counts).'''
    if os.path.realpath(a) == os.path.realpath(b): return True
    return os.path.exists(a) and os.path.exists(b) and os.path.samefile(a, b)

def check_paths(deck, house_style, outputs):
    '''Step 0: raise ConversionError, unless the deck and the house style exist,
        each output's folder exists (_snapshots/ is made) and can be written to,
        no output is open in another program (a lock file beside it),
        no output is the deck, the house style or another output (same_file),
        no other output is <deck>.docx, the instructor's edited copy (only -o can name it)
    An existing output file is replaced, except an edited <deck>.docx. A Word document named with -o
    is copied to _snapshots/ first (see save).'''
    if not os.path.isfile(deck): raise ConversionError(f'the deck was not found: {deck}')
    inputs = {'the deck': deck}
    if house_style is not None:
        if not os.path.isfile(house_style): raise ConversionError(f'the house style was not found: {house_style}')
        inputs['the house style'] = house_style
    edited = os.path.splitext(deck)[0] + '.docx'
    doc = outputs.get('the Word document')
    if os.path.exists(edited) and not (doc and same_file(doc, edited)):
        inputs['the edited Word document'] = edited
    made = os.path.dirname(os.path.abspath(outputs['the generated copy'])) if 'the generated copy' in outputs else None
    seen = {}
    for what, path in outputs.items():
        folder = os.path.dirname(os.path.abspath(path))
        if folder != made and not os.path.isdir(folder):
            raise ConversionError(f'the folder for {what} does not exist: {folder}')
        if os.path.isdir(folder) and not os.access(folder, os.W_OK):
            raise ConversionError(f'the folder for {what} can\'t be written to: {folder}')
        locks = lock_files(path)
        if locks: raise ConversionError(f'{what} is open in another program: {path}; close it first, or delete the '
                                        f'lock file if it isn\'t open ({os.path.basename(locks[0])})')
        for inp, ip in inputs.items():
            if same_file(path, ip): raise ConversionError(f'{what} would be written over {inp}: {path}; choose another name')
        for other, op in seen.items():
            if same_file(path, op): raise ConversionError(f'{other} and {what} would be the same file: {path}; choose another name')
        seen[what] = path

def open_deck(deck):
    '''The deck, opened; ConversionError if it isn't a PowerPoint file that can be read.'''
    try: return Presentation(deck)
    except (PackageNotFoundError, zipfile.BadZipFile, KeyError, ValueError) as e:
        raise ConversionError(f'not a PowerPoint file (.pptx) that can be opened: {deck} (save a show or '
                              f'template, .ppsx or .potx, as .pptx first)') from e

def choose_settings(deck, settings, house_style):
    '''Step 0: the settings given; else the house style named, the nearest one ('auto'), or the
    built-in values.'''
    if settings is None:
        if house_style == 'auto': house_style = find_house_style(deck)
        try: settings = read_house_style(house_style) if house_style and house_style != 'none' else Settings()
        except (UnicodeDecodeError, OSError) as e:
            raise ConversionError(f'the house style could not be read as a text file (UTF-8): {house_style}') from e
    return settings

def visible_slides(prs):
    '''Step 1: the slides that aren't hidden; the hidden ones go on the review list.'''
    all_slides = list(prs.slides)
    hidden = [i + 1 for i, s in enumerate(all_slides) if ooxml.is_hidden(s)]
    ctx.numbers[:] = [i + 1 for i, s in enumerate(all_slides) if not ooxml.is_hidden(s)]
    if hidden:
        ctx.review.append(f'hidden slides skipped and not numbered, as in the exported PDF: {", ".join(map(str, hidden))}')
    for n, s in enumerate(prs.slides, 1):
        names = [] if n in hidden else ooxml.take_off_unseen(s)
        if names:
            ctx.review.append(f'slide {n}: turned off in the Selection Pane, so left out, as in the '
                              f'exported PDF: {"; ".join(names)}')
    return [s for s in all_slides if not ooxml.is_hidden(s)]

def document_title(prs, ts, base):
    '''Step 2: the deck's Title property, else the title slide's "Week N: ..." line, else the file name.'''
    title = prs.core_properties.title or ''
    if not title and ts is not None:            # no Title property: the title slide's "Week N: ..." line
        title = next((l for ls in title_slide_lines(ts) for l in ls if re.match(r'week\s*\d', l, re.I)), '')
        if title: ctx.review.append(f'no Title property in the deck; document title taken from the title slide: "{title}"')
    if not title:
        title = os.path.basename(base)
        ctx.review.append(f'no Title property in the deck, and no "Week N" line on a title slide: '
                          f'the document title is the file name, "{title}"; give the deck a Title '
                          '(File › Properties) and convert again, or change the title in Word '
                          '(File › Properties)')
    return title

def spoken_title(slide):
    '''A slide's title on one line, an equation in it in words.'''
    said = ooxml.title_text(slide, lambda om: math_words(om, ctx.notes.where))
    return ' '.join(said.replace('\x0b', ' ').split())

def slide_text(slide):
    '''What a slide says outside its title, its slide-number, date and footer boxes and its
    described figures, as two dicts of {paragraph key: its text}: what is read, and what is marked
    decorative.'''
    shown, decorative = {}, {}
    title = getattr(ooxml.title_shape(slide), '_element', None)
    def collect(container, hidden):
        for child in container:
            el = unwrap(child)
            if el is None or el is title: continue
            deco = hidden or is_decorative(el)
            if local(el) == 'grpSp':
                if not descr(el): collect(el, deco)
            elif local(el) == 'sp' and (ph_info(el) or ('', ''))[0] not in SKIP_PH:
                for ap in el.iter(q('a', 'p')):
                    key = para_key(ap)
                    if re.search(r'\w', key):
                        said = decorative if deco else shown
                        said[key] = ' '.join(key_text(key).split())
    collect(slide.shapes._spTree, False)
    return shown, decorative

def slide_look(slide):
    '''How a slide's lines of text look, tables' and titles' too, in order: [(the line's key, its
    words in pieces, each with whether it is bold or underlined and its color; the words crossed
    out)].
    A described group's text and anything decorative are left out, as in the companion.'''
    out = []
    def mark(pr):
        if pr is None: return (False, False, '')
        colors = [x for c in (pr.find(q('a', 'solidFill')), pr.find(q('a', 'highlight')))
                  if c is not None for x in c.iter()]
        return (pr.get('b') in ooxml.TRUE, pr.get('u', 'none') != 'none',
                ' '.join(f'{local(x)} {x.get("val", "")}' for x in colors))
    def look(container):
        for el in map(unwrap, container):
            if el is None or is_decorative(el) or local(el) not in SHAPES: continue
            if local(el) == 'grpSp':
                if not descr(el): look(el)
                continue
            if local(el) == 'sp' and (ph_info(el) or ('', ''))[0] in SKIP_PH: continue
            for ap in el.iter(q('a', 'p')):
                key, pieces, crossed = para_key(ap), [], ['']
                if not key.strip('|'): continue
                for r in ap.iter(q('a', 'r')):
                    pr = r.find(q('a', 'rPr'))
                    text = ''.join(t.text or '' for t in r.iter(q('a', 't')))
                    if text.strip():                    # a space's look isn't seen
                        if pieces and pieces[-1][1] == mark(pr): pieces[-1][0] += text.strip()
                        else: pieces.append([text.strip(), mark(pr)])
                    if pr is not None and pr.get('strike', 'noStrike') != 'noStrike':
                        crossed[-1] += text
                    else: crossed.append('')
                out.append((key, pieces, tuple(' '.join(x.split()) for x in crossed if x.strip())))
    look(slide.shapes._spTree)
    return out

def slide_pictures(slide):
    '''The pictures, charts, diagrams and tables on a slide, as two sets of codes for what each
    shows (figure_content): those that are read, and those marked decorative.'''
    shown, decorative = set(), set()
    def collect(container, hidden):
        for child in container:
            el = unwrap(child)
            if el is None: continue
            deco = hidden or is_decorative(el)
            if local(el) == 'grpSp': collect(el, deco)
            elif local(el) in ('pic', 'graphicFrame'):
                tbl = el.find('.//' + q('a', 'tbl'))
                (decorative if deco else shown).add(
                    figure_content(el) if tbl is None else repr(table_data(tbl)))
    collect(slide.shapes._spTree, False)
    return shown, decorative

def repeats_marked_decorative(slide, before):
    '''For REPEATS_IN_FULL: the shapes on a slide marked decorative that repeat something heard on
    the slide before, so that they can be written again. A logo or a footer that is decorative
    everywhere never counts. before: {what was heard or repeated there: the slide that describes
    it}. Returns (the shapes; the decorative groups they are in; those that are figures with no
    description left, or only a file name or placeholder -> that slide; the same dict for this
    slide).'''
    again, opened, back, now = set(), set(), {}, {}
    number, title = ctx.notes.number_now, ooxml.title_shape(slide)
    def keys(el):
        if local(el) == 'graphicFrame' and el.find('.//' + q('a', 'tbl')) is not None:
            return ['TBL|' + repr(table_data(el.find('.//' + q('a', 'tbl'))))]
        text = [para_key(ap).replace(' |', '|')                              # no space at its end
                for ap in el.iter(q('a', 'p')) if para_key(ap).strip('|')]
        if local(el) == 'grpSp' and not descr(el):   # its pieces are looked at one by one, unless
            key = f'FIG|{figure_content(el)}'        # they were in a described figure, unheard
            return [key] if key in before and not (text and all(k in before for k in text)) else []
        if local(el) == 'sp' and text: return text
        content = figure_content(el)
        return [f'FIG|{content}' if content else f'FIG|{descr(el)}'] if content or descr(el) else []
    def whole(el):
        '''A key for all of a group's text, so that a group shown again is known as a whole.'''
        text = [para_key(ap) for ap in el.iter(q('a', 'p')) if para_key(ap).strip('|')]
        return 'GROUP|' + '\n'.join(text) if local(el) == 'grpSp' and text else None
    def look(container, hidden):
        for el in map(unwrap, container):
            if el is None or title is not None and el is title._element or local(el) not in SHAPES:
                continue
            if local(el) == 'sp' and (ph_info(el) or ('', ''))[0] in SKIP_PH: continue
            deco, mine, group = hidden or ooxml.is_decorative(el), keys(el), whole(el)
            if group and not deco: now[group] = number
            if deco and mine and all(k in before for k in mine):
                figure, d = mine[0].startswith('FIG|'), descr(el)
                if figure and (not d or classify_alt(d, '') in ('FILENAME', 'GENERIC')):
                    back[el] = before[mine[0]]
                else: again.add(el)
                now.update({k: before[k] if el in back else number for k in mine})
                groups = [a for a in el.iterancestors() if local(a) == 'grpSp']
                if any(a in again for a in groups): continue       # all of it is written again
                outer = max((k for k, a in enumerate(groups) if ooxml.is_decorative(a)), default=-1)
                opened.update(groups[:outer + 1])
            elif mine and not deco: now.update({k: number for k in mine})
            elif deco and group in before:
                pieces = [d for d in el.iterdescendants() if local(d) in SHAPES]
                if any(k in before for d in pieces for k in keys(d)): again.add(el)
                else: back[el] = before[group]      # only the figure's description was heard
                now[group] = before[group] if el in back else number
            if local(el) == 'grpSp' and not descr(el) and el not in back: look(el, deco)
    look(slide.shapes._spTree, False)
    return again, opened, back, now

def left_in_groups():
    '''For REPEATS_IN_FULL: the text and described figures left out because their group is marked
    decorative, where another piece of the group is a repeat that is written again.'''
    n, left = ctx.notes, []
    for group in n.opened:
        for el in map(unwrap, group):
            if el is None or local(el) not in SHAPES or el in n.said_again or el in n.opened \
                    or el in n.point_back or ooxml.is_decorative(el): continue
            text = ''.join(t.text or '' for t in el.iter(q('a', 't')))
            said = ' '.join(text.split()) or descr(el)
            if said: left.append(clip(said, 60))
    return left

SHAPES = ('sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp')

def slide_links(slides):
    '''Step 5: each link or button that goes to another slide, as a line for the review list. The
    companion keeps its text only, and a button's text can read as a stray line.'''
    number = {s.part: i for i, s in enumerate(slides)}
    from .text import R_ID
    for i, s in enumerate(slides):
        for h in s._element.iter(q('a', 'hlinkClick')):
            if 'hlinksldjump' not in (h.get('action') or ''): continue
            try: to = number.get(s.part.rels[h.get(R_ID)].target_part) if h.get(R_ID) else None
            except KeyError: to = None
            holder = h.getparent().getparent()          # the run, or the shape's nvSpPr
            if h.getparent().tag != q('a', 'rPr'): holder = holder.getparent()
            text = ' '.join(''.join(t.text or '' for t in holder.iter(q('a', 't'))).split())
            goes = f'to {ctx.slide_label(to)}' if to is not None else 'to a slide the companion leaves out'
            ctx.review.append(f'{ctx.slide_label(i)}: "{text[:50] or "a shape"}" is a link {goes}; the '
                              'companion keeps only its text, so say where to go, or take the line out')

def links_lost(slides):
    '''Step 5: each web link in the slides' text that the companion didn't keep (a link in a table,
    say), as a line for the review list. A link counts as kept when the same address is a link
    from the same slide, or from the slide before with the same title (a build, whose repeated
    lines are written once).'''
    from .text import R_ID
    titles = [same_words(ooxml.title_text(s)) for s in slides]
    listed = set()
    for i, s in enumerate(slides):
        for h in s._element.iter(q('a', 'hlinkClick')):
            if h.getparent().tag != q('a', 'rPr'): continue      # a link on a shape, not on text
            try: rel = s.part.rels[h.get(R_ID)] if h.get(R_ID) else None
            except KeyError: rel = None
            if rel is None or not rel.is_external: continue
            url = rel.target_ref
            if (s.slide_id, url) in ctx.notes.links_kept: continue
            if i and titles[i] == titles[i - 1] and (slides[i - 1].slide_id, url) in ctx.notes.links_kept:
                continue
            if (s.slide_id, url) in listed: continue
            run = h.getparent().getparent()
            text = ''.join(t.text or '' for t in run.iter(q('a', 't'))).strip()
            ctx.review.append(f'{ctx.slide_label(i)}: the link "{text[:50]}" ({url}) is '
                              'not a link in the companion; add it in Word (Insert › Link)')
            listed.add((s.slide_id, url))

class SlideWriter:
    '''Steps 3 and 4. When made, it plans the sections, from repeated agenda slides or from titles
    like "Part 1: Basics". Then write_slide writes each slide in turn, carrying from one slide to
    the next whether a section has started, the agendas written in full, and the heading a build
    can join.'''
    def __init__(self, slides, ts, title):
        self.ts, self.title = ts, title
        self.failures = []                          # (what was skipped, traceback): slide numbers, step names
        agendas = [i for i, s in enumerate(slides) if ctx.S.AGENDA_RE.match(ooxml.title_text(s))]
        try:
            self.plan = agenda_plan(slides, agendas)
        except Exception as e:                      # the deck is still converted, without section headings
            self.plan = {}
            ctx.review.append(f'the agenda slides could not be read for section headings ({type(e).__name__}: {e}); '
                              f'the document has slide headings only (details at the end of the report)')
            self.failures.append(('the section headings', traceback.format_exc()))
        self.early = early = self.plan.pop('early', None)
        if early:
            at, name, rest = early
            if at is None:
                ctx.review.append(f'section "{name}" is listed in the agenda, but no agenda slide opens it; add its heading above its first slide')
            else:
                ctx.review.append(f'{ctx.slide_label(at)}: section "{name}" has no agenda slide of '
                                  'its own; its heading is placed above this slide (check)')
            for r in rest:
                ctx.review.append(f'section "{r}" is listed in the agenda, but no agenda slide opens it; add its heading above its first slide')
        has_sections = any(k == 'section' for k, _ in self.plan.values())
        # Without agendas, slides titled "Part 1: ..." (two or more) head the slides after them.
        parts = [] if has_sections else [i for i, s in enumerate(slides)
                                         if ctx.S.PART_RE.match(ooxml.title_text(s))]
        if len(parts) < 2: parts = []
        self.parts = parts
        self.title_level = 3 if has_sections or parts else 2   # slide titles sit under the section headings
        self.in_section = False                     # slides before the first section sit at level 2
        self.lists = []                             # (slide number, items) for agendas written in full
        self.on_slide = ({}, {}, set(), set())      # the last slide's text and pictures
        self.run = None                             # the heading the last slide wrote: a build can join it
        self.look = []                              # the last slide's lines and how each looks
        self.heard = {}                             # for repeats_marked_decorative()

    def write_slide(self, i, s):
        '''One slide (convert_slide), as a transaction. If converting it fails, the document goes
        back to what it was before the slide, including an earlier heading or table the slide
        changed; the slide is skipped and flagged (skip_slide), and the rest of the deck is still
        converted. Each paragraph and table written is recorded as the slide's (Notes.slide_of).'''
        saved = snapshot()
        try:
            self.convert_slide(i, s)
        except Exception as e:
            restore(saved)
            self.skip_slide(i, s, e)
        label_new(saved, ctx.slide_label(i))

    def skip_slide(self, i, s, error):
        '''A slide that couldn't be converted, written after the document is restored: its heading
        and one line saying so. The review list flags it, and the report keeps the error's
        details. Nothing carries over to the next slide: no repeat is skipped because of it, and
        no build joins it.'''
        n = i + 1
        ctx.notes.reset_slide_state(held=True)
        ctx.notes.this_slide = set(); ctx.notes.this_slide_tables = []
        ctx.notes.this_n = {}; ctx.notes.redoing = False
        ctx.notes.last_title = None; self.run = None
        try: tt = spoken_title(s)
        except Exception: tt = ''
        ctx.notes.doc.add_heading(slide_heading(n, n, tt), level=self.title_level if self.in_section else 2)
        ctx.notes.doc.add_paragraph(SKIPPED_LINE)
        stats_inc('slides that could not be converted')
        ctx.review.append(f'{ctx.slide_label(i)}: could not be converted '
                          f'({type(error).__name__}: {error}); skipped, and the document says so '
                          'in its place; check the slide by hand (details at the end of the '
                          'report)')
        self.failures.append((n, traceback.format_exc()))

    def convert_slide(self, i, s):
        '''One slide: a section heading if one starts here, its own heading, its shapes in reading
        order, any narration left over, and the join to the slide before if it is a build.'''
        n = i + 1                               # the slide's page in the exported PDF
        where = ctx.slide_label(i)              # PowerPoint's number, for the review list
        ctx.notes.new_slide(where); ctx.notes.slide = s
        ctx.notes.in_full = False; ctx.notes.number_now = n
        before, self.on_slide = self.on_slide, slide_text(s) + slide_pictures(s)
        look, self.look = self.look, slide_look(s)
        if self.early and self.early[0] == i:
            h = clean_title(self.early[1])
            ctx.notes.doc.add_heading(h, level=2); ctx.notes.section_heading = h; self.in_section = True
        t_el = getattr(ooxml.title_shape(s), '_element', None)
        tt = spoken_title(s)
        # Repeats are skipped only within a build: a slide with the slide before's title (or both
        # untitled). Under a new title, a repeated line is kept, or the new slide loses it
        # (an equation, or a symbol's meaning, repeated on a new slide).
        ctx.notes.same_title = same_words(tt) == ctx.notes.prev_title
        ctx.notes.prev_title = same_words(tt)
        self.shown_by_look(where, look if ctx.notes.same_title else [])
        if ctx.S.REPEATS_IN_FULL:               # nothing carries over from the slide before
            ctx.notes.same_title = False
            ctx.notes.prev_slide = set(); ctx.notes.prev_tables = []
            ctx.notes.said_again, ctx.notes.opened, ctx.notes.point_back, self.heard = \
                repeats_marked_decorative(s, self.heard)
            left = left_in_groups()
            if left:
                ctx.review.append(f'{where}: left out, since it is in a group marked decorative, '
                                  'though part of that group is written again: '
                                  f'"{"; ".join(left)}"')
            more = len(ctx.notes.said_again) + len(ctx.notes.point_back)
            if more:
                stats_inc('repeats marked decorative written again', more)
                # one wording for every slide, so the list joins them into one line
                ctx.review.append(f'{where}: what is marked decorative as a repeat of the slide '
                                  'before is written again; check that it comes where it belongs, '
                                  'since a repeat\'s place in the reading order may never have '
                                  'been checked')
        if not ctx.notes.same_title: ctx.notes.run_tables = set()
        agenda, sec_name = self.plan.get(i, (None, None))   # 'first', 'section', 'intro', 'closing'
        if agenda == 'section' and not sec_name:
            ctx.review.append(f'{where}: agenda slide with no matching section name')
        elif agenda == 'section' and sec_name == ctx.notes.section_heading:
            ctx.review.append(f'{where}: this agenda shows the same section in bold as the agenda before ("{sec_name}"); check the bold in the deck')
        if i == 0 and self.ts is not None:
            self.title_slide(s, where, t_el)
            self.run = None; return             # the document title and front matter
        hp = None
        if not ctx.S.SLIDE_HEADINGS:
            if self.title_heading(where, s, t_el, tt, agenda, sec_name): return
        else:
            hp = self.numbered_heading(i, n, where, s, tt, agenda, sec_name)
            if hp is None:
                self.run = None; return         # a repeated agenda, written as one line
        undo = ctx.notes.mark()
        self.slide_body(s, where, t_el)
        if ctx.S.SLIDE_HEADINGS and ctx.notes.repeats_since(undo):
            if not self.adds_only():
                # The slide has its own heading, so what it shares with the slide before is written
                # again: a formula its new labels explain, a question its new answers belong to. A
                # figure or table on both gets a line saying where it was (same_as_before).
                ctx.notes.back_to(undo)
                ctx.notes.same_title = False; ctx.notes.in_full = True
                self.slide_body(s, where, t_el)
                if not ctx.S.REPEATED_SENTENCES: leave_out_repeats(where, hp)
                stats_inc('slides with a repeated title written in full')
                if ctx.S.BUILD_RANGES:
                    ctx.review.append(f'{where}: same title as the slide before, but not a build '
                                      '(some of that slide isn\'t on this one), so it has its own '
                                      'heading and is written in full; if it is a build, join the '
                                      'headings')
            elif (hp._p.getnext().tag == qn('w:sectPr')
                  and not (ctx.S.BUILD_RANGES and self.is_build(n, tt, agenda))):
                ctx.notes.doc.add_paragraph(ctx.S.NOTHING_NEW); stats_inc('slides with nothing new')
        self.repeats_left_out(where, before, hp)
        if ctx.S.SLIDE_HEADINGS: self.join_build(n, where, tt, agenda, hp)

    def shown_by_look(self, where, before):
        '''List what a slide says only by how its text looks, which the companion doesn't say: words
        crossed out, and, in a build (before: the last slide's look), the same lines as the slide
        before but in another order, or with other words bold, underlined or colored. That is often
        how an answer is shown, and the companion would say that nothing is new. Also list a line
        said once more in a build, but above where it was (the first of two "False" answers, shown
        second): the companion writes the last one, which may go with another question.'''
        known = {(key, crossed) for key, _, crossed in before}
        for key, _, crossed in self.look:
            if crossed and (key, crossed) not in known:
                words = '", "'.join(clip(x, 50) for x in crossed)
                ctx.review.append(f'{where}: crossed out on the slide, and read as if it weren\'t: '
                                  f'"{words}"; say so in words, or take it out')
        lines = [[key for key, _, _ in look] for look in (before, self.look)]
        if before and not ctx.S.REPEATS_IN_FULL and not Counter(lines[0]) - Counter(lines[1]):
            left, now = Counter(lines[0]), []           # this slide without its last, new lines
            for key in lines[1]:
                if left[key]: left[key] -= 1; now.append(key)
            above = lambda ls, key: [Counter(ls[:i]) for i, k in enumerate(ls) if k == key]
            cells = {para_key(ap) for t in ctx.notes.slide._element.iter(q('a', 'tbl'))
                     for ap in t.iter(q('a', 'p'))}
            for key in dict.fromkeys(lines[1]):
                n = lines[0].count(key)
                if key in cells or not 0 < n < lines[1].count(key): continue
                if above(lines[0], key) != above(now, key):
                    ctx.review.append(f'{where}: "{clip(key.split("|")[0], 40)}" was on the slide '
                                      'before, and is here again above it; check that the new one '
                                      'is read with the line it belongs to')
        if not before or sorted(lines[0]) != sorted(lines[1]): return
        if lines[0] != lines[1]:
            if ctx.S.REPEATS_IN_FULL: return            # they are written in that order
            how = 'in another order'
        elif [x[1] for x in before] != [x[1] for x in self.look]:
            how = 'with other words bold, underlined or in color'
        else: return
        ctx.review.append(f'{where}: the same words as the slide before, {how}; if that shows an '
                          'answer or a step, say it in words')

    def repeats_left_out(self, where, before, hp):
        '''What is marked decorative on this slide and was on the one before is left out, like
        anything decorative. In a build that is right. On any other slide what is new may need its
        text or equations (a question its answers belong to), so the slide goes on the review list.
        A heading left with nothing under it gets the line that says so, whether the repeats are
        text or pictures.'''
        if ctx.S.REPEATS_IN_FULL: return        # written again (repeats_marked_decorative)
        shown, decorative, _, pictures = self.on_slide
        prev = {**before[0], **before[1]}
        if (hp is not None and hp._p.getnext().tag == qn('w:sectPr') and ctx.notes.same_title
                and (decorative or pictures) and all(k in prev for k in decorative)
                and pictures <= before[2] | before[3]):
            ctx.notes.doc.add_paragraph(ctx.S.NOTHING_NEW); stats_inc('slides with nothing new')
        gone = [t for k, t in decorative.items() if k in prev]
        if not gone: return
        if not ctx.notes.same_title or set(prev) - set(shown) - set(decorative):
            # one wording for every slide, so the list joins them into one line
            ctx.review.append(f'{where}: text marked decorative as a repeat of the slide before '
                              'is left out (listed below); if something new on the slide needs it, '
                              'such as a question its answers belong to, clear the decorative flag '
                              'in the deck')
            some = '; '.join(clip(t, 40) for t in gone[:3])
            if len(gone) > 3: some += f'; and {len(gone) - 3} more'
            ctx.notes.changes.append((where, 'repeats marked decorative', some, 'left out'))

    def title_slide(self, s, where, t_el):
        '''The title slide: with slide headings, "Slide 1: " and its title, then its other lines;
        then everything on it that isn't a text box.'''
        if ctx.S.SLIDE_HEADINGS:                  # title slide: "Slide 1: " and its title, then its other lines
            paras = ooxml.title_shape(s).text_frame.paragraphs if t_el is not None else []
            tl = join_lines([' '.join(p.text.replace('\x0b', ' ').split()) for p in paras
                             if p.text.strip()]) if t_el is not None else ''
            if t_el is not None and has_omath(t_el): tl = spoken_title(s)
            ctx.notes.doc.add_heading(slide_heading(1, 1, tl), level=2); stats_inc('slide headings')
            front_matter(self.ts, self.title, skip=t_el, keep_all=True)
        # Everything else on the title slide (pictures, groups, tables, charts, equations) goes
        # through walk() like any slide's; its plain text boxes are front matter, written above.
        written = {str(sh.shape_id) for sh in plain_boxes(s)}
        walk(s.shapes._spTree, where, t_el, skip=written)
        flush_label(); flush_symbol(); flush_number()

    def title_heading(self, where, s, t_el, tt, agenda, sec_name):
        '''Without slide headings (SLIDE_HEADINGS off): agendas as their own headings and lists,
        titles as headings only when they change. True when the slide is done (an agenda).'''
        if agenda in ('closing', 'intro'): return True
        if agenda == 'first':
            ctx.notes.doc.add_heading(clean_title(tt) or "Today's agenda", level=2)
            for lvl, t in agenda_items(s):
                ap_ = ctx.notes.doc.add_paragraph(clean_text(t))
                if lvl: ap_.paragraph_format.left_indent = Pt(9 * min(lvl, 4))
            ctx.notes.last_title = None; return True
        if agenda == 'section':
            if sec_name:
                h = clean_text(sec_name)
                ctx.notes.doc.add_heading(h, level=2); ctx.notes.section_heading = h
            ctx.notes.last_title = None; return True
        if t_el is not None and not is_decorative(t_el) and tt and tt != ctx.notes.last_title:
            emit = True
            if ctx.notes.section_heading:
                a, b = (same_words(x).lower() for x in (tt, ctx.notes.section_heading))
                if a == b:
                    emit = False; stats_inc('titles same as section heading dropped')
                elif close_titles(tt, ctx.notes.section_heading):
                    ctx.review.append(f'{where}: slide title "{tt}" closely matches the section heading "{ctx.notes.section_heading}"; keep both?')
                ctx.notes.section_heading = None
            if emit:
                ctx.notes.doc.add_heading(clean_title(tt), level=self.title_level); stats_inc('slide-title headings')
            ctx.notes.last_title = tt
        return False

    def numbered_heading(self, i, n, where, s, tt, agenda, sec_name):
        '''Every slide gets a numbered heading, its title as on the slide (repeats included), under
        a section heading if one starts here. Returns the heading, or None for an agenda written in
        full before, which is then one line and the whole slide.'''
        if agenda == 'section' and sec_name:
            h = clean_title(sec_name)
            ctx.notes.doc.add_heading(h, level=2); ctx.notes.section_heading = h; self.in_section = True
        if i in self.parts: self.in_section = True
        level = 2 if i in self.parts or not self.in_section else self.title_level
        hp = ctx.notes.doc.add_heading(slide_heading(n, n, tt), level=level)
        stats_inc('slide headings')
        if not tt: ctx.review.append(f'{where}: no slide title; the heading is the slide number alone')
        if agenda is not None:
            # An agenda whose list was written in full before is one line; otherwise the list.
            its = [t for _, t in agenda_items(s)]
            m = next((k for k, l in reversed(self.lists) if l == its), None)
            if m is not None and agenda != 'first' and not ctx.S.REPEATS_IN_FULL:
                line = ctx.S.AGENDA_REPEAT_FMT.format(title=clean_title(tt), n=m)
                if agenda == 'section' and sec_name: line += ctx.S.AGENDA_NEXT_FMT.format(section=clean_title(sec_name))
                ctx.notes.doc.add_paragraph(line + '.'); stats_inc('repeated agendas as one line')
                return None
            self.lists.append((n, its))
        return hp

    def slide_body(self, s, where, t_el):
        '''Write the slide's shapes in reading order. Write out any labels, symbols, or numbers
        still waiting to be included, and handle narration that was not attached to a later item.'''
        g = grid_table(s, t_el) if ctx.S.GRID_TABLES else None
        if g is not None: ctx.notes.grid = (g[0], {id(e) for e in g[1]})
        if g is None and ctx.S.GRID_FLAG and looks_like_grid(s, t_el):
            ctx.review.append(f'{where}: text laid out in rows and columns; it may read better as a table in the companion (make it one by hand, or ask your assistant)')
        table_axes(s)                           # text boxes heading a table's columns and rows
        collect_figures(s)                      # described figures, for labels laid over them
        walk(s.shapes._spTree, where, t_el)     # write the slide's shapes in reading order
        flush_label(); flush_symbol(); flush_number()
        if ctx.notes.prefix: drop_named_symbol()
        if ctx.notes.prefix and place_trailing_narration(where): pass
        elif ctx.notes.prefix:
            ctx.review.append(f'{where}: narration "{ctx.notes.prefix}" had nothing after it on the slide')
            ctx.notes.doc.add_paragraph(ctx.notes.prefix); ctx.notes.prefix = ''
        table_notes(where)

    def adds_only(self):
        '''Whether everything on the slide before is on this one. A table this slide filled in counts
        (so a slide whose only content was that table is a build, not an empty heading).'''
        if ctx.S.BUILD_JOIN == 'same title': return True
        prev, this, filled = ctx.notes.prev_slide, ctx.notes.this_slide, ctx.notes.tables_filled
        return bool((this | filled) & prev) and not (prev - this - filled)

    def is_build(self, n, tt, agenda):
        '''Whether this slide is a build of the slide before: the same title, and adds_only().'''
        run = self.run
        if ctx.S.REPEATS_IN_FULL: return False
        return bool(agenda is None and run is not None and tt and run['last'] == n - 1
                    and same_words(tt) == same_words(run['title']) and self.adds_only())

    def join_build(self, n, where, tt, agenda, hp):
        '''A build (is_build) shares the heading of the slide before, "Slides 37 to 40"; otherwise
        this slide's heading starts a new run.'''
        run = self.run
        carry_notes(ctx.notes.filled_els)
        if ctx.S.BUILD_RANGES and self.is_build(n, tt, agenda):
            drop_step_lines()                         # one heading: no line for each step
            drop_filled_tables()                      # the table appears once, complete
            hp._p.getparent().remove(hp._p)           # a build: its additions go under one heading
            run['last'] = n; run['p'].text = slide_heading(run['first'], n, run['title'])
            stats_inc('slide headings', -1); stats_inc('build slides joined to the heading before')
        else:
            point_to_filled_tables(n)
            self.run = {'p': hp, 'first': n, 'last': n, 'title': tt} if agenda is None else None

SENTENCE_WORDS = 8                      # a repeated line this long is a sentence, not a label
# A line that starts by pointing back to the one before it.
BACK_RE = re.compile(r'(?:this|that|these|those|it|they|which|so|but|and|or|because|therefore|thus'
                     r'|then|here)\b', re.I)
NAMED_RE = re.compile(r'(?:[^\s:]+\s+){0,2}[^\s:]+:\s')      # "V sub 2: ...", "Definition: ..."
ON_ITS_OWN_RE = re.compile(r'[\u0370-\u03ff]|_{3,}|\([A-Z][A-Za-z]{0,5}\)')    # σ; a blank; (SD)
# A line that stops mid-sentence ("The probability that they move is"): what follows finishes it.
UNFINISHED_RE = re.compile(r'(?:=|\b(?:is|are|was|were|be|of|to|the|a|an|that|for|with|by|than|and'
                           r'|or|in|on|as|at|from|equals|about|approximately|if|when))$', re.I)
# A line that is only a value ("42%", "about $900", "< 0.001", "12 points"): what comes before it
# says what it is.
VALUE_RE = re.compile(r'(?:(?:about|approximately)\s+)?[~≈=<>≤≥±]*\s*[-−–]?\s*[$€£]?\d[\d.,]*'
                      r'\s*(?:%|[A-Za-z]+)?[.!]?', re.I)
QUESTION_LINE_RE = re.compile(r'(?:Q|Question)\s*\d*(?:$|[.:,]\s)')

def leave_out_repeats(where, hp):
    '''On a slide that shares the title of the one before but isn't a build, take out the sentences
    that are on both; each goes on the list of changes. What something else may need is kept:
        everything, where the slide has a question (its answers belong to it)
        labels, terms and short items (under SENTENCE_WORDS words), code and numbered steps
        a line with a formula, a symbol, or an abbreviation it introduces ("standard deviation
          (SD)")
        a line that names what it explains ("V sub 2: ..."), or that a line ending in a colon leads
          to
        a list item, unless every item of its list goes and no label heads the list
        a line that leads into a list, an equation or a figure, or that the next one points back to
        a line that stops mid-sentence, or that a bare value after it completes
        a line that ends in a colon or an ellipsis, unless a table comes after it that carries on
          from one on the slide before (the same one, a later step, or one with the same header row
          or first column): that table says what is new
        a line worded like a new one ("if our sample has a mean in this region"): they are a set
        a line that a drawn line or arrow touches: what it points out is new'''
    n = ctx.notes
    after = [e for e in hp._p.itersiblings() if e.tag in (qn('w:p'), qn('w:tbl'))]
    is_p = lambda e: e is not None and e.tag == qn('w:p')
    said = {id(e): ''.join(x.text or '' for x in e.iter(qn('w:t'))).strip() for e in after}
    if any(QUESTION_LINE_RE.match(said[id(e)]) or said[id(e)].endswith('?')
           for e in after if is_p(e)):
        return
    def style(e):
        styled = is_p(e) and e.pPr is not None and e.pPr.pStyle is not None
        return e.pPr.pStyle.val if styled else ''
    bullet = lambda e: style(e).startswith('ListBullet')
    equation = lambda e: e.find('.//' + q('m', 'oMath')) is not None
    again = {id(p): k for p, k in n.repeated}
    runs = lambda e: {tuple(w[i:i + 5]) for w in [re.findall(r'\w+', said[id(e)].lower())]
                      for i in range(len(w) - 4)}
    fresh = set().union(*(runs(e) for e in after if is_p(e) and id(e) not in again))
    def sentence(e):
        text, key = said[id(e)], again.get(id(e))
        if key is None or equation(e) or style(e) and not bullet(e): return False
        typed = key_text(key)
        words = len(typed.split())
        return (words >= SENTENCE_WORDS and len(text.split()) <= words + 2
                and not key.split(SHAPE)[0].split('|', 1)[-1].strip()       # its equations
                and not ON_ITS_OWN_RE.search(typed) and not NAMED_RE.match(text)
                and not runs(e) & fresh and not touched(n.box_of.get(e)))
    goes = {id(e) for e in after if sentence(e)}
    def keep_lists_whole():                     # a list goes whole, or not at all
        k = 0
        while k < len(after):
            j = k
            while j < len(after) and bullet(after[j]): j += 1
            parent = after[k - 1] if k and j > k else None      # "Data", with its items under it
            headed = (is_p(parent) and id(parent) not in goes
                      and len(said[id(parent)].split()) < SENTENCE_WORDS)
            if headed or not all(id(e) in goes for e in after[k:j]):
                goes.difference_update({id(e) for e in after[k:j]})
            k = j + 1
    keep_lists_whole()
    # The lines that stand in for a table or say what it adds, and the tables of the slide before.
    lines = {id(x) for x in (*n.pointers, *n.step_lines.values())}
    earlier = [n.table_rows[k] for k in n.prev_slide if k in n.table_rows]
    def carries_on(e):
        return id(e) in lines or e in n.shown and any(related(n.shown[e][0], a) for a in earlier)
    def table_after(k): return any(carries_on(x) for x in after[k + 1:])
    for k in range(len(after) - 1, -1, -1):     # from the end, so what a kept line needs is known
        e = after[k]
        if id(e) not in goes: continue
        left = [x for x in after[k + 1:] if id(x) not in goes]
        nxt, before = left[0] if left else None, after[k - 1] if k else None
        leads = re.search(r'(?::|…|\.\.\.)$', said[id(e)]) is not None
        if is_p(nxt) and (BACK_RE.match(said[id(nxt)])
                          or said[id(nxt)].startswith(ctx.S.FIGURE_PREFIX)
                          or leads and (bullet(nxt) or equation(nxt) or not table_after(k))):
            goes.discard(id(e))
        elif nxt is not None and (UNFINISHED_RE.search(said[id(e)])
                                  or is_p(nxt) and VALUE_RE.fullmatch(said[id(nxt)])):
            goes.discard(id(e))
        elif (is_p(before) and not bullet(e) and id(before) not in goes
                and re.search(r'[:…]$', said[id(before)])):
            goes.discard(id(e))
    keep_lists_whole()                          # a list may have just kept one of its items
    for e in after:
        if id(e) not in goes: continue
        e.getparent().remove(e); n.stats['paragraphs'] -= 1
        n.changes.append((where, 'a sentence also on the slide before', clip(said[id(e)], 60),
                          'left out'))
    if not goes: return
    stats_inc('repeated sentences left out', len(goes))
    if hp._p.getnext().tag == qn('w:sectPr'):
        n.doc.add_paragraph(ctx.S.NOTHING_NEW); stats_inc('slides with nothing new')

def snapshot():
    '''What a step may change, saved so restore() can undo it: a copy of the document's body with each
    element's slide, the change list, the review list and the counts.'''
    body = list(ctx.notes.doc.element.body)
    return (body, [copy.deepcopy(e) for e in body], [ctx.notes.slide_of.get(e) for e in body],
            len(ctx.notes.changes), len(ctx.review), dict(ctx.notes.stats))

def restore(saved):
    '''The document as it was at snapshot(): its body (from the copy), slides, changes, review lines
    and counts.'''
    _, copies, labels, n_changes, n_review, stats = saved
    body = ctx.notes.doc.element.body
    for el in list(body): body.remove(el)
    for el in copies: body.append(el)
    ctx.notes.slide_of = {e: l for e, l in zip(copies, labels) if l}
    del ctx.notes.changes[n_changes:]; del ctx.review[n_review:]
    ctx.notes.stats = stats

def label_new(saved, label):
    '''Records each body element added since snapshot() as label's (a slide).'''
    before = set(saved[0]) | set(saved[1])
    for el in ctx.notes.doc.element.body:
        if el not in before and el not in ctx.notes.slide_of: ctx.notes.slide_of[el] = label

def document_passes(failures):
    '''Step 5: the passes over the whole document, in order: output as tables, code markers,
    spacing, signs, symbol keys, letter case, numbers, spaces in parentheses, nested lists,
    equations, spaces kept. A pass that fails is undone and skipped, and flagged; the others still
    run.'''
    doc, code = ctx.notes.doc, ctx.notes.code_style_id
    def output():
        ctx.notes.stats['output tables'] = output_tables(doc, code)
    def markers():
        nb, ne = add_code_markers(doc, code)
        ctx.notes.stats['code blocks marked'] = nb; ctx.notes.stats['code end markers'] = ne
    def spacing():
        ctx.notes.stats['empty paragraphs removed'] = tidy_spacing(doc, code)
    passes = [('program output as tables', output, ctx.S.OUTPUT_TABLES), ('code markers', markers, True),
              ('spacing', spacing, True),
              ('ranges and signs', lambda: signs_pass(doc, code), ctx.S.SIGNS_AS_WORDS or ctx.S.NEGATIVES_AS_WORD),
              ('symbol keys', lambda: symbol_key_pass(doc, code), True),
              ('letter case', lambda: letter_case_pass(doc, code), True),
              ('large numbers', lambda: number_pass(doc, code), ctx.S.NUMBER_RULE != 'off'),
              ('spaces in parentheses', lambda: paren_pass(doc, code), True),
              ('table rows', lambda: keep_rows_whole(doc), True),
              ('nested lists', lambda: list_pass(doc), ctx.S.REAL_BULLETS),
              ('equations', lambda: equation_pass(doc), True), ('spaces', lambda: keep_spaces(doc), True)]
    for name, run, wanted in passes:
        if not wanted: continue
        saved = snapshot()
        try:
            run()
        except Exception as e:
            restore(saved)
            ctx.review.append(f'the {name} pass over the document could not be done ({type(e).__name__}: {e}); '
                              f'skipped, so check {name} by hand (details at the end of the report)')
            failures.append((f'the {name} pass', traceback.format_exc()))

def save(deck, base, out):
    '''Step 6: out if given, after a dated copy of any file already there in _snapshots/, since it
    may have been edited; else the generated copy in _snapshots/, and <deck>.docx unless an edited one
    exists. Returns the path of the copy the report goes beside.'''
    if out:
        if os.path.exists(out):
            print(f'{out} was there already; the earlier file is kept as {guard.snapshot(out)}')
        ctx.notes.doc.save(out); print('wrote', out); saved = out
    else:
        snap = os.path.join(os.path.dirname(os.path.abspath(deck)), '_snapshots')
        os.makedirs(snap, exist_ok=True)
        gen = os.path.join(snap, os.path.basename(base) + '_generated.docx')
        ctx.notes.doc.save(gen); print('wrote', gen); saved = gen
        master = base + '.docx'
        if os.path.exists(master):
            print(f'NOT overwritten: {master} exists (the edited master). Compare with Review > Compare.')
        else:
            shutil.copyfile(gen, master); print('wrote', master)
    return saved

def slides_said(labels):
    '''Several slide labels (slide_label()) as one: "slides 1, 2, 8", or, where hidden slides make
    the numbers differ, "slides 1, 3, 9 (1, 2, 7 in the companion and PDF)".'''
    ppt, comp = [], []
    for w in labels:
        m = re.match(r'slide (\d+(?: to \d+)?)(?: \(slides? (.+) in the companion and PDF\))?$', w)
        ppt.append(m.group(1) if m else w); comp.append(m.group(2) or m.group(1) if m else w)
    said = 'slides ' + ', '.join(ppt)
    return said + (f' ({", ".join(comp)} in the companion and PDF)' if comp != ppt else '')


def report(deck, saved, changes, failures=()):
    '''Step 7: the report, printed and saved as <name>_report.txt beside saved, and the change list,
    saved as <name>_changes.csv or as changes. failures: (what was skipped, traceback) pairs,
    whose details go at the end of the saved report.'''
    lines = []
    def say(t): print(t); lines.append(t)
    if ctx.S.read_from:
        say(f'house style: {ctx.S.read_from}')
        for r in ctx.S.read_notes: say(f'  - {r}')
    else:
        say('house style: none; the built-in values (the template\'s defaults)')
    for k, v in ctx.notes.stats.items(): say(f'  {k}: {v}')
    # Code is recognized by its font: say which fonts counted, so a deck's code font can be checked.
    say('  fonts read as code: ' + (', '.join(sorted(ctx.notes.code_fonts)) if ctx.notes.code_fonts else
        'none (if the deck has code, check its font is monospace, or add the font to MONO)'))
    # The same flag on several slides is listed once, with every slide it came from.
    groups, order = {}, []
    for r in ctx.review:
        w, k = r.split(': ', 1) if r.startswith('slide ') and ': ' in r else (None, r)
        if k not in groups: groups[k] = []; order.append(k)
        if w and w not in groups[k]: groups[k].append(w)
    uniq = []
    for k in order:
        ws = groups[k]
        if not ws: uniq.append(k)
        elif len(ws) == 1: uniq.append(f'{ws[0]}: {k}')
        else: uniq.append(f'{slides_said(ws)}: {k}')
    say('review:' if uniq else 'review: nothing flagged')
    for r in uniq: say(f'  - {r}')
    if ctx.notes.changes:
        say(f'numbers, signs, symbols and labels rewritten for listening, or left as possible years ({len(ctx.notes.changes)}; check each):')
        for w, kind, before, after in ctx.notes.changes: say(f'  - {w}, {kind}: {before} -> {after}')
    for what, tb in failures:
        name = ctx.slide_label(what - 1) if isinstance(what, int) else what
        lines += ['', f'{name} could not be converted; the details, for fixing the converter:', tb.rstrip()]
    stem = os.path.splitext(saved)[0]
    with open(stem + '_report.txt', 'w', encoding='utf-8') as fh:
        fh.write(f'{os.path.basename(deck)} -> {os.path.basename(saved)}\n' + '\n'.join(lines) + '\n')
    print('wrote', stem + '_report.txt')
    changes = changes or stem + '_changes.csv'
    with open(changes, 'w', newline='', encoding='utf-8') as fh:
        cw = csv.writer(fh); cw.writerow(['where', 'kind', 'before', 'after']); cw.writerows(ctx.notes.changes)
    print('wrote', changes)
