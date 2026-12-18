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
from pptx import Presentation
from pptx.exc import PackageNotFoundError
from docx.shared import Pt
import ooxml
from guard import lock_files
from . import context as ctx
from .settings import Settings, find_house_style, read_house_style
from .common import clean_text, clean_title, is_decorative, q, stats_inc
from .passes import add_code_markers, letter_case_pass, number_pass, signs_pass, symbol_key_pass, tidy_spacing
from .output_tables import output_tables
from .document import Notes, flush_number, flush_symbol
from .text import flush_label
from .headings import agenda_items, agenda_plan, close_titles, front_matter, is_title_slide, join_lines, norm_title, slide_heading, title_slide_lines
from .tables import drop_filled_tables, grid_table, looks_like_grid
from .labels import collect_figures, place_trailing_narration
from .walk import walk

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
    links_lost(slides)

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
        no output is the deck, the house style or another output (same_file)
    An existing output file is replaced, except an edited <deck>.docx (see save).'''
    if not os.path.isfile(deck): raise ConversionError(f'the deck was not found: {deck}')
    inputs = {'the deck': deck}
    if house_style is not None:
        if not os.path.isfile(house_style): raise ConversionError(f'the house style was not found: {house_style}')
        inputs['the house style'] = house_style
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

def links_lost(slides):
    '''Step 5: each web link in the slides' text that the companion didn't keep (a link in a table,
    say), as a line for the review list. A link counts as kept when the same address is a link
    from the same slide, or from the slide before with the same title (a build, whose repeated
    lines are written once).'''
    from .text import R_ID
    titles = [norm_title(s.shapes.title.text_frame.text) if s.shapes.title is not None else ''
              for s in slides]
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
        agendas = [i for i, s in enumerate(slides) if s.shapes.title is not None and ctx.S.AGENDA_RE.match(s.shapes.title.text_frame.text)]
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
                                         if s.shapes.title is not None and ctx.S.PART_RE.match(s.shapes.title.text_frame.text)]
        if len(parts) < 2: parts = []
        self.parts = parts
        self.title_level = 3 if has_sections or parts else 2   # slide titles sit under the section headings
        self.in_section = False                     # slides before the first section sit at level 2
        self.lists = []                             # (slide number, items) for agendas written in full
        self.run = None                             # the heading the last slide wrote: a build can join it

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
        ctx.notes.last_title = None; self.run = None
        try: tt = ' '.join(s.shapes.title.text_frame.text.replace('\x0b', ' ').split()) if s.shapes.title is not None else ''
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
        if self.early and self.early[0] == i:
            h = clean_title(self.early[1])
            ctx.notes.doc.add_heading(h, level=2); ctx.notes.section_heading = h; self.in_section = True
        t_el = s.shapes.title._element if s.shapes.title is not None else None
        tt = ' '.join(s.shapes.title.text_frame.text.replace('\x0b', ' ').split()) if t_el is not None else ''
        # Repeats are skipped only within a build: a slide with the slide before's title (or both
        # untitled). Under a new title, a repeated line is kept, or the new slide loses it
        # (an equation, or a symbol's meaning, repeated on a new slide).
        ctx.notes.same_title = norm_title(tt) == ctx.notes.prev_title_norm
        ctx.notes.prev_title_norm = norm_title(tt)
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
        self.slide_body(s, where, t_el)
        if ctx.S.SLIDE_HEADINGS: self.join_build(n, where, tt, agenda, hp)

    def title_slide(self, s, where, t_el):
        '''The title slide: with slide headings, "Slide 1: " and its title, then its other lines;
        then everything on it that isn't a text box.'''
        if ctx.S.SLIDE_HEADINGS:                  # title slide: "Slide 1: " and its title, then its other lines
            tl = join_lines([' '.join(p.text.replace('\x0b', ' ').split()) for p in s.shapes.title.text_frame.paragraphs
                             if p.text.strip()]) if t_el is not None else ''
            ctx.notes.doc.add_heading(slide_heading(1, 1, tl), level=2); stats_inc('slide headings')
            front_matter(self.ts, self.title, skip=t_el, keep_all=True)
        # Everything else on the title slide (pictures, groups, tables, charts, equations) goes
        # through walk() like any slide's; its text boxes are front matter, written above.
        written = {str(sh.shape_id) for sh in s.shapes if sh.has_text_frame}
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
                a, b = norm_title(tt), norm_title(ctx.notes.section_heading)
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
            if m is not None and agenda != 'first':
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
        collect_figures(s)                      # described figures, for labels laid over them
        walk(s.shapes._spTree, where, t_el)     # write the slide's shapes in reading order
        flush_label(); flush_symbol(); flush_number()
        if ctx.notes.prefix and place_trailing_narration(where): pass
        elif ctx.notes.prefix:
            ctx.review.append(f'{where}: narration "{ctx.notes.prefix}" had nothing after it on the slide')
            ctx.notes.doc.add_paragraph(ctx.notes.prefix); ctx.notes.prefix = ''

    def join_build(self, n, where, tt, agenda, hp):
        '''A build (everything on the slide before is on this one) under the slide before's title
        shares its heading, "Slides 37 to 40"; otherwise this slide's heading starts a new run.'''
        run = self.run
        same_title = (agenda is None and run is not None and tt and run['last'] == n - 1
                      and norm_title(tt) == norm_title(run['title']))
        # A build: everything on the slide before is on this one, where a table it filled in counts
        # (so a slide whose only content was that table joins, rather than keeping an empty heading).
        # The "not a build" flag still needs something unchanged on both slides.
        shared = ctx.notes.this_slide & ctx.notes.prev_slide
        carried = shared | (ctx.notes.tables_filled & ctx.notes.prev_slide)
        build = carried and not (ctx.notes.prev_slide - ctx.notes.this_slide - ctx.notes.tables_filled)
        if ctx.S.BUILD_JOIN == 'same title': build = True
        if same_title and shared and not build:
            ctx.review.append(f'{where}: same title as the slide before, but not a build (some of that slide isn\'t on this one), so it has its own heading; if it is a build, join the headings')
        if ctx.S.BUILD_RANGES and same_title and build:
            drop_filled_tables()                      # the table appears once, complete
            hp._p.getparent().remove(hp._p)           # a build: its additions go under one heading
            run['last'] = n; run['p'].text = slide_heading(run['first'], n, run['title'])
            stats_inc('slide headings', -1); stats_inc('build slides joined to the heading before')
        else:
            self.run = {'p': hp, 'first': n, 'last': n, 'title': tt} if agenda is None else None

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
    spacing, signs, symbol keys, letter case, numbers. A pass that fails is undone and skipped, and
    flagged; the others still run.'''
    doc, code = ctx.notes.doc, ctx.notes.code_style_id
    def output():
        ctx.notes.stats['output tables'] = output_tables(doc, code)
    def markers():
        nb, ne = add_code_markers(doc, code)
        ctx.notes.stats['code blocks marked'] = nb; ctx.notes.stats['code end markers'] = ne
    def spacing():
        ctx.notes.stats['empty paragraphs removed'] = tidy_spacing(doc, code)
    passes = [('program output as tables', output, ctx.S.OUTPUT_TABLES), ('code markers', markers, True),
              ('spacing', spacing, True), ('ranges and signs', lambda: signs_pass(doc, code), ctx.S.SIGNS_AS_WORDS),
              ('symbol keys', lambda: symbol_key_pass(doc, code), True),
              ('letter case', lambda: letter_case_pass(doc, code), True),
              ('large numbers', lambda: number_pass(doc, code), ctx.S.NUMBER_RULE != 'off')]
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
    '''Step 6: out if given; else the generated copy in _snapshots/, and <deck>.docx unless an
    edited one exists. Returns the path of the copy the report goes beside.'''
    if out:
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
