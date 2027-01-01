'''document.py -- the Word document being written, and what goes into it:
    Notes          the document, its styles and lists, and what is held between lines and slides
    flush_number   a held number written out (also flush_symbol and replay_skipped, for held
                   symbols and repeats)
    emit_figure    a figure, as its description'''
import copy, hashlib, re
from datetime import datetime, timezone
from lxml import etree
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Pt
from alt_audit import classify as classify_alt
from . import context as ctx
from .common import AUTONUM_FMT, SHAPE, clean_text, clip, q, shape_of, stats_inc
from .mathtext import is_short_math, math_words

# ------------------------------------------------------------------ document
class Notes:
    '''The Word document being written, with the state the slides share: what was on the slide
    before (for repeats in a build), the numbered lists, every change made for listening, and
    what is held for the next line (a narration lead-in, a symbol, a label).'''
    def __init__(self, title):
        self.doc = Document()
        st = self.doc.styles
        for name in ('Normal', 'Heading 1', 'Heading 2', 'Heading 3', 'List Bullet', 'List Bullet 2', 'List Bullet 3', 'Title'):
            s = st[name]; s.font.name = ctx.S.BODY_FONT
            rpr = s.element.get_or_add_rPr(); rf = rpr.find(qn('w:rFonts'))
            if rf is None: rf = etree.SubElement(rpr, qn('w:rFonts'))
            for k in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'): rf.set(qn(k), ctx.S.BODY_FONT)
            rf.attrib.pop(qn('w:asciiTheme'), None); rf.attrib.pop(qn('w:hAnsiTheme'), None)
            if name.startswith('Heading') or name == 'Title':
                s.font.color.rgb = None
        st['Normal'].font.size = Pt(12)
        code = st.add_style('Code', WD_STYLE_TYPE.PARAGRAPH); code.base_style = st['Normal']
        code.font.name = ctx.S.CODE_FONT; code.font.size = Pt(ctx.S.CODE_SIZE)
        code.paragraph_format.space_after = Pt(0)
        self.code_style_id = code.style_id
        props = self.doc.core_properties
        props.title, props.language = title, ctx.S.LANGUAGE
        # python-docx's blank document names itself as the author and is dated 2013
        props.author, props.comments = '', ''
        props.created = props.modified = datetime.now(timezone.utc).replace(tzinfo=None)
        dd = st.element.find(qn('w:docDefaults'))           # the language every run inherits
        rpr = dd.find(qn('w:rPrDefault') + '/' + qn('w:rPr')) if dd is not None else None
        if rpr is not None:
            lang = rpr.find(qn('w:lang'))
            if lang is None: lang = etree.SubElement(rpr, qn('w:lang'))
            lang.set(qn('w:val'), ctx.S.LANGUAGE)
        self.changes = []        # (where, kind, before, after): every number and symbol rewritten
        self.slide = None        # the python-pptx slide being written, for inherited bullets
        self.links_kept = set()  # (slide id, web address) for each link kept in the companion
        self.out_tables = set()  # Word tables made from program output: the number rule leaves them alone
        self.doc.add_heading(title, level=1)
        self.slide_of = {}       # body element -> 'slide 7': where each paragraph and table came from
        self.prev_slide = set(); self.this_slide = set()
        self.prev_n = {}; self.this_n = {}      # how many times each line is on those slides
        self.redoing = False        # a repeat, already counted, is being written (replay_skipped)
        self.last_title = None; self.section_heading = None
        self.same_title = False     # this slide's title is the slide before's: a repeat on it is a build's
        self.said_again = set()     # its decorative repeats written again (REPEATS_IN_FULL)
        self.opened = set()         # decorative groups looked into only to reach those repeats
        self.point_back = {}        # those with no description of their own -> the slide with it
        self.in_full = False        # this slide is being written again in full, since it isn't a build
        self.number_now = 0         # this slide's number in the companion
        self.first_on = {}          # a table's or figure's key -> the slide it was last written out on
        self.filled_by = {}         # a table -> the next slide's table that filled it in
        self.table_notes = {}       # a table -> the notes moved before it
        self.fill_lines = {}        # a table -> the line standing in for its first step
        self.step_lines = {}        # a table -> the line before it saying what it adds
        self.axis_lines = {}        # a table -> the line before it naming its columns and rows
        self.shown = {}             # a table -> (its data, its cells as written, whether headed)
        self.kept_rows = {}         # a Word table -> the slide table's row behind each of its rows
        self.cell_words = {}        # a Word table -> [(row, column, words)]: symbols added to it
        self.looks = {}             # a table's key -> (header marked, cell fills) when last shown
        self.table_rows = {}        # a table's key -> its data, to tell whether two are related
        self.labels_on = {}         # a table's key -> (slide, its labels) when last said
        self.label_lines = {}       # a table -> the line after it that says its labels
        self.pointers = {}          # a line pointing back to a table -> (the table's key, its data)
        self.table_at = {}          # a table's key -> the Word table last written for it
        self.run_tables = set()     # keys of the tables written since the title last changed
        self.prev_title = None
        self.code_fonts = set()     # the fonts read as code, listed in the report
        self.last_skipped = None; self.skip_chain = []
        self.prev_tables = []; self.this_slide_tables = []; self.where = ''
        self.stats = {'paragraphs': 0, 'figures': 0, 'equations': 0, 'tables': 0, 'repeats skipped': 0}
        self.num_last = {}; self.num_seq = 0
        self.num_parent = {}        # a nested sequence -> the sequence it sits under (one Word list)
        self.reset_slide_state(held=True)

    def new_num(self, typ, start):
        '''A fresh one-level Word list (its own abstractNum), starting at `start`.'''
        fmt, text = AUTONUM_FMT.get(typ, ('decimal', '%1.'))
        numbering = self.doc.part.numbering_part.element
        W = lambda t: qn('w:' + t)
        ids = [int(e.get(W('abstractNumId'))) for e in numbering.findall(W('abstractNum'))]
        nids = [int(e.get(W('numId'))) for e in numbering.findall(W('num'))]
        aid, nid = max(ids + [0]) + 1, max(nids + [0]) + 1
        an = etree.Element(W('abstractNum')); an.set(W('abstractNumId'), str(aid))
        etree.SubElement(an, W('multiLevelType')).set(W('val'), 'singleLevel')
        lvl = etree.SubElement(an, W('lvl')); lvl.set(W('ilvl'), '0')
        etree.SubElement(lvl, W('start')).set(W('val'), str(start))
        etree.SubElement(lvl, W('numFmt')).set(W('val'), fmt)
        etree.SubElement(lvl, W('lvlText')).set(W('val'), text)
        etree.SubElement(lvl, W('lvlJc')).set(W('val'), 'left')
        ind = etree.SubElement(etree.SubElement(lvl, W('pPr')), W('ind'))
        ind.set(W('left'), '360'); ind.set(W('hanging'), '360')
        first_num = numbering.find(W('num'))
        if first_num is not None: first_num.addprevious(an)
        else: numbering.append(an)
        num = etree.SubElement(numbering, W('num')); num.set(W('numId'), str(nid))
        etree.SubElement(num, W('abstractNumId')).set(W('val'), str(aid))
        return nid

    def list_level(self, nid, ilvl, typ):
        '''Define level ilvl of list nid's own numbering (its abstractNum) as `typ`, if not yet.'''
        W = lambda t: qn('w:' + t)
        numbering = self.doc.part.numbering_part.element
        num = next(e for e in numbering.findall(W('num')) if e.get(W('numId')) == str(nid))
        aid = num.find(W('abstractNumId')).get(W('val'))
        an = next(e for e in numbering.findall(W('abstractNum')) if e.get(W('abstractNumId')) == aid)
        if any(l.get(W('ilvl')) == str(ilvl) for l in an.findall(W('lvl'))): return
        an.find(W('multiLevelType')).set(W('val'), 'multilevel')
        fmt, text = AUTONUM_FMT.get(typ, ('decimal', '%1.'))
        lvl = etree.SubElement(an, W('lvl')); lvl.set(W('ilvl'), str(ilvl))
        etree.SubElement(lvl, W('start')).set(W('val'), '1')
        etree.SubElement(lvl, W('numFmt')).set(W('val'), fmt)
        etree.SubElement(lvl, W('lvlText')).set(W('val'), text.replace('%1', f'%{ilvl + 1}'))
        etree.SubElement(lvl, W('lvlJc')).set(W('val'), 'left')
        ind = etree.SubElement(etree.SubElement(lvl, W('pPr')), W('ind'))
        ind.set(W('left'), str(360 * (ilvl + 1))); ind.set(W('hanging'), '360')

    def number(self, p, typ, n, seq, lvl):
        '''Put Word paragraph p in the numbered list for PowerPoint sequence `seq`, as item n.
        A gap (an item skipped as a repeat in a build) starts a new list at n, so the number
        heard is always the number on the slide. Steps numbered under a numbered step go in the
        same Word list one level down (a. under 1.), so a listener hears one list with levels;
        Word restarts them under each step.'''
        parent, ilvl = self.num_parent.get(seq), 0
        while parent is not None and parent in self.num_last and ilvl < 8:
            ilvl += 1; top = parent; parent = self.num_parent.get(parent)
        last = self.num_last.get(seq)
        if ilvl and (last is not None and last[1] == n - 1 or last is None and n == 1):
            nid = self.num_last[top][0]
            self.list_level(nid, ilvl, typ)
            self.num_last[seq] = (nid, n)
            p.style = self.doc.styles['List Number']
            ppr = p._p.get_or_add_pPr(); numpr = ppr.get_or_add_numPr()
            numpr.get_or_add_ilvl().val = ilvl; numpr.get_or_add_numId().val = nid
            p.paragraph_format.left_indent = Pt(18 * min(lvl, 3) + 18)
            p.paragraph_format.first_line_indent = Pt(-18)
            stats_inc('numbered list items'); stats_inc('nested numbered items in one list')
            return
        nid = last[0] if last is not None and last[1] == n - 1 else self.new_num(typ, n)
        self.num_last[seq] = (nid, n)
        p.style = self.doc.styles['List Number']          # a list style, as Word's own lists have
        ppr = p._p.get_or_add_pPr(); numpr = ppr.get_or_add_numPr()
        numpr.get_or_add_ilvl().val = 0; numpr.get_or_add_numId().val = nid
        p.paragraph_format.left_indent = Pt(18 * min(lvl, 3) + 18)
        p.paragraph_format.first_line_indent = Pt(-18)
        stats_inc('numbered list items')

    def is_new(self, key, earlier=0):
        '''Whether a line isn't on the slide before, or is on this one more times than on that one:
        a second "True" in a build is the next question's answer. earlier: how many times the line
        comes before this one in the same box, where none has been written yet.'''
        return (key not in self.prev_slide
                or self.this_n.get(key, 0) + earlier + 1 > self.prev_n.get(key, 1))

    def heard(self, key):
        '''Record a line as on this slide.'''
        self.this_slide.add(key)
        if not self.redoing: self.this_n[key] = self.this_n.get(key, 0) + 1

    def para(self, style=None, key=None, force=False, redo=None):
        '''Add and return a new Word paragraph. Return None for a paragraph skipped as a repeat in
        a build, unless narration or a symbol waits to lead into it. A pending symbol is
        joined to it as its meaning ("beta sub 0 means intercept"), and pending narration leads
        into it.'''
        if key is not None:
            new = self.is_new(key); self.heard(key)
            # Not while narration or a symbol waits to lead into it: the lead-in would land on the
            # next line instead ("beta sub 1 is the x, ...", the repeated "Slope" lost).
            if (not new and self.same_title and not force and not self.prefix
                    and self.pending_symbol is None):
                self.stats['repeats skipped'] += 1
                self.last_skipped = redo; self.skip_chain.append((key, redo))
                return None
        self.last_skipped = None; self.skip_chain = []
        p = self.doc.add_paragraph(style=style)
        if (self.in_full and key in self.prev_slide and not self.prefix
                and self.pending_symbol is None):
            self.repeated.append((p._p, key))
        if self.pending_symbol is not None:
            ms = self.pending_symbol; self.pending_symbol = None; self.pending_box = None
            if all(is_short_math(m) for m in ms):
                p.add_run(' '.join(math_words(m, self.where) for m in ms) + ' means ')
                stats_inc('inline equations to words', len(ms))
            else:
                for m in ms: p._p.append(m)
                p.add_run(' means ')
            stats_inc('symbol keys joined')
        if self.prefix:
            p.add_run(self.prefix + ' '); self.prefix = ''
            self.prefixed.add(p._p)
        self.stats['paragraphs'] += 1
        return p

    def mark(self):
        '''Where the document stands before a slide's body is written, so back_to() can undo it.'''
        held = {k: copy.copy(v) if isinstance(v, (set, list, dict)) else v
                for k, v in vars(self).items()}
        return list(self.doc.element.body), held, len(ctx.review)

    def repeats_since(self, mark):
        '''How many repeats were skipped since mark().'''
        return self.stats['repeats skipped'] - mark[1]['stats']['repeats skipped']

    def back_to(self, mark):
        '''Take out what was written since mark(), and put back what these notes held then.'''
        body, held, n_review = mark
        before = set(body)
        for el in list(self.doc.element.body):
            if el not in before: self.doc.element.body.remove(el)
        vars(self).update(held)
        del ctx.review[n_review:]

    def new_slide(self, where=''):
        self.prev_slide = self.this_slide; self.this_slide = set()
        self.prev_n = self.this_n; self.this_n = {}
        self.prev_tables = self.this_slide_tables; self.this_slide_tables = []
        self.where = where; self.said_again = set(); self.opened = set(); self.point_back = {}
        self.reset_slide_state()

    def reset_slide_state(self, held=False):
        '''Empty the state that belongs to one slide: for each new slide, and after a slide that
        couldn't be converted. With held=True, also empty what waits for the next line: a
        narration lead-in, a symbol or a label.'''
        if held:
            self.prefix = ''
            self.pending_symbol = None; self.pending_box = None
            self.pending_label = None   # (shape, box, info): a short label held for the text it introduces
            self.label_tile = None      # a letter tile written before the held label (G, Generative)
        self.tables_filled = set()  # keys of the slide before's tables that a table here filled in
        self.filled_els = []        # those tables in the document, dropped if the slides share a heading
        self.pending_number = None  # a lone number box: it numbers the next paragraph beside it
        self.number_el = None       # its shape, the number as typed, and the text read before it
        self.number_typed = self.number_after = self.last_read = ''
        self.last_skipped = None
        self.skip_chain = []        # (key, redo) of the repeats skipped since the last line written
        self.label_boxes = None     # the slide's text boxes, for telling a label from a tag (label_text)
        self.grid = None            # (rows, ids of the shapes in them): a schedule written as a table
        self.grid_done = False
        self.slide_shapes = []      # (box, first Word paragraph) per text shape written on this slide
        self.slide_tables = []      # (box, row heights, Word table) per table written on this slide
        self.header_math = {}       # table shape id -> [(row, column, words)]: symbols on its edges
        self.fig_boxes = []         # (box, description words) per described figure on this slide
        self.lead_labels = set()    # labels moved before the text below them
        self.prefix_box = None; self.prefix_points = []
        self.slide_items = []       # (box, first Word paragraph or None for a table), in writing order
        self.prefixed = set()       # Word paragraphs that already took a narration lead-in
        self.repeated = []          # (Word paragraph, key) of what is also on the slide before
        self.box_of = {}            # those paragraphs' text boxes
        self.axes = {}              # id of a table shape -> the labels of its columns and rows
        self.axis_shapes = []       # those labels' shapes, written with the table
        self.edge_labels = {}       # a slide table -> the labels grouped with it, with their cells

def flush_number():
    '''A lone number box with nothing after it to number: written as it is, and flagged.'''
    if ctx.notes.pending_number is None: return
    ctx.review.append(f'{ctx.notes.where}: a box holding only the number {ctx.notes.number_typed} had no text after it to number')
    ctx.notes.doc.add_paragraph(ctx.notes.number_typed)
    ctx.notes.pending_number = ctx.notes.number_el = None

def replay_skipped():
    '''Bring back the repeat just skipped, for narration that continues from it ("is similar to
    ..." after an equation), and the lead-in line skipped just before it, one ending in a colon or
    an ellipsis ("Summing the difference ...…" over that equation), so it isn't heard unintroduced.'''
    chain = ctx.notes.skip_chain; ctx.notes.skip_chain = []
    redo = ctx.notes.last_skipped; ctx.notes.last_skipped = None
    ctx.notes.redoing = True
    if len(chain) >= 2:
        k, lead = chain[-2]
        text, math = (k.split(SHAPE)[0].split('|', 1) + [''])[:2]
        if lead is not None and not math.strip() and text.rstrip().endswith((':', '…', '...')):
            lead(); stats_inc('lead-ins kept with a repeat')
    redo()
    ctx.notes.redoing = False

def flush_symbol():
    if ctx.notes.pending_symbol is not None:
        p = ctx.notes.doc.add_paragraph()
        for m in ctx.notes.pending_symbol: p._p.append(m)
        ctx.notes.pending_symbol = None; ctx.notes.pending_box = None

def same_as_before(key, kind, prefix=''):
    '''A figure or table heard already gets a line saying where it was ("Figure. The same as on
    slide 12.") rather than being heard again:
        a figure or table on the slide before, where this slide shares its title but isn't a build
          (Notes.in_full)
        a table on the slide before, whatever its title, or earlier under the same title
    Returns the line's Word paragraph, or None; if None, notes where the figure or table is now.'''
    n = ctx.notes
    again = n.in_full and key in n.prev_slide
    if kind == 'Table' and ctx.S.SLIDE_HEADINGS:
        again = again or key in n.prev_slide or key in n.run_tables
    if again and key in n.first_on:
        n.this_slide.add(key); n.last_skipped = None
        p = n.doc.add_paragraph(f'{prefix or kind + ". "}The same as on slide {n.first_on[key]}.')
        stats_inc('repeated figures and tables as one line')
        return p._p
    if key not in n.prev_slide or not n.same_title: n.first_on[key] = n.number_now
    return None

R_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

def figure_content(el):
    '''A short code for what a figure shows, from its pictures (and how each is cropped), its chart
    or diagram, and the text on it, so two figures with one description can be told apart. Empty
    when it is only drawn shapes.'''
    found, part = hashlib.sha256(), ctx.notes.slide.part
    n = 0
    text = ' '.join(''.join(t.text or '' for t in ap.iter(q('a', 't'), q('m', 't'))) + shape_of(ap)
                    for ap in el.iter(q('a', 'p')))
    if text.strip(): found.update(' '.join(text.split()).encode()); n = 1
    for x in el.iter():
        if not isinstance(x.tag, str): continue
        if x.tag.endswith('}srcRect'): found.update(repr(sorted(x.items())).encode())
        for name, rid in x.items():
            if not name.startswith(R_NS) or x.tag.endswith(('}hlinkClick', '}hlinkHover')): continue
            try: found.update(part.related_part(rid).blob)
            except (KeyError, ValueError): found.update(rid.encode())     # a linked file
            n += 1
    return found.hexdigest()[:12] if n else ''

def emit_figure(text, where, force=False, kind='figure', el=None):
    '''A figure (picture, described group, chart, SmartArt) as its alt text, in place, after
    FIGURE_PREFIX ("Figure. "). A figure with no description is written "[No description]" and
    flagged, with kind naming it in the flag ("chart with no description"). A description that is
    a file name or a placeholder, such as "image.png" or "Picture 3" (alt_audit.py's rules), is
    written and flagged. el: the figure's shape, so a different picture with the description of the
    slide before's isn't skipped as a repeat (figure_content).'''
    flush_symbol()
    if not text:
        ctx.review.append(f'{where}: {kind} with no description')
        p = ctx.notes.para(None, None); p.add_run(ctx.S.FIGURE_PREFIX + '[No description]'); return
    if ctx.notes.prefix:
        # Narration waiting for a figure is a sentence of its own before it: "Figure." can't
        # come mid-sentence ("A box highlighting the file ... Figure. A line of code ...").
        pre = ctx.notes.prefix.rstrip(); ctx.notes.prefix = ''; ctx.notes.prefix_box = None
        ctx.notes.doc.add_paragraph(pre if re.search(r'[.!?:…]$', pre) else pre + '.')
        ctx.notes.stats['paragraphs'] += 1; stats_inc('narration before a figure')
    verdict = classify_alt(text, '')
    named = verdict in ('FILENAME', 'GENERIC')     # not a description: two pictures can share it
    content = figure_content(el) if el is not None else ''
    key = f'FIG|{text}|{content}'
    if named and not content: key = None           # nothing to tell it from another: never a repeat
    prev = ctx.notes.prev_slide
    changed = key not in prev and any(k.startswith(f'FIG|{text}|') for k in prev)
    if not named and same_as_before(key, 'Figure', ctx.S.FIGURE_PREFIX) is not None: return
    p = ctx.notes.para(None, key, force=force,
                       redo=lambda: emit_figure(text, where, True, kind, el))
    if p is None: return
    if changed and not named:
        ctx.review.append(f'{where}: a different {kind} from the slide before, with the same '
                          f'description; say what changed: "{clip(text, 60)}"')
    p.add_run(ctx.S.FIGURE_PREFIX + clean_text(text))
    ctx.notes.stats['figures'] += 1
    if named:
        ctx.review.append(f'{where}: {kind} description is a {"file name" if verdict == "FILENAME" else "placeholder"}, '
                      f'not a description: "{text[:60]}"')
    marks = sorted(set(re.findall(r'[=%()]', text)))
    if marks:
        ctx.review.append(f'{where}: figure description uses {" ".join(marks)}, which a screen reader reads aloud: "{clip(text, 70)}"')
