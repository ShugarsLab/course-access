#!/usr/bin/env python3
'''
build_transcript.py -- make a Word file, and an accessible PDF from it, from a reading's transcript.
Experimental.

Some readings can't be repaired: a web article saved with its ads and menus, or a scan. Their text
goes into a transcript instead, a plain text file, and this builds the two files students get. The
same transcript can come from a repaired PDF (tagged_to_transcript.py), for a Word version alone.

Usage:
    python3 build_transcript.py reading.md -o folder          # folder/reading.docx and .pdf
    python3 build_transcript.py reading.md -o folder --word-only

The transcript is a small part of Markdown:

    title: / lang: / author:         the first lines, then a blank line. "first page: 5" is
                                     optional: the printed number of the first page
    # Heading   ## Heading           headings, one level at a time
    - item                           a bulleted list
    1. item   (a) item   iv) item    a list that keeps its own numbers or letters, one line each.
                                     A lone letter counts as a label only beside its neighbor (a, b)
    ![description](picture.jpg)      a picture with its description, on a line of its own;
                                     (picture.jpg 3.5) makes it at most 3.5 inches tall
    caption: text                    the caption printed with the picture or table beside it
    | a | b |                        a table; the first row is its header row
    [words](https://...)  *italics*  **bold**  \\*   inside any text; \\* is a plain asterisk
    [^1]  and, on its own line,  [^1]: text     a footnote ([^*] for one marked with a star)
    H{sub 0}   awareness{sup 1}      a lowered or raised letter or number, such as a note's number
                                     when the note itself is missing
    {p6}                             the printed page 6 starts here, on a line of its own or inside
                                     a paragraph

It stops, and writes nothing, at a line it can't take: an unknown line at the top, a skipped heading
level, a picture with no description (or "NEEDS A DESCRIPTION"), a table row that is too long or
short, a note used twice, a "pull quote:" that draft_transcript.py left for you to place or delete.

A printed page starts a new page in both files. The Word file says "Page 6" where each one starts,
since a screen reader doesn't announce a new page there, so a reader can find and cite it. In the
PDF, the viewer and the foot of the page show the printed numbers. If a printed page is too long for
one page, they would be wrong, so the PDF has the words "Page 6" instead.

The Word file is 12-point Arial, left aligned, with real headings, lists, tables, links and notes.
LibreOffice (free) exports the PDF with its tags. Neither file is ever written over, and neither is
left behind if one can't be made. Then check the PDF with pdf_audit.py --check, compare the words
with compare_reading_text.py, and look at every page. Needs python-docx, Pillow, LibreOffice for the
PDF, and pikepdf for printed page numbers.
'''
import argparse, os, re, shutil, string, subprocess, sys, tempfile
from datetime import datetime, timezone

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from lxml import etree
from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from picture_sheet import LIBREOFFICE

STAR = '\ue000'                 # a plain asterisk, while the text is read
WIDE = 6.5                      # inches between the margins
LINK_BLUE = RGBColor(0x05, 0x4A, 0x91)
def starred(name, star):
    '''Words between stars. The stars have to touch the words, so "*p < .05, **p < .01" keeps its
    own, and can end inside a word ("*Open*AI").'''
    return (rf'(?<!\*)(?:(?<!\w)|(?={star}\w)){star}(?=[^\s*])(?P<{name}>[^*]+)'
            rf'(?<=[^\s*]){star}(?:(?!\w)|(?<=\w{star}))(?!\*)')


# What a line can hold besides plain words. A link's address may have brackets, in pairs.
INLINE = re.compile(r'\[\^(?P<note>\d+|\*)\]|\{p(?P<page>\w+)\}'
                    r'|\{(?P<low>sub|sup) (?P<small>[^{}]+)\}'
                    r'|\[(?P<words>[^\]]+)\]\((?P<link>(?:[^\s()]|\([^\s()]*\))+)\)'
                    '|' + starred('bold', r'\*\*') + '|' + starred('italic', r'\*'))
NOTE = re.compile(r'\[\^(\d+|\*)\]: (.+)')
LABEL = re.compile(r'(\(?)(\d{1,3}|[a-z]|[A-Z]|[ivxl]{2,5})([.)]) +(?=\S)')
FIELDS = ('title', 'lang', 'author', 'first page')
PLACEHOLDER = 'NEEDS A DESCRIPTION'     # what tagged_to_transcript.py puts where one is missing


class Stop(Exception):
    '''Something in the transcript that can't be built, with the reason.'''


# ------------------------------------------------------------- lists that keep their labels
def roman(n):
    out = ''
    for value, sign in ((50, 'l'), (40, 'xl'), (10, 'x'), (9, 'ix'), (5, 'v'), (4, 'iv'), (1, 'i')):
        while n >= value: out += sign; n -= value
    return out


def label_of(line, beside=()):
    '''A line's list label, as (kind, number, before, after, the rest of the line), or None. A lone
    letter can start a sentence ("A. Smith wrote"), so it counts only with the letter before or
    after it at the start of a line beside.'''
    m = LABEL.match(line)
    if not m or m[1] and m[3] == '.': return None
    text, rest = m[2], line[m.end():]
    if text.isdigit(): return 'decimal', int(text), m[1], m[3], rest
    near = [x[2] for x in map(LABEL.match, beside) if x and (x[1], x[3]) == (m[1], m[3])]
    readings = [('lowerRoman', next((n for n in range(1, 90) if roman(n) == text), None), roman)]
    for kind, letters in (('lowerLetter', string.ascii_lowercase),
                          ('upperLetter', string.ascii_uppercase)):
        if text in letters:
            readings.insert(0, (kind, letters.index(text) + 1,
                                lambda n, x=letters: x[n - 1] if 0 < n <= 26 else None))
    for kind, n, write in readings:
        if n and {write(n - 1) if n > 1 else None, write(n + 1)} & set(near):
            return kind, n, m[1], m[3], rest
    return None


class Lists:
    '''Word's own numbering, so each item is a real list item with the label it has in print.'''
    def __init__(self, doc):
        self.root, self.last = doc.part.numbering_part.element, None

    def number(self, kind, n, before, after):
        '''The id of the numbering an item uses: the last one's if it carries on, or a new one.'''
        style = (kind, before, after)
        if self.last and self.last[:2] == (style, n - 1):
            self.last = (style, n, self.last[2]); return self.last[2]
        ids = lambda tag, name: [int(x.get(qn(name))) for x in self.root.findall(qn(tag))]
        shape = max(ids('w:abstractNum', 'w:abstractNumId') + [0]) + 1
        num = max(ids('w:num', 'w:numId') + [0]) + 1
        a = OxmlElement('w:abstractNum'); a.set(qn('w:abstractNumId'), str(shape))
        level = OxmlElement('w:lvl'); level.set(qn('w:ilvl'), '0'); a.append(level)
        for tag, value in (('w:start', str(n)), ('w:numFmt', kind),
                           ('w:lvlText', f'{before}%1{after}'), ('w:lvlJc', 'left')):
            x = OxmlElement(tag); x.set(qn('w:val'), value); level.append(x)
        first = self.root.find(qn('w:num'))         # the shapes come before the lists that use them
        if first is None: self.root.append(a)
        else: first.addprevious(a)
        x = OxmlElement('w:num'); x.set(qn('w:numId'), str(num)); self.root.append(x)
        ref = OxmlElement('w:abstractNumId'); ref.set(qn('w:val'), str(shape)); x.append(ref)
        self.last = (style, n, num); return num

    def put(self, par, num):
        pr = par._p.get_or_add_pPr(); np = pr.get_or_add_numPr()
        np.get_or_add_ilvl().val = 0; np.get_or_add_numId().val = num


# ------------------------------------------------------------- the Word file
def set_font(style, size, bold=None):
    font = style.font
    font.name, font.size, font.italic = 'Arial', Pt(size), False
    font.color.rgb = RGBColor(0, 0, 0)
    if bold is not None: font.bold = bold
    fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
    for a in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'):
        fonts.attrib.pop(qn(f'w:{a}'), None)
    for a in ('ascii', 'hAnsi', 'cs', 'eastAsia'): fonts.set(qn(f'w:{a}'), 'Arial')


def new_document(meta, footer):
    doc = Document()
    s, st = doc.sections[0], doc.styles
    s.page_width, s.page_height = Inches(8.5), Inches(11)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Inches(1)
    set_font(st['Normal'], 12)
    st['Normal'].paragraph_format.space_after = Pt(8)
    st['Normal'].paragraph_format.line_spacing = 1.15
    for n, size in ((1, 18), (2, 14), (3, 12), (4, 12)):
        h = st[f'Heading {n}']; set_font(h, size, True)
        h.paragraph_format.space_before = Pt(12 if n > 1 else 0)
        h.paragraph_format.space_after = Pt(6)
    set_font(st['Caption'], 12, False)
    for n in ('List Bullet', 'List Number'): set_font(st[n], 12)
    note = st.add_style('Footnote Text', WD_STYLE_TYPE.PARAGRAPH)
    set_font(note, 11); note.paragraph_format.space_after = Pt(3)
    if footer and meta.get('first page'):
        num = OxmlElement('w:pgNumType'); num.set(qn('w:start'), meta['first page'])
        s._sectPr.find(qn('w:pgMar')).addnext(num)
    lang = st.element.find(qn('w:docDefaults')).find('.//' + qn('w:lang'))
    lang.set(qn('w:val'), meta['lang'])
    p = doc.core_properties
    p.title, p.language, p.author, p.comments = (meta['title'], meta['lang'],
                                                 meta.get('author', ''), '')
    p.created = p.modified = datetime.now(timezone.utc).replace(tzinfo=None)
    if not footer: return doc
    foot = s.footer.paragraphs[0]; foot.add_run('Page ')
    for kind in ('begin', None, 'end'):
        r = foot.add_run()._r
        x = OxmlElement('w:fldChar' if kind else 'w:instrText')
        if kind: x.set(qn('w:fldCharType'), kind)
        else: x.text = 'PAGE'
        r.append(x)
    return doc


class Writer:
    '''Writes a transcript's lines into a Word file. With cues, the words "Page 6" go in where each
    printed page starts. The footer has a number unless that could contradict the printed one.'''
    def __init__(self, meta, notes, folder, cues, footer):
        self.doc = new_document(meta, footer)
        self.notes, self.used, self.folder, self.cues = notes, [], folder, cues
        self.lists, self.level = Lists(self.doc), 0
        self.turned = False                 # whether the next paragraph starts a printed page

    def par(self, style=None):
        p = self.doc.add_paragraph(style=style)
        if self.turned: p.paragraph_format.page_break_before = True
        self.turned = False
        return p

    def page(self, number):
        '''A printed page that starts between two paragraphs.'''
        self.turned = True
        if self.cues: self.par().add_run(f'Page {number}')

    def text(self, par, text):
        '''Text with its links, italics, bold, notes and page marks, into a paragraph.'''
        text, at = text.replace('\\*', STAR), 0
        plain = lambda t: t.replace(STAR, '*')
        for m in INLINE.finditer(text):
            if m.start() > at: par.add_run(plain(text[at:m.start()]))
            at = m.end()
            if m['note']: self.note_mark(par, m['note'])
            elif m['page']: self.page_break(par, m['page'])
            elif m['low']:
                font = par.add_run(plain(m['small'])).font
                if m['low'] == 'sub': font.subscript = True
                else: font.superscript = True
            elif m['link']: self.link(par, plain(m['words']), m['link'])
            elif m['bold']: par.add_run(plain(m['bold'])).bold = True
            else: par.add_run(plain(m['italic'])).italic = True
        rest = text[at:]
        if re.search(r'\]\(\S', re.sub(r'\[\^', '', rest)):
            raise Stop(f'a link this can\'t read: "{rest.strip()[:70]}"')
        if rest: par.add_run(plain(rest))
        return par

    def link(self, par, words, address):
        h = OxmlElement('w:hyperlink')
        h.set(qn('r:id'), self.doc.part.relate_to(address, RT.HYPERLINK, is_external=True))
        run = par.add_run(words); run.font.color.rgb = LINK_BLUE; run.font.underline = True
        par._p.remove(run._r); h.append(run._r); par._p.append(h)

    def page_break(self, par, number):
        '''A printed page that starts inside a paragraph. finish() rejoins the two parts in the
        PDF's tags.'''
        par.add_run().add_break(WD_BREAK.PAGE)
        if self.cues: par.add_run(f'(Page {number}) ')

    def note_mark(self, par, name):
        if name not in self.notes: raise Stop(f'note {name} is used but has no text')
        run = par.add_run(); run.font.superscript = True
        ref = OxmlElement('w:footnoteReference')
        ref.set(qn('w:id'), str(list(self.notes).index(name) + 2))
        run._r.append(ref); self.used.append(name)
        if name == '*':
            ref.set(qn('w:customMarkFollows'), '1')
            t = OxmlElement('w:t'); t.text = '*'; run._r.append(t)

    def heading(self, n, text):
        if n > self.level + 1: raise Stop(f'heading level skipped: "{text}"')
        if n > 4: raise Stop(f'a heading below level 4: "{text}"')
        self.level = n
        self.text(self.par(f'Heading {n}'), text)

    def picture(self, description, file, tall, keep):
        if not description.strip() or description.strip().upper().startswith(PLACEHOLDER):
            raise Stop(f'a picture has no description: {file}')
        path = os.path.join(self.folder, file)
        if not os.path.isfile(path): raise Stop(f'no such picture: {path}')
        with Image.open(path) as im: shape = im.height / im.width
        p = self.par(); p.paragraph_format.keep_with_next = keep
        pic = p.add_run().add_picture(path, width=Inches(min(5.5, float(tall or 5.5) / shape)))
        pic._inline.docPr.set('descr', description)
        for side in ('distL', 'distR', 'distT', 'distB'): pic._inline.set(side, '0')

    def table(self, rows):
        '''A table with a header row, a header column where every cell of it is bold, no row split
        over two pages, and columns sized to what is in them.'''
        if self.turned:
            raise Stop('a page can\'t start at a table: put the {p...} on a line of text above it')
        for row in rows:
            if len(row) != len(rows[0]):
                raise Stop(f'a table row has {len(row)} cells, not {len(rows[0])}: {row}')
        longest = [max(len(r[c]) for r in rows) for c in range(len(rows[0]))]
        inches = [min(0.35 + 0.09 * n, WIDE) for n in longest]
        if sum(inches) > WIDE:              # shared by the square root, so that one long column
            root = [n ** 0.5 for n in inches]           # doesn't squeeze the rest
            inches = [WIDE * n / sum(root) for n in root]
        t = self.doc.add_table(len(rows), len(rows[0])); t.style = 'Table Grid'
        t.autofit = False
        for r, row in enumerate(rows):
            pr = t.rows[r]._tr.get_or_add_trPr(); pr.append(OxmlElement('w:cantSplit'))
            if r == 0: pr.append(OxmlElement('w:tblHeader'))
            for c, text in enumerate(row):
                cell = t.cell(r, c); cell.width = Inches(inches[c])
                p = self.text(cell.paragraphs[0], text); p.paragraph_format.space_after = Pt(2)
                if r == 0:
                    for run in p.runs: run.bold = True

    def footnotes(self):
        '''Real footnotes: a part of the Word file that python-docx has no command for.'''
        if self.used != list(self.notes):
            raise Stop(f'each note has to be used once, in the order of their texts: used '
                       f'{self.used}, and the texts are {list(self.notes)}')
        root = OxmlElement('w:footnotes')
        for i, kind in ((0, 'separator'), (1, 'continuationSeparator')):
            n = OxmlElement('w:footnote')
            n.set(qn('w:type'), kind); n.set(qn('w:id'), str(i))
            p = OxmlElement('w:p'); r = OxmlElement('w:r')
            r.append(OxmlElement(f'w:{kind}')); p.append(r); n.append(p); root.append(n)
        for i, (name, text) in enumerate(self.notes.items(), 2):
            n = OxmlElement('w:footnote'); n.set(qn('w:id'), str(i)); root.append(n)
            for k, part in enumerate(text.split(' // ')):
                if '](' in part: raise Stop(f'a link in note {name}: not supported yet')
                p = self.doc.add_paragraph(style='Footnote Text')
                if not k:
                    mark = p.add_run(); mark.font.superscript = True
                    if name == '*': mark.text = '*'
                    else: mark._r.append(OxmlElement('w:footnoteRef'))
                    p.add_run(' ')
                self.text(p, part); n.append(p._p)
        blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        part = Part(PackURI('/word/footnotes.xml'), CT.WML_FOOTNOTES, blob, self.doc.part.package)
        self.doc.part.relate_to(part, RT.FOOTNOTES)


def read_transcript(path):
    '''(the fields at the top, {note: its text}, the other lines).'''
    with open(path, encoding='utf-8') as fh: raw = fh.read().split('\n')
    meta, i = {}, 0
    while i < len(raw) and raw[i].strip():
        if ':' not in raw[i]:
            raise Stop('the first lines are "title: ..." and "lang: ...", then a blank line; this '
                       f'one isn\'t: "{raw[i][:60]}"')
        k, v = raw[i].split(':', 1)
        if k.strip() not in FIELDS:
            raise Stop(f'the lines at the top are {", ".join(FIELDS)}, then a blank line; this one '
                       f'isn\'t: "{raw[i][:60]}"')
        meta[k.strip()] = v.strip(); i += 1
    for k in ('title', 'lang'):
        if not meta.get(k): raise Stop(f'the transcript needs a "{k}:" line at the top')
    notes = {}
    for m in filter(None, map(NOTE.match, raw[i:])):
        if m[1] in notes: raise Stop(f'two texts for note {m[1]}')
        notes[m[1]] = m[2].strip()
    return meta, notes, [x.strip() for x in raw[i:] if not NOTE.match(x)]


def printed_pages(source):
    '''The printed number of each page that the transcript marks, the first one included.'''
    meta, _, lines = read_transcript(source)
    marks = re.findall(r'\{p(\w+)\}', '\n'.join(lines)); first = meta.get('first page')
    return ([first] if first and marks[:1] != [first] else []) + marks


def build(source, docx, cues=True):
    '''
    Primary function: write the Word file. With cues, it says "Page 6" where each printed page
    starts, and has no number of its own at the foot of a page that could contradict it.
    '''
    meta, notes, lines = read_transcript(source)
    footer = not cues or not printed_pages(source)
    w = Writer(meta, notes, os.path.dirname(os.path.abspath(source)), cues, footer)
    lines = [x for x in lines if x]
    i = 0
    while i < len(lines):
        line, after = lines[i], lines[i + 1] if i + 1 < len(lines) else ''
        before = lines[i - 1] if i else ''
        i += 1
        m = re.match(r'((?:#+ |- )?)\{p(\w+)\}(.*)', line)
        if m:                                           # a printed page starts with this line
            w.page(m[2]); line = m[1] + m[3].strip()
            if not line.strip(): continue
        m = re.match(r'(#+) (.+)', line)
        if m: w.heading(len(m[1]), m[2]); continue
        m = re.fullmatch(r'!\[(.*)\]\((\S+?)(?: ([\d.]+))?\)', line)
        if m: w.picture(*m.groups(), keep=after.startswith('caption:')); continue
        if line.startswith('caption:'):
            p = w.text(w.par('Caption'), line[8:].strip())
            p.paragraph_format.keep_with_next = after.startswith('|'); continue
        if line.startswith('pull quote:'):
            raise Stop(f'delete this pull quote, or make it a paragraph: "{line[11:70].strip()}"')
        if line.startswith('|'):
            rows = [line]
            while i < len(lines) and lines[i].startswith('|'): rows.append(lines[i]); i += 1
            cells = [[c.strip() for c in re.split(r'(?<!\\)\|', r.strip()[1:].rstrip('|'))]
                     for r in rows]
            if len(cells) > 1 and all(re.fullmatch(r':?-+:?', c) for c in cells[1]):
                cells.pop(1)                            # the line under a Markdown header row
            w.table([[c.replace('\\|', '|') for c in r] for r in cells])
            continue
        label = label_of(line, (before, after))
        if line.startswith('- '):
            p = w.text(w.par('List Bullet'), line[2:]); w.lists.last = None
        elif label:
            p = w.text(w.par('List Number'), label[4])
            w.lists.put(p, w.lists.number(*label[:4]))
        else:
            p = w.text(w.par(), line); w.lists.last = None
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # a line in bold just above a picture or a table is its title
        if re.fullmatch(r'\*\*[^*]+\*\*', line) and after.startswith(('![', '|')):
            p.paragraph_format.keep_with_next = True
    if notes: w.footnotes()
    w.doc.save(docx)


# ------------------------------------------------------------- the PDF
def office():
    '''LibreOffice's program, on the path or in its usual place.'''
    return next((p for p in (shutil.which(x) or (x if os.path.isfile(x) else None)
                             for x in LIBREOFFICE) if p), None)


def export(docx, folder):
    options = ('pdf:writer_pdf_Export:{"UseTaggedPDF":{"type":"boolean","value":"true"},'
               '"PDFUACompliance":{"type":"boolean","value":"true"},'
               '"ExportBookmarks":{"type":"boolean","value":"true"}}')
    done = subprocess.run([office(), f'-env:UserInstallation=file://{folder}/profile',
                           '--headless', '--convert-to', options, '--outdir', folder, docx],
                          stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    pdf = os.path.splitext(docx)[0] + '.pdf'
    if not os.path.exists(pdf):
        raise Stop('LibreOffice made no PDF: ' + done.stdout.decode(errors='replace')[-300:])
    return pdf


def index_entries(tree):
    '''Each entry of a PDF's index from marks to tags.'''
    for k in tree.get('/Kids', []): yield from index_entries(k)
    a = tree.get('/Nums', [])
    yield from (a[i] for i in range(1, len(a), 2))


def finish(pdf, docx, first=None):
    '''One paragraph tag for a paragraph that runs over a page break, which LibreOffice gives two,
    and, from the first one, page numbers in the viewer as printed.'''
    import pikepdf
    breaks = []                                     # for each plain paragraph, the breaks inside it
    for p in Document(docx).paragraphs:
        if p.style.name == 'Normal' and not p._p.findall('.//' + qn('w:drawing')):
            breaks.append(sum(b.get(qn('w:type')) == 'page' for b in p._p.iter(qn('w:br'))))
    with pikepdf.open(pdf, allow_overwriting_input=True) as f:
        if first:
            f.Root.PageLabels = pikepdf.Dictionary(Nums=pikepdf.Array(
                [0, pikepdf.Dictionary(S=pikepdf.Name.D, St=int(first))]))
        root = f.Root.StructTreeRoot
        doc = root.K[0] if isinstance(root.K, pikepdf.Array) else root.K
        roles = root.get('/RoleMap', {})
        def holds_picture(x):
            ks = x.get('/K', [])
            return any(isinstance(k, pikepdf.Dictionary) and k.get('/S') == pikepdf.Name.Figure
                       for k in (ks if isinstance(ks, pikepdf.Array) else [ks]))
        ps = [k for k in doc.K if roles.get(str(k.S), k.S) == pikepdf.Name.P
              and not holds_picture(k)]
        if len(ps) != sum(breaks) + len(breaks):
            raise Stop(f'the PDF has {len(ps)} paragraph tags, and the Word file has '
                       f'{sum(breaks) + len(breaks)} paragraphs')
        drop, i = set(), 0
        for n in breaks:
            for part in ps[i + 1:i + 1 + n]:
                join_tags(root, ps[i], part, pikepdf); drop.add(part.objgen)
            i += 1 + n
        doc.K = pikepdf.Array([k for k in doc.K if k.objgen not in drop])
        f.save(pdf)


def join_tags(root, keep, part, pikepdf):
    '''Move what one paragraph tag holds to the end of another, and point the index there.'''
    if not isinstance(keep.K, pikepdf.Array): keep.K = pikepdf.Array([keep.K])
    for kid in part.K if isinstance(part.K, pikepdf.Array) else [part.K]:
        if isinstance(kid, int):
            kid = pikepdf.Dictionary(Type=pikepdf.Name.MCR, Pg=part.Pg, MCID=kid)
        elif isinstance(kid, pikepdf.Dictionary) and '/S' in kid: kid.P = keep
        keep.K.append(kid)
    for node in index_entries(root.ParentTree):
        if not isinstance(node, pikepdf.Array): continue
        for j in range(len(node)):
            if isinstance(node[j], pikepdf.Dictionary) and node[j].objgen == part.objgen:
                node[j] = keep


def make_pdf(source, word, name, tmp):
    '''(the PDF, whether it says "Page 6" where each printed page starts). It doesn't have to when
    each printed page takes one page of the PDF, since the viewer and the footer then show the
    printed numbers. Otherwise they would be wrong, so it is made from the Word file, which does.'''
    import pikepdf
    plain = os.path.join(tmp, 'pdf'); os.mkdir(plain)
    pages, docx = printed_pages(source), os.path.join(plain, name + '.docx')
    in_order = (all(re.fullmatch('[0-9]+', x) for x in pages)
                and all(int(b) == int(a) + 1 for a, b in zip(pages, pages[1:])))
    if in_order:
        build(source, docx, cues=False); pdf = export(docx, plain)
        if not pages: return pdf, False
        with pikepdf.open(pdf) as f: count = len(f.pages)
        if count == len(pages): finish(pdf, docx, pages[0]); return pdf, False
        os.remove(pdf); os.remove(docx)
    shutil.copy(word, docx); pdf = export(docx, plain); finish(pdf, docx)
    return pdf, True


def main():
    ap = argparse.ArgumentParser(description='Build a Word file and an accessible PDF from a '
                                             'reading\'s transcript.')
    ap.add_argument('transcript')
    ap.add_argument('-o', '--out', required=True, help='the folder for the two files')
    ap.add_argument('--word-only', action='store_true', help='make no PDF')
    args = ap.parse_args()
    if not os.path.isfile(args.transcript): sys.exit(f'not found: {args.transcript}')
    if not args.word_only and not office():
        sys.exit('LibreOffice, which makes the PDF, wasn\'t found. Install it (free, '
                 'libreoffice.org), or use --word-only and export the PDF from Word')
    name = os.path.splitext(os.path.basename(args.transcript))[0]
    kinds = ['.docx'] + ['.pdf'] * (not args.word_only)
    outs = [os.path.join(args.out, name + x) for x in kinds]
    for path in outs:
        if os.path.exists(path): sys.exit(f'{path} exists; refusing to overwrite')
    cues = False
    with tempfile.TemporaryDirectory() as tmp:          # both are finished before either is put out
        made = [os.path.join(tmp, name + x) for x in kinds]
        try:
            build(args.transcript, made[0])
            if not args.word_only:
                made[1], cues = make_pdf(args.transcript, made[0], name, tmp)
        except Stop as why: sys.exit(f'{why}. Nothing written')
        os.makedirs(args.out, exist_ok=True)
        for a, b in zip(made, outs): shutil.move(a, b)
    print('wrote ' + ' and '.join(outs))
    if cues:
        print('A printed page takes more than one page of the PDF, or their numbers skip. So the '
              'PDF says "Page 6" where each one starts, like the Word file, and doesn\'t number '
              'its own pages')
    print('Next: pdf_audit.py --check, compare_reading_text.py, and a look at every page')


if __name__ == '__main__':
    main()
