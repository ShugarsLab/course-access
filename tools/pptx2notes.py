'''pptx2notes.py -- turn a remediated .pptx into a text-only Word companion (.docx).

Usage: python3 pptx2notes.py <deck.pptx> [-o out.docx] [--changes changes.csv]
                              [--house-style house-style.md | none]

The converter does not write descriptions. It reads the remediation already in the deck --
alt text, decorative flags, reading order, equations, tables -- and turns it into a screen-reader
optimized, text-only document: a heading for every slide, its text in reading order, each figure
as its description, tables as real tables, equations as live Word equations, and code marked where
it begins and ends. Decorative objects, slide numbers, speaker notes and repeats in a build are
left out. Along the way it adjusts text for listening (numbers, signs, short math, labels joined
to their values), lists every change, and lists anything to check by hand.

The Word companion is written under the deck's own name, <deck>.docx, beside the deck, and an
as-generated copy is saved to _snapshots/<deck>_generated.docx for comparison. If
<deck>.docx already exists it is treated as the instructor's edited master and is NOT
overwritten: only the generated copy is written (compare the two with Word's Review > Compare).
With -o, writes the companion to the provided path instead: no <deck>.docx and no copy in
_snapshots/. Either way, it saves the report as <name>_report.txt and the change list as
<name>_changes.csv beside the file it wrote.

Settings: the companion's format follows the course's house style (guide/house-style-template.md).
The converter reads the nearest house-style.md beside the deck or in a folder above it, or the
file named with --house-style ("none" for the template's defaults), and prints what it read
from each entry. tools/README.md (Settings) lists each setting, the entry that
sets it, and its default. They are attributes of the Settings class, below the imports, which
also holds the settings a house style doesn't cover (the fonts, the agenda titles, how code is
recognized); a script can pass its own: convert(deck, settings=Settings(BUILD_JOIN='same title')).

Where to look: convert(), at the end, runs the whole conversion in numbered steps; walk() reads
each slide's shapes in reading order and hands each to the function that writes it. Each of those
functions says in its docstring what it does and which settings change it: emit_textbody (lists,
joined lines), label_text and join_label (labels), emit_table and color_flags (tables),
grid_table (schedules), emit_figure and is_narration_group (figures, narration), is_short_math
and emit_equation_group (math), add_code_markers and output_tables (code), number_said and
signs_said (numbers, ranges, signs), agenda_plan and slide_heading (headings and sections), and
read_house_style (the house style).
'''
import argparse, copy, difflib, os, re, shutil, sys
from lxml import etree
from pptx import Presentation
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import mathspeech
import ooxml
from alt_audit import classify as classify_alt   # FILENAME, GENERIC: placeholders for a description

# XML namespaces
NS = {
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'a14': 'http://schemas.microsoft.com/office/drawing/2010/main',
    'adec': 'http://schemas.microsoft.com/office/drawing/2017/decorative',
}

def q(pfx, tag): return '{%s}%s' % (NS[pfx], tag)
LONE_NUMBER_RE = re.compile(r'^0*(\d{1,2})[.)]?$')   # a box holding only a step number: 1, 02., 3)
SKIP_PH = {'sldNum', 'dt', 'ftr', 'hdr'}
RELATION_RE = re.compile(r'[=≠<>≤≥≈~∼]')
OPERATOR_TEXT = set('  -−+=×·/,')
# structures that make an equation more than "a symbol or two"
MATH_STRUCT = {'f', 'nary', 'rad', 'd', 'func', 'eqArr', 'limLow', 'limUpp', 'groupChr', 'm',
               'box', 'borderBox', 'sPre', 'phant'}
GROUP_TOKEN_RE = re.compile(r'^(?:argmin|argmax|min|max|for|lim|[\s()\[\],=+\-−·×/0-9])*$', re.I)
EMU_PT = 12700
NARRATION_GEOMS = {'line', 'straightConnector1', 'bentConnector2', 'bentConnector3', 'curvedConnector2',
                   'curvedConnector3', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow',
                   'leftBrace', 'rightBrace', 'leftBracket', 'rightBracket'}
RELATION_START_RE = re.compile(r'^\s*[=<>≤≥≈≠]')

# --- the settings: one course's choices (see SETTINGS in the docstring, and read_house_style)
class Settings:
    '''The converter's settings: a course's choices for the companion document. The built-in
    values are the house-style template's defaults (guide/house-style-template.md); a filled-in
    house style changes them (read_house_style, below). Read them as S.NAME. A script or plugin
    can pass its own: convert(deck, settings=Settings(BUILD_JOIN='same title')).'''
    # --- set from the house style (the entry each comes from in brackets)
    LANGUAGE = 'en-US'                  # the document's language tag [Spelling variety]
    REMOVE_QUOTES = True                # quote marks removed from prose [Quote marks and colons]
    COLONS_TO_COMMAS = True             # colons in sentences become commas, or are dropped at the end [same]
    NUMBER_RULE = 'digits'              # numbers of 1,000 or more [Large numbers]: 'digits' (exact numbers
                                        # as digits without the comma), 'words' (exact whole numbers in
                                        # words), 'off'; in both, round or approximate ones take a word for
                                        # the magnitude (140 thousand, about 1.2 million)
    NUMBER_WORD_HYPHENS = False         # True: "forty-eight"; False: "forty eight" [same]
    CODE_MARKERS = ('Begin code block.', 'End code block.')   # [Code in the companion document]
    OUTPUT_TABLES = True                # table-like program output becomes a real Word table, R only so
                                        # far [Program output that is a table]
    SLIDE_HEADINGS = True               # a numbered heading on every slide; off: titles as headings only
                                        # where they change, without numbers [Slide numbers and headings]
    BUILD_RANGES = True                 # a build shares one heading, "Slides 37 to 40" [same]
    BUILD_JOIN = 'all kept'             # 'all kept': join a slide to the one before only if everything on
                                        # that one is still on it; 'same title': join every run of slides
                                        # with the same title (fewer headings, for listening straight
                                        # through). A student's preference [same]
    FIGURE_PREFIX = 'Figure. '          # before each description [Figures in the companion document]
    SHORT_MATH = 'symbol or two'        # inline equations written as words: 'symbol or two', or 'single
                                        # symbol' (no operator or sign) [Short math and signs]
    SUPERSCRIPTS_AS_WORDS = True        # R2 -> R-squared, 10 to the power of 4, in prose [same]
    SUBSCRIPTS_AS_WORDS = True          # beta with subscript k -> beta sub k, in prose [same]
    TIMES_AS_WORD = True                # a × b -> a times b, in prose [same]
    SIGNS_AS_WORDS = True               # in sentences and tables: ranges with to (18 to 44), comparison
                                        # signs, the tilde, arrows and check marks as words (34999 or
                                        # less, about 13%, safety up, H1 supported) [same]
    REAL_BULLETS = True                 # off: bullets become indented paragraphs [Lists and bullets]
    CODE_LANGUAGES = ()                 # the course's programming languages, as named ('R', 'Python'):
                                        # whose output can become a table, and the "In R:" label dropped
                                        # before code [Programming language]
    JOIN_LABELS = True                  # a short label in its own box just above or left of a sentence or
                                        # value is joined to it, on one line [Labels and values]
    TABLE_PALETTE = {}                  # fill (hex) -> what it marks; header, body and total fills aren't
                                        # flagged as color-coded cells [Table palette]

    # --- not in the house style: the course's materials and the document's look
    MONO = {'menlo', 'courier', 'courier new', 'consolas', 'monaco', 'source code pro',
            'andale mono', 'fira mono', 'fira code', 'sf mono', 'lucida console', 'dejavu sans mono'}
    MONO_RE = re.compile(r'mono|code|courier|consol', re.I)   # other monospace faces, by name (Roboto Mono, Cascadia Code)
    # Prose that looks like code: an assignment arrow, a pipe, a call to a common function, a package
    # load, a function definition. Text like this in a proportional font is flagged, since code is
    # recognized by its font.
    CODE_LIKE_RE = re.compile(r'<-|%>%|\|>|\b(?:library|require|source|function|def|print)\(|^\s*import\s+[\w.]+(?:\s+as\s+\w+)?\s*$|^\s*from\s+[\w.]+\s+import\b|'
                              r'\w\$\w|\b\w+\([^()]*\b(?:data|family|method)\s*=|\b\w+_\w+\([^()]*\)')
    AGENDA_RE = re.compile(r'^\s*(?:today.?s\s+(?:agenda|plan)|agenda|outline|roadmap|plan for today)\s*$', re.I)
    AGENDA_REPEAT_FMT = '{title}, as on slide {n}'   # a repeated agenda, as one line ...
    AGENDA_NEXT_FMT = '; next, {section}'           # ... naming the section it opens
    PART_RE = re.compile(r'^\s*part\s+(?:\d+|[ivx]+|one|two|three|four|five|six)\b', re.I)   # a deck's parts, without agendas
    SLIDE_HEADING_FMT = 'Slide {n}: {title}'
    BUILD_HEADING_FMT = 'Slides {first} to {last}: {title}'
    GRID_FLAG = True                    # flag text laid out in rows and columns (a table in all but name)
    GRID_TABLES = True                  # a schedule laid out in text boxes (row labels, two or more boxes
                                        # beside one of them) becomes a Word table (grid_table)
    VECTOR_WIDE_MAX = 8                 # a named vector up to this long is one row; longer, one row per name
    SHORT_MATH_CHARS = 6                # an inline equation this short, with no structure, is short math
    SOFT_BREAKS_AS_SPACES = True        # line breaks inside a prose paragraph become spaces
    JOIN_FRAGMENTS = True               # a sentence Keynote split over two paragraphs becomes one
    BODY_FONT, CODE_FONT, CODE_SIZE = 'Times New Roman', 'Consolas', 10.5

    def __init__(self, **changes):
        self.read_from = None           # the house-style file these came from, if any
        self.read_notes = []            # what was read from it, for the report
        self.read_flags = []            # what couldn't be read or isn't built, for the review list
        for k, v in changes.items():
            if not hasattr(Settings, k) or not k.isupper(): raise ValueError(f'no setting named {k}')
            setattr(self, k, v)

S = Settings()                          # the settings in use; convert() replaces it

BULLET_STYLES = ('List Bullet', 'List Bullet 2', 'List Bullet 3')
GREEK_LETTERS = mathspeech.GREEK        # symbol -> name, shared with mathspeech.py
AUTONUM_FMT = {   # PowerPoint buAutoNum type -> Word numFmt, lvlText
    'arabicPeriod': ('decimal', '%1.'), 'arabicParenR': ('decimal', '%1)'),
    'arabicParenBoth': ('decimal', '(%1)'), 'arabicPlain': ('decimal', '%1'),
    'alphaLcPeriod': ('lowerLetter', '%1.'), 'alphaLcParenR': ('lowerLetter', '%1)'),
    'alphaLcParenBoth': ('lowerLetter', '(%1)'), 'alphaUcPeriod': ('upperLetter', '%1.'),
    'alphaUcParenR': ('upperLetter', '%1)'), 'alphaUcParenBoth': ('upperLetter', '(%1)'),
    'romanLcPeriod': ('lowerRoman', '%1.'), 'romanLcParenR': ('lowerRoman', '%1)'),
    'romanUcPeriod': ('upperRoman', '%1.'), 'romanUcParenR': ('upperRoman', '%1)'),
}
GENERIC_NAME_RE = re.compile(r'^(image|picture|graphic|group|shape|freeform|rectangle|oval|line|object|icon)?\s*\d*$', re.I)

review = []
QUOTES = set('“”"‘')
CODE_QUOTES = {'‘': "'", '’': "'", '“': '"', '”': '"'}

def local(e): return etree.QName(e).localname

def clean_chars(chars, colons=None):
    '''chars: list of (ch, seg). Drop quote marks; turn colons into commas or drop them.
    Keeps apostrophes (a right single quote within or after a word), colons between digits, colons
    inside names (Gr_Liv_Area:Bldg_Type) or before "=" (:=), and a colon standing alone ("joined
    by :").'''
    if colons is None: colons = S.COLONS_TO_COMMAS
    out = []
    n = len(chars)
    open_single = False                 # inside a ‘…’ quotation, whose ’ closes it
    for i, (c, seg) in enumerate(chars):
        prev = chars[i - 1][0] if i > 0 else ''
        nxt = chars[i + 1][0] if i + 1 < n else ''
        if c in QUOTES and S.REMOVE_QUOTES:
            if c == '‘': open_single = True
            continue
        if c == '’' and S.REMOVE_QUOTES and not (prev.isalpha() and nxt.isalpha()):
            # An apostrophe after a word, a digit or “)” is kept (students’, 1990’s, f(x)’s),
            # unless it closes a ‘…’ quotation; a ’ after a space or at the start is a quote mark.
            if open_single or not (prev.isalnum() or prev == ')'):
                open_single = False
                continue
        if c == ':':
            if not colons:
                out.append((c, seg)); continue
            if prev.isdigit() and nxt.isdigit():
                out.append((c, seg)); continue
            if (prev and nxt and not prev.isspace() and not nxt.isspace()) or nxt == '=':
                out.append((c, seg)); continue           # inside a name, or :=
            if not prev or prev.isspace():
                out.append((c, seg)); continue           # a colon standing alone is the symbol itself
            rest = ''.join(ch for ch, _ in chars[i + 1:]).split('\n')[0]
            if not rest.strip():
                stats_inc('colons removed'); continue        # trailing colon
            stats_inc('colons to commas')
            out.append((',', seg))
            if nxt not in (' ', '\n'): out.append((' ', seg))
            continue
        out.append((c, seg))
    return out

def clean_text(t, colons=None):
    t = t.replace(' ', ' ')
    return ''.join(c for c, _ in clean_chars([(c, 0) for c in t], colons)).strip()

def clean_title(t):
    '''A slide title for its heading: as on the slide, quote marks removed, colons kept.'''
    return ' '.join(clean_text(t, colons=False).split())

def stats_inc(k, n=1):
    if notes is not None: notes.stats[k] = notes.stats.get(k, 0) + n

def lower_first(t):
    if len(t) > 1 and t[0].isupper() and t[1].islower(): return t[0].lower() + t[1:]
    return t

is_decorative = ooxml.is_decorative      # PowerPoint's decorative flag on the shape's cNvPr

def descr(el):
    cnv = el.find('.//' + q('p', 'cNvPr'))
    return (cnv.get('descr') or '').strip() if cnv is not None else ''

def ph_info(sp):
    ph = sp.find('.//' + q('p', 'ph'))
    if ph is None: return None
    return ph.get('type', 'body'), ph.get('idx', '0')

def unwrap(child):
    '''mc:AlternateContent -> the element inside mc:Choice.'''
    if child.tag == q('mc', 'AlternateContent'):
        ch = child.find(q('mc', 'Choice'))
        if ch is not None and len(ch): return ch[0]
        fb = child.find(q('mc', 'Fallback'))
        if fb is not None and len(fb): return fb[0]
        return None
    return child

def clean_math(el):
    '''Copy OMML out of PowerPoint, dropping DrawingML run properties Word rejects.'''
    m = copy.deepcopy(el)
    for bad in list(m.iter('{%s}*' % NS['a'])):
        par = bad.getparent()
        if par is not None: par.remove(bad)
    return m

def M(tag): return etree.Element(q('m', tag), nsmap={'m': NS['m']})

def mrun(text, plain=False):
    r = M('r')
    if plain:
        rp = etree.SubElement(r, q('m', 'rPr')); s = etree.SubElement(rp, q('m', 'sty')); s.set(q('m', 'val'), 'p')
    t = etree.SubElement(r, q('m', 't')); t.text = text
    return r

# ------------------------------------------------------------------ geometry
def local_box(el):
    for path in (q('p', 'spPr'), q('p', 'grpSpPr'), q('p', 'xfrm')):
        c = el.find(path)
        if c is None: continue
        x = c if c.tag == q('p', 'xfrm') else c.find(q('a', 'xfrm'))
        if x is None: continue
        off, ext = x.find(q('a', 'off')), x.find(q('a', 'ext'))
        if off is None or ext is None: continue
        return [int(off.get('x')), int(off.get('y')), int(ext.get('cx')), int(ext.get('cy'))]
    return None

def abs_box(el):
    b = local_box(el)
    if b is None: return None
    x, y, w, h = b
    anc = el.getparent()
    while anc is not None:
        if anc.tag == q('p', 'grpSp'):
            gx = anc.find(q('p', 'grpSpPr') + '/' + q('a', 'xfrm'))
            if gx is not None:
                off, ext = gx.find(q('a', 'off')), gx.find(q('a', 'ext'))
                co, ce = gx.find(q('a', 'chOff')), gx.find(q('a', 'chExt'))
                if None not in (off, ext, co, ce):
                    sx = int(ext.get('cx')) / int(ce.get('cx')) if int(ce.get('cx')) else 1
                    sy = int(ext.get('cy')) / int(ce.get('cy')) if int(ce.get('cy')) else 1
                    x = int(off.get('x')) + (x - int(co.get('x'))) * sx; w *= sx
                    y = int(off.get('y')) + (y - int(co.get('y'))) * sy; h *= sy
        anc = anc.getparent()
    return [x, y, w, h]

def beside(sym, other):
    '''Is `other` laid out as the meaning of the symbol at `sym` (to its right, or just below)?'''
    if sym is None or other is None: return False
    sx, sy, sw, sh = sym; ox, oy, ow, oh = other
    v_overlap = sy < oy + oh and oy < sy + sh
    gap_right = ox - (sx + sw)
    if v_overlap and -0.5 * sw <= gap_right <= 150 * EMU_PT: return True
    gap_below = oy - (sy + sh)
    return -10 * EMU_PT <= gap_below <= 60 * EMU_PT and abs(ox - sx) <= 150 * EMU_PT

# ------------------------------------------------------------------ fonts
def latin_of(container):
    if container is None: return None
    l = container.find(q('a', 'latin'))
    return l.get('typeface') if l is not None else None

def run_face(r, ap, tb):
    f = latin_of(r.find(q('a', 'rPr')))
    if f: return f
    ppr = ap.find(q('a', 'pPr'))
    if ppr is not None:
        f = latin_of(ppr.find(q('a', 'defRPr')))
        if f: return f
    lvl = int(ppr.get('lvl', '0')) if ppr is not None else 0
    lst = tb.find(q('a', 'lstStyle')) if tb is not None else None
    if lst is not None:
        lp = lst.find(q('a', 'lvl%dpPr' % (lvl + 1)))
        if lp is not None:
            f = latin_of(lp.find(q('a', 'defRPr')))
            if f: return f
    return ''

def is_mono(ap, tb=None):
    '''Code if every run with visible text resolves (through the paragraph and the text box's
    list style) to a monospace face. A prose bullet with one `lm()` run is not code.'''
    faces = [run_face(r, ap, tb).lower() for r in ap.iter(q('a', 'r'))
             if ''.join(x.text or '' for x in r.iter(q('a', 't'))).strip()]
    if bool(faces) and all(f in S.MONO or S.MONO_RE.search(f) for f in faces):
        if notes is not None: notes.code_fonts.update(faces)
        return True
    return False

# ------------------------------------------------------------------ math
def math_text(el):
    return ''.join(x.text or '' for x in el.iter(q('m', 't')))

def is_short_math(om):
    '''Short math, written as words in a sentence because Word announces "begin equation" for each
    equation: a symbol or two (mu, beta sub 1, alpha = 0.05), up to SHORT_MATH_CHARS characters
    with no structure (fraction, root, sum ...). SHORT_MATH 'single symbol': only a symbol with no
    sign or operator. Full equations stay live Word equations.'''
    lin = math_text(om).replace(' ', '')
    if not lin or len(lin) > S.SHORT_MATH_CHARS: return False
    if S.SHORT_MATH == 'single symbol' and (RELATION_RE.search(lin) or any(c in OPERATOR_TEXT for c in lin)):
        return False                                           # alpha = 0.05 stays an equation
    return not any(local(e) in MATH_STRUCT for e in om.iter()
                   if isinstance(e.tag, str) and e.tag.startswith('{%s}' % NS['m']))

def math_words(om, where):
    '''Short math as words, read by mathspeech.py ("beta sub 0"); a symbol in a sentence's own
    parentheses keeps them ("observed (P sub o)").'''
    t = math_text(om).strip()
    if len(t) > 2 and t[0] == '(' and t[-1] == ')' and t[1:-1].count('(') == t[1:-1].count(')'):
        # A symbol in parentheses inside a sentence, "observed (P sub o)": the parentheses are the
        # sentence's, not a group, so they aren't read as "the quantity".
        inner = copy.deepcopy(om)
        ts = [x for x in inner.iter(q('m', 't')) if x.text]
        ts[0].text = ts[0].text.lstrip()[1:]; ts[-1].text = ts[-1].text.rstrip()[:-1]
        return '(' + math_words(inner, where) + ')'
    s = mathspeech.speak([om]).strip()
    if 'is distributed as' in s:
        review.append(f'{where}: "{math_text(om)}" written as "{s}"; in a model formula say "tilde"')
    return s

def strip_trailing_colon(math_el):
    ts = [x for x in math_el.iter(q('m', 't')) if (x.text or '').strip()]
    if ts and ts[-1].text.rstrip().endswith(':'):
        ts[-1].text = ts[-1].text.rstrip()[:-1]

# ------------------------------------------------------------------ document
class Notes:
    def __init__(self, title):
        self.doc = Document()
        st = self.doc.styles
        for name in ('Normal', 'Heading 1', 'Heading 2', 'Heading 3', 'List Bullet', 'List Bullet 2', 'List Bullet 3', 'Title'):
            s = st[name]; s.font.name = S.BODY_FONT
            rpr = s.element.get_or_add_rPr(); rf = rpr.find(qn('w:rFonts'))
            if rf is None: rf = etree.SubElement(rpr, qn('w:rFonts'))
            for k in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'): rf.set(qn(k), S.BODY_FONT)
            rf.attrib.pop(qn('w:asciiTheme'), None); rf.attrib.pop(qn('w:hAnsiTheme'), None)
            if name.startswith('Heading') or name == 'Title':
                s.font.color.rgb = None
        st['Normal'].font.size = Pt(12)
        code = st.add_style('Code', WD_STYLE_TYPE.PARAGRAPH); code.base_style = st['Normal']
        code.font.name = S.CODE_FONT; code.font.size = Pt(S.CODE_SIZE)
        code.paragraph_format.space_after = Pt(0)
        self.code_style_id = code.style_id
        self.doc.core_properties.title = title
        self.doc.core_properties.language = S.LANGUAGE
        dd = st.element.find(qn('w:docDefaults'))           # the language every run inherits
        rpr = dd.find(qn('w:rPrDefault') + '/' + qn('w:rPr')) if dd is not None else None
        if rpr is not None:
            lang = rpr.find(qn('w:lang'))
            if lang is None: lang = etree.SubElement(rpr, qn('w:lang'))
            lang.set(qn('w:val'), S.LANGUAGE)
        self.changes = []        # (where, kind, before, after): every number and symbol rewritten
        self.slide = None        # the python-pptx slide being written, for inherited bullets
        self.out_tables = set()  # Word tables made from program output: the number rule leaves them alone
        self.doc.add_heading(title, level=1)
        self.prefix = ''
        self.pending_symbol = None; self.pending_box = None; self.pending_number = None
        self.prev_slide = set(); self.this_slide = set()
        self.last_title = None; self.section_heading = None
        self.same_title = False     # this slide's title is the slide before's: a repeat on it is a build's
        self.prev_title_norm = None
        self.code_fonts = set()     # the fonts read as code, listed in the report
        self.last_skipped = None; self.skip_chain = []
        self.prev_tables = []; self.this_slide_tables = []; self.where = ''
        self.stats = {'paragraphs': 0, 'figures': 0, 'equations': 0, 'tables': 0, 'repeats skipped': 0}
        self.num_last = {}; self.num_seq = 0
        self.num_parent = {}        # a nested sequence -> the sequence it sits under (one Word list)
        self.pending_label = None   # (shape, box, info): a short label held for the text it introduces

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

    def para(self, style=None, key=None, force=False, redo=None):
        '''A new Word paragraph, or None for a paragraph identical to one on the slide before (a
        repeat in a build), unless narration or a symbol waits to lead into it. A pending symbol is
        joined to it as its meaning ("beta sub 0 means intercept"), and pending narration leads
        into it.'''
        if key is not None:
            # Not while narration or a symbol waits to lead into it: the lead-in would land on the
            # next line instead ("beta sub 1 is the x, ...", the repeated "Slope" lost).
            if key in self.prev_slide and self.same_title and not force and not self.prefix and self.pending_symbol is None:
                self.stats['repeats skipped'] += 1
                self.this_slide.add(key)
                self.last_skipped = redo; self.skip_chain.append((key, redo))
                return None
            self.this_slide.add(key)
        self.last_skipped = None; self.skip_chain = []
        p = self.doc.add_paragraph(style=style)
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
            if hasattr(self, 'prefixed'): self.prefixed.add(p._p)
        self.stats['paragraphs'] += 1
        return p

    def new_slide(self, where=''):
        self.prev_slide = self.this_slide; self.this_slide = set()
        self.prev_tables = self.this_slide_tables; self.this_slide_tables = []
        self.tables_filled = set()  # keys of the slide before's tables that a table here filled in
        self.filled_els = []        # those tables in the document, dropped if the slides share a heading
        self.pending_number = None  # a lone number box: it numbers the next paragraph
        self.where = where; self.last_skipped = None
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

notes = None

def para_key(ap):
    t = ''.join(x.text or '' for x in ap.iter(q('a', 't')))
    mt = ''.join(x.text or '' for x in ap.iter(q('m', 't')))
    return re.sub(r'\s+', ' ', (t + '|' + mt)).strip()

def bullet_level(ap, placeholder_body):
    ppr = ap.find(q('a', 'pPr'))
    lvl = int(ppr.get('lvl', '0')) if ppr is not None else 0
    if ppr is not None and ppr.find(q('a', 'buNone')) is not None: return None
    has_bu = ppr is not None and (ppr.find(q('a', 'buChar')) is not None or ppr.find(q('a', 'buAutoNum')) is not None)
    if placeholder_body or has_bu: return lvl
    return None

def _bu_kind(ppr):
    ''''none', 'char' (a bullet), 'auto' (a number), or None when this level doesn't say.'''
    if ppr is None: return None
    if ppr.find(q('a', 'buNone')) is not None: return 'none'
    if ppr.find(q('a', 'buAutoNum')) is not None: return 'auto'
    if ppr.find(q('a', 'buChar')) is not None or ppr.find(q('a', 'buBlip')) is not None: return 'char'
    return None

def para_indent(ap, sp):
    '''A slide paragraph's left margin (marL, in EMU), following PowerPoint's inheritance as
    bullet_info() does (a text box that isn't a placeholder ends at the master's otherStyle); None
    if nothing says.'''
    lvl = para_level(ap)
    ppr = ap.find(q('a', 'pPr'))
    if ppr is not None and ppr.get('marL') is not None: return int(ppr.get('marL'))
    tb = sp.find(q('p', 'txBody')) if sp is not None else None
    chain = [_lvl_ppr(tb.find(q('a', 'lstStyle')) if tb is not None else None, lvl)]
    slide = notes.slide if notes is not None else None
    if slide is None: return None
    layout = slide.slide_layout; master = layout.slide_master
    styles = master._element.find('.//' + q('p', 'txStyles'))
    ph = sp.find('.//' + q('p', 'ph')) if sp is not None else None
    if ph is None:
        chain.append(_lvl_ppr(styles.find(q('p', 'otherStyle')) if styles is not None else None, lvl))
    else:
        typ, idx = ph.get('type', 'body'), ph.get('idx')
        lay_ph = _ph_match(layout._element, typ, idx, True)
        if lay_ph is None: lay_ph = _ph_match(layout._element, typ, idx, False)
        for base in (lay_ph, _ph_match(master._element, 'body' if typ in ('obj', 'body') else typ, None, False)):
            btb = base.find(q('p', 'txBody')) if base is not None else None
            chain.append(_lvl_ppr(btb.find(q('a', 'lstStyle')) if btb is not None else None, lvl))
        chain.append(_lvl_ppr(styles.find(q('p', 'bodyStyle')) if styles is not None else None, lvl))
    for c in chain:
        if c is not None and c.get('marL') is not None: return int(c.get('marL'))
    return None

def _lvl_ppr(lst, lvl):
    return lst.find(q('a', 'lvl%dpPr' % (lvl + 1))) if lst is not None else None

def _ph_match(tree, typ, idx, by_idx):
    '''The layout's or master's placeholder that a slide placeholder inherits from.'''
    for sp in tree.iter(q('p', 'sp')):
        ph = sp.find('.//' + q('p', 'ph'))
        if ph is None: continue
        if by_idx and idx is not None and ph.get('idx') == idx: return sp
        if not by_idx and ph.get('type', 'body') == typ: return sp
    return None

def bullet_info(ap, sp):
    '''(kind, level) of a slide paragraph, following PowerPoint's inheritance: the paragraph, the
    text box's list style, the layout's placeholder, the master's placeholder, the master's text
    styles. kind is 'none', 'char' or 'auto'. A text box that isn't a placeholder has no bullets
    unless it says so.'''
    lvl = para_level(ap)
    k = _bu_kind(ap.find(q('a', 'pPr')))
    if k: return k, lvl
    tb = sp.find(q('p', 'txBody')) if sp is not None else None
    k = _bu_kind(_lvl_ppr(tb.find(q('a', 'lstStyle')) if tb is not None else None, lvl))
    if k: return k, lvl
    ph = sp.find('.//' + q('p', 'ph')) if sp is not None else None
    slide = notes.slide if notes is not None else None
    if ph is None or slide is None: return 'none', lvl
    typ, idx = ph.get('type', 'body'), ph.get('idx')
    if typ in ('title', 'ctrTitle', 'sldNum', 'dt', 'ftr', 'hdr'): return 'none', lvl
    master_typ = 'body' if typ in ('obj', 'body') else typ
    layout = slide.slide_layout; master = layout.slide_master
    lay_ph = _ph_match(layout._element, typ, idx, True)
    if lay_ph is None: lay_ph = _ph_match(layout._element, typ, idx, False)
    chain = [lay_ph,
             _ph_match(master._element, master_typ, None, False)]
    for base in chain:
        if base is None: continue
        btb = base.find(q('p', 'txBody'))
        k = _bu_kind(_lvl_ppr(btb.find(q('a', 'lstStyle')) if btb is not None else None, lvl))
        if k: return k, lvl
    styles = master._element.find('.//' + q('p', 'txStyles'))
    body = styles.find(q('p', 'bodyStyle')) if styles is not None else None
    k = _bu_kind(_lvl_ppr(body, lvl))
    return (k or 'none'), lvl

def autonum_of(ap):
    '''(type, startAt) for a paragraph PowerPoint numbers automatically, else None.'''
    ppr = ap.find(q('a', 'pPr'))
    if ppr is None or ppr.find(q('a', 'buNone')) is not None: return None
    an = ppr.find(q('a', 'buAutoNum'))
    if an is None: return None
    return an.get('type', 'arabicPeriod'), int(an.get('startAt', '1'))

def para_level(ap):
    ppr = ap.find(q('a', 'pPr'))
    return int(ppr.get('lvl', '0')) if ppr is not None else 0

def merge_split_math(items):
    '''math, operator-only text, math -> one equation (y_i - y-hat_i split around a text minus).'''
    out = []
    for it in items:
        if (it[0] == 'math' and len(out) >= 2 and out[-1][0] == 't' and out[-2][0] == 'math'
                and ''.join(c for c, _ in out[-1][1]).strip()
                and all(c in OPERATOR_TEXT for c, _ in out[-1][1])):
            ops = ''.join(c for c, _ in out[-1][1]).strip().replace('-', '−')
            out.pop(); base = out[-1][1]
            base.append(mrun(ops))
            for k in list(it[1]): base.append(k)
            stats_inc('split equations merged')
            continue
        out.append(it)
    return out

SUP_CHARS_RE = re.compile('⁻?[⁰¹²³⁴⁵⁶⁷⁸⁹]+')       # superscript digits typed as characters
SUP_DIGITS = str.maketrans('⁻⁰¹²³⁴⁵⁶⁷⁸⁹', '−0123456789')

def superscript_words(sup, before):
    '''A superscript number in prose, as words: R-squared, x squared, 10 to the power of 4.'''
    neg = sup.startswith(('−', '-')); n = sup.lstrip('−-')
    if not neg and n == '2':
        return '-squared' if re.search(r'(?:^|\W)R$', before) else ' squared'
    if not neg and n == '3': return ' cubed'
    return ' to the power of ' + ('negative ' if neg else '') + n

SUB_RUN_RE = re.compile(r'\s*\(?([\w,]{1,4})\)?\s*')    # a subscript run: i, j1, (i)
POWER_END_RE = re.compile(r'(?: squared| cubed| to the power of (?:negative )?\d+)$')
ACCENT_CHARS = ''.join(mathspeech.ACCENTS)               # combining hat, bar, tilde, dot, vector
ACCENTED_RE = re.compile(r'\w[' + re.escape(ACCENT_CHARS) + r']+')

def subscript_said(sub):
    '''A subscript as read after "sub": letters that are separate indices spaced out (j1 -> j 1,
    jm -> j m, ij -> i j); a number, or a word or abbreviation of three or more letters (max,
    obs), kept whole.'''
    if sub.isdigit() or not re.fullmatch(r'[A-Za-z0-9]{2,3}', sub) or re.search(r'[A-Za-z]{3}', sub):
        return sub
    return ' '.join(re.findall(r'[A-Za-z]|\d+', sub))

def subscripted_symbol(tail):
    '''The text before a subscript run, split for "sub": (the text before the symbol, the symbol
    as said, the symbol as typed, a power typed before the subscript). A Greek letter is said by
    name, a combining accent as its word (θ̂ -> theta hat), and a power written between the symbol
    and its subscript (σ² then i) is returned to go after the subscript: sigma sub i squared.'''
    power = ''
    m = POWER_END_RE.search(tail)
    if m and m.start() > 0 and not tail[m.start() - 1].isspace():
        power, tail = m.group(0), tail[:m.start()]
    m = re.search(r'([^\s(\[{]*?)(\S)([' + re.escape(ACCENT_CHARS) + r']*)$', tail)   # (exp(β, Residual
    if not m or not m.group(0): return tail, '', '', power
    letter, acc = m.group(2), m.group(3)
    said = m.group(1) + GREEK_LETTERS.get(letter, letter) + ''.join(' ' + mathspeech.ACCENTS[a] for a in acc)
    return tail[:m.start()], said, m.group(0), power

def emit_text_paragraph(ap, placeholder_body, tb=None, bold=False, force=False, into=None, num=None, bu=None):
    '''Write one slide paragraph; returns the Word paragraph (None if skipped as a repeat).
    into: continue an existing Word paragraph (a fragment joined to the line before it).
    num: (type, number, sequence key) for a numbered step. bu: (kind, level) from bullet_info.'''
    key = para_key(ap)
    if key.strip('|') == '': return None
    if bu is None:
        lvl = bullet_level(ap, placeholder_body); kind = 'char' if lvl is not None else 'none'
    else:
        kind, lvl = bu
    style = 'Code' if is_mono(ap, tb) else None
    if style is None:
        txt = ''.join(x.text or '' for x in ap.iter(q('a', 't')))
        m = S.CODE_LIKE_RE.search(txt)
        if m and not any(S.MONO_RE.search(f) or f in S.MONO for f in (run_face(r, ap, tb).lower() for r in ap.iter(q('a', 'r')))):
            review.append(f'{notes.where}: "{txt.strip()[:50]}" has what looks like code ({m.group(0).strip()}…) in no code font, so it is read as prose; if it is a line of code, give it a monospace font in the deck')
    if into is not None:
        p = into; notes.this_slide.add(key); lead_in = False
        if not p.text.endswith((' ', '\u00a0')): p.add_run(' ')
        stats_inc('fragments joined')
    else:
        lead_in = bool(notes.prefix) or notes.pending_symbol is not None
        prefix_was = notes.prefix
        p = notes.para(style, key, force=force,
                       redo=lambda: emit_text_paragraph(ap, placeholder_body, tb, bold, force=True, num=num, bu=bu))
        if p is None: return None
        if prefix_was and len(key.replace('|', '').strip()) <= 2:
            review.append(f'{notes.where}: narration "{prefix_was[:60]}" joined to a lone symbol "{key.replace("|", "").strip()}"; check what the arrow points to')
        if num is None and style is None and notes.pending_number is not None:
            num = ('arabicPeriod', notes.pending_number, (notes.where, 'lone numbers'))
            notes.pending_number = None; stats_inc('number boxes as list numbers')
        if num is not None and style is None:
            notes.number(p, num[0], num[1], num[2], lvl or 0)
        elif kind == 'char' and style is None and S.REAL_BULLETS:
            p.style = notes.doc.styles[BULLET_STYLES[min(lvl or 0, len(BULLET_STYLES) - 1)]]
            stats_inc('bulleted list items')
        elif lvl and style is None:
            p.paragraph_format.left_indent = Pt(18 * min(lvl, 3))
    only_math = all(c.tag in (q('a', 'pPr'), q('a', 'endParaRPr'), q('mc', 'AlternateContent'), q('a14', 'm'))
                    for c in ap) and any(True for _ in ap.iter(q('m', 'oMath')))
    items = []   # ('t', [(ch, rpr)]) | ('math', el)
    chars = []
    def flush():
        if chars: items.append(('t', list(chars))); chars.clear()
    for c in ap:
        c = unwrap(c) if c.tag == q('mc', 'AlternateContent') else c
        if c is None: continue
        if c.tag in (q('a', 'r'), q('a', 'fld')):
            rpr = c.find(q('a', 'rPr'))
            for ch in ''.join(x.text or '' for x in c.iter(q('a', 't'))):
                if ch == ' ': ch = ' '
                if style == 'Code': ch = CODE_QUOTES.get(ch, ch)
                chars.append((ch, rpr))
        elif c.tag == q('a', 'br'):
            # Keynote breaks lines for layout; in prose they become spaces. Code keeps its line
            # breaks.
            chars.append(('\n' if style == 'Code' or not S.SOFT_BREAKS_AS_SPACES else ' ', None))
        elif c.tag == q('a14', 'm'):
            flush()
            for om in c:
                if om.tag == q('m', 'oMathPara') and not only_math:
                    for inner in om.iter(q('m', 'oMath')): items.append(('math', clean_math(inner)))
                else:
                    items.append(('math', clean_math(om)))
            notes.stats['equations'] += 1
    flush()
    items = merge_split_math(items)
    # short inline equations become words (only inside a sentence; an equation on its own line stays)
    if not only_math and style != 'Code':
        for k, it in enumerate(items):
            if it[0] != 'math': continue
            om = it[1] if local(it[1]) == 'oMath' else next(it[1].iter(q('m', 'oMath')), None)
            if om is not None and is_short_math(om):
                items[k] = ('t', [(ch, None) for ch in math_words(om, notes.where)])
                stats_inc('inline equations to words')
    merged = []
    for it in items:
        if it[0] == 't' and merged and merged[-1][0] == 't': merged[-1] = ('t', merged[-1][1] + it[1])
        else: merged.append(it)
    items = merged
    flat = []
    for idx, it in enumerate(items):
        if it[0] == 't': flat += [(ch, (idx, r)) for ch, r in it[1]]
        else: flat.append(('⁣', (idx, None)))          # placeholder for math: counts as content
    # Code is verbatim: its colons and quote marks (R's "data:", quoted strings) must survive.
    cleaned = flat if style == 'Code' else clean_chars(flat)
    if style != 'Code':
        out = []                                             # collapse double spaces left by removals
        for c, s in cleaned:
            if c == ' ' and out and out[-1][0] == ' ': continue
            out.append((c, s))
        cleaned = out
    if lead_in and cleaned:
        first = ''.join(ch for ch, _ in cleaned)
        lf = lower_first(first)
        if lf != first:
            cleaned[0] = (lf[0], cleaned[0][1])
    run_text, run_rpr = '', 'unset'
    def add_run(text, rpr):
        if not text: return
        lines = text.split('\n')
        for k, line in enumerate(lines):
            if k: p.add_run().add_break()
            if not line: continue
            base = int(rpr.get('baseline', '0')) if rpr is not None else 0
            if style != 'Code':
                if S.TIMES_AS_WORD and '×' in line:
                    new_line = re.sub(r'\s*×\s*', ' times ', line)
                    notes.changes.append((notes.where, 'times sign', line.strip(), new_line.strip()))
                    line = new_line; stats_inc('times signs as words')
                if S.SUPERSCRIPTS_AS_WORDS and SUP_CHARS_RE.search(line):
                    def sup(m):             # ² typed as a character: its word, as for a superscript run
                        words = superscript_words(m.group(0).translate(SUP_DIGITS), p.text + line[:m.start()])
                        sym = (re.findall(r'\S+$', line[:m.start()]) or [''])[0]
                        notes.changes.append((notes.where, 'superscript', sym + m.group(0), sym + words))
                        stats_inc('superscripts as words')
                        return words
                    line = SUP_CHARS_RE.sub(sup, line)
                if base > 0 and S.SUPERSCRIPTS_AS_WORDS and re.fullmatch(r'\s*[−-]?\d+\s*', line):
                    before = p.text
                    words = superscript_words(line.strip(), before)
                    sym = (re.findall(r'\S+$', before) or [''])[0]
                    notes.changes.append((notes.where, 'superscript', f'{sym}^{line.strip()}', f'{sym}{words}'))
                    r = p.add_run(words); stats_inc('superscripts as words')
                    if bold: r.bold = True
                    continue
                if base < 0 and S.SUBSCRIPTS_AS_WORDS and SUB_RUN_RE.fullmatch(line):
                    # theta-hat sub i, sigma sub i squared, lambda sub j 1: see subscripted_symbol
                    # and subscript_said
                    runs = p.runs
                    tail = runs[-1].text if runs else ''
                    head, said, typed, power = subscripted_symbol(tail)
                    if runs and head + said != tail: runs[-1].text = head + said
                    sub = subscript_said(SUB_RUN_RE.fullmatch(line).group(1))
                    notes.changes.append((notes.where, 'subscript', f'{typed}{power}_{line.strip()}', f'{said} sub {sub}{power}'.strip()))
                    r = p.add_run(' sub ' + sub + power); stats_inc('subscripts as words')
                    if bold: r.bold = True
                    continue
            r = p.add_run(line)
            if bold: r.bold = True
            if base > 0:
                r.font.superscript = True
                review.append(f'{notes.where}: superscript "{line}" in "{key.split("|")[0][:60]}" (a screen reader may not say it; consider words)')
            elif base < 0:
                r.font.subscript = True
    for ch, (idx, rpr) in cleaned:
        if ch == '⁣':
            add_run(run_text, run_rpr if run_rpr != 'unset' else None); run_text, run_rpr = '', 'unset'
            p._p.append(items[idx][1])
            continue
        if run_rpr == 'unset' or rpr is run_rpr:
            run_text += ch; run_rpr = rpr
        else:
            add_run(run_text, run_rpr); run_text, run_rpr = ch, rpr
    add_run(run_text, run_rpr if run_rpr != 'unset' else None)
    if style != 'Code':
        for m in ACCENTED_RE.finditer(p.text):     # θ̂ with no subscript stays as typed: flag it
            review.append(f'{notes.where}: "{m.group(0)}" in "{p.text.strip()[:60]}" has a combining accent a screen reader may not say; consider words ({subscripted_symbol(m.group(0))[1]})')
    return p

LEADS_ON = {'if', 'where', 'when', 'for', 'with', 'and', 'or', 'of', 'to', 'by', 'that', 'the', 'been'}
GREEK_NAMES = {n for n in mathspeech.GREEK.values() if ' ' not in n}   # alpha, beta, ... (not capital delta)

ELLIPSIS_END_RE = re.compile(r'(?:…|\.\.\.)\s*$')
ELLIPSIS_START_RE = re.compile(r'^\s*(?:…|\.\.\.)')

def ellipsis_continues(a, b):
    '''A sentence carried over two lines (often two bullets of a build) by an ellipsis at the end
    of one and the start of the next: "... predict values of y…" / "…That are relatively close".'''
    ta = ''.join(x.text or '' for x in a.iter(q('a', 't')))
    tb_ = ''.join(x.text or '' for x in b.iter(q('a', 't')))
    return bool(ELLIPSIS_END_RE.search(ta) and ELLIPSIS_START_RE.match(tb_))

def join_ellipsis(p, n_runs):
    '''After an ellipsis join, the two ellipses go and the carried-over word is lowercased
    ("… values of y that are relatively close").'''
    runs = p.runs
    for r_ in reversed(runs[:n_runs]):
        if r_.text.strip():
            r_.text = ELLIPSIS_END_RE.sub('', r_.text); break
    for r_ in runs[n_runs:]:
        if r_.text.strip():
            t = ELLIPSIS_START_RE.sub('', r_.text).lstrip()
            t = re.sub(r'^([A-Z])(?=[a-z])', lambda m: m.group(1).lower(), t)
            r_.text = t; break
    stats_inc('sentences joined across an ellipsis')

def lead_into_relation(a, b):
    '''A line ending on "where", "if", ... and a next line that is a short relation starting with a
    capitalized word ("A flat line, ie, where" / "Slope = 0"): one sentence.'''
    ta = ''.join(x.text or '' for x in a.iter(q('a', 't'))).rstrip()
    tb_ = ''.join(x.text or '' for x in b.iter(q('a', 't'))).strip()
    last = re.findall(r'[A-Za-z]+', ta)
    return bool(last) and last[-1].lower() in LEADS_ON and bool(re.match(r'[A-Z][a-z]+\s*[=<>≤≥≠]', tb_))

def lowercase_after(p, n_runs):
    for r_ in p.runs[n_runs:]:
        if r_.text.strip():
            r_.text = re.sub(r'^(\s*)([A-Z])(?=[a-z])', lambda m: m.group(1) + m.group(2).lower(), r_.text); break

def continues(a, b, tb, placeholder_body, bu_a=None, bu_b=None):
    '''Is paragraph b the rest of a sentence Keynote broke over two lines (same box)?
    Joined when a does not end a sentence and b starts with '(' or a lowercase word that is not a
    symbol being defined ("sigma is", "x = 0", "n, the number", "exp() undoes"); or when a ends on
    "if", "where", ... and b starts with a short equation ("Residuals if" / "beta sub 1 = .1").
    Derived from an instructor's hand edits of generated Word versions.'''
    if is_mono(a, tb) or is_mono(b, tb): return False
    if ellipsis_continues(a, b) and (bu_a is None or bu_a == bu_b): return True   # "... values of y…" / "…that are"
    if lead_into_relation(a, b) and (bu_a is None or bu_a == bu_b) and autonum_of(b) is None: return True
    if autonum_of(b) is not None: return False                 # a numbered step starts its own line
    if bu_a is not None and bu_b is not None:
        if bu_b[0] != 'none' or bu_a != bu_b: return False     # a bulleted item starts its own line
    elif bullet_level(a, placeholder_body) != bullet_level(b, placeholder_body): return False
    ta = ''.join(x.text or '' for x in a.iter(q('a', 't'))).replace('\u2028', ' ').rstrip()
    if not ta or ta[-1] in '.?!:;…': return False
    last = re.findall(r'[A-Za-z]+', ta)
    for c in b:
        c = unwrap(c) if c.tag == q('mc', 'AlternateContent') else c
        if c is None or c.tag in (q('a', 'pPr'), q('a', 'endParaRPr')): continue
        if c.tag == q('a14', 'm'):
            om = next(c.iter(q('m', 'oMath')), None)
            return bool(last) and last[-1].lower() in LEADS_ON and om is not None and is_short_math(om)
        t = ''.join(x.text or '' for x in c.iter(q('a', 't'))).lstrip()
        if not t: continue
        if t[0] == '(': return True
        if re.match(r'[~≈]?\s*\d', t) and last and last[-1].lower() in LEADS_ON | {'from', 'than', 'between'}:
            return True                                     # "rated from" / "1 (very inaccurate) to"; "length of" / "~ 186 mm"
        if RELATION_START_RE.match(t): return True         # "Population statistic" / "= 42"
        m = re.match(r'([A-Za-z]+)(.{0,3})', t)
        if not m or not t[0].islower(): return False
        word, after = m.group(1), m.group(2)
        if len(word) == 1 or word in GREEK_NAMES: return False
        if after.startswith(('(', ' is', ' =', '=', ',', '_', ' <')): return False
        return True
    return False

def emit_textbody(sp, placeholder_body=False):
    '''Write a text box's paragraphs. Bullets become real Word bulleted lists, nested as indented on
    the slide, by left margin (REAL_BULLETS; off: indented paragraphs); numbered steps a Word numbered list, numbered
    as on the slide, with steps under a numbered step as the next level of the same list. A
    sentence Keynote split over two paragraphs is joined back unless the second is a bulleted
    item (JOIN_FRAGMENTS, continues()); line breaks in prose become spaces (SOFT_BREAKS_AS_SPACES);
    a line starting with a relation sign ("= 42") joins the line before. Code (a monospace font,
    MONO) keeps its lines, and a code box is skipped as a repeat only when the whole box repeats.
    A repeated line that a new line continues is kept, so the new half doesn't stand alone.'''
    tb = sp.find(q('p', 'txBody'))
    if tb is None: return False
    any_text = False; last_ap = last_p = last_bu = None; first_p = None
    counters = {}        # level -> [type, next number, sequence key]: PowerPoint's own numbering
    paras = [ap for ap in tb.findall(q('a', 'p')) if para_key(ap).strip('|')]
    force_all = False
    depth = {lvl: k for k, lvl in enumerate(sorted({para_level(ap) for ap in paras}))}
    # Bullets nest by how far the slide indents them (each one's left margin, inherited as
    # PowerPoint does), ranked among the box's bulleted lines; by level where a margin can't be
    # found. Keynote writes levels 0, 2, 4, and can give a level-0 bullet a sub-bullet's margin,
    # which looks the same as level 1 on the slide. A plain lead-in line at level 0 doesn't push
    # the bullets under it down a level.
    binfo = {id(ap): bullet_info(ap, sp) for ap in paras}
    bul = [ap for ap in paras if binfo[id(ap)][0] != 'none']
    inds = {id(ap): para_indent(ap, sp) for ap in bul}
    if bul and all(v is not None for v in inds.values()):
        # Margins within 0.3 inch of each other are one level (Keynote's hand-set margins drift).
        steps = []
        for v in sorted(set(inds.values())):
            if steps and v - steps[-1][-1] <= 274320: steps[-1].append(v)
            else: steps.append([v])
        rank_of = {v: k for k, g in enumerate(steps) for v in g}
        brank = {i: rank_of[v] for i, v in inds.items()}
    else:
        bd = {lvl: k for k, lvl in enumerate(sorted({binfo[id(ap)][1] for ap in bul}))}
        brank = {id(ap): bd[binfo[id(ap)][1]] for ap in bul}
    def bu_of(ap):
        k, lvl = binfo[id(ap)]
        return (k, depth.get(lvl, 0) if k == 'none' else brank[id(ap)])
    if paras and any(is_mono(ap, tb) for ap in paras):
        # Code repeats as a block, never line by line: a block shown again with one change keeps
        # every line, or its output loses its labels.
        bkey = 'CODE|' + '\n'.join(para_key(ap) for ap in paras)
        if bkey in notes.prev_slide and notes.same_title:
            notes.this_slide.add(bkey); notes.stats['repeats skipped'] += len(paras)
            for ap in paras: notes.this_slide.add(para_key(ap))
            return True
        notes.this_slide.add(bkey); force_all = True
    # A repeated line that a new line continues ("Residuals if" / "beta sub 1 = .6") is kept, or
    # the new half would stand alone. Worked from the end, so a sentence over three lines holds.
    bus = [bu_of(ap) for ap in paras]
    keep = set()
    for i in range(len(paras) - 2, -1, -1):
        nxt = paras[i + 1]
        if (S.JOIN_FRAGMENTS and notes.same_title and para_key(paras[i]) in notes.prev_slide
                and (para_key(nxt) not in notes.prev_slide or id(nxt) in keep)
                and continues(paras[i], nxt, tb, placeholder_body, bus[i], bus[i + 1])):
            keep.add(id(paras[i]))
    for ap in tb.findall(q('a', 'p')):
        if not para_key(ap).strip('|'): continue
        lvl, an, num = para_level(ap), autonum_of(ap), None
        for L in list(counters):            # a shallower paragraph, or an unnumbered one at the
            if L > lvl or (L == lvl and an is None): del counters[L]   # same level, ends a sequence
        if an is not None:
            c = counters.get(lvl)
            if c is None or c[0] != an[0]:
                notes.num_seq += 1
                c = counters[lvl] = [an[0], an[1], (notes.where, notes.num_seq)]
                up = [L for L in counters if L < lvl]
                if up:          # numbered steps under a numbered step: one list with levels
                    notes.num_parent[c[2]] = counters[max(up)][2]
            num = (c[0], c[1], c[2]); c[1] += 1
        bu = bu_of(ap)
        if S.JOIN_FRAGMENTS and last_p is not None and continues(last_ap, ap, tb, placeholder_body, last_bu, bu):
            n_runs = len(last_p.runs)
            emit_text_paragraph(ap, placeholder_body, tb, into=last_p, bu=bu)
            if ellipsis_continues(last_ap, ap): join_ellipsis(last_p, n_runs)
            elif lead_into_relation(last_ap, ap): lowercase_after(last_p, n_runs)
            if os.environ.get('PPTX2NOTES_DEBUG'): print('  joined:', last_p.text[-90:])
        else:
            last_p = emit_text_paragraph(ap, placeholder_body, tb, num=num, force=force_all or id(ap) in keep, bu=bu)
            if first_p is None and last_p is not None: first_p = last_p
        last_ap = ap; last_bu = bu; any_text = True
    if first_p is not None:
        b = abs_box(sp)
        if b is not None:
            notes.slide_shapes.append((b, first_p._p)); notes.slide_items.append((b, first_p._p))
    return any_text

def text_boxes(container, title_el):
    '''The boxes of a slide's text shapes, looking inside groups that aren't figures.'''
    for child in container:
        el = unwrap(child)
        if el is None or el is title_el or is_decorative(el): continue
        tag = local(el)
        if tag == 'grpSp':
            if not descr(el): yield from text_boxes(el, title_el)
        elif tag == 'sp' and ''.join(x.text or '' for x in el.iter(q('a', 't'))).strip():
            info = ph_info(el)
            if info and info[0] in SKIP_PH: continue
            tb = el.find(q('p', 'txBody'))
            aps = [ap for ap in el.iter(q('a', 'p')) if ''.join(x.text or '' for x in ap.iter(q('a', 't'))).strip()]
            if aps and all(is_mono(ap, tb) for ap in aps): continue      # code beside its output isn't a table
            if LONE_NUMBER_RE.match(''.join(x.text or '' for x in el.iter(q('a', 't'))).strip()): continue   # a list number
            b = abs_box(el)
            if b is not None: yield b

def looks_like_grid(slide, title_el):
    '''Text laid out in rows and columns, which may read better as a table: three or more rows of
    two or more boxes side by side, with a column whose left edge lines up in at least three rows.'''
    tol = 30 * EMU_PT
    rows = []                                   # [top, [left, ...]]
    for x, y, w, h in sorted(text_boxes(slide.shapes._spTree, title_el), key=lambda b: b[1]):
        r = next((r for r in rows if abs(r[0] - y) <= tol), None)
        if r is None: rows.append([y, [x]])
        else: r[1].append(x)
    wide = [sorted(r[1]) for r in rows if len(r[1]) >= 2]
    if len(wide) < 3: return False
    lefts = [x for r in wide for x in r]
    return any(sum(any(abs(x - c) <= tol for x in r) for r in wide) >= 3 for c in lefts)

def text_shapes(container, title_el):
    '''(shape, box) for a slide's text shapes, looking inside groups that aren't figures.'''
    for child in container:
        el = unwrap(child)
        if el is None or el is title_el or is_decorative(el): continue
        tag = local(el)
        if tag == 'grpSp':
            if not descr(el): yield from text_shapes(el, title_el)
        elif tag == 'sp' and ''.join(x.text or '' for x in el.iter(q('a', 't'))).strip():
            info = ph_info(el)
            if info and info[0] in SKIP_PH: continue
            b = abs_box(el)
            if b is not None: yield el, b

def grid_table(slide, title_el):
    '''A schedule laid out in text boxes (week by week: what happens, what's due) as table rows:
    a column of three or more short row labels with the same left edge and width, starting with the
    same word or a number or month (Week 12, Week 13), each with text beside it and none to its
    left, and at least one row with two or more boxes beside its label (fewer, and it's a label
    and its text, joined by JOIN_LABELS). Each other text box goes into the row whose band
    holds its middle, in the column whose left edge it shares with another row's box (or the
    nearest column to its left). Returns (rows of cells, each a list of paragraphs, and the shapes
    used), or None. Not when any of the boxes holds an equation or code.'''
    E, tol = EMU_PT, 15 * EMU_PT
    shapes = list(text_shapes(slide.shapes._spTree, title_el))
    def words(el): return ' '.join(''.join(x.text or '' for x in el.iter(q('a', 't'))).split())
    cands = {}
    for el, b in shapes:
        if len(words(el).split()) <= 4:
            key = next((k for k in cands if abs(k[0] - b[0]) <= tol and abs(k[1] - b[2]) <= tol), (b[0], b[2]))
            cands.setdefault(key, []).append((el, b))
    for key, heads in sorted(cands.items(), key=lambda kv: kv[0][0]):
        heads.sort(key=lambda t: t[1][1])
        if len(heads) < 3 or len({h[1][1] // (10 * E) for h in heads}) < len(heads): continue
        # Row labels of a schedule: Week 12, Week 13, ...; Day 1, Day 2; dates. Not a diagram's labels.
        firsts = [words(h[0]).split()[0].lower() for h in heads]
        if len(set(firsts)) > 1 and not all(re.match(r'\W*\d|(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)', f) for f in firsts): continue
        tops = [h[1][1] for h in heads]
        step = (tops[-1] - tops[0]) / (len(tops) - 1)
        bands = [(tops[i] - 0.25 * step, (tops[i + 1] if i + 1 < len(tops) else tops[i] + step) - 0.25 * step) for i in range(len(tops))]
        head_ids = {id(h[0]) for h in heads}
        right = key[0] + key[1] - 2 * tol
        rows = [[] for _ in heads]
        for el, b in shapes:
            if id(el) in head_ids: continue
            mid = b[1] + b[3] / 2
            k = next((i for i, (lo, hi) in enumerate(bands) if lo <= mid < hi), None)
            if k is None: continue
            if b[0] < right: rows[k] = None if b[0] + b[2] <= key[0] + tol else rows[k]   # text left of a row label: not a schedule
            elif rows[k] is not None: rows[k].append((el, b))
        if not all(rows) or max(len(r) for r in rows) < 2: continue
        lefts = []
        for r in rows:
            for el, b in r:
                c = next((c for c in lefts if abs(c[0] - b[0]) <= 120 * E), None)
                if c is None: lefts.append([b[0], 1])
                else: c[1] += 1
        cols = sorted(c[0] for c in lefts if c[1] >= 2) or [min(c[0] for c in lefts)]
        def col_of(x):
            near = [i for i, c in enumerate(cols) if abs(c - x) <= 120 * E]
            if near: return near[0]
            left = [i for i, c in enumerate(cols) if c <= x]
            return left[-1] if left else 0
        used = [h[0] for h in heads] + [el for r in rows for el, _ in r]
        if any(el.find('.//' + q('m', 'oMath')) is not None for el in used): return None
        if any(is_mono(ap, el.find(q('p', 'txBody'))) for el in used for ap in el.iter(q('a', 'p'))): return None
        def paras(el):
            out = []
            for ap in el.iter(q('a', 'p')):
                t = ''.join(x.text or '' for x in ap.iter(q('a', 't'))).replace('\x0b', ' ').replace('\u2028', ' ')
                if t.strip(): out.append(clean_text(' '.join(t.split())))
            return out
        table = []
        for (hel, _), r in zip(heads, rows):
            cells = [paras(hel)] + [[] for _ in cols]
            for el, b in sorted(r, key=lambda t: (t[1][1], t[1][0])):
                cells[1 + col_of(b[0])].extend(paras(el))
            table.append(cells)
        return table, used
    return None

def emit_grid_table(where):
    '''Write the slide's schedule (grid_table) as a Word table, where its first box is read.'''
    flush_label(); flush_symbol(); flush_number()
    rows = notes.grid[0]; notes.grid_done = True
    t = notes.doc.add_table(rows=len(rows), cols=max(len(r) for r in rows)); t.style = 'Table Grid'
    for i, r in enumerate(rows):
        for j, ps in enumerate(r):
            cell = t.cell(i, j)
            for k, text in enumerate(ps):
                par = cell.paragraphs[0] if k == 0 else cell.add_paragraph()
                par.add_run(text)
            if ps: notes.this_slide.add('GRID|' + '|'.join(ps))
    notes.doc.add_paragraph()
    notes.stats['tables'] += 1; stats_inc('text grids made tables')
    review.append(f'{where}: text laid out in rows and columns made a table, without a header row (the slide doesn\'t name its columns); add one if the columns need names')

def flush_number():
    '''A lone number box with nothing after it to number: written as it is, and flagged.'''
    if notes.pending_number is None: return
    review.append(f'{notes.where}: a box holding only the number {notes.pending_number} had no text after it to number')
    notes.doc.add_paragraph(str(notes.pending_number)); notes.pending_number = None

def replay_skipped():
    '''Bring back the repeat just skipped, for narration that continues from it ("is similar to
    ..." after an equation), and the lead-in line skipped just before it, one ending in a colon or
    an ellipsis ("Summing the difference ...…" over that equation), so it isn't heard unintroduced.'''
    chain = notes.skip_chain; notes.skip_chain = []
    redo = notes.last_skipped; notes.last_skipped = None
    if len(chain) >= 2:
        k, lead = chain[-2]
        text, math = (k.split('|', 1) + [''])[:2]
        if lead is not None and not math.strip() and text.rstrip().endswith((':', '…', '...')):
            lead(); stats_inc('lead-ins kept with a repeat')
    redo()

def flush_symbol():
    if notes.pending_symbol is not None:
        p = notes.doc.add_paragraph()
        for m in notes.pending_symbol: p._p.append(m)
        notes.pending_symbol = None; notes.pending_box = None

def emit_figure(text, where, force=False, kind='figure'):
    '''A figure (picture, described group, chart, SmartArt) as its alt text, in place, after
    FIGURE_PREFIX ("Figure. "); one with no description is written "[No description]" and flagged
    (kind names it in the flag: "chart with no description"). A description that is a file name
    or a placeholder ("image.png", "Picture 3": alt_audit.py's rules) is written and flagged.'''
    flush_symbol()
    if not text:
        review.append(f'{where}: {kind} with no description')
        p = notes.para(None, None); p.add_run(S.FIGURE_PREFIX + '[No description]'); return
    if notes.prefix:
        # Narration waiting for a figure is a sentence of its own before it: "Figure." can't
        # come mid-sentence ("A box highlighting the file ... Figure. A line of code ...").
        pre = notes.prefix.rstrip(); notes.prefix = ''; notes.prefix_box = None
        notes.doc.add_paragraph(pre if re.search(r'[.!?:…]$', pre) else pre + '.')
        notes.stats['paragraphs'] += 1; stats_inc('narration before a figure')
    p = notes.para(None, 'FIG|' + text, force=force, redo=lambda: emit_figure(text, where, force=True))
    if p is None: return
    p.add_run(S.FIGURE_PREFIX + clean_text(text))
    notes.stats['figures'] += 1
    verdict = classify_alt(text, '')
    if verdict in ('FILENAME', 'GENERIC'):
        review.append(f'{where}: {kind} description is a {"file name" if verdict == "FILENAME" else "placeholder"}, '
                      f'not a description: "{text[:60]}"')
    marks = sorted(set(re.findall(r'[=%()]', text)))
    if marks:
        review.append(f'{where}: figure description uses {" ".join(marks)}, which a screen reader reads aloud: "{text[:70]}…"')

# ------------------------------------------------------------------ equation groups
def leaves(g):
    for child in g:
        el = unwrap(child)
        if el is None: continue
        tag = local(el)
        if tag in ('nvGrpSpPr', 'grpSpPr', 'extLst'): continue
        if tag == 'grpSp': yield from leaves(el)
        else: yield el

def leaf_text(el):
    return ''.join(x.text or '' for x in el.iter(q('a', 't'))).replace(' ', ' ')

def is_equation_group(g):
    '''A group made only of equation pieces (argmin over a sum, with a "For ..." piece), written as
    ONE live equation rather than its figure description (emit_equation_group; flagged).'''
    every = list(leaves(g))
    # a drawn part (curve, line, shading), even one marked decorative, makes it a figure
    if any(not leaf_text(l).strip() and not any(True for _ in l.iter(q('m', 'oMath'))) for l in every):
        return False
    ls = [l for l in every if not is_decorative(l)]
    if not ls or not any(True for l in ls for _ in l.iter(q('m', 'oMath'))): return False
    for l in ls:
        if local(l) in ('pic', 'graphicFrame'): return False
        txt = leaf_text(l); has_math = any(True for _ in l.iter(q('m', 'oMath')))
        if not txt.strip() and not has_math: return False      # a drawn shape: a figure, not an equation
        if txt.strip() and not GROUP_TOKEN_RE.match(txt): return False   # words (DV, intercept): a labeled figure
    return True

def leaf_content(l, drop_parens=False, drop_word=None):
    '''m: elements for one piece, in its own order: text tokens as math runs, equations unwrapped.'''
    out = []
    for ap in l.iter(q('a', 'p')):
        for c in ap:
            c = unwrap(c) if c.tag == q('mc', 'AlternateContent') else c
            if c is None: continue
            if c.tag in (q('a', 'r'), q('a', 'fld')):
                t = ''.join(x.text or '' for x in c.iter(q('a', 't'))).replace(' ', ' ')
                if drop_word: t = re.sub(drop_word, '', t, flags=re.I)
                if drop_parens: t = t.replace('(', '').replace(')', '')
                t = t.strip().replace('-', '−')
                if t: out.append(mrun(t))
            elif c.tag == q('a14', 'm'):
                for om in c.iter(q('m', 'oMath')):
                    for k in clean_math(om): out.append(k)
    return out

def build_group_math(g):
    ls = [l for l in leaves(g) if not is_decorative(l)]
    box = {id(l): (abs_box(l) or [0, 0, 0, 0]) for l in ls}
    order = lambda l: (box[id(l)][0], box[id(l)][1])
    ops = [l for l in ls if re.match(r'\s*(argmin|argmax|min|max)', leaf_text(l), re.I)]
    fors = [l for l in ls if re.match(r'\s*for\b', leaf_text(l), re.I)]
    om = M('oMath')
    if len(ops) == 1 and len(fors) == 1:
        name = re.match(r'\s*(argmin|argmax|min|max)', leaf_text(ops[0]), re.I).group(1).lower()
        rest = sorted([l for l in ls if l is not ops[0] and l is not fors[0]], key=order)
        paren = '(' in leaf_text(ops[0]) and any(')' in leaf_text(l) for l in rest)
        inner = [k for l in rest for k in leaf_content(l, drop_parens=paren)]
        f = M('func'); fn = etree.SubElement(f, q('m', 'fName')); ll = etree.SubElement(fn, q('m', 'limLow'))
        e = etree.SubElement(ll, q('m', 'e')); e.append(mrun(name, plain=True))
        lim = etree.SubElement(ll, q('m', 'lim'))
        for k in leaf_content(fors[0], drop_word=r'^\s*for\s*'): lim.append(k)
        fe = etree.SubElement(f, q('m', 'e'))
        if paren:
            d = etree.SubElement(fe, q('m', 'd')); de = etree.SubElement(d, q('m', 'e'))
            for k in inner: de.append(k)
        else:
            for k in inner: fe.append(k)
        om.append(f)
    else:
        for l in sorted(ls, key=order):
            for k in leaf_content(l): om.append(k)
    return om

def emit_equation_group(g, where, d):
    '''Write a group of equation pieces (is_equation_group) as one live equation, flagged.'''
    flush_symbol()
    om = build_group_math(g)
    p = notes.para(None, 'EQG|' + math_text(om))
    if p is None: return
    mp = M('oMathPara'); mp.append(om); p._p.append(mp)
    notes.stats['equations'] += 1; stats_inc('equation groups as live equations')
    review.append(f'{where}: equation group written as one live equation from its pieces; check it against its reading: "{d[:90]}"')

# ------------------------------------------------------------------ equation-shaped figures
WORDS_RE = re.compile(r'([A-Za-z]{2,}(?:\s+[A-Za-z]{2,})*)')

def mtext(text):
    '''Upright words inside an equation, spaces kept (Word's normal-text math run).'''
    r = M('r'); rp = etree.SubElement(r, q('m', 'rPr')); etree.SubElement(rp, q('m', 'nor'))
    t = etree.SubElement(r, q('m', 't')); t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return r

def text_math(t):
    '''Slide text inside an equation: words (two letters or more) as upright text, the rest as
    math with layout spaces dropped.'''
    out = []
    for k, seg in enumerate(WORDS_RE.split(t)):
        if k % 2: out.append(mtext(' '.join(seg.split())))
        else:
            seg = ''.join(seg.split()).replace('-', '−')
            if seg: out.append(mrun(seg))
    return out

def piece_runs(l):
    '''('t', text) / ('m', oMath) for one piece, in order.'''
    out = []
    for ap in l.iter(q('a', 'p')):
        for c in ap:
            c = unwrap(c) if c.tag == q('mc', 'AlternateContent') else c
            if c is None: continue
            if c.tag in (q('a', 'r'), q('a', 'fld')):
                t = ''.join(x.text or '' for x in c.iter(q('a', 't'))).replace('\u00a0', ' ')
                if out and out[-1][0] == 't': out[-1] = ('t', out[-1][1] + t)   # ".", "0", "3" -> ".03"
                else: out.append(('t', t))
            elif c.tag == q('a14', 'm'):
                for om in c.iter(q('m', 'oMath')): out.append(('m', om))
    return out

def runs_math(runs):
    out = []
    for kind, v in runs:
        if kind == 't': out += text_math(v)
        else: out += list(clean_math(v))
    return out

def has_omath(l): return any(True for _ in l.iter(q('m', 'oMath')))

def is_fraction_bar(l):
    if local(l) not in ('sp', 'cxnSp') or leaf_text(l).strip() or has_omath(l): return False
    g = l.find('.//' + q('a', 'prstGeom')); b = abs_box(l)
    return (g is not None and g.get('prst') in ('line', 'straightConnector1') and b is not None
            and b[2] > 0 and b[3] <= 2 * EMU_PT)

def hand_fraction(g):
    '''A fraction built by hand (Z = mu bar minus mu, a drawn line, and a term below it):
    one horizontal line, every other piece an equation or a
    short term, left of it, right of it, above it or below it. Returns the pieces or None.'''
    ls = list(leaves(g))
    bars = [l for l in ls if is_fraction_bar(l)]
    if len(bars) != 1: return None
    bar = bars[0]; bx, by, bw, bh = abs_box(bar); tol = 6 * EMU_PT
    left, num, den, right = [], [], [], []
    for l in ls:
        if l is bar: continue
        txt = leaf_text(l).strip()
        if local(l) in ('pic', 'graphicFrame') or is_decorative(l): return None
        if not txt and not has_omath(l): return None           # another drawn part: a figure
        if len(txt.split()) > 4: return None                   # a sentence, not a term
        b = abs_box(l)
        if b is None: return None
        x, y, w, h = b
        if x + w <= bx + tol: left.append(l)
        elif x >= bx + bw - tol: right.append(l)
        elif y + h <= by + tol: num.append(l)
        elif y >= by - tol: den.append(l)
        else: return None
    if not num or not den or not any(has_omath(l) for l in left + num + den + right): return None
    return left, num, den, right

def build_fraction(parts):
    left, num, den, right = parts
    byx = lambda ls: sorted(ls, key=lambda l: (abs_box(l)[0], abs_box(l)[1]))
    om = M('oMath')
    for l in byx(left): om.extend(runs_math(piece_runs(l)))
    f = M('f'); fn = etree.SubElement(f, q('m', 'num')); fd = etree.SubElement(f, q('m', 'den'))
    for l in byx(num): fn.extend(runs_math(piece_runs(l)))
    for l in byx(den): fd.extend(runs_math(piece_runs(l)))
    om.append(f)
    for l in byx(right): om.extend(runs_math(piece_runs(l)))
    return [om]

def icon_name(l):
    cnv = l.find('.//' + q('p', 'cNvPr'))
    d = descr(l) if not is_decorative(l) else ''
    name = d if d and len(d.split()) <= 2 else (cnv.get('name') or '').strip() if cnv is not None else ''
    if not name or GENERIC_NAME_RE.match(name) or not re.match(r'^[A-Za-z][A-Za-z ]{1,30}$', name): return None
    return name.lower() if name[0].isupper() and name[1:].islower() else name

def equation_rows(g):
    '''Rows of equations, each with a gap holding a named icon (P( [icon] in s) = 15% = .15,
    where the icon is a picture named for what it shows). Every text piece must be an equation (a relation sign, no words); every other
    piece a picture whose name is a word. Returns one oMath per row, top to bottom, or None.'''
    rows, icons = [], []
    for l in leaves(g):
        txt = leaf_text(l)
        if txt.strip() or has_omath(l):
            if is_decorative(l): return None
            if re.search(r'[A-Za-z]{3,}', txt) or not RELATION_RE.search(txt + math_text(l)): return None
            rows.append(l)
        elif local(l) in ('sp', 'pic') and l.find('.//' + q('a', 'blipFill')) is not None:
            icons.append(l)
        else:
            return None
    if len(rows) < 2: return None
    top = {id(r): abs_box(r) for r in rows}
    if any(b is None for b in top.values()): return None
    owner = {}
    for ic in icons:
        b = abs_box(ic); name = icon_name(ic)
        if b is None or name is None: return None
        cy = b[1] + b[3] / 2
        above = [r for r in rows if top[id(r)][1] <= cy]
        if not above: return None
        r = max(above, key=lambda r: top[id(r)][1])
        if id(r) in owner: return None
        owner[id(r)] = name
    out = []
    for r in sorted(rows, key=lambda r: (top[id(r)][1], top[id(r)][0])):
        runs = piece_runs(r); name = owner.get(id(r))
        if name is not None:
            for k, (kind, v) in enumerate(runs):
                m = re.search(r' {3,}', v) if kind == 't' else None
                if m:
                    runs[k:k + 1] = [('t', v[:m.start()]), ('name', name), ('t', v[m.end():])]
                    break
            else:
                return None                                     # an icon with no gap to fill
        elif any(kind == 't' and re.search(r' {3,}', v.strip()) for kind, v in runs):
            return None                                         # a gap with nothing to fill it
        om = M('oMath')
        for kind, v in runs:
            if kind == 'name': om.append(mtext(v))
            elif kind == 't': om.extend(text_math(v))
            else: om.extend(list(clean_math(v)))
        out.append(om)
    return out

def emit_equation_figure(g, where, d):
    '''An equation-shaped figure as live equations. True if handled.'''
    parts = hand_fraction(g)
    oms = build_fraction(parts) if parts else equation_rows(g)
    if not oms: return False
    if d and notes.same_title and all('EQF|' + math_text(om) in notes.prev_slide for om in oms):
        return False      # a repeat whose description says what changed (66: the denominator boxed in red)
    flush_symbol()
    for om in oms:
        p = notes.para(None, 'EQF|' + math_text(om))
        if p is None: continue
        mp = M('oMathPara'); mp.append(om); p._p.append(mp)
        notes.stats['equations'] += 1
    stats_inc('equation-shaped figures as live equations')
    review.append(f'{where}: figure written as {len(oms)} live equation(s) instead of its description; check against it: "{d[:90]}"')
    return True

# ------------------------------------------------------------------ tables
def drop_filled_tables(els=None):
    '''Drop the slide before's copies of tables this slide filled in (a build's earlier steps):
    those given, or all of them.'''
    for old_el in (notes.filled_els if els is None else els):
        if old_el.getparent() is None: continue
        spacer = old_el.getnext()
        old_el.getparent().remove(old_el)
        if spacer is not None and spacer.tag == qn('w:p') and not ''.join(spacer.itertext()).strip():
            spacer.getparent().remove(spacer)
        notes.stats['tables'] -= 1; stats_inc('build tables merged')
    notes.filled_els = [e for e in notes.filled_els if e.getparent() is not None]

def cell_fill(tc):
    '''A table cell's own fill: a hex color (upper case), a theme color's name, or "picture" and the
    image's name for a picture fill (Keynote's textures); None if none.'''
    bf = tc.find(q('a', 'tcPr') + '/' + q('a', 'blipFill'))
    if bf is not None:
        blip = bf.find(q('a', 'blip'))
        rid = blip.get('{%s}embed' % RELS) if blip is not None else None
        try: return 'picture ' + str(notes.slide.part.related_part(rid).partname).rsplit('/', 1)[-1]
        except Exception: return 'picture'
    sf = tc.find(q('a', 'tcPr') + '/' + q('a', 'solidFill'))
    if sf is None or not len(sf): return None
    v = sf[0].get('val')
    return v.upper() if v and re.fullmatch(r'[0-9A-Fa-f]{6}', v) else v

PLAIN_FILLS = {None, 'FFFFFF', 'bg1', 'lt1'}

def wordy(t):
    '''Text that is mostly words (two letters or more, most of what isn't a space: Yes, No).'''
    letters = sum(c.isalpha() for c in t)
    return letters >= 2 and letters >= 0.6 * len(t.replace(' ', ''))
RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

def color_flags(grid, text, has_header, where):
    '''Flag body cells whose fill sets them apart, since color may carry a meaning their text
    doesn't say (color is never the only signal). Not flagged: plain fills, the house style's
    header, body and total fills, a first column filled alike (row headers), whole rows or columns
    in a color that is the only one doing so (banding or emphasis) or that the row's or column's
    header shares (the header names it), blank cells, a color whose cells are all words (they name
    what they are: a confusion matrix's Correct inference), and a color whose cells all say the same
    word and no other cell does (the text already says it). Rows in two or more colors are flagged: the
    colors sort them into kinds (a training set shown only by color).'''
    first = 1 if has_header else 0
    body = [(i, j) for i in range(first, len(grid)) for j in range(len(grid[i]))]
    if not body: return
    fills = {(i, j): cell_fill(grid[i][j]) for i, j in body}
    plain = set(PLAIN_FILLS) | {f for f, name in S.TABLE_PALETTE.items() if re.search(r'header|body|total', name, re.I)}
    col0 = {fills[c] for c in body if c[1] == 0}
    groups = {}
    for (i, j), f in fills.items():
        if f in plain or (j == 0 and len(col0) == 1): continue
        groups.setdefault(f, []).append((i, j))
    def whole_rows(f, cells): return all(fills.get((i, j)) == f for i in {i for i, _ in cells} for j in range(1, len(grid[i])))
    def whole_cols(f, cells): return all(fills[c] == f for c in body if c[1] in {j for _, j in cells})
    row_colors = {f for f, cells in groups.items() if whole_rows(f, cells)}
    col_colors = {f for f, cells in groups.items() if f not in row_colors and whole_cols(f, cells)}
    flagged, names = 0, set()
    for f, cells in groups.items():
        rs, cs = {i for i, _ in cells}, {j for _, j in cells}
        if f in row_colors and (len(row_colors) == 1 or all(cell_fill(grid[i][0]) == f for i in rs)): continue
        if f in col_colors and (len(col_colors) == 1 or all(j < len(grid[0]) and cell_fill(grid[0][j]) == f for j in cs)): continue
        words = {text[i][j] for i, j in cells}
        if words <= {''}: continue
        if all(wordy(w) for w in words if w): continue      # the cells name what they are: Correct inference
        if len(words) == 1 and not any(text[i][j] in words for (i, j) in body if (i, j) not in cells): continue
        flagged += len(cells)
        if S.TABLE_PALETTE.get(f): names.add(S.TABLE_PALETTE[f])
    if flagged:
        # One line per table, worded the same on every slide, so a build's slides are listed together.
        pal = f" (the house style's {', '.join(sorted(names))})" if names else ''
        review.append(f'{where}: table cells set apart by color{pal}; if a color means something their text '
                      "doesn't say, add the word in the companion")
        stats_inc('color-coded table cells flagged', flagged)

def table_data(tbl):
    '''A slide table's cell texts, row by row.'''
    return [[' '.join(''.join(t.text or '' for t in tc.iter(q('a', 't'))).split()) for tc in tr.findall(q('a', 'tc'))]
            for tr in tbl.findall(q('a', 'tr'))]

def emit_table(gf, where):
    '''A slide table as a Word table: a header row, bold and repeating, only where the slide's table
    has one (a table without one is flagged); a merged cell's value repeated in each row or column
    it spans; an empty spacer row left out; color-coded cells flagged (color_flags). A table a
    build fills in appears once, complete (drop_filled_tables).'''
    flush_symbol()
    tbl = gf.find('.//' + q('a', 'tbl'))
    rows = tbl.findall(q('a', 'tr'))
    if not rows: return
    data = table_data(tbl)
    key = 'TBL|' + repr(data)
    if key in notes.prev_slide and notes.same_title:
        notes.stats['repeats skipped'] += 1; notes.this_slide.add(key); return
    notes.this_slide.add(key); notes.last_skipped = None
    for old_data, old_el in list(notes.prev_tables):
        # A table revealed over a build appears once, complete. When this one fills in the slide
        # before's empty cells, that copy (heard with "blank" cells) is dropped. When it only adds
        # rows, that copy is dropped if the two slides share a heading (decided after the slide).
        same_shape = len(old_data) <= len(data) and all(len(a) == len(b) for a, b in zip(old_data, data))
        if same_shape and all(o == '' or o == n for ro, rn in zip(old_data, data) for o, n in zip(ro, rn)):
            notes.tables_filled.add('TBL|' + repr(old_data)); notes.prev_tables.remove((old_data, old_el))
            if len(old_data) == len(data) or not (S.SLIDE_HEADINGS and S.BUILD_RANGES): drop_filled_tables([old_el])
            else: notes.filled_els.append(old_el)
    ncol = max(len(r) for r in data)
    # A header row only where the slide's table has one marked (Table Design > Header Row).
    tpr = tbl.find(q('a', 'tblPr'))
    has_header = tpr is not None and tpr.get('firstRow') in ('1', 'true')
    if not has_header and len(data) > 1:
        review.append(f'{where}: a table with no header row marked; if its first row holds headers, mark it in the deck')
    # A merged cell's value is repeated in each row or column it spans, so every row reads
    # complete on its own: a cell a merge covers (vMerge, hMerge) takes its origin's runs.
    grid = [tr.findall(q('a', 'tc')) for tr in rows]
    src = []
    for i, r in enumerate(grid):
        src.append([])
        for j, tc in enumerate(r):
            if tc.get('vMerge') in ('1', 'true') and i > 0 and j < len(src[i - 1]):
                src[i].append(src[i - 1][j])
            elif tc.get('hMerge') in ('1', 'true') and j > 0:
                src[i].append(src[i][j - 1])
            else:
                src[i].append(tc); continue
            if ''.join(x.text or '' for x in src[i][j].iter(q('a', 't'))).strip(): stats_inc('merged cells repeated')
    text = [[' '.join(''.join(x.text or '' for x in tc.iter(q('a', 't'))).split()) for tc in r] for r in src]
    # A spacer row (empty, between rows with text) is left out; the slide keeps it.
    filled = [any(r) for r in text]
    keep = [i for i in range(len(rows)) if filled[i] or not (any(filled[:i]) and any(filled[i + 1:]))]
    if len(keep) < len(rows): stats_inc('spacer rows left out', len(rows) - len(keep))
    color_flags(grid, text, has_header, where)
    t = notes.doc.add_table(rows=len(keep), cols=ncol); t.style = 'Table Grid'
    for k, i in enumerate(keep):
        for j, tc in enumerate(src[i]):
            par = t.cell(k, j).paragraphs[0]
            for ar in tc.iter(q('a', 'r')):
                txt = ''.join(x.text or '' for x in ar.iter(q('a', 't')))
                if not txt: continue
                rpr = ar.find(q('a', 'rPr'))
                base = int(rpr.get('baseline', '0')) if rpr is not None else 0
                if base > 0 and S.SUPERSCRIPTS_AS_WORDS and re.fullmatch(r'\s*[−-]?\d+\s*', txt):
                    # A power in a cell reads as in prose (10 to the power of negative 6): "10 -6"
                    # isn't clear if the superscript isn't announced.
                    words = superscript_words(txt.strip(), par.text)
                    sym = (re.findall(r'\S+$', par.text) or [''])[0]
                    notes.changes.append((where, 'superscript', f'{sym}^{txt.strip()}', f'{sym}{words}'))
                    run = par.add_run(words); stats_inc('superscripts as words')
                    if i == 0 and has_header: run.bold = True
                    continue
                run = par.add_run(clean_text(txt) if txt.strip() else txt)
                if i == 0 and has_header: run.bold = True
                if base > 0:
                    run.font.superscript = True
                    review.append(f'{where}: superscript "{txt}" in a table cell (a screen reader may not say it)')
                elif base < 0:
                    run.font.subscript = True
    if has_header:
        trpr = t.rows[0]._tr.get_or_add_trPr()
        h = etree.SubElement(trpr, qn('w:tblHeader')); h.set(qn('w:val'), 'true')
    if notes.prefix:
        review.append(f'{where}: narration "{notes.prefix}" led into a table; placed before it')
    notes.doc.add_paragraph()
    notes.stats['tables'] += 1
    notes.this_slide_tables.append((data, t._tbl))
    nv = gf.find('.//' + q('p', 'cNvPr'))
    for row, col, words in notes.header_math.pop(nv.get('id') if nv is not None else None, []):
        add_cell_words(t._tbl, row, col, words)
    b = abs_box(gf)
    if b is not None:
        notes.slide_tables.append((b, [int(tr.get('h', '0')) for tr in rows], t._tbl))
        notes.slide_items.append((b, None))

# ------------------------------------------------------------------ labels, narration, annotations
def word_stems(text):
    return {w[:-1] if len(w) > 3 and w.endswith('s') else w for w in re.findall(r'[a-z]+', text.lower())}

def box_gap(a, b):
    '''Distance between two boxes (0 if they overlap).'''
    dx = max(b[0] - (a[0] + a[2]), a[0] - (b[0] + b[2]), 0)
    dy = max(b[1] - (a[1] + a[3]), a[1] - (b[1] + b[3]), 0)
    return max(dx, dy)

def collect_figures(slide):
    '''Described figures on the slide, for labels laid over them.'''
    for el in slide.shapes._spTree.iter(q('p', 'grpSp'), q('p', 'pic')):
        d = descr(el)
        if d and not is_decorative(el):
            b = abs_box(el)
            if b is not None: notes.fig_boxes.append((b, word_stems(d)))

def covered_label(el, paras, math_els, text_only):
    '''A short label inside a described figure whose words its description already says (two
    Tail labels over a chart described as having arrows pointing to the tails). It should have
    been grouped with the figure; the description covers it either way.'''
    words = re.findall(r'[A-Za-z]+', text_only)
    if math_els or len(paras) != 1 or not 1 <= len(words) <= 3: return False
    b = abs_box(el)
    if b is None: return False
    cx, cy = b[0] + b[2] / 2, b[1] + b[3] / 2
    for fb, stems in notes.fig_boxes:
        if fb[0] <= cx <= fb[0] + fb[2] and fb[1] <= cy <= fb[1] + fb[3] and word_stems(text_only) <= stems:
            return True
    return False

def is_lead_label(el):
    if local(el) != 'sp' or (ph_info(el) or ('', ''))[0] in ('title', 'ctrTitle'): return False
    paras = [ap for ap in el.iter(q('a', 'p')) if para_key(ap).strip('|')]
    if len(paras) != 1 or any(True for _ in el.iter(q('m', 'oMath'))): return False
    t = ''.join(x.text or '' for x in paras[0].iter(q('a', 't'))).strip()
    return t.endswith(':') and 1 <= len(t.split()) <= 5

def reorder_lead_labels(children):
    '''A label ending in a colon just above a text box, but read after it (Two-tailed test:
    above An observation in the left or right tail ...), is moved before it and leads into it.
    Header before body; the deck's own order is still wrong
    for the PDF.'''
    els = [unwrap(c) for c in children]
    order = list(range(len(els)))
    for i, el in enumerate(els):
        if el is None or is_decorative(el) or not is_lead_label(el): continue
        lb = abs_box(el)
        if lb is None: continue
        best = None
        for j in range(i):
            t = els[j]
            if t is None or local(t) != 'sp' or is_decorative(t) or not any(para_key(ap).strip('|') for ap in t.iter(q('a', 'p'))): continue
            tb = abs_box(t)
            if tb is None: continue
            gap = tb[1] - (lb[1] + lb[3])
            overlap = min(lb[0] + lb[2], tb[0] + tb[2]) - max(lb[0], tb[0])
            if -5 * EMU_PT <= gap <= 80 * EMU_PT and overlap >= 0.5 * lb[2]:
                if best is None or gap < best[0]: best = (gap, j)
        if best is not None:
            j = best[1]; order.remove(i); order.insert(order.index(j), i)
            notes.lead_labels.add(id(el))
    return [children[k] for k in order]

OUTLINE_GEOMS = {'rect', 'roundRect', 'ellipse'}

def outline_only(sp):
    '''A shape drawn as an outline with no fill: a highlight box around part of the slide.'''
    sppr = sp.find(q('p', 'spPr'))
    if sppr is None or sppr.find(q('a', 'ln')) is None or sppr.find(q('a', 'ln') + '/' + q('a', 'noFill')) is not None:
        return False
    if sppr.find(q('a', 'noFill')) is not None: return True
    if any(sppr.find(q('a', t)) is not None for t in ('solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill')): return False
    ref = sp.find(q('p', 'style') + '/' + q('a', 'fillRef'))
    return ref is None or ref.get('idx') == '0'

def is_narration_group(g):
    '''A group of bare arrows or lines carrying alt text (two arrows from two steps of a list,
    The comparison and decision is:) is narration, like a single narrated arrow.'''
    ls = list(leaves(g))
    if not ls: return False
    for l in ls:
        if local(l) not in ('sp', 'cxnSp') or leaf_text(l).strip() or has_omath(l): return False
        if l.find('.//' + q('a', 'blipFill')) is not None: return False
        geom = l.find('.//' + q('a', 'prstGeom'))
        if geom is None: return False
        if geom.get('prst') not in NARRATION_GEOMS and not (geom.get('prst') in OUTLINE_GEOMS and outline_only(l)
                                                            and re.match(r'\s*[a-z]', descr(g) or '')):
            return False                         # a highlight box counts only with a lead-in ("referring to ...")
    return True

def line_ends(el):
    '''Both ends of a narrated line, or of every line in a narrated group.'''
    pts = []
    for l in ([el] if local(el) != 'grpSp' else list(leaves(el))):
        b = abs_box(l); sppr = l.find(q('p', 'spPr'))
        x = sppr.find(q('a', 'xfrm')) if sppr is not None else None
        if b is None or x is None: continue
        fh, fv = x.get('flipH') == '1', x.get('flipV') == '1'
        pts.append((b[0] + (b[2] if fh else 0), b[1] + (b[3] if fv else 0)))
        pts.append((b[0] + (0 if fh else b[2]), b[1] + (0 if fv else b[3])))
    return pts

def point_gap(pt, b):
    dx = max(b[0] - pt[0], 0, pt[0] - (b[0] + b[2])); dy = max(b[1] - pt[1], 0, pt[1] - (b[1] + b[3]))
    return (dx * dx + dy * dy) ** 0.5

def place_trailing_narration(where):
    '''Narration with nothing after it on the slide goes before the item nearest its arrow (The
    comparison and decision is / (This is where p-values come in)).'''
    if not notes.prefix or notes.prefix_box is None or not notes.slide_items: return False
    ends = notes.prefix_points
    if ends:
        # The narration joins the items at its ends; it goes before the one read later, where a
        # narrated arrow belongs in reading order. A table can't take it.
        near = [p for b, p in notes.slide_items if min(point_gap(e, b) for e in ends) <= 40 * EMU_PT]
        if not near: return False
        p = near[-1]
        if p is None or p in notes.prefixed: return False
    else:
        if not notes.slide_shapes: return False
        gap, p = min(((box_gap(notes.prefix_box, b), p) for b, p in notes.slide_shapes), key=lambda x: x[0])
        if gap > 60 * EMU_PT or p in notes.prefixed: return False
    runs = p.findall(qn('w:r'))
    first_t = next((t for r in runs for t in r.iter(qn('w:t')) if t.text), None)
    if first_t is not None:
        lead = '(' if first_t.text.startswith('(') else ''
        first_t.text = lead + lower_first(first_t.text[len(lead):])
    r = etree.Element(qn('w:r')); t = etree.SubElement(r, qn('w:t')); t.text = notes.prefix + ' '
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    ppr = p.find(qn('w:pPr'))
    if ppr is not None: ppr.addnext(r)
    else: p.insert(0, r)
    review.append(f'{where}: narration "{notes.prefix[:60]}" had nothing after it; placed before the nearest item, "{"".join(x.text or "" for x in p.iter(qn("w:t")))[:60]}"')
    stats_inc('trailing narration placed'); notes.prefix = ''; notes.prefix_box = None
    return True

def add_cell_words(tbl, row, col, words):
    '''Words for a symbol on a table's edge, added to the cell it labels: a header ("Single-family
    slope, beta sub 1"), a last-row value ("5.67, sigma sub 1 squared"), or a row's last cell; the
    words alone if the cell is empty. row and col may be -1 (the last).'''
    trs = tbl.findall(qn('w:tr'))
    if not trs: return
    tr = trs[row] if -len(trs) <= row < len(trs) else None
    tcs = tr.findall(qn('w:tc')) if tr is not None else []
    if not tcs or not -len(tcs) <= col < len(tcs): return
    tc = tcs[col]
    p = tc.findall(qn('w:p'))[-1]
    had = ''.join(x.text or '' for x in tc.iter(qn('w:t'))).strip()
    r = etree.SubElement(p, qn('w:r'))
    if tr is trs[0] and tr.find(qn('w:trPr') + '/' + qn('w:tblHeader')) is not None:
        etree.SubElement(etree.SubElement(r, qn('w:rPr')), qn('w:b'))
    t = etree.SubElement(r, qn('w:t')); t.text = (', ' if had else '') + words
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    notes.changes.append((notes.where, 'symbol into a table cell', words, (had + ', ' + words) if had else words))

def table_edge_math(el, math_els):
    '''An equation laid on a table's edge labels part of it, and goes into the cell it labels, where
    the listener meets that part: over the header row or just above a column (beta sub 1 over
    "Single-family slope"), that column's header; on the last row or just below a column (sigma sub 1
    squared under a Variance row), that column's last cell; just right of a row, that row's last
    cell. Written loose, it would come before or after the table with nothing to label. True if
    placed (now, or when the table is written).'''
    b = abs_box(el)
    if b is None or notes.slide is None or b[3] > 1.25 * 914400: return False      # a small box
    cx, cy, top_b, bottom = b[0] + b[2] / 2, b[1] + b[3] / 2, b[1], b[1] + b[3]
    for gf in notes.slide.shapes._spTree.iter(q('p', 'graphicFrame')):
        tbl = gf.find('.//' + q('a', 'tbl')); tb = abs_box(gf)
        if tbl is None or tb is None: continue
        rows = tbl.findall(q('a', 'tr'))
        if not rows: continue
        hs = [int(r_.get('h', '0')) for r_ in rows]
        top, end = tb[1], tb[1] + sum(hs)
        widths = [int(gc.get('w', '0')) for gc in tbl.findall(q('a', 'tblGrid') + '/' + q('a', 'gridCol'))]
        col, x = None, tb[0]
        for j, w in enumerate(widths):
            if x <= cx < x + w: col = j; break
            x += w
        right = tb[0] + sum(widths)
        row = None
        if col is not None and (top <= cy <= top + hs[0] or top - 0.4 * 914400 <= bottom <= top + 0.25 * hs[0]):
            row = 0
        elif col is not None and len(rows) > 1 and (end - hs[-1] <= cy <= end or end - 0.25 * hs[-1] <= top_b <= end + 0.4 * 914400):
            row = -1
        elif right - 10 * EMU_PT <= b[0] <= right + 80 * EMU_PT and top + hs[0] <= cy < end:
            y = top
            for k, h in enumerate(hs):
                if y <= cy < y + h: row, col = k, -1; break
                y += h
        if row is None: continue
        words = ' and '.join(math_words(m, notes.where) for m in math_els)
        written = [t_ for bx, _, t_ in notes.slide_tables if bx == tb]
        if written: add_cell_words(written[-1], row, col, words)
        elif col == -1: continue                    # beside a row of a table not yet written
        else:
            nv = gf.find('.//' + q('p', 'cNvPr'))
            notes.header_math.setdefault(nv.get('id') if nv is not None else None, []).append((row, col, words))
        stats_inc('symbols on a table edge put in its cells')
        return True
    return False

def annotate_table_row(el, text_only):
    '''A wordless annotation beside a table row (< 0.01 to the right of a row)
    goes at the end of that row's last cell, where it sits on the slide.'''
    b = abs_box(el)
    if b is None: return False
    cy = b[1] + b[3] / 2
    for tb, heights, tbl in notes.slide_tables:
        right = tb[0] + tb[2]
        if not (right - 10 * EMU_PT <= b[0] <= right + 80 * EMU_PT): continue
        y = tb[1]
        for k, h in enumerate(heights):
            if y <= cy < y + h:
                trs = tbl.findall(qn('w:tr'))
                if k >= len(trs) or k == 0: return False
                cell_p = trs[k].findall(qn('w:tc'))[-1].findall(qn('w:p'))[-1]
                r = etree.SubElement(cell_p, qn('w:r')); t = etree.SubElement(r, qn('w:t'))
                t.text = ' ' + clean_text(text_only)
                t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                row_text = ''.join(x.text or '' for x in trs[k].iter(qn('w:t')))
                review.append(f'{notes.where}: annotation "{text_only}" beside the table added to its row: "{row_text[:60]}"')
                stats_inc('table annotations into rows')
                return True
            y += h
    return False

# ------------------------------------------------------------------ walk
LABEL_LOWER = {'of', 'in', 'on', 'at', 'for', 'with', 'from', 'were', 'was', 'are', 'is', 'had', 'have',
               'used', 'use', 'said', 'say', 'reported', 'report', 'more', 'less', 'fewer', 'than', 'who',
               'that', 'which', 'did', 'do', 'does', 'not',
               'the', 'a', 'an', 'this', 'these', 'those', 'it', 'its', 'we', 'our', 'they', 'their'}

def label_text(el, paras, math_els, text_only, info):
    '''A label: one short line (four words or fewer, no sentence end) alone in a box at the top
    level of the slide, not code, a list item or a placeholder's title. Its text, or None.'''
    if math_els or len(paras) != 1 or not text_only or len(text_only) > 32 or len(text_only.split()) > 4: return None
    if info and info[0] in ('title', 'ctrTitle', 'subTitle'): return None
    if re.search(r'[.!?;,]$', text_only) or text_only.endswith('…'): return None
    if re.search(r'[=<>≤≥≈]', text_only) or re.fullmatch(r'\(.*\)', text_only): return None   # a sum; an aside
    b = abs_box(el)
    if b is not None and notes.slide is not None:
        # A tag laid over another text box (a verdict beside a bullet) belongs to that text, not
        # to the text below it.
        if notes.label_boxes is None: notes.label_boxes = list(text_boxes(notes.slide.shapes._spTree, None))
        x, y, w, h = b
        for ox, oy, ow, oh in notes.label_boxes:
            if (ox, oy, ow, oh) == (x, y, w, h): continue
            iw, ih = min(x + w, ox + ow) - max(x, ox), min(y + h, oy + oh) - max(y, oy)
            if iw > 0 and ih > 0 and iw * ih >= 0.25 * w * h:
                # Which of that box's lines it sits beside isn't stored in the deck, so it is
                # written where it is read and flagged for a join by hand.
                review.append(f'{notes.where}: "{text_only}" is laid over another text box, beside one of its lines; '
                              'it is written after that box: join it to the line it belongs to')
                return None
    if not re.search(r'[A-Za-z]', text_only) and not re.fullmatch(r'\$?[\d.,]+%?', text_only): return None
    tb = el.find(q('p', 'txBody'))
    if is_mono(paras[0], tb) or bullet_info(paras[0], el)[0] != 'none' or autonum_of(paras[0]) is not None: return None
    return text_only

def label_joins(lab_box, el, paras, tb):
    '''How a held label joins this text box: (separator, lowercase the first word) when the box sits
    just below the label or just right of it and starts with a sentence or a value; None if not, or
    if the box also sits under another box in the label's row (a line under a row of choices).'''
    b = abs_box(el)
    if lab_box is None or b is None or not paras: return None
    lx, ly, lw, lh = lab_box; x, y, w, h = b
    gap_below, gap_right = y - (ly + lh), x - (lx + lw)
    h_overlap = min(lx + lw, x + w) - max(lx, x); v_overlap = min(ly + lh, y + h) - max(ly, y)
    below = -0.3 * lh <= gap_below <= max(1.2 * lh, 457200) and h_overlap >= 0.5 * min(lw, w)
    right = -0.3 * lw <= gap_right <= 1828800 and v_overlap >= 0.5 * min(lh, h)
    if not (below or right): return None
    if below and notes.slide is not None:
        # A line under a whole row of like boxes (choices side by side) belongs to none of them.
        if notes.label_boxes is None: notes.label_boxes = list(text_boxes(notes.slide.shapes._spTree, None))
        for ox, oy, ow, oh in notes.label_boxes:
            if (ox, oy, ow, oh) == tuple(lab_box): continue
            peer = abs(oy - ly) <= 0.25 * lh and abs(oh - lh) <= 0.25 * lh and (ox >= lx + lw or ox + ow <= lx)
            if peer and min(ox + ow, x + w) - max(ox, x) >= 0.5 * ow:
                stats_inc('labels not joined to a line under their row'); return None
    first = paras[0]
    if bullet_info(first, el)[0] != 'none' or autonum_of(first) is not None or is_mono(first, tb): return None
    rel = [ap for ap in paras if re.match(r'\s*\w{1,3}\s*[=<>≤≥]', ''.join(x.text or '' for x in ap.iter(q('a', 't'))))]
    if len(paras) > 1 and len(rel) == len(paras):
        return None                              # a list of definitions (x = 0 when ..., x = 1 when ...), not the label's value
    if not ''.join(x.text or '' for x in first.iter(q('a', 't'))).strip(): return None   # an equation: the label leads into it
    if notes.prefix: return None                 # narration leads into this text
    return True

def join_label(label, value_text, colon=False):
    '''The separator between a label and the text it introduces: "Example, Black vs White ..."
    (the label ended in a colon), "H1. More frequent contact ..." (a sentence), "38.78% of adults
    ..." (one phrase), "H sub 0, Null Hypothesis" (otherwise).'''
    v = value_text.lstrip(); first = (re.findall(r'[A-Za-z]+', v) or [''])[0]
    lower = first[:1].isupper() and first[1:].islower() and first.lower() in LABEL_LOWER
    if colon: return label, ', ', lower                   # Example: Black vs White -> Example, Black vs White
    if v.startswith('('): return label, ' ', False        # Numeric (Is a number)
    if not re.search(r'[A-Za-z]', label) and (lower or v[:1].islower()):
        return label, ' ', lower                          # one phrase over two boxes: 38.78% / of adults
    if v[:1].isupper() and (len(v.split()) > 3 or re.search(r'[.!?]\s*$', v)): return label, '. ', False
    return label, ', ', lower

def flush_label():
    '''A held label with nothing to join: written as its own line, as any text box is.'''
    if notes.pending_label is None: return
    el, _, info = notes.pending_label; notes.pending_label = None
    emit_textbody(el, placeholder_body=bool(info and info[0] in ('body', 'obj')))

def new_paras(before):
    '''The Word paragraphs added to the document since `before` (a set of its elements) was taken.'''
    return [e for e in notes.doc.element.body if e.tag == qn('w:p') and e not in before]

def frame_kind(el):
    '''What a graphic frame that isn't a table holds, for the review list: a chart, a SmartArt
    diagram, an embedded object, or (anything else) a graphic.'''
    gd = el.find('.//' + q('a', 'graphicData'))
    uri = gd.get('uri', '') if gd is not None else ''
    return ('chart' if uri.endswith('/chart') else 'SmartArt diagram' if uri.endswith('/diagram')
            else 'embedded object' if uri.endswith('/ole') else 'graphic')

def walk(container, where, title_el, skip=None):
    '''Write a slide's (or a group's) shapes in reading order, skipping the title, decorative
    shapes and slide numbers. Groups go to narration, equations, figures or their pieces;
    text boxes to emit_textbody(); tables to emit_table(); pictures to emit_figure(). skip: the
    shape ids of shapes already written (the title slide's text, by front_matter()).'''
    children = list(container)
    if container.tag == q('p', 'spTree'): children = reorder_lead_labels(children)
    for child in children:
        el = unwrap(child)
        if el is None: continue
        tag = local(el)
        if tag in ('nvGrpSpPr', 'grpSpPr', 'extLst'): continue
        if el is title_el: continue
        if skip and ooxml.cnvpr(el) is not None and ooxml.cnvpr(el).get('id') in skip: continue
        if is_decorative(el): continue
        info = ph_info(el) if tag == 'sp' else None
        if info and info[0] in SKIP_PH: continue
        d = descr(el)
        if notes.grid is not None and id(el) in notes.grid[1]:
            if not notes.grid_done: emit_grid_table(where)
            continue
        if notes.pending_label is not None and not (tag == 'sp' and any(para_key(ap).strip('|') for ap in el.iter(q('a', 'p')))):
            flush_label()                       # anything but text ends the label's wait
        if tag == 'grpSp':
            if d and is_narration_group(el):
                if notes.last_skipped is not None:
                    replay_skipped()
                    stats_inc('repeats kept before narration')
                notes.prefix = (notes.prefix + ' ' + clean_text(d)).strip(); notes.prefix_box = abs_box(el)
                notes.prefix_points = line_ends(el)
                stats_inc('narration groups')
            elif is_equation_group(el): emit_equation_group(el, where, d)
            elif emit_equation_figure(el, where, d): pass
            elif d: emit_figure(d, where)
            else:
                ls = list(leaves(el))
                tbls = [t for x in ls if local(x) == 'graphicFrame' for t in [x.find('.//' + q('a', 'tbl'))] if t is not None]
                if tbls and notes.same_title and all('TBL|' + repr(table_data(t)) in notes.prev_slide for t in tbls):
                    # A table repeated from the slide before, with loose labels on its cells: the
                    # labels repeat with it, or they would be heard with nothing to label.
                    for t in tbls: notes.this_slide.add('TBL|' + repr(table_data(t)))
                    for x in ls:
                        for ap in x.iter(q('a', 'p')):
                            if para_key(ap).strip('|'): notes.this_slide.add(para_key(ap))
                    notes.stats['repeats skipped'] += 1; stats_inc('labels repeated with their table')
                    continue
                if any(local(x) in ('graphicFrame', 'pic') for x in ls):
                    for l in ls:
                        t = leaf_text(l).strip()
                        if t and len(t.split()) <= 2 and not has_omath(l) and not is_decorative(l):
                            review.append(f'{where}: label "{t}" comes from a group with no description (a table or picture with loose labels); describe the group, or mark the label decorative')
                walk(el, where, title_el)
        elif tag == 'pic':
            emit_figure(d, where)
        elif tag == 'graphicFrame':
            if el.find('.//' + q('a', 'tbl')) is not None: emit_table(el, where)
            else: emit_figure(d, where, kind=frame_kind(el))   # a chart, SmartArt or object: described or flagged
        elif tag in ('sp', 'cxnSp'):
            has_text = tag == 'sp' and any(para_key(ap).strip('|') for ap in el.iter(q('a', 'p')))
            if has_text:
                paras = [ap for ap in el.iter(q('a', 'p')) if para_key(ap).strip('|')]
                math_els = [m for ap in paras for m in ap.iter(q('m', 'oMath'))]
                text_only = ''.join(x.text or '' for ap in paras for x in ap.iter(q('a', 't'))).strip()
                sym = ''.join(math_text(m) for m in math_els).replace(':', '').strip()
                # A symbol's meaning is never left to a figure's description: the symbol would stand alone.
                if math_els and not text_only and table_edge_math(el, math_els): continue
                if notes.pending_symbol is None and covered_label(el, paras, math_els, text_only):
                    stats_inc('labels left to the figure description'); continue
                m = LONE_NUMBER_RE.match(text_only) if not math_els and len(paras) == 1 else None
                if m and notes.pending_symbol is None:
                    # A box holding only a number (a step in a designed list): the next paragraph
                    # becomes that item of a numbered list.
                    flush_label()                       # a held label before it was an item of its own
                    if notes.pending_number is not None: flush_number()
                    notes.pending_number = int(m.group(1)); continue
                lab = (label_text(el, paras, math_els, text_only, info) if S.JOIN_LABELS and container.tag == q('p', 'spTree')
                       and id(el) not in notes.lead_labels and notes.pending_symbol is None and not notes.prefix else None)
                if lab is not None:
                    flush_label(); notes.pending_label = (el, abs_box(el), info); continue
                if notes.pending_label is not None:
                    lab_el, lab_box, lab_info = notes.pending_label
                    tb_ = el.find(q('p', 'txBody'))
                    if not label_joins(lab_box, el, paras, tb_):
                        flush_label()
                    else:
                        notes.pending_label = None
                        n0 = set(notes.doc.element.body)
                        emit_textbody(lab_el, placeholder_body=bool(lab_info and lab_info[0] in ('body', 'obj')))
                        lp = new_paras(n0)
                        n1 = set(notes.doc.element.body)
                        emit_textbody(el, placeholder_body=bool(info and info[0] in ('body', 'obj')))
                        vp = new_paras(n1)
                        if len(lp) == 1 and vp:
                            # The value's first paragraph moves into the label's: "H1. More frequent ..."
                            label_t = ''.join(x.text or '' for x in lp[0].iter(qn('w:t'))).strip()
                            value_t = ''.join(x.text or '' for x in vp[0].iter(qn('w:t')))
                            raw = ''.join(x.text or '' for x in lab_el.iter(q('a', 't'))).strip()
                            text, sep, lower = join_label(label_t, value_t, colon=raw.endswith(':'))
                            ts = [x for x in lp[0].iter(qn('w:t')) if x.text]
                            if ts: ts[-1].text = ts[-1].text.rstrip().rstrip(':').rstrip()
                            r = etree.SubElement(lp[0], qn('w:r')); t_ = etree.SubElement(r, qn('w:t'))
                            t_.text = sep; t_.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                            moved = [c for c in vp[0] if c.tag != qn('w:pPr')]
                            for c in moved: lp[0].append(c)
                            if lower:
                                for x in lp[0].iter(qn('w:t')):
                                    if x is t_ or x in ts: continue
                                    if (x.text or '').strip():
                                        x.text = re.sub(r'^(\s*)([A-Z])', lambda m: m.group(1) + m.group(2).lower(), x.text, 1); break
                            vp[0].getparent().remove(vp[0]); notes.stats['paragraphs'] -= 1
                            joined = ''.join(x.text or '' for x in lp[0].iter(qn('w:t')))
                            notes.changes.append((where, 'label joined', label_t, joined[:70]))
                            stats_inc('labels joined to their text')
                        continue
                if id(el) in notes.lead_labels:
                    notes.prefix = (notes.prefix + ' ' + clean_text(text_only.rstrip().rstrip(':')) + ',').strip()
                    notes.prefix_box = None
                    stats_inc('labels read before the text below them')
                    review.append(f'{where}: label "{text_only}" read after the text below it; written as its lead-in (fix the reading order in the deck for the PDF)')
                    continue
                if (not math_els and len(paras) == 1 and RELATION_START_RE.match(text_only)
                        and not re.search(r'[A-Za-z]{2,}', text_only)):
                    if annotate_table_row(el, text_only): continue
                    review.append(f'{where}: "{text_only}" stands alone (an annotation with no words); say what it refers to in the deck')
                if math_els and not text_only and 0 < len(sym) <= 4 and not RELATION_RE.search(sym):
                    flush_symbol()
                    ms = [clean_math(m) for m in math_els]
                    strip_trailing_colon(ms[-1])
                    notes.pending_symbol = ms; notes.pending_box = abs_box(el)
                    continue
                if notes.pending_symbol is not None:
                    tb = el.find(q('p', 'txBody'))
                    words = re.search(r'[A-Za-z]{2,}', text_only)
                    code = bool(paras) and is_mono(paras[0], tb)
                    if not words or code or not beside(notes.pending_box, abs_box(el)):
                        flush_symbol()
                emit_textbody(el, placeholder_body=bool(info and info[0] in ('body', 'obj')))
            elif d and el.find(q('p', 'spPr') + '/' + q('a', 'blipFill')) is not None:
                emit_figure(d, where)                   # a shape filled with a picture is a picture
            elif d:
                if notes.last_skipped is not None:      # the narration continues from a repeated item: keep it
                    replay_skipped()
                    stats_inc('repeats kept before narration')
                notes.prefix = (notes.prefix + ' ' + clean_text(d)).strip()   # narrated arrow / labeled shape
                notes.prefix_box = abs_box(el); notes.prefix_points = line_ends(el)

def agenda_items(slide, emphasis=False):
    '''An agenda slide's items: (level, text), or (level, text, bold) with emphasis.'''
    items = []
    for sh in slide.shapes:
        if not sh.has_text_frame or sh == slide.shapes.title: continue
        for para in sh.text_frame.paragraphs:
            t = ''.join(r.text for r in para.runs).strip()
            if t: items.append((para.level, t, is_bold(para._p, sh._element, slide)) if emphasis else (para.level, t))
    return items

def _bold_rpr(rpr):
    '''True or False if this run property says bold or not (b, or the typeface's name), None if
    it says neither.'''
    if rpr is None: return None
    if rpr.get('b') is not None: return rpr.get('b') in ('1', 'true')
    lat = rpr.find(q('a', 'latin'))
    if lat is not None and lat.get('typeface'): return 'bold' in lat.get('typeface').lower()
    return None

def inherited_bold(ap, sp, slide):
    '''Whether a run that says nothing about bold is bold by inheritance: the list style of its
    box, then the layout's and master's placeholder, then the master's text styles (Keynote sets
    the agenda's current item this way: the others in "Barlow Regular", it in the default bold).'''
    if sp is None or slide is None: return False
    lvl = para_level(ap)
    tb = sp.find(q('p', 'txBody'))
    chain = [_lvl_ppr(tb.find(q('a', 'lstStyle')) if tb is not None else None, lvl)]
    layout = slide.slide_layout; master = layout.slide_master
    styles = master._element.find('.//' + q('p', 'txStyles'))
    ph = sp.find('.//' + q('p', 'ph'))
    if ph is None:
        chain.append(_lvl_ppr(styles.find(q('p', 'otherStyle')) if styles is not None else None, lvl))
    else:
        typ, idx = ph.get('type', 'body'), ph.get('idx')
        lay_ph = _ph_match(layout._element, typ, idx, True)
        if lay_ph is None: lay_ph = _ph_match(layout._element, typ, idx, False)
        for base in (lay_ph, _ph_match(master._element, 'body' if typ in ('obj', 'body') else typ, None, False)):
            btb = base.find(q('p', 'txBody')) if base is not None else None
            chain.append(_lvl_ppr(btb.find(q('a', 'lstStyle')) if btb is not None else None, lvl))
        chain.append(_lvl_ppr(styles.find(q('p', 'bodyStyle')) if styles is not None else None, lvl))
    for ppr in chain:
        v = _bold_rpr(ppr.find(q('a', 'defRPr')) if ppr is not None else None)
        if v is not None: return v
    return False

def is_bold(ap, sp=None, slide=None):
    '''Whether a paragraph is set in bold, on any run: b="1", or a bold typeface (Keynote's way),
    on the run, the paragraph's default, or (with sp, the paragraph's shape) by inheritance.'''
    para_default = _bold_rpr(ap.find(q('a', 'pPr') + '/' + q('a', 'defRPr')))
    for r_ in ap.findall(q('a', 'r')):
        v = _bold_rpr(r_.find(q('a', 'rPr')))
        if v is None: v = para_default
        if v is None and sp is not None and (''.join(t.text or '' for t in r_.iter(q('a', 't')))).strip():
            v = inherited_bold(ap, sp, slide)
        if v: return True
    return bool(para_default) and not ap.findall(q('a', 'r'))   # runs that all say otherwise win

def norm_title(t): return re.sub(r'[^a-z0-9]+', ' ', t.lower()).strip()

def close_titles(a, b):
    a, b = norm_title(a), norm_title(b)
    return bool(a and b) and (a in b or b in a or difflib.SequenceMatcher(None, a, b).ratio() >= 0.8)

def agenda_plan(slides, agendas):
    '''What each agenda slide does, as {slide index: (kind, section name)}. Kinds: 'first', the
    opening agenda; 'section', opening the section named; 'intro', followed straight away by
    another agenda (it introduces a part with sections of its own); 'closing', with no slides
    after it. Also 'early': (slide index, name, other names) for a section the agenda lists
    before the first one an agenda slide opens.

    How a section is found: a later agenda sets the item it opens in bold. An item bold on every
    such agenda (the part they all belong to) doesn't count. Of the items newly bold since the
    agenda before, the shallowest names the section (an item and its sub-items all bold: the
    item). With nothing in bold, sections are taken in order from the deepest items of the first
    such agenda. A section listed before the first one opened, and not itself a slide's title,
    goes above the first slide after the opening agenda whose title isn't an agenda item.'''
    plan = {}
    if len(agendas) < 2: return plan
    items = {i: agenda_items(slides[i], emphasis=True) for i in agendas}
    for i in agendas:
        later = [j for j in range(i + 1, len(slides)) if j not in agendas]
        kind = ('first' if i == agendas[0] else 'closing' if not later
                else 'intro' if i + 1 in agendas else 'section')
        plan[i] = [kind, None]
    sec = [i for i in agendas if plan[i][0] == 'section']
    if not sec: return {i: tuple(v) for i, v in plan.items()}
    bold = {i: {k for k, it in enumerate(items[i]) if it[2]} for i in sec}
    const = set.intersection(*bold.values()) if len(sec) > 1 else set()
    first = items[sec[0]]
    deepest = max(l for l, _, _ in first)
    fallback = [t for l, t, _ in first if l == deepest]
    prev, name, first_k = set(), None, None
    for n_sec, i in enumerate(sec):
        b = bold[i] - const
        new = b - prev
        if new:                              # the shallowest item newly in bold
            # a bare part label ("Part 2:") names no section: the item under it does
            named = {k for k in new if not re.fullmatch(r'(?i)\s*part\s+\S+?[:.]?\s*', items[i][k][1])} or new
            k = min(named, key=lambda k: (items[i][k][0], k)); name = items[i][k][1]
            if n_sec == 0: first_k = k
        elif not b:                          # nothing in bold: the next section in order
            name = fallback[n_sec] if n_sec < len(fallback) else None
        plan[i][1] = name; prev = b          # the same items in bold: the same section again
    out = {i: tuple(v) for i, v in plan.items()}
    if first_k is not None:                  # sections listed before the first one opened
        lvl = first[first_k][0]
        sibs = []
        for k in range(first_k - 1, -1, -1):
            if first[k][0] < lvl: break
            if first[k][0] == lvl: sibs.insert(0, first[k][1])
        between = [j for j in range(agendas[0] + 1, sec[0]) if j not in agendas]
        titles = {j: slides[j].shapes.title.text_frame.text if slides[j].shapes.title is not None else '' for j in between}
        named = {v[1] for v in out.values()}
        sibs = [t for t in sibs if t not in named and not any(close_titles(t, tt) for tt in titles.values())]
        if sibs:
            listed = [t for a in (agendas[0], sec[0]) for _, t, _ in items[a]]
            at = next((j for j in between if not any(close_titles(titles[j], t) for t in listed)), None)
            out['early'] = (at, sibs[0], sibs[1:])
    return out

def is_title_slide(s):
    '''A title slide: its layout is Title or Title Slide, or it has a centered title or subtitle
    placeholder ("Title Only" and "Title and Content" are ordinary slides).'''
    if s.slide_layout.name.lower().strip() in ('title', 'title slide'): return True
    return any(ph.get('type') in ('ctrTitle', 'subTitle') for ph in s._element.iter(q('p', 'ph')))

def title_slide_lines(s, skip=None):
    '''[[line, ...] per text shape] on the title slide, in reading order, decorative skipped.'''
    out = []
    for sh in s.shapes:
        if not sh.has_text_frame or is_decorative(sh._element) or sh._element is skip: continue
        lines = [' '.join(p.text.split()) for p in sh.text_frame.paragraphs]
        lines = [l for l in lines if l]
        if lines: out.append(lines)
    return out

def front_matter(s, title, skip=None, keep_all=False):
    '''Course name, instructor and pronouns from the title slide, under the document title, one
    line per text box. A line the title already says is left out, unless keep_all (under the
    title slide's own heading, which lists everything on the slide).'''
    nt = norm_title(title)
    for lines in title_slide_lines(s, skip):
        keep = [clean_text(l, colons=False if keep_all else None) for l in lines if norm_title(l) and (keep_all or norm_title(l) not in nt)]
        if keep:
            notes.doc.add_paragraph(', '.join(keep)); stats_inc('title page lines')

# ------------------------------------------------------------------ slide headings
def slide_heading(first, last, title):
    '''A slide's heading: "Slide 37: <title as on the slide>" (SLIDE_HEADING_FMT), or for a build,
    "Slides 37 to 40: <title>" (BUILD_HEADING_FMT). Every slide gets one when SLIDE_HEADINGS is on;
    which slides share one is BUILD_RANGES and BUILD_JOIN (in convert).'''
    t = clean_title(title)
    fmt = S.BUILD_HEADING_FMT if last != first else S.SLIDE_HEADING_FMT
    h = fmt.format(n=first, first=first, last=last, title=t)
    if not t: h = re.sub(r'[\s:.,;-]+$', '', h)          # "Slide 12" for a slide with no title
    return h

# ------------------------------------------------------------------ program output as tables
# Recognizers by language. R's are the only set so far; another language (Python's pandas
# data frames or statsmodels summaries, say) would add its own patterns and a branch in
# output_tables() below.
R_STARS = re.compile(r'^[*.]+$')
R_NAME = re.compile(r'^(?:\(Intercept\)|[A-Za-z.][\w.]*)$')
R_NUM = re.compile(r'^[<>]?-?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?$|^NA$', re.I)
R_KINDS = [
    ('coef', re.compile(r'^\s*Estimate\s+Std\.\s*Error\s+([tz])\s+value\s+Pr\(>\|[tz]\|\)\s*$')),
    ('aov', re.compile(r'^\s*Df\s+Sum\s+Sq\s+Mean\s+Sq\s+F\s+value\s+Pr\(>F\)\s*$')),
    ('anova', re.compile(r'^\s*Res\.Df\s+RSS\s+Df\s+Sum\s+of\s+Sq\s+F\s+Pr\(>F\)\s*$')),
    ('lavaan', re.compile(r'^\s*Estimate\s+Std\.Err\s+z-value\s+P\(>\|z\|\)')),
]
R_NOT_ROW = ('Signif', '---', 'Residual standard error', 'F-statistic', 'Multiple R-squared', 'Begin ', 'End ')

def _r_toks(line): return re.sub(r'([<>])\s+', r'\1', line.strip()).split()

def _r_split_stars(tk): return (tk[:-1], tk[-1]) if tk and R_STARS.match(tk[-1]) else (tk, '')

def r_kind(line):
    for kind, rx in R_KINDS:
        m = rx.match(line)
        if m: return kind, m
    return None, None

def is_named_vector(head, values):
    h, v = _r_toks(head), _r_toks(values)
    return (len(h) >= 2 and len(h) == len(v) and all(R_NAME.match(x) for x in h)
            and all(R_NUM.match(x) for x in v) and not head.lstrip().startswith(('#', '>')))

def is_matrix_row(head, row):
    '''A printed R matrix or data frame: a header of column names, then rows of a row name (or
    number; a name may be several words, "SS loadings") and one number per column (cor() output,
    fa()'s variance table, a small data frame).'''
    h, v = _r_toks(head), _r_toks(row)
    n = len(h)
    if n < 2 or len(v) < n + 1 or not all(R_NAME.match(x) for x in h) or head.lstrip().startswith(('#', '>')):
        return False
    name, vals = v[:-n], v[-n:]
    return (all(R_NUM.match(x) for x in vals) and all(R_NAME.match(x) for x in name[1:])
            and (R_NAME.match(name[0]) or name[0].isdigit()) and not any(R_NUM.match(x) for x in name[1:]))

def aligned_row(head, row, tol=1):
    '''A row of a printed R matrix with blanks (print(loadings, cutoff = 0.3) leaves out small
    values), read by position: each value goes to the column whose name starts (a character matrix)
    or ends (numbers) where it does, within tol characters. The row's cells, the row name first,
    or None if a value lines up with no column.'''
    hc = [(m.start(), m.end(), m.group()) for m in re.finditer(r'\S+', head)]
    rc = [(m.start(), m.end(), m.group()) for m in re.finditer(r'\S+', row)]
    if len(hc) < 2 or len(rc) < 2 or head.lstrip().startswith(('#', '>')): return None
    if not all(R_NAME.match(t) for _, _, t in hc): return None
    name, vals = rc[0][2], rc[1:]
    if not (R_NAME.match(name) or name.isdigit()) or len(vals) > len(hc): return None
    if not all(R_NUM.match(t) for _, _, t in vals): return None
    for key in (0, 1):
        cells = [''] * len(hc)
        for v in vals:
            j = min(range(len(hc)), key=lambda k: abs(hc[k][key] - v[key]))
            if abs(hc[j][key] - v[key]) > tol or cells[j]: break
            cells[j] = v[2]
        else:
            return [name] + cells
    return None

OUTPUT_LANGUAGES = {'R'}            # languages whose output formats are recognized

def output_tables(doc, code_id):
    '''Table-like program output in Code paragraphs becomes a real Word table, after a lead-in
    line ("R output as a table"). Returns the number of tables made. Output is recognized by its
    printed format (only R's so far). With the course's programming languages named
    (CODE_LANGUAGES), only their formats are tried and the lead-in names the language; with none
    named, every format is tried, the lead-in is "Output as a table", and the review list asks
    for the language.'''
    langs = [o for o in OUTPUT_LANGUAGES for l in S.CODE_LANGUAGES if l.lower() == o.lower()]
    if S.CODE_LANGUAGES and not langs:
        has_code = any(e.find(qn('w:pPr') + '/' + qn('w:pStyle')) is not None and
                       e.find(qn('w:pPr') + '/' + qn('w:pStyle')).get(qn('w:val')) == code_id
                       for e in doc.element.body.iter(qn('w:p')))
        if has_code:
            review.append(f'program output stays as code: no recognizer for {", ".join(S.CODE_LANGUAGES)} output yet')
        return 0
    lang = langs[0] if langs else None      # None: no language named, every recognizer tried
    from docx.text.paragraph import Paragraph
    W_P = qn('w:p'); body = doc.element.body
    def is_code(e):
        if e is None or e.tag != W_P: return False
        ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
        return ps is not None and ps.get(qn('w:val')) == code_id
    def text(e): return Paragraph(e, doc).text
    def new_p(text_, style_id, before):
        el = etree.Element(W_P); ppr = etree.SubElement(el, qn('w:pPr'))
        if style_id: etree.SubElement(ppr, qn('w:pStyle')).set(qn('w:val'), style_id)
        r = etree.SubElement(el, qn('w:r')); t = etree.SubElement(r, qn('w:t')); t.text = text_
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        before.addprevious(el); return el
    # a Code paragraph holding several lines of table-like output is split into one per line
    for e in list(body.iterchildren(W_P)):
        if not is_code(e): continue
        lines = text(e).split('\n')
        if len(lines) < 2: continue
        if (not any(r_kind(l)[0] for l in lines) and not any(is_named_vector(a, b) for a, b in zip(lines, lines[1:]))
                and not any(is_matrix_row(a, b) for a, b in zip(lines, lines[1:]))):
            continue
        for l in lines: new_p(l, code_id, e)
        body.remove(e)
    made = 0
    for e in list(body.iterchildren()):
        if e.getparent() is None or not is_code(e): continue
        h = text(e)
        kind, m = r_kind(h)
        nxt = e.getnext()
        if kind is None and is_code(nxt) and is_named_vector(h, text(nxt)):
            kind = 'vector'
        if kind is None and is_code(nxt) and is_matrix_row(h, text(nxt)) and is_code(nxt.getnext()) \
                and is_matrix_row(h, text(nxt.getnext())):
            kind = 'matrix'                 # two rows at least
        if kind is None and is_code(nxt) and aligned_row(h, text(nxt)) and is_code(nxt.getnext()) \
                and aligned_row(h, text(nxt.getnext())):
            kind = 'aligned'                # a matrix with blanks, read by position
        if kind is None: continue
        lines, cur = [], e.getnext()
        if kind == 'matrix':
            while is_code(cur) and is_matrix_row(h, text(cur)):
                lines.append(cur); cur = cur.getnext()
        elif kind == 'aligned':
            while is_code(cur) and aligned_row(h, text(cur)):
                lines.append(cur); cur = cur.getnext()
            # Only where the blanks fall differently from row to row (a cutoff): the same count in
            # every row is a header of several words ("Std. Error", "t value") or a labeled
            # confusion matrix, not blanks.
            if len({len(_r_toks(text(x))) for x in lines}) < 2: continue
        elif kind == 'vector':
            lines, cur = [nxt], nxt.getnext()
            # R wraps a long named vector: more pairs of names and values lines belong to it
            while is_code(cur) and is_code(cur.getnext()) and is_named_vector(text(cur), text(cur.getnext())):
                lines += [cur, cur.getnext()]; cur = cur.getnext().getnext()
        else:
            while is_code(cur):
                t = text(cur)
                if not t.strip() or t.strip().startswith(R_NOT_ROW) or r_kind(t)[0]: break
                if not (re.search(r'\d', t) or t.rstrip().endswith('~')): break
                lines.append(cur); cur = cur.getnext()
        if not lines: continue
        rl = [text(x) for x in lines]
        rows, stars = [], []
        if kind == 'coef':
            header = ['Term', 'Estimate', 'Std. Error', f'{m.group(1)} value', 'p-value']
            for l in rl:
                tk, s_ = _r_split_stars(_r_toks(l))
                if len(tk) < 2: continue
                n_vals = min(4, len(tk) - 1)
                rows.append([' '.join(tk[:-n_vals])] + tk[-n_vals:] + [''] * (4 - n_vals)); stars.append(s_)
        elif kind in ('aov', 'anova'):
            header = (['Term', 'Df', 'Sum Sq', 'Mean Sq', 'F value', 'p-value'] if kind == 'aov' else
                      ['Model', 'Res.Df', 'RSS', 'Df', 'Sum of Sq', 'F', 'p-value'])
            for l in rl:
                tk, s_ = _r_split_stars(_r_toks(l))
                rows.append((tk + [''] * len(header))[:len(header)]); stars.append(s_)
        elif kind == 'lavaan':
            cols = ['p-value' if c.startswith('P(>') else c for c in _r_toks(h)]
            paths = any(l.rstrip().endswith('~') for l in rl)
            header = (['Path', 'Label'] if paths else ['Quantity']) + cols
            lhs = ''
            for l in rl:
                tk = _r_toks(l)
                if tk[-1] in ('~', '=~', '~~'): lhs = f'{tk[0]} {tk[-1]}'; continue
                lab = tk[1].strip('()') if len(tk) > 1 and tk[1].startswith('(') else ''
                vals = tk[2:] if lab else tk[1:]
                first = f'{lhs} {tk[0]}' if (paths and lhs) else tk[0]
                rows.append(([first, lab] if paths else [first]) + vals); stars.append('')
            header += [''] * (max(len(r) for r in rows) - len(header))
        elif kind == 'aligned':
            header = [''] + _r_toks(h)
            rows = [aligned_row(h, l) for l in rl]; stars = [''] * len(rows)
            review.append(f'R output with blanks read by column position and made a table (blank cells where R '
                          f'printed nothing): {" ".join(header).strip()[:60]}; check each value is in its column')
        elif kind == 'matrix':
            header = [''] + _r_toks(h)
            n = len(header) - 1
            rows = [[' '.join(_r_toks(l)[:-n])] + _r_toks(l)[-n:] for l in rl]; stars = [''] * len(rows)
            review.append(f'R output read as a matrix and made a table: {" ".join(header).strip()[:60]}; check it')
        else:   # a named vector: names across the top, or one row per name when there are many
            names = _r_toks(h) + [x for l in rl[1::2] for x in _r_toks(l)]
            values = [x for l in rl[0::2] for x in _r_toks(l)]
            if len(names) <= S.VECTOR_WIDE_MAX:
                header = names; rows = [values]; stars = ['']
            else:
                header = ['Name', 'Value']; rows = [[a, b] for a, b in zip(names, values)]; stars = [''] * len(rows)
            review.append(f'R output read as a named vector and made a table: {" ".join(names)[:60]}; check it')
        if any(stars):
            header = header + ['Significance']
            rows = [r + [s_] for r, s_ in zip(rows, stars)]
        width = len(header)
        rows = [(r + [''] * width)[:width] for r in rows]
        # what follows: the R-squared line of a summary() becomes a sentence after the table
        rsq_el = cur if (kind == 'coef' and is_code(cur) and text(cur).strip().startswith('Multiple R-squared')) else None
        anchor = rsq_el.getnext() if rsq_el is not None else cur
        if anchor is None:
            anchor = new_p('', None, body[-1]) if body[-1].tag == qn('w:sectPr') else etree.SubElement(body, W_P)
        prev = e.getprevious()
        label = text(prev).strip() if is_code(prev) else ''
        lead = f'{lang} output as a table' if lang else 'Output as a table'
        if label.endswith(':') and len(label.split()) <= 3:
            if label != 'Coefficients:': lead += ', ' + label.rstrip(':')
            body.remove(prev)
        new_p(lead, None, anchor)
        t = doc.add_table(rows=1 + len(rows), cols=width); t.style = 'Table Grid'
        for j, c in enumerate(header):
            t.rows[0].cells[j].paragraphs[0].add_run(c).bold = True
        for i, r in enumerate(rows, 1):
            for j, v in enumerate(r): t.rows[i].cells[j].paragraphs[0].add_run(v)
        trpr = t.rows[0]._tr.get_or_add_trPr()
        etree.SubElement(trpr, qn('w:tblHeader')).set(qn('w:val'), 'true')
        tp = t._tbl.tblPr; look = tp.find(qn('w:tblLook'))
        if look is None: look = etree.SubElement(tp, qn('w:tblLook'))
        look.set(qn('w:firstRow'), '1'); look.set(qn('w:firstColumn'), '1')
        anchor.addprevious(t._tbl)
        notes.out_tables.add(t._tbl)
        if rsq_el is not None:
            vals = re.findall(r'-?\d*\.\d+|-?\d+', text(rsq_el))
            if len(vals) >= 2:
                new_p(f'Multiple R-squared {vals[0]}, adjusted R-squared {vals[1]}', None, anchor)
                body.remove(rsq_el)
        for x in [e] + lines: body.remove(x)
        made += 1
    if made and lang is None:
        review.append('program output recognized by its format as R\'s and made a table; name the course\'s '
                      'programming language in the house style (The course and its students, Programming language)')
    return made

# ------------------------------------------------------------------ spacing
def tidy_spacing(doc, code_id):
    '''Space after code blocks and tables as paragraph spacing, not empty paragraphs, which a
    screen reader announces as "blank". An empty paragraph stays only between two tables, where
    Word needs one.'''
    from docx.text.paragraph import Paragraph
    W_P, W_TBL = qn('w:p'), qn('w:tbl'); body = doc.element.body
    def style(e):
        ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
        return ps.get(qn('w:val')) if ps is not None else None
    def empty(e):
        return (e.tag == W_P and not ''.join(x.text or '' for x in e.iter(qn('w:t'))).strip()
                and not any(True for _ in e.iter(q('m', 'oMath'))) and e.find('.//' + qn('w:drawing')) is None)
    removed = 0
    for e in list(body.iterchildren()):
        if not empty(e): continue
        prv, nxt = e.getprevious(), e.getnext()
        if nxt is None or nxt.tag == qn('w:sectPr'): continue
        if prv is not None and prv.tag == W_TBL and nxt.tag == W_TBL: continue
        body.remove(e); removed += 1
    for e in body.iterchildren(W_P, W_TBL):
        nxt = e.getnext()
        if e.tag == W_P and style(e) == code_id and not (nxt is not None and nxt.tag == W_P and style(nxt) == code_id):
            Paragraph(e, doc).paragraph_format.space_after = Pt(12)
        if e.tag == W_TBL and nxt is not None and nxt.tag == W_P:
            Paragraph(nxt, doc).paragraph_format.space_before = Pt(12)
    return removed

# ------------------------------------------------------------------ large numbers
_ONES = ('zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen '
         'fifteen sixteen seventeen eighteen nineteen').split()
_TENS = ' ten twenty thirty forty fifty sixty seventy eighty ninety'.split(' ')

def _below_1000(n):
    h, r = divmod(n, 100); out = []
    if h: out.append(_ONES[h] + ' hundred')
    if r:
        if r < 20: out.append(_ONES[r])
        else:
            t, o = divmod(r, 10)
            out.append(_TENS[t] + (('-' if S.NUMBER_WORD_HYPHENS else ' ') + _ONES[o] if o else ''))
    return ' '.join(out)

def number_words(n):
    '''Exact whole numbers in words, without "and": 2413 -> two thousand four hundred thirteen.'''
    if n == 0: return 'zero'
    out = []
    for value, name in ((10 ** 12, 'trillion'), (10 ** 9, 'billion'), (10 ** 6, 'million'), (1000, 'thousand'), (1, '')):
        k, n = divmod(n, value)
        if k: out.append((_below_1000(k) if k < 1000 else number_words(k)) + (' ' + name if name else ''))
    return ' '.join(out)

APPROX_RE = re.compile(r'(?:\b(?:about|approximately|approx\.|around|roughly|nearly|almost|some|over|under|'
                       r'more than|less than|fewer than|close to)|[~≈∼])\s*$', re.I)

def number_said(whole, frac, dollar, in_table, approx=False):
    '''The number rule: None when the number is left as it is. approx: the text before says the
    number is approximate (about $170,800), so it takes a word for its magnitude (about 170.8
    thousand dollars) rather than exact words.'''
    if whole < 1000: return None
    if dollar and in_table and not frac:
        return f'${whole}'                                     # a table cell keeps its dollar sign: $34999
    if approx and not in_table:
        s = (f'{round(whole / 10 ** 6, 1):g} million' if whole >= 10 ** 6
             else f'{round(whole / 1000, 1):g} thousand')
    elif frac or in_table:
        s = f'{whole}{frac}'                                   # digits without the comma
    elif whole % 1000 == 0 and whole < 10 ** 6:
        k = whole // 1000                                      # 140 thousand; one thousand
        s = f'{number_words(k) if k < 10 else k} thousand'
    elif whole >= 10 ** 9 and whole % 10 ** 8 == 0:
        s = f'{whole / 10 ** 9:g} billion'
    elif whole >= 10 ** 6 and whole % 10 ** 5 == 0:
        s = f'{whole / 10 ** 6:g} million'
    elif S.NUMBER_RULE in ('words', True):
        s = number_words(whole)                                # two thousand four hundred thirteen
    else:
        s = f'{whole}'                                         # 'digits': 2413
    return s + (' dollars' if dollar else '')

NUM_RE = re.compile(r'(?<![\w.,$])(\$?)(\d{1,3}(?:,\d{3})+|\d{4,})(\.\d+)?(?![\w$]|,\d|\.\d)')

def number_pass(doc, code_id):
    '''Numbers of 1,000 or more outside code, equations, and R output tables. Records every change.'''
    W_P, W_TBL = qn('w:p'), qn('w:tbl'); body = doc.element.body
    where = ['the start']
    def style(e):
        ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
        return ps.get(qn('w:val')) if ps is not None else ''
    def fix_para(e, in_table):
        seen = False                       # text before this run: a number at the start is capitalized
        for t in e.iter(qn('w:t')):
            old = t.text or ''
            def rep(m):
                dollar, digits, frac = m.group(1), m.group(2), m.group(3) or ''
                whole = int(digits.replace(',', ''))
                if re.search(r'\b(?:pp?\.|pages?)\s*(?:\d+\s*[–-]\s*)?$', old[:m.start()], re.I):
                    stats_inc('page numbers left as digits'); return m.group(0)
                if not dollar and not frac and ',' not in digits and 1600 <= whole <= 2099:
                    stats_inc('possible years left as digits')
                    notes.changes.append((where[0], 'left as a year', m.group(0), m.group(0)))
                    return m.group(0)
                if in_table and ',' not in digits: return m.group(0)
                # A number in arithmetic (next to =, +, −, ×, /, < or >) stays digits, as in a table.
                sums = bool(re.search(r'[=+−×÷/<>≤≥]', old[max(0, m.start() - 3):m.start()] + old[m.end():m.end() + 3]))
                said = number_said(whole, frac, bool(dollar), in_table or sums, bool(APPROX_RE.search(old[:m.start()])))
                if said is None or said == m.group(0): return m.group(0)
                if re.search(r'[.!?]\s+$', old[:m.start()]) or (not seen and not old[:m.start()].strip()):
                    said = said[0].upper() + said[1:]                # a sentence starts with it
                notes.changes.append((where[0], 'number', m.group(0), said)); stats_inc('numbers rewritten')
                return said
            new = NUM_RE.sub(rep, old)
            if new != old: t.text = new
            seen = seen or bool(old.strip())
    for e in body.iterchildren(W_P, W_TBL):
        if e.tag == W_P:
            st = style(e)
            txt = ''.join(x.text or '' for x in e.iter(qn('w:t')))
            m = re.match(r'\s*Slides?\s+(\d+)(?:\s+to\s+(\d+))?', txt)
            if st.lower().startswith('heading') and m:
                where[0] = f'slide {m.group(1)}' + (f' to {m.group(2)}' if m.group(2) else '')
            if st == code_id: continue
            fix_para(e, False)
        elif e not in notes.out_tables:
            for p in e.iter(W_P): fix_para(p, True)

# ------------------------------------------------------------------ ranges and signs
_NUM = r'\$?−?(?:\d[\d,]*(?:\.\d+)?|\.\d+)%?k?'
# (kind, pattern, replacement): comparison signs and the tilde before a number, then ranges
SIGN_RULES = [
    ('sign', re.compile(r'(?:<=|≤)\s*(' + _NUM + r')(?=\s*(?:$|[),;:]|\.(?!\d)))'), r'\1 or less'),   # at the end: 34999 or less
    ('sign', re.compile(r'(?:>=|≥)\s*(' + _NUM + r')(?=\s*(?:$|[),;:]|\.(?!\d)))'), r'\1 or more'),
    ('sign', re.compile(r'(?:<=|≤)\s*(' + _NUM + r')(?![\w.])'), r'at most \1'),     # before a unit: at most 5 days
    ('sign', re.compile(r'(?:>=|≥)\s*(' + _NUM + r')(?![\w.])'), r'at least \1'),
    ('sign', re.compile(r'(?<![<\-=])<(?![-=<])\s*(' + _NUM + r')(?![\w.])'), r'less than \1'),
    ('sign', re.compile(r'(?<![\-=>])>(?![=>])\s*(' + _NUM + r')(?![\w.])'), r'greater than \1'),
    ('sign', re.compile(r'≠\s*(' + _NUM + r')(?![\w.])'), r'not equal to \1'),
    ('sign', re.compile(r'(?<=[\d)])\s*(?:~|∼|≈)\s*(' + _NUM + r')(?![\w.])'), r' is about \1'),   # 1 − 0.95 is about 0.40
    ('sign', re.compile(r'(?:~|∼|≈)\s*(' + _NUM + r')(?![\w.])'), r'about \1'),
    # a range: 18-44, 1822 – 1911, (1.28-3.00); not a date (2026-11-24), a name (COVID-19), or a
    # subtraction (a hyphen with spaces, or a minus sign)
    ('range', re.compile(r'(?<![\w.,$−–-])(\$?\d[\d,]*(?:\.\d+)?%?)(?:\s*–\s*|-)(\$?\d[\d,]*(?:\.\d+)?%?k?)(?![\w.]*[-–]\d)(?![\w])'), r'\1 to \2'),
]
ARROW_RE = re.compile(r'([↑↓⬆⬇])\s*([A-Za-z][\w-]*)?')

def signs_said(text, in_table, record, before=''):
    '''Ranges with "to", and comparison signs, the tilde, arrows and check marks as words, in one
    run of text (SIGNS_AS_WORDS). before: the paragraph's text before this run, read as context
    ("H1" before a check mark) but not changed. record(kind, before, after) lists each change.'''
    cut = len(before); full = before + text
    def in_sum(m, s):
        # A sign in a sentence with an equals sign (a sum or an equation in text) stays. The
        # sentence, not the paragraph: narration before it may hold an "x = 186" of its own.
        a = max(s.rfind(x, 0, m.start()) for x in ('. ', '? ', '! ', '; '))
        ends = [k for k in (s.find(x, m.end()) for x in ('. ', '? ', '! ', '; ')) if k >= 0]
        return not in_table and '=' in s[a + 1:min(ends) if ends else len(s)]
    def apply(rx, fn):
        return rx.sub(lambda m: m.group(0) if m.start() < cut else fn(m), full)
    for kind, rx, rep_ in SIGN_RULES:
        def sub(m, rep_=rep_, kind=kind, s=full):
            if kind == 'sign' and in_sum(m, s): return m.group(0)
            new = m.expand(rep_)
            if rep_.startswith(' is about'):
                # the sentence already has its verb ("the chance … is 1 − 0.95 to the power of 20
                # ≈ 0.64"): ", about 0.64", not a second "is"
                a = max(s.rfind(x, 0, m.start()) for x in ('. ', '? ', '! ', '; '))
                if re.search(r'\b(?:is|are|was|were)\b', s[a + 1:m.start()]):
                    new = ', about ' + m.group(1)
            if kind == 'range':
                a, b = m.group(1), m.group(2)          # $35-75k: $35k to $75k
                if b.startswith('$') and not a.startswith('$'): a = '$' + a
                if a.startswith('$') and not b.startswith('$'): b = '$' + b
                if b.endswith('k') and not a.endswith('k'): a += 'k'
                joiner = 'and' if re.search(r'\bbetween\s*$', full[:m.start()], re.I) else 'to'
                new = f'{a} {joiner} {b}'                 # between 16 and 35
            record(kind, m.group(0).strip(), new.strip()); return new
        full = apply(rx, sub)
    def arrow(m):
        new = ' to ' if m.group(0).strip() else 'to'
        record('arrow', m.group(0).strip(), 'to'); return new
    full = apply(re.compile(r'\s*→\s*'), arrow)
    words = {'↑': 'up', '⬆': 'up', '↓': 'down', '⬇': 'down'}
    def updown(m):
        new = (m.group(2) + ' ' if m.group(2) else '') + words[m.group(1)]
        record('arrow', m.group(0).strip(), new); return new
    if ARROW_RE.search(full[cut:]):
        full = apply(ARROW_RE, updown)
        full = full[:cut] + re.sub(r'\b(up|down)\s+(?=[A-Za-z])', r'\1, ', full[cut:])   # safety up, efficacy up
    def mark(m):
        yes = m.group(1) in '✓✔'
        hyp = re.search(r'\bH\d+[a-z]?\s*$', full[:m.start()])
        word = ('supported' if yes else 'not supported') if hyp else ('yes' if yes else 'no')
        after = full[m.end():]
        new = word + (',' if after[:1] == ' ' and re.match(r'\s*\w', after) and not yes else '')
        record('check mark', (full[max(0, m.start() - 3):m.start()] + m.group(0)).strip(), new); return new
    full = apply(re.compile(r'([✓✔✗✘])'), mark)
    return full[cut:]

def _paragraphs_by_slide(doc, code_id):
    '''[(slide label, [paragraphs])] for the body's prose paragraphs (not headings, code, or figure
    descriptions), grouped by the slide headings they fall under.'''
    W_P = qn('w:p'); out = [('the start', [])]
    for e in doc.element.body.iterchildren(W_P):
        ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
        st = ps.get(qn('w:val')) if ps is not None else ''
        txt = ''.join(x.text or '' for x in e.iter(qn('w:t')))
        if st.lower().startswith(('heading', 'title')):
            m = re.match(r'\s*Slides?\s+(\d+)(?:\s+to\s+(\d+))?', txt)
            if m: out.append((f'slide {m.group(1)}' + (f' to {m.group(2)}' if m.group(2) else ''), []))
            continue
        if st == code_id or (S.FIGURE_PREFIX.strip() and txt.startswith(S.FIGURE_PREFIX.strip())): continue
        out[-1][1].append(e)
    return out

SYMBOL_KEY_RE = re.compile(r'^\s*(\w{1,4}|min\([^)]{1,20}\))\s+:\s+(?=\S)')

def symbol_key_pass(doc, code_id):
    '''A symbol key typed with a spaced colon, "n : total number of observations", reads as the
    house style's key, "n means total number of observations"; the colon would be read aloud or
    dropped.'''
    for where, paras in _paragraphs_by_slide(doc, code_id):
        for e in paras:
            ts = [x for x in e.iter(qn('w:t'))]
            full = ''.join(x.text or '' for x in ts)
            m = SYMBOL_KEY_RE.match(full)
            if not m: continue
            for x in ts:
                if x.text and re.search(r'\s+:\s+', x.text):
                    x.text = re.sub(r'\s+:\s+', ' means ', x.text, count=1)
                    notes.changes.append((where, 'symbol key', full[:40], full[:m.end()].replace(' : ', ' means ').strip()))
                    stats_inc('symbol keys with a colon'); break

CASE_TOKEN = r"(?<![\w'’-])({})(?![\w'’-]|\.\w)"

def case_tokens(e, cls):
    '''Single letters standing alone in a paragraph's text (read across its runs, so "Y" before a
    subscript run "predicted" isn't one), leaving out a list of labels ("I, K, J, L", "I, K").'''
    full = ''.join(x.text or '' for x in e.iter(qn('w:t')))
    lists = [m.span() for m in re.finditer(r'\b[A-Z](?:,\s*[A-Z]\b)+', full)]
    for m in re.finditer(CASE_TOKEN.format(cls), full):
        if not any(a <= m.start(1) < b for a, b in lists): yield m

def letter_case_pass(doc, code_id):
    '''A letter used in both cases on one slide, as separate symbols (N samples of n observations),
    is said with its case: "capital N", "lowercase n" (rule F16). Not a, A, i, I (words), nor a
    programming language's name (R); not in code, equations or figure descriptions.'''
    skip = {'a', 'A', 'i', 'I'} | {l for l in S.CODE_LANGUAGES if len(l) == 1}
    for where, paras in _paragraphs_by_slide(doc, code_id):
        found = set()
        for e in paras:
            found |= {m.group(1) for m in case_tokens(e, '[A-Za-z]')}
        both = {c for c in found if c.lower() in found and c.upper() in found and c not in skip
                and c.lower() not in skip and c.upper() not in skip}
        if not both: continue
        cls = '[' + ''.join(sorted(both)) + ']'
        for e in paras:
            ts = [x for x in e.iter(qn('w:t'))]
            starts, pos = [], 0
            for x in ts: starts.append(pos); pos += len(x.text or '')
            for m in reversed(list(case_tokens(e, cls))):
                k = max(i for i, st in enumerate(starts) if st <= m.start(1))
                if m.end(1) > starts[k] + len(ts[k].text or ''): continue      # split across runs
                off = m.start(1) - starts[k]
                word = ('capital ' if m.group(1).isupper() else 'lowercase ') + m.group(1)
                ts[k].text = ts[k].text[:off] + word + ts[k].text[off + 1:]
        notes.changes.append((where, 'letter case', '/'.join(sorted(both)), ', '.join(f'capital {c.upper()}, lowercase {c.lower()}' for c in sorted({c.lower() for c in both}))))
        stats_inc('letters said with their case', len({c.lower() for c in both}))

def signs_pass(doc, code_id):
    '''Ranges and signs as words in the companion's sentences and tables; headings, code, equations
    and R output tables are left alone. Records every change.'''
    W_P, W_TBL = qn('w:p'), qn('w:tbl'); body = doc.element.body
    where = ['the start']
    def style(e):
        ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
        return ps.get(qn('w:val')) if ps is not None else ''
    def record(kind, before, after):
        notes.changes.append((where[0], kind, before, after)); stats_inc('ranges and signs as words')
    def fix_para(e, in_table):
        seen = ''                                  # the paragraph's text before this run
        for t in e.iter(qn('w:t')):
            old = t.text or ''
            if re.search(r'[<>≤≥≠~∼≈→↑↓⬆⬇✓✔✗✘]|\d\s*[-–]\s*\$?\d', old):
                new = signs_said(old, in_table, record, seen)
                if new != old: t.text = new
            seen += t.text or ''
    for e in body.iterchildren(W_P, W_TBL):
        if e.tag == W_P:
            st = style(e)
            txt = ''.join(x.text or '' for x in e.iter(qn('w:t')))
            m = re.match(r'\s*Slides?\s+(\d+)(?:\s+to\s+(\d+))?', txt)
            if st.lower().startswith(('heading', 'title')):
                if m: where[0] = f'slide {m.group(1)}' + (f' to {m.group(2)}' if m.group(2) else '')
                continue
            if st == code_id: continue
            fix_para(e, False)
        elif e not in notes.out_tables:
            for p in e.iter(W_P): fix_para(p, True)

# ------------------------------------------------------------------ code markers
def in_label_re():
    '''A slide's own label before code ("In R:", "In Python:") for the course's languages; None if the
    house style names none.'''
    langs = '|'.join(re.escape(l) for l in S.CODE_LANGUAGES)
    return re.compile(rf'^\s*in (?:{langs})\s*[,:]?\s*$', re.I) if langs else None

def add_code_markers(doc, code_id):
    '''Begin before each run of Code paragraphs; End after it when plain text follows
    (not before a figure, an equation, a heading or a table).'''
    W_P, W_TBL = qn('w:p'), qn('w:tbl')
    def style_of(e):
        ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
        return ps.get(qn('w:val')) if ps is not None else 'Normal'
    def text_of(e): return ''.join(x.text or '' for x in e.iter(qn('w:t')))
    def has_math(e): return any(True for _ in e.iter(q('m', 'oMath')))
    def is_code(e): return e.tag == W_P and style_of(e) == code_id
    def empty(e): return e.tag == W_P and not text_of(e).strip() and not has_math(e)
    def needs_end(e):
        if e is None or e.tag == W_TBL: return False
        st = style_of(e)
        if st.lower().startswith(('heading', 'title')): return False
        t = text_of(e).strip()
        if S.FIGURE_PREFIX.strip() and t.startswith(S.FIGURE_PREFIX.strip()): return False
        if not t and has_math(e): return False                 # an equation
        return bool(t)
    def marker(text):
        p = etree.Element(W_P); ppr = etree.SubElement(p, qn('w:pPr'))
        ps = etree.SubElement(ppr, qn('w:pStyle')); ps.set(qn('w:val'), code_id)
        r = etree.SubElement(p, qn('w:r')); t = etree.SubElement(r, qn('w:t')); t.text = text
        return p
    els = [e for e in doc.element.body if e.tag in (W_P, W_TBL)]
    in_label = in_label_re()
    i = nb = ne = 0
    while i < len(els):
        if not is_code(els[i]): i += 1; continue
        j = i
        while j + 1 < len(els) and (is_code(els[j + 1]) or (empty(els[j + 1]) and j + 2 < len(els) and is_code(els[j + 2]))):
            j += 1
        prev = els[i].getprevious()
        while prev is not None and prev.tag == W_P and empty(prev): prev = prev.getprevious()
        if in_label and prev is not None and prev.tag == W_P and in_label.match(text_of(prev)):
            prev.getparent().remove(prev)                    # the slide's own "In R:" label: the marker replaces it
        els[i].addprevious(marker(S.CODE_MARKERS[0])); nb += 1
        k = j + 1
        while k < len(els) and empty(els[k]): k += 1
        if needs_end(els[k] if k < len(els) else None):
            els[j].addnext(marker(S.CODE_MARKERS[1])); ne += 1
        i = j + 1
    return nb, ne

# ------------------------------------------------------------------ the house style
# The converter reads a filled-in copy of guide/house-style-template.md: its entries (### headings)
# and fields (- **My choice:** ...). Each entry the converter uses is matched against the wording
# of the template's options; *default* takes the entry's Default field, read the same way; *not
# applicable* keeps the built-in value. What was read is printed; a choice that can't be matched,
# or that the converter can't do yet, keeps the built-in value and is flagged in the review list.
HOUSE_STYLE_NAME = 'house-style.md'     # looked for beside the deck and in the folders above it

def find_house_style(deck):
    '''The nearest house-style.md: in the deck's folder, then each folder above it.'''
    d = os.path.dirname(os.path.abspath(deck))
    while True:
        p = os.path.join(d, HOUSE_STYLE_NAME)
        if os.path.isfile(p): return p
        up = os.path.dirname(d)
        if up == d: return None
        d = up

def parse_house_style(text):
    '''{entry heading: {field name: text}}, fields as written (continuation lines included).'''
    entries, entry, field = {}, None, None
    for line in text.split('\n'):
        if line.startswith('### '):
            entry = line[4:].strip(); entries[entry] = {}; field = None; continue
        if line.startswith(('## ', '# ')) or line.strip() == '---':
            entry = field = None; continue
        if entry is None: continue
        m = re.match(r'^- \*\*([^*]+?):\*\*\s*(.*)$', line)
        if m:
            field = m.group(1).strip(); entries[entry][field] = m.group(2).strip(); continue
        if field is not None and line.strip():
            entries[entry][field] += '\n' + line.strip()
    return entries

def _plain(t):
    '''A field's text without Markdown emphasis or code marks, on one line.'''
    return ' '.join(re.sub(r'[*`]|(?<!\w)_|_(?!\w)', '', t).split())

def _hs_language(t, set_):
    m = re.search(r'\b(american|british|canadian|australian|new zealand|irish|scottish|indian|south african)\b', t, re.I)
    tags = {'american': 'en-US', 'british': 'en-GB', 'canadian': 'en-CA', 'australian': 'en-AU', 'new zealand': 'en-NZ',
            'irish': 'en-IE', 'scottish': 'en-GB', 'indian': 'en-IN', 'south african': 'en-ZA'}
    if m: set_('LANGUAGE', tags[m.group(1).lower()]); return True
    tag = re.search(r'\b([a-z]{2,3}-[A-Z]{2})\b', t)
    if tag: set_('LANGUAGE', tag.group(1)); return True
    return bool(re.match(r'none\b', t, re.I))          # the template's default: no choice, built-in kept

def _hs_quotes(t, set_):
    ok = False
    if re.search(r'minimum|minimi[sz]|avoid|remov|none in the companion|no quote', t, re.I): set_('REMOVE_QUOTES', True); ok = True
    elif re.search(r'\b(curly|straight)\b|\bmatch(es)? the surrounding', t, re.I): set_('REMOVE_QUOTES', False); ok = True
    if re.search(r'colons?\b[^.;]{0,60}\b(become|turn\w*|changed?)\b[^.;]{0,25}comma|colons?\b[^.;]{0,40}\bdropped|turn them into commas', t, re.I):
        set_('COLONS_TO_COMMAS', True); return ok
    if re.search(r'\bkeep (the |them|colons)|colons (are |stay |remain )?kept', t, re.I):
        set_('COLONS_TO_COMMAS', False); return ok
    return False

def _hs_numbers(t, set_):
    if re.search(r'exact (whole )?numbers?\b[^.;]{0,30}\bin words|written out in words', t, re.I): set_('NUMBER_RULE', 'words')
    elif re.search(r'\b(without|no) (thousands )?commas|digits without', t, re.I): set_('NUMBER_RULE', 'digits')
    elif re.search(r'digits with commas|leave (all )?numbers as', t, re.I): set_('NUMBER_RULE', 'off')
    else: return False
    if re.search(r'\b(twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety)-(one|two|three|four|five|six|seven|eight|nine)\b', t, re.I):
        set_('NUMBER_WORD_HYPHENS', True)
    return True

def _hs_code(t, set_, raw):
    m = re.search(r'\bBegin ([^.]{0,30}?)code block\.', raw, re.I)
    if m:
        lang = m.group(1)
        set_('CODE_MARKERS', (f'Begin {lang}code block.', f'End {lang}code block.')); return True
    if re.search(r'\bheading', t, re.I): return 'a heading for each code block is not built yet; spoken markers are used'
    return False

def _hs_output(t, set_):
    if re.search(r'\bboth\b', t, re.I):
        set_('OUTPUT_TABLES', True); return 'output both as code and as a table is not built yet; a table is made'
    if re.search(r'(keep|kept|stays?|left|leave)( it| them)? as code', t, re.I): set_('OUTPUT_TABLES', False); return True
    if re.search(r'real table|becomes? a table|as a table', t, re.I): set_('OUTPUT_TABLES', True); return True
    return False

def _hs_headings(t, set_):
    ok = False
    if re.search(r'only at section', t, re.I):
        set_('SLIDE_HEADINGS', False); ok = 'headings only at section breaks is not built yet; slide titles are headings where they change'
    elif re.search(r'only where the title changes|where the title changes|when the title changes', t, re.I):
        set_('SLIDE_HEADINGS', False); ok = True
    elif re.search(r'every slide|each slide|numbered heading', t, re.I):
        set_('SLIDE_HEADINGS', True); ok = True
    if re.search(r'whenever (the|a) title (repeats|is repeated)|every run of (slides with )?the same title|all slides with the same title', t, re.I):
        set_('BUILD_JOIN', 'same title')
    elif re.search(r'never share|no ranges|builds? included', t, re.I):
        set_('BUILD_RANGES', False)
    elif re.search(r'\bbuild|keeps everything', t, re.I):
        set_('BUILD_RANGES', True); set_('BUILD_JOIN', 'all kept')
    return ok

def _hs_figures(t, set_, raw):
    if re.search(r'no marker|no lead word|without a marker|^none\b', t, re.I): set_('FIGURE_PREFIX', ''); return True
    m = re.search(r'(?<![\w])([A-Z][A-Za-z]*(?: [A-Za-z]+)?[.:])(?=[\s,]|$)', raw)
    if m: set_('FIGURE_PREFIX', m.group(1) + ' '); return True
    if re.search(r'\bheading', t, re.I): return 'a heading for each figure is not built yet; Figure. is used'
    return False

def _hs_notes(t, set_):
    if re.search(r'leave (them )?out|left out|not included|omit|^none\b|^no\b', t, re.I): return True
    if re.search(r'includ', t, re.I): return 'speaker notes in the companion are not built yet; they are left out'
    return False

def _hs_short_math(t, set_):
    ok = False
    if re.search(r'only single symbols?', t, re.I): set_('SHORT_MATH', 'single symbol'); ok = True
    elif re.search(r'symbol or two', t, re.I): set_('SHORT_MATH', 'symbol or two'); ok = True
    for clause in re.split(r'[;.](?:\s|$)', t):
        if not re.search(r'subscript|superscript|×|times sign', clause, re.I): continue
        if re.search(r'as on the slide|unchanged|as symbols', clause, re.I): v = False
        elif re.search(r'words|\bsub\b|written as', clause, re.I): v = True
        else: continue
        if re.search(r'subscript', clause, re.I): set_('SUBSCRIPTS_AS_WORDS', v)
        if re.search(r'superscript', clause, re.I): set_('SUPERSCRIPTS_AS_WORDS', v)
        if re.search(r'×|times sign|\btimes\b', clause, re.I): set_('TIMES_AS_WORD', v)
        ok = True
    flags = []
    if re.search(r'greek letters? typed as (ordinary )?text[^.;]{0,40}\bbecomes? words|greek letters?[^.;]{0,40}become words too', t, re.I):
        flags.append('Greek letters typed as text written as words')
    if re.search(r'(signs|ranges)[^.;]{0,40}as on the slide', t, re.I): set_('SIGNS_AS_WORDS', False); ok = True
    elif re.search(r'(comparison signs|ranges)[^.;]{0,80}\b(as words|with to)|\bwritten as words, and ranges|ranges (are )?written with to', t, re.I):
        set_('SIGNS_AS_WORDS', True); ok = True
    if flags: return ok and ('not built yet, so done by hand: ' + '; '.join(flags))
    return ok

def _hs_lists(t, set_):
    if re.search(r'real (bulleted )?lists|bulleted lists', t, re.I): set_('REAL_BULLETS', True); return True
    if re.search(r'plain paragraphs', t, re.I):
        set_('REAL_BULLETS', False); return 'plain paragraphs are not built; bullets are written as indented paragraphs'
    if re.search(r'\bindent', t, re.I): set_('REAL_BULLETS', False); return True
    return False

def _hs_labels(t, set_):
    if re.search(r'line breaks|keep|separate', t, re.I) and not re.search(r'\bjoin(ed)? them|labels joined', t, re.I):
        set_('JOIN_LABELS', False); return 'a symbol and its meaning are still joined with means (not a setting yet)'
    if re.search(r'\bjoin', t, re.I): set_('JOIN_LABELS', True); return True
    return False

def _hs_palette(t, set_, raw):
    pal = {}
    for line in raw.split('\n'):
        cells = [c.strip() for c in line.strip().strip('|').split('|')] if line.strip().startswith('|') else []
        hexes = [h.upper() for c in cells[1:] for h in re.findall(r'#([0-9A-Fa-f]{6})\b', c)]
        if cells and hexes and cells[0].lower() not in ('element', ''): pal[hexes[0]] = _plain(cells[0])
    if pal: set_('TABLE_PALETTE', pal); return True
    if '__' in raw: return 'not filled in (no fill colors given); color-coded cells are judged without it'
    return bool(re.match(r'none\b', t, re.I))

LANGUAGE_NAMES = ('Python', 'Stata', 'SAS', 'SPSS', 'Julia', 'MATLAB', 'JavaScript', 'SQL')

def _hs_programming(t, set_, raw):
    if re.match(r'(none|no code)\b', t, re.I): set_('CODE_LANGUAGES', ()); return True
    found = [m.group(0) for m in re.finditer(r'(?<![\w-])R(?![\w-])|\b(?:' + '|'.join(LANGUAGE_NAMES) + r')\b', raw, re.I)
             if m.group(0) == 'R' or m.group(0).lower() != 'r']
    names = []
    for f in found:
        canon = 'R' if f == 'R' else next(n for n in LANGUAGE_NAMES if n.lower() == f.lower())
        if canon not in names: names.append(canon)
    if names: set_('CODE_LANGUAGES', tuple(names)); return True
    return False

def _hs_reading(t, set_):
    if re.search(r'clearspeak', t, re.I):
        return 'short math is written in mathspeech.py\'s own conventions; ClearSpeak (with MathCAT) is planned after release 1.0'
    return True

def _hs_screen_reader(t, set_):
    if re.match(r'no\b', t, re.I): return 'the course expects no student using a screen reader; the companion entries may not apply'
    return True

# entry heading (lowercase) -> reader(text, set_[, raw]); the other entries guide descriptions and slide text
HOUSE_STYLE_ENTRIES = {
    'students who use a screen reader': _hs_screen_reader,
    'programming language': _hs_programming,
    'spelling variety': _hs_language,
    'quote marks and colons': _hs_quotes,
    'large numbers': _hs_numbers,
    'reading structure aloud': _hs_reading,
    'code in the companion document': _hs_code,
    'program output that is a table': _hs_output,
    'slide numbers and headings': _hs_headings,
    'figures in the companion document': _hs_figures,
    'speaker notes in the companion document': _hs_notes,
    "short math and signs in the companion's text": _hs_short_math,
    'lists and bullets': _hs_lists,
    'labels and values': _hs_labels,
    'table palette': _hs_palette,
}
HOUSE_STYLE_OTHER = {'course level', 'prior knowledge', 'preferred terms and synonyms to avoid',
                     'terms for disability and assistive technology', 'symbols, signs, and numbers',
                     'punctuation and notation in visible slide text', 'greek letters and other symbols in slide text',
                     'abbreviations and units', 'letter case', 'code shown on slides',
                     'plot colors', 'images from popular culture'}

def read_house_style(path):
    '''A Settings from a filled-in house style. Its read_notes say what each entry set; its
    read_flags list choices that couldn't be read or aren't built (the built-in value is kept).'''
    st = Settings(); st.read_from = path
    entries = parse_house_style(open(path, encoding='utf-8').read())
    seen = set()
    for name, fields in entries.items():
        key = name.lower().replace('’', "'")
        seen.add(key)
        reader = HOUSE_STYLE_ENTRIES.get(key)
        if reader is None:
            if key not in HOUSE_STYLE_OTHER:
                st.read_flags.append(f'house style: entry "{name}" is not one of the template\'s; not read')
            continue
        raw = fields.get('My choice', fields.get('My course', ''))
        t = _plain(raw)
        how = ''
        if re.fullmatch(r'_*|\W*', t):
            st.read_flags.append(f'house style: "{name}" is not filled in; the default is used'); how = 'default (not filled in)'
        elif re.fullmatch(r'not applicable\W*', t, re.I):
            st.read_notes.append(f'{name}: not applicable (built-in values kept)'); continue
        elif re.fullmatch(r'default\W*', t, re.I):
            how = 'default'
        if how:
            raw = fields.get('Default', ''); t = _plain(raw)
        sets = {}
        def set_(k, v): setattr(st, k, v); sets[k] = v
        args = (t, set_, raw) if reader in (_hs_code, _hs_figures, _hs_palette, _hs_programming) else (t, set_)
        got = reader(*args)
        if got is False and how != 'default' and re.match(r'default\b', t, re.I):
            raw = fields.get('Default', ''); t = _plain(raw); how = 'default'   # "default, ..." with more text
            got = reader(*((t, set_, raw) if reader in (_hs_code, _hs_figures, _hs_palette, _hs_programming) else (t, set_)))
        said = ', '.join(f'{k} = {v!r}' for k, v in sets.items()) or 'no converter setting'
        if got is False:
            for k in sets: setattr(st, k, getattr(Settings, k))   # nothing half-read is used
            sets.clear()
            st.read_flags.append(f'house style: "{name}" could not be read ("{t[:60]}…"); the built-in value is kept, so check the document')
            said = 'not read; built-in values kept'
        elif isinstance(got, str):
            st.read_flags.append(f'house style: "{name}": {got}')
        st.read_notes.append(f'{name}{" (" + how + ")" if how else ""}: {said}')
    for key in HOUSE_STYLE_ENTRIES:
        if key not in seen:
            st.read_flags.append(f'house style: no entry "{key}"; the built-in value is used')
    return st

# ------------------------------------------------------------------ main
def main():
    ap = argparse.ArgumentParser(description='Turn a remediated .pptx into a text-only companion document (.docx).')
    ap.add_argument('deck', help='the remediated .pptx')
    ap.add_argument('-o', '--out', help='write the companion here instead of <deck>.docx (no copy in _snapshots/)')
    ap.add_argument('--changes', help='write the list of every number, sign, symbol and label rewritten to this CSV file '
                                      '(default: <name>_changes.csv beside the generated copy)')
    ap.add_argument('--house-style', default='auto', metavar='FILE',
                    help='a filled-in house style (default: the nearest house-style.md beside the deck or in a '
                         'folder above it; "none": the built-in values, the template\'s defaults)')
    args = ap.parse_args()
    convert(args.deck, args.out, args.changes, house_style=args.house_style)

def convert(deck, out=None, changes=None, settings=None, house_style='auto'):
    '''Convert one deck. out: write only this .docx (no copy in _snapshots/); changes: where to
    write the change list (default: beside the generated copy); settings: a Settings to use as it is;
    otherwise house_style: a filled-in house style to read, 'auto' for the nearest house-style.md
    (find_house_style), or None or 'none' for the built-in values. Can be called more than once:
    each call starts a new document and review list.'''
    global S, notes
    # 0. The settings: given, read from the course's house style, or the built-in values.
    if settings is None:
        if house_style == 'auto': house_style = find_house_style(deck)
        settings = read_house_style(house_style) if house_style and house_style != 'none' else Settings()
    S = settings
    review.clear(); review.extend(S.read_flags)
    prs = Presentation(deck)
    base = os.path.splitext(deck)[0]
    # 1. The slides to convert: hidden slides are skipped and not numbered, as in the PDF.
    all_slides = list(prs.slides)
    hidden = [i + 1 for i, s in enumerate(all_slides) if ooxml.is_hidden(s)]
    if hidden:
        review.append(f'hidden slides skipped and not numbered, as in the exported PDF: {", ".join(map(str, hidden))}')
    slides = [s for s in all_slides if not ooxml.is_hidden(s)]
    # 2. The document's title: the deck's Title property, else the title slide's "Week N" line.
    ts = slides[0] if slides and is_title_slide(slides[0]) else None
    title = prs.core_properties.title or ''
    if not title and ts is not None:            # no Title property: the title slide's "Week N: ..." line
        title = next((l for ls in title_slide_lines(ts) for l in ls if re.match(r'week\s*\d', l, re.I)), '')
        if title: review.append(f'no Title property in the deck; document title taken from the title slide: "{title}"')
    title = title or os.path.basename(base)
    notes = Notes(title)
    if ts is not None and not S.SLIDE_HEADINGS: front_matter(ts, title)   # else under the title slide's heading
    # 3. Section headings come from repeated agenda slides (S.AGENDA_RE); see agenda_plan().
    agendas = [i for i, s in enumerate(slides) if s.shapes.title is not None and S.AGENDA_RE.match(s.shapes.title.text_frame.text)]
    plan = agenda_plan(slides, agendas)
    early = plan.pop('early', None)
    if early:
        at, name, rest = early
        if at is None:
            review.append(f'section "{name}" is listed in the agenda, but no agenda slide opens it; add its heading above its first slide')
        else:
            review.append(f'slide {at + 1}: section "{name}" has no agenda slide of its own; its heading is placed above this slide (check)')
        for r in rest:
            review.append(f'section "{r}" is listed in the agenda, but no agenda slide opens it; add its heading above its first slide')
    has_sections = any(k == 'section' for k, _ in plan.values())
    # Without agendas, slides titled "Part 1: ..." (two or more) head the slides after them.
    parts = [] if has_sections else [i for i, s in enumerate(slides)
                                     if s.shapes.title is not None and S.PART_RE.match(s.shapes.title.text_frame.text)]
    if len(parts) < 2: parts = []
    title_level = 3 if has_sections or parts else 2   # slide titles sit under the section headings
    in_section = False                          # slides before the first section sit at level 2
    lists = []                                  # (slide number, items) for agendas written in full
    run = None                                  # the heading the last slide wrote: a build can join it
    # 4. Each slide in turn: its heading, then its shapes in reading order (walk), then any
    #    narration left over; a build that only adds to the slide before shares its heading.
    for i, s in enumerate(slides):
        n = i + 1                               # the slide's page in the exported PDF
        where = f'slide {n}'
        notes.new_slide(where); notes.slide = s
        if early and early[0] == i:
            h = clean_title(early[1])
            notes.doc.add_heading(h, level=2); notes.section_heading = h; in_section = True
        t_el = s.shapes.title._element if s.shapes.title is not None else None
        tt = ' '.join(s.shapes.title.text_frame.text.replace('\x0b', ' ').split()) if t_el is not None else ''
        # Repeats are skipped only within a build: a slide with the slide before's title (or both
        # untitled). Under a new title, a repeated line is kept, or the new slide loses it
        # (an equation, or a symbol's meaning, repeated on a new slide).
        notes.same_title = norm_title(tt) == notes.prev_title_norm
        notes.prev_title_norm = norm_title(tt)
        agenda, sec_name = plan.get(i, (None, None))   # 'first', 'section', 'intro', 'closing'
        if agenda == 'section' and not sec_name:
            review.append(f'{where}: agenda slide with no matching section name')
        elif agenda == 'section' and sec_name == notes.section_heading:
            review.append(f'{where}: this agenda shows the same section in bold as the agenda before ("{sec_name}"); check the bold in the deck')
        if i == 0 and ts is not None:
            if S.SLIDE_HEADINGS:                  # title slide: "Slide 1: " and its title, then its other lines
                tl = ', '.join(' '.join(p.text.replace('\x0b', ' ').split()) for p in s.shapes.title.text_frame.paragraphs
                               if p.text.strip()) if t_el is not None else ''
                notes.doc.add_heading(slide_heading(1, 1, tl), level=2); stats_inc('slide headings')
                front_matter(ts, title, skip=t_el, keep_all=True)
            # Everything else on the title slide (pictures, groups, tables, charts, equations) goes
            # through walk() like any slide's; its text boxes are front matter, written above.
            written = {str(sh.shape_id) for sh in s.shapes if sh.has_text_frame}
            walk(s.shapes._spTree, where, t_el, skip=written)
            flush_label(); flush_symbol(); flush_number()
            run = None; continue                # the document title and front matter
        if not S.SLIDE_HEADINGS:
            # the earlier format: agendas as before, titles as headings only when they change
            if agenda in ('closing', 'intro'): continue
            if agenda == 'first':
                notes.doc.add_heading(clean_title(tt) or "Today's agenda", level=2)
                for lvl, t in agenda_items(s):
                    ap_ = notes.doc.add_paragraph(clean_text(t))
                    if lvl: ap_.paragraph_format.left_indent = Pt(9 * min(lvl, 4))
                notes.last_title = None; continue
            if agenda == 'section':
                if sec_name:
                    h = clean_text(sec_name)
                    notes.doc.add_heading(h, level=2); notes.section_heading = h
                notes.last_title = None; continue
            if t_el is not None and not is_decorative(t_el) and tt and tt != notes.last_title:
                emit = True
                if notes.section_heading:
                    a, b = norm_title(tt), norm_title(notes.section_heading)
                    if a == b:
                        emit = False; stats_inc('titles same as section heading dropped')
                    elif close_titles(tt, notes.section_heading):
                        review.append(f'{where}: slide title "{tt}" closely matches the section heading "{notes.section_heading}"; keep both?')
                    notes.section_heading = None
                if emit:
                    notes.doc.add_heading(clean_title(tt), level=title_level); stats_inc('slide-title headings')
                notes.last_title = tt
        else:
            # every slide gets a numbered heading, its title as on the slide (repeats included)
            if agenda == 'section' and sec_name:
                h = clean_title(sec_name)
                notes.doc.add_heading(h, level=2); notes.section_heading = h; in_section = True
            if i in parts: in_section = True
            level = 2 if i in parts or not in_section else title_level
            hp = notes.doc.add_heading(slide_heading(n, n, tt), level=level)
            stats_inc('slide headings')
            if not tt: review.append(f'{where}: no slide title; the heading is the slide number alone')
            if agenda is not None:
                # An agenda whose list was written in full before is one line; otherwise the list.
                its = [t for _, t in agenda_items(s)]
                m = next((k for k, l in reversed(lists) if l == its), None)
                if m is not None and agenda != 'first':
                    line = S.AGENDA_REPEAT_FMT.format(title=clean_title(tt), n=m)
                    if agenda == 'section' and sec_name: line += S.AGENDA_NEXT_FMT.format(section=clean_title(sec_name))
                    notes.doc.add_paragraph(line + '.'); stats_inc('repeated agendas as one line')
                    run = None; continue
                lists.append((n, its))
        g = grid_table(s, t_el) if S.GRID_TABLES else None
        if g is not None: notes.grid = (g[0], {id(e) for e in g[1]})
        if g is None and S.GRID_FLAG and looks_like_grid(s, t_el):
            review.append(f'{where}: text laid out in rows and columns; it may read better as a table in the companion (make it one by hand, or ask your assistant)')
        collect_figures(s)                      # described figures, for labels laid over them
        walk(s.shapes._spTree, where, t_el)     # write the slide's shapes in reading order
        flush_label(); flush_symbol(); flush_number()
        if notes.prefix and place_trailing_narration(where): pass
        elif notes.prefix:
            review.append(f'{where}: narration "{notes.prefix}" had nothing after it on the slide')
            notes.doc.add_paragraph(notes.prefix); notes.prefix = ''
        if S.SLIDE_HEADINGS:
            same_title = (agenda is None and run is not None and tt and run['last'] == n - 1
                          and norm_title(tt) == norm_title(run['title']))
            # A build: everything on the slide before is on this one (a table may have filled in).
            shared = notes.this_slide & notes.prev_slide
            build = shared and not (notes.prev_slide - notes.this_slide - notes.tables_filled)
            if S.BUILD_JOIN == 'same title': build = True
            if same_title and shared and not build:
                review.append(f'{where}: same title as the slide before, but not a build (some of that slide isn\'t on this one), so it has its own heading; if it is a build, join the headings')
            if S.BUILD_RANGES and same_title and build:
                drop_filled_tables()                      # the table appears once, complete
                hp._p.getparent().remove(hp._p)           # a build: its additions go under one heading
                run['last'] = n; run['p'].text = slide_heading(run['first'], n, run['title'])
                stats_inc('slide headings', -1); stats_inc('build slides joined to the heading before')
            else:
                run = {'p': hp, 'first': n, 'last': n, 'title': tt} if agenda is None else None
    # 5. Passes over the whole document: output as tables, code markers, spacing, numbers.
    if S.OUTPUT_TABLES:
        notes.stats['output tables'] = output_tables(notes.doc, notes.code_style_id)
    nb, ne = add_code_markers(notes.doc, notes.code_style_id)
    notes.stats['code blocks marked'] = nb; notes.stats['code end markers'] = ne
    notes.stats['empty paragraphs removed'] = tidy_spacing(notes.doc, notes.code_style_id)
    if S.SIGNS_AS_WORDS: signs_pass(notes.doc, notes.code_style_id)
    symbol_key_pass(notes.doc, notes.code_style_id)
    letter_case_pass(notes.doc, notes.code_style_id)
    if S.NUMBER_RULE not in ('off', False): number_pass(notes.doc, notes.code_style_id)
    # 6. Save: the generated copy in _snapshots/, and <deck>.docx unless an edited one exists.
    if out:
        notes.doc.save(out); print('wrote', out); saved = out
    else:
        snap = os.path.join(os.path.dirname(os.path.abspath(deck)), '_snapshots')
        os.makedirs(snap, exist_ok=True)
        gen = os.path.join(snap, os.path.basename(base) + '_generated.docx')
        notes.doc.save(gen); print('wrote', gen); saved = gen
        master = base + '.docx'
        if os.path.exists(master):
            print(f'NOT overwritten: {master} exists (the edited master). Compare with Review > Compare.')
        else:
            shutil.copyfile(gen, master); print('wrote', master)
    # 7. Report: the house style read, counts, the review list (things to check by hand), every
    #    number, sign, symbol and label rewritten. Printed, and saved beside the generated copy
    #    (<name>_report.txt, and the changes as <name>_changes.csv) so they can be checked later.
    lines = []
    def say(t): print(t); lines.append(t)
    if S.read_from:
        say(f'house style: {S.read_from}')
        for r in S.read_notes: say(f'  - {r}')
    else:
        say('house style: none; the built-in values (the template\'s defaults)')
    for k, v in notes.stats.items(): say(f'  {k}: {v}')
    # Code is recognized by its font: say which fonts counted, so a deck's code font can be checked.
    say('  fonts read as code: ' + (', '.join(sorted(notes.code_fonts)) if notes.code_fonts else
        'none (if the deck has code, check its font is monospace, or add the font to MONO)'))
    # The same flag on several slides is listed once, with every slide it came from.
    groups, order = {}, []
    for r in review:
        w, k = r.split(': ', 1) if r.startswith('slide ') and ': ' in r else (None, r)
        if k not in groups: groups[k] = []; order.append(k)
        if w and w not in groups[k]: groups[k].append(w)
    uniq = []
    for k in order:
        ws = groups[k]
        if not ws: uniq.append(k)
        elif len(ws) == 1: uniq.append(f'{ws[0]}: {k}')
        else: uniq.append('slides ' + ', '.join(w.split()[-1] for w in ws) + f': {k}')
    say('review:' if uniq else 'review: nothing flagged')
    for r in uniq: say(f'  - {r}')
    if notes.changes:
        say(f'numbers, signs, symbols and labels rewritten for listening, or left as possible years ({len(notes.changes)}; check each):')
        for w, kind, before, after in notes.changes: say(f'  - {w}, {kind}: {before} -> {after}')
    stem = os.path.splitext(saved)[0]
    with open(stem + '_report.txt', 'w', encoding='utf-8') as fh:
        fh.write(f'{os.path.basename(deck)} -> {os.path.basename(saved)}\n' + '\n'.join(lines) + '\n')
    print('wrote', stem + '_report.txt')
    import csv
    changes = changes or stem + '_changes.csv'
    with open(changes, 'w', newline='', encoding='utf-8') as fh:
        cw = csv.writer(fh); cw.writerow(['where', 'kind', 'before', 'after']); cw.writerows(notes.changes)
    print('wrote', changes)

if __name__ == '__main__':
    main()
