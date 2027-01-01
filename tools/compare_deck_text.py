#!/usr/bin/env python3
'''
compare_deck_text.py -- compare the words of a deck with its Word companion, or with another copy.

Checks on a finished file can't see a sentence that isn't there. This reads both files with a small
reader of its own, apart from the converter's, so a mistake in the converter doesn't hide itself.
It reports; it changes nothing.

Usage:
    python3 compare_deck_text.py lecture.pptx lecture.docx      # the deck and its companion
    python3 compare_deck_text.py untouched.pptx finished.pptx   # two copies of one deck
    python3 compare_deck_text.py lecture.pptx lecture.docx --all # the usual differences too

With a companion, slide by slide:
    left out   a line of the slide that the companion doesn't have
    changed    a line it has in other words, shown both ways
    added      a line with words that are nowhere on the slide
A line the slide says twice has to be there twice. A table is compared cell by cell when the
companion has it as a table of the same size; one it has in another form is named, to compare by
eye.
The companion writes some things its own way on purpose, so those count as the same: signs and Greek
letters as words ("less than" for <, "mu" for μ), "18 to 44" for 18-44, quote marks, punctuation,
capitals. A line that an earlier slide of the same build already said isn't left out; it is counted,
and an equation among them is listed, since new labels may need it again. Lines the
companion adds itself ("The same as on slide 4", "Begin code block") are counted. --all lists both.

With two copies of a deck, slide by slide (matched by PowerPoint's own slide ids, so a moved slide
keeps its place):
    left out, changed, added    the words on the slide itself, titles and punctuation included
    now skipped                 text a screen reader read before and doesn't now: marked decorative,
                                or in a group with a description
A table's cells are compared by row and column. A slide that is now hidden, or no longer hidden,
counts as changed, and so does text turned off, or back on, in the Selection Pane.
Descriptions and speaker notes aren't compared.

A line is a place to look, not a verdict: an instructor may have asked for the change. The companion
needs a heading for every slide ("Slide 7: ..."). Text inside a chart, a SmartArt diagram or a
picture isn't read; slides with a chart or diagram are named. The order of the lines isn't compared.
Hidden slides, and objects turned off in the Selection Pane, are left out of a comparison with a
companion, as in the PDF. A lost root or bracket
in an equation shows between two decks, but not against a companion, which may have it in words.

Exit status: 0 if nothing is left out, changed or added, 1 if something is.
'''
import argparse, difflib, os, re, sys, unicodedata
from collections import Counter
from docx import Document
from docx.oxml.ns import qn
from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml
from ooxml import A, MC, P, local

# Office Math (M): the equations in both kinds of file.
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'

GREEK = dict(zip('alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi pi rho '
                 'sigma tau upsilon phi chi psi omega'.split(), 'αβγδεζηθικλμνξπρστυφχψω'))
ACCENTS = {'\u0302': ' hat ', '\u0304': ' bar ', '\u0305': ' bar ', '\u0303': ' tilde '}
NUMBER = r'\$?-?(?:\d[\d,]*(?:\.\d+)?|\.\d+)%?k?'

# What the companion writes in words, put back into signs. The order matters: "is less than or equal
# to" before "less than", "negative 2" before "minus".
SIGNS = [(r'\bnegative\s+(?=[$.\d])', ' -'),
         (r'\b(?:is )?less than or equal to\b', '≤'),
         (r'\b(?:is )?greater than or equal to\b', '≥'),
         (r'\b(?:is )?less than\b\s*(?=[-$.\d])', '<'),
         (r'\b(?:is )?greater than\b\s*(?=[-$.\d])', '>'),
         (rf'({NUMBER})\s+or less\b', r'≤\1'), (rf'({NUMBER})\s+or more\b', r'≥\1'),
         (rf'\bat most\s+({NUMBER})', r'≤\1'), (rf'\bat least\s+({NUMBER})', r'≥\1'),
         (r'\bplus or minus\b', '±'), (r'\b(?:is )?not equal to\b', '≠'),
         (r'\b(?:is )?not an element of\b', '∉'), (r'\bis an element of\b', '∈'),
         (r'\bis approximately\b', '~'),
         (r'(?:\bis )?\babout\s+(?=[-$.\d])', '~'), (r'\b(?:is distributed as|tilde)\b', '~'),
         (r'\bthe real numbers\b', 'R'),
         (r'-?\s*\bsquared\b', '^2'), (r'\bcubed\b', '^3'), (r'\bto the power of\b', '^'),
         (r'\bsub\s+', '_'), (r'\btimes\b', '×'), (r'\bequals\b', '='), (r'\bplus\b', '+'),
         (r'\bminus\b', '-'), (r',?(?:\s+all)?\s+divided by\b', '/'), (r'\s*\bpercent\b', '%'),
         (r'(?<=\d) thousand\b', 'k'), (rf'({NUMBER}) dollars?\b', r'$\1'),
         (r'\bper\b', '/'), (r'(?<=\d) mm\b', ' millimeters'), (r'(?<=\d) cm\b', ' centimeters'),
         (r'(?<=\d) km\b', ' kilometers'), (r'(?<=\d) kg\b', ' kilograms'),
         # 2SE is "2 times SE", N(0, 1) is "N of 0, 1", and N(μ, σ) "N of μ and σ"
         (r'(?<=[\d.])\s*×\s*(?=[a-zα-ω])', ' '),
         (r'\b([a-z]) of ([^\s,]+)(?:,| and) ([^\s,]+)', r'\1(\2, \3)'),
         (r'\bone[- ]half\b', '1/2'), (r'\bone[- ]third\b', '1/3'), (r'\bone[- ]quarter\b', '1/4')]
TOKEN = re.compile(r'\d[\d,]*(?:\.\d+)?|\.\d+|[^\W\d_]+|[-<>≤≥≠±^_~+/×=%$*†‡∈∉∞∝≮≯≰≱≁≉≢∄∌⊄⊈]')

# Lines the companion adds itself: where code begins and ends, what a build adds to a table, and
# those that point to another slide. And what it puts before a description.
# R's printed output, written as a real table, and the headers the companion gives it.
OUTPUT = re.compile(r'^(?:\w+ o|O)utput as a table')
HEADER = re.compile(r'P(?:r)?\(>|^(?:Coefficients|Residuals|Regressions|Defined Parameters):$')
OUTPUT_WORDS = {'term', 'model', 'name', 'value', 'significance', 'p', '-', 'path',
                'label', 'quantity'}
POINTER = re.compile(r'(?:the same as|as|is|shown|repeated|continued)(?: \w+)? on slides? \d+'
                     r'|^(?:Begin|End) code block\.$|^Added to the table: '
                     r'|^Columns: .*Rows: ', re.I)
LEAD = re.compile(r'^(?:Figure|Table notes?|Note|Table)[.:]\s+')
UNDESCRIBED = '[no description]'
RAISED = '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻'
SAME = 0.6              # lines at least this alike (difflib's ratio) are one line, changed


# ------------------------------------------------------------- one form for both files
def signs(text):
    '''A line with every sign in one form, whichever file it is from.'''
    t = text.translate(str.maketrans('ϕϵς−–—‐‑∼≈·⋅∗', 'φεσ-----~~×××'))
    t = t.replace('<=', '≤').replace('>=', '≥')
    for rx, put in SIGNS:
        t = re.sub(rx, put, t, flags=re.I)
    t = re.sub(r'\b(?:capital|lowercase) (?=[A-Za-zα-ω](?![A-Za-z]))', '', t)
    t = re.sub(r'(?<=[\d%k])\s*(?:to|and)\s*(?=[-$.\d])', '-', t)            # a range
    t = re.sub(r'\^(\d+)\s*_\s*(\w)', r'_\2^\1', t)                         # x^2_i, x_i^2
    t = re.sub(r'(_\w+)\s+(bar|hat|~)(?!\w)', r' \2\1', t)                  # x_i bar, x bar_i
    t = re.sub(r'^(\w(?: bar| hat)?(?:\([^)]*\))?) means(?: |$)', r'\1 ', t)         # n: ..., n means
    return t.lower()


def tokens(text):
    '''A line as its words, numbers and signs. A hyphen between words isn't a sign, nor is a dash on
    its own, unless a number or a single letter is on both sides.'''
    t = ' '.join(text.split())
    t = re.sub(f'[{RAISED}]+', lambda m: '^' + unicodedata.normalize('NFKC', m[0]), t)      # 10⁻³
    for sign, put in (('½', '1/2'), ('→', ' to '), ('->', ' to ')):
        t = t.replace(sign, put)
    # accents come off below; the stroke in ≠ or ∉ is the sign's meaning, so it stays
    apart = [(c, unicodedata.normalize('NFD', c)) for c in unicodedata.normalize('NFKC', t)]
    t = ''.join(c if '\u0338' in d else d for c, d in apart)
    t = re.sub(r'(?<![^\W\d_])([^\W\d_])([\u0302\u0304\u0305])',          # x with a bar on it
               lambda m: m[1] + ACCENTS[m[2]], t)
    t = ''.join(c for c in t if not unicodedata.combining(c))
    t = re.sub(r'(?<![A-Za-z])(' + '|'.join(GREEK) + r')(?![A-Za-z])',
               lambda m: GREEK[m[1].lower()], t, flags=re.I)
    t = re.sub(r"(?<=[^\W\d_])['’](?=[^\W\d_])", '', t)                      # don't, dont
    t = re.sub(r'(?<=[^\W\d_]{2})[-–—‐‑]+(?=[^\W\d_]{2})', ' ', t)           # co-worker
    t = re.sub(r'(?<![\d%)] )(?<!\b\w )(?<!_\w )(?<!\S)[-–—]+(?!\S)', ' ', t)   # Week - Intro
    t = re.sub(r'(?<!\S)[-–—]+(?!\S)(?! ?(?:[\d.(]|\w\b))', ' ', t)         # Week 1 - Intro
    t = signs(t)
    return ['0' + x if x[0] == '.' else x.replace(',', '') if x[0].isdigit() else x
            for x in TOKEN.findall(t)]


def forms(line):
    '''A companion line's tokens, and again without the lead-in the converter puts before it.'''
    bare = LEAD.sub('', line)
    return [tokens(line)] + ([tokens(bare)] if bare != line else [])


def spans(line, other):
    '''Where a line's tokens are in another's: the index each time they start.'''
    return [i for i in range(len(other) - len(line) + 1) if line == other[i:i + len(line)]]


def once_too_few(lines, companion):
    '''The lines a slide says more often than the companion does, longest first: each takes a place
    in the companion of its own, so one "5" there can't stand for two on the slide. lines are Lines;
    companion is the token lists of its lines.'''
    taken, short = [set() for _ in companion], []
    for line in sorted(lines, key=lambda x: -len(x.tokens)):
        size, there = len(line.tokens), False
        for used, other in zip(taken, companion):
            for i in spans(line.tokens, other):
                place = set(range(i, i + size))
                there = True
                if not place & used:
                    used |= place; break
            else: continue
            break
        else:
            if there: short.append(line)
    return short


def within(line, whole):
    '''Whether a line's tokens are in whole, a list of token lists: in order, inside one of them, or
    running on from one to the next. A longer line may also match with its spaces gone, since an
    equation's letters can come in one piece or several.'''
    if any(spans(line, other) for other in whole): return True
    squeezed = ''.join(line)
    return len(squeezed) >= 6 and len(line) > 1 and squeezed in ''.join(map(''.join, whole))


# ------------------------------------------------------------- reading a deck
def math_text(el):
    '''An equation as a line: a subscript after _, a superscript after ^, a fraction with /, a root
    after √, and brackets around any part with more than one piece, so its structure shows.'''
    whole = lambda parts: (lambda t: t if len(t.strip()) < 2 else f'({t})')(''.join(parts))
    tag = local(el)
    if tag == 't': return el.text or ''
    if tag.endswith('Pr'): return ''
    kids = {}
    for c in el:
        if isinstance(c.tag, str): kids.setdefault(local(c), []).append(math_text(c))
    if tag == 'bar': return ''.join(kids.get('e', [])) + ' bar '
    if tag == 'acc':
        chr_ = el.find(M + 'accPr/' + M + 'chr')        # the hat, when the file doesn't say
        mark = chr_.get(M + 'val', '') if chr_ is not None else '\u0302'
        mark = {'¯': '\u0304', '^': '\u0302'}.get(mark, mark)
        return ''.join(kids.get('e', [])) + ACCENTS.get(mark, '')
    if tag == 'f': return whole(kids.get('num', [])) + '/' + whole(kids.get('den', []))
    if tag == 'rad': return ''.join(kids.get('deg', [])) + '√(' + ''.join(kids.get('e', [])) + ')'
    if tag == 'd':
        ends = [el.find(M + 'dPr/' + M + x) for x in ('begChr', 'endChr')]
        a, b = (x.get(M + 'val', '') if x is not None else y for x, y in zip(ends, '()'))
        return a + ','.join(kids.get('e', [])) + b
    if tag in ('sSup', 'sSub', 'sSubSup'):
        return (''.join(kids.get('e', [])) + ''.join('_' + whole([x]) for x in kids.get('sub', []))
                + ''.join('^' + whole([x]) for x in kids.get('sup', [])))
    return ''.join(math_text(c) for c in el if isinstance(c.tag, str))


def paragraph_text(ap):
    '''A paragraph of a slide as a line, its equations and raised or lowered text included.'''
    out = []
    def walk(e):
        for c in e:
            if not isinstance(c.tag, str) or c.tag == MC + 'Fallback': continue
            if c.tag in (A + 'r', A + 'fld'):
                pr = c.find(A + 'rPr')
                level = int(pr.get('baseline', 0)) if pr is not None else 0
                t = ''.join(x.text or '' for x in c.iter(A + 't'))
                out.append(('^' if level > 0 else '_') + t.strip() if level and t.strip() else t)
            elif c.tag == A + 'br': out.append(' ')
            elif c.tag == M + 'oMath': out.append(math_text(c))
            else: walk(c)
    walk(ap)
    return ''.join(out)


class Line:
    '''One line of a slide: its text, its tokens, whether a screen reader reads it (heard), whether
    it is a description, and whether it holds an equation.'''
    def __init__(self, text, heard=True, described=False, math=False):
        self.text, self.tokens = ' '.join(text.split()), tokens(text)
        self.heard, self.described, self.math = heard, described, math


def slide_lines(slide):
    '''([Line, ...], unread): every line on a slide in reading order, titles included and slide
    numbers, dates and footers left out; and whether it has a chart or diagram, which isn't read.'''
    lines, unread = [], []
    def add(box, heard):
        for el in box:
            shape = ooxml.unwrap(el) if isinstance(el.tag, str) else None
            tag = local(shape) if shape is not None else ''
            if tag not in ('sp', 'grpSp', 'pic', 'graphicFrame', 'cxnSp'): continue
            ph = shape.find('./*/' + P + 'nvPr/' + P + 'ph')
            if ph is not None and ph.get('type') in ('sldNum', 'dt', 'ftr', 'hdr'): continue
            read = heard and not ooxml.is_decorative(shape)
            alt = (ooxml.cnvpr(shape).get('descr') or '').strip()
            if tag == 'grpSp':
                if alt and read: lines.append(Line(alt, True, True))
                add(shape, read and not alt)
                continue
            has_table = tag == 'graphicFrame' and shape.find('.//' + A + 'tbl') is not None
            if tag == 'graphicFrame' and not has_table: unread.append(shape)
            texts = [ap for ap in shape.iter(A + 'p')] if tag == 'sp' or has_table else []
            texts = [(paragraph_text(ap), ap.find('.//' + M + 'oMath') is not None) for ap in texts]
            texts = [(t, math) for t, math in texts if tokens(t)]
            lines.extend(Line(t, read, False, math) for t, math in texts)
            if alt and not texts and read: lines.append(Line(alt, True, True))
    add(slide.shapes._spTree, True)
    return lines, bool(unread)


def slide_tables(slide, heard=True):
    '''{shape id: its rows, each a list of cells' text} for a slide's tables; with heard, only those
    read as tables (not decorative, not described, not in a group that is).'''
    out = {}
    for el in slide.shapes._spTree.iter(P + 'graphicFrame'):
        tbl = el.find('.//' + A + 'tbl')
        if tbl is None: continue
        around = [el, *(a for a in el.iterancestors() if local(a) == 'grpSp')]
        if heard and any(ooxml.is_decorative(a) or ooxml.cnvpr(a).get('descr') for a in around):
            continue
        out[ooxml.cnvpr(el).get('id')] = [
            [' '.join(' '.join(map(paragraph_text, tc.iter(A + 'p'))).split())
             for tc in tr.findall(A + 'tc')] for tr in tbl.findall(A + 'tr')]
    return out


def unseen_text(slide):
    '''The lines of text in the objects turned off in the Selection Pane, those in a group that is
    turned off included. Each paragraph counts once, in a group in a group too.'''
    paragraphs = dict.fromkeys(ap for el in ooxml.unseen(slide) for ap in el.iter(A + 'p'))
    return [' '.join(paragraph_text(ap).split()) for ap in paragraphs if tokens(paragraph_text(ap))]


def filled(rows):
    '''A table without its empty rows and columns, every row the same length.'''
    wide = max(map(len, rows), default=0)
    rows = [r + [''] * (wide - len(r)) for r in rows if any(map(tokens, r))]
    keep = [c for c in range(wide) if any(tokens(r[c]) for r in rows)]
    return [[r[c] for c in keep] for r in rows]


def cells_changed(a, b, same):
    '''The cells that differ between two tables of one size: [(before, after)].'''
    return [(f'table row {r}, column {c}: {x or "(empty)"}', y or '(empty)')
            for r, (one, two) in enumerate(zip(a, b), 1)
            for c, (x, y) in enumerate(zip(one, two), 1) if not same(x, y)]


def title_tokens(slide):
    return tokens(ooxml.title_text(slide))


# ------------------------------------------------------------- reading a companion
def word_text(p):
    '''A paragraph of a Word file as a line.'''
    out = []
    for x in p.iter(qn('w:t'), qn('w:br'), qn('w:tab'), M + 'oMath'):
        if x.tag == M + 'oMath': out.append(math_text(x))
        elif x.tag != qn('w:t'): out.append(' ')
        else:
            v = x.getparent().find(qn('w:rPr') + '/' + qn('w:vertAlign'))
            raised = v.get(qn('w:val')) if v is not None else ''
            out.append({'superscript': '^', 'subscript': '_'}.get(raised, '') + (x.text or ''))
    return ''.join(out)


def word_table(tbl):
    '''A Word table's rows, each a list of cells' text; a merged cell is followed by empty ones.'''
    rows = []
    for tr in tbl.findall(qn('w:tr')):
        rows.append([])
        for tc in tr.findall(qn('w:tc')):
            wide = tc.find(qn('w:tcPr') + '/' + qn('w:gridSpan'))
            rows[-1].append(' '.join(' '.join(map(word_text, tc.iter(qn('w:p')))).split()))
            rows[-1] += [''] * (int(wide.get(qn('w:val'))) - 1 if wide is not None else 0)
    return rows


def sections(path):
    '''({slide number: [line, ...]}, {slide number: [table, ...]}) from a companion, by its "Slide
    7: ..." headings. The heading's own words count as a line, so a title is looked for there.'''
    doc = Document(path)
    heads = {s.style_id for s in doc.styles if (s.name or '').lower().startswith('heading')}
    out, tables, at = {}, {}, []
    for p in doc.element.body.iter(qn('w:p'), qn('w:tbl')):
        if p.tag == qn('w:tbl'):
            for n in at: tables.setdefault(n, []).append(filled(word_table(p)))
            continue
        text, style = word_text(p), p.find(qn('w:pPr') + '/' + qn('w:pStyle'))
        head = style is not None and style.get(qn('w:val')) in heads
        m = re.match(r'\s*Slides? (\d+)(?: to (\d+))?\b:?\s*', text) if head else None
        if m:
            at = list(range(int(m[1]), int(m[2] or m[1]) + 1))
            for n in at: out.setdefault(n, [])
            text = text[m.end():]
        elif head:
            at = []                                     # a section heading, between slides
        if tokens(text):
            for n in at: out[n].append(' '.join(text.split()))
    if not out:
        sys.exit(f'{path}: no "Slide 1: ..." headings, so its text can\'t be matched to slides')
    return out, tables


# ------------------------------------------------------------- comparing
def pair(gone, new):
    '''Match lines left out with lines added that are nearly the same: (still gone, still new,
    [(before, after), ...]). Each is matched once, the closest first.'''
    likes = [(difflib.SequenceMatcher(None, tokens(a), tokens(b), autojunk=False).ratio(), i, j)
             for i, a in enumerate(gone) for j, b in enumerate(new)]
    used_a, used_b, changed = set(), set(), []
    for r, i, j in sorted(likes, key=lambda x: (-x[0], x[1], x[2])):
        if r >= SAME and i not in used_a and j not in used_b:
            used_a.add(i); used_b.add(j); changed.append((gone[i], new[j]))
    return ([a for i, a in enumerate(gone) if i not in used_a],
            [b for j, b in enumerate(new) if j not in used_b], changed)


def listed(kinds):
    '''Every line already listed as left out, changed or added, so a cell isn't listed twice.'''
    return {x for both in kinds['changed'] for x in both} | {*kinds['left out'], *kinds['added']}


def tables_to_word(slide, here, near):
    '''A slide's tables against the companion's, here (on its slide) and near (on slides it points
    to): (cells that differ, as (before, after); how many it has in another form).'''
    same = lambda x, y: not tokens(x) or any(within(tokens(x), [f]) or ''.join(tokens(x))
                                             == ''.join(f) for f in forms(y))
    size = lambda t: (len(t), len(t[0]) if t else 0)
    changed, other = [], 0
    for rows in map(filled, slide_tables(slide).values()):
        if not rows: continue
        diffs = [cells_changed(rows, t, same) for t in here + near if size(t) == size(rows)]
        if not diffs: other += 1
        elif [] not in diffs:
            fits = [d for t, d in zip([t for t in here + near if size(t) == size(rows)], diffs)
                    if t in here]
            if fits: changed += min(fits, key=len)
            else: other += 1
    return changed, other


def deck_to_word(deck, docx):
    '''
    Primary function for a deck and its companion. Returns [(label, {kind: [line or pair, ...]})]
    for each slide with something to say; the kinds are left out, changed, added, and the ones --all
    lists: earlier (said on an earlier slide of the build), pointer; and equation (an earlier one
    that holds an equation), chart (nothing to compare: a chart, or a table in another form).
    '''
    (word, grids), slides = sections(docx), Presentation(deck).slides
    found, run, last = [], [], None
    shown = [(ppt, s) for ppt, s in enumerate(slides, 1) if not ooxml.is_hidden(s)]
    for _, s in shown: ooxml.take_off_unseen(s)         # not on the slide, nor in the companion
    for n, (ppt, slide) in enumerate(shown, 1):
        label = f'slide {n}' + (f' (slide {ppt} in PowerPoint)' if ppt != n else '')
        title = title_tokens(slide)
        run = run + [n] if title == last else [n]
        last = title
        here = word.get(n, [])
        # an agenda shown before is one line, pointing to the slide that has it; a table filled in
        # over several slides is on the one that completes it
        other = {int(k) for x in here for k in re.findall(r'on slides? (\d+)', x)}
        mine = [f for x in here for f in forms(x)]
        beside = sorted({*run[:-1], *other})
        near = [f for k in beside for x in word.get(k, []) for f in forms(x)]
        lines, chart = slide_lines(slide)
        kinds = {k: [] for k in ('left out', 'changed', 'added', 'earlier', 'equation', 'pointer')}
        output = any(OUTPUT.match(x) for x in here)
        bag = {t for x in mine for t in x}
        fewer = once_too_few([x for x in lines if x.heard], [tokens(x) for x in here])
        for line in lines:
            if not line.heard or line not in fewer and within(line.tokens, mine): continue
            if output and (HEADER.search(line.text)
                           or len(line.tokens) > 1 and bag >= set(line.tokens)):
                kinds['pointer'].append(line.text); continue
            if within(line.tokens, near):
                kinds['equation' if line.math else 'earlier'].append(line.text)
            else:
                kinds['left out'].append(line.text)
        cells, reshaped = tables_to_word(slide, grids.get(n, []),
                                         [t for k in beside for t in grids.get(k, [])])
        known = {t for line in lines for t in line.tokens}
        run_on = ''.join(t for line in lines for t in line.tokens)
        stray = []                  # no new word, but not a line of the slide either: a lost sign
        for x in here:
            if UNDESCRIBED in x.lower(): continue       # companion_check.py lists these
            new = [t for t in forms(x)[-1] if t not in known]
            if ''.join(forms(x)[-1]) in run_on: continue
            if not new:
                stray.append(x); continue
            own = POINTER.search(x) or output and (OUTPUT.match(x) or OUTPUT_WORDS >= set(new))
            kinds['pointer' if own else 'added'].append(x)
        again = {x.text for x in fewer}
        kinds['left out'], new, kinds['changed'] = pair(kinds['left out'], kinds['added'] + stray)
        kinds['added'] = [x for x in new if x not in stray]
        kinds['left out'] = [x + ' (the slide says it more often)' if x in again else x
                             for x in kinds['left out']]
        if n not in word: kinds['left out'].insert(0, '(the companion has no heading for it)')
        told = listed(kinds)
        kinds['changed'] += [(a, b) for a, b in cells if a.split(': ', 1)[1] not in told]
        kinds['chart'] = ['text inside a chart or diagram isn\'t read; compare it by eye'] * chart
        kinds['chart'] += ['a table the companion has in another form; compare its rows and '
                           'columns by eye'] * reshaped
        if any(kinds.values()): found.append((label, kinds))
    for n in sorted(set(word) - set(range(1, len(shown) + 1))):
        found.append((f'slide {n}', {'added': ['(a heading for a slide the deck doesn\'t have)']}))
    return found


def deck_to_deck(before, after):
    '''
    Primary function for two copies of a deck: the same list, for the words on each slide. The kind
    "now skipped" is text both copies show that a screen reader now passes over.
    '''
    old = {s.slide_id: s for s in Presentation(before).slides}
    found, met = [], set()
    for n, slide in enumerate(Presentation(after).slides, 1):
        label = f'slide {n}' + (' (hidden)' if ooxml.is_hidden(slide) else '')
        met.add(slide.slide_id)
        if slide.slide_id not in old:
            found.append((label, {'added': ['(a new slide)']})); continue
        (a, _), (b, chart) = slide_lines(old[slide.slide_id]), slide_lines(slide)
        a, b = ([x for x in lines if not x.described] for lines in (a, b))
        left, gone, skipped = [x.text for x in b], [], []
        for x in a:                             # to the letter: a quote mark taken out counts
            if x.text in left: left.remove(x.text)
            else: gone.append(x.text)
        heard = [{x.text for x in lines if x.heard} for lines in (a, b)]
        for x in b:
            if x.text in heard[0] - heard[1] and x.text not in skipped: skipped.append(x.text)
        kinds = {'now skipped': skipped}
        kinds['left out'], kinds['added'], kinds['changed'] = pair(gone, left)
        was, now = slide_tables(old[slide.slide_id], False), slide_tables(slide, False)
        told = listed(kinds)
        for i in was:
            if i not in now: continue               # its lines are compared above
            if [len(r) for r in was[i]] != [len(r) for r in now[i]]:
                kinds['changed'].append(('(a table)', '(it has other rows or columns)')); continue
            kinds['changed'] += [(x, y) for x, y in cells_changed(was[i], now[i], str.__eq__)
                                 if x.split(': ', 1)[1] not in told]
        off = [Counter(unseen_text(s)) for s in (old[slide.slide_id], slide)]
        seen = [Counter(x.text for x in lines) - gone for lines, gone in zip((a, b), off)]
        names = ' (turned off in the Selection Pane)', ' (shown)'
        for i, j in ((0, 1), (1, 0)):           # turned on, then turned off: how many of each line
            for x, n in (off[i] - off[j]).items():
                n = min(n, seen[j][x] - seen[i][x])
                kinds['changed'] += [(x + names[i], x + names[j])] * n
        hid = [ooxml.is_hidden(s) for s in (old[slide.slide_id], slide)]
        if hid[0] != hid[1]:
            kinds['changed'].append(tuple('(the slide is hidden)' if h else '(the slide is shown)'
                                          for h in hid))
        if chart: kinds['chart'] = ['text inside a chart or diagram isn\'t read; compare it by eye']
        if any(kinds.values()): found.append((label, kinds))
    for i, s in enumerate(old.values(), 1):
        if s.slide_id not in met:
            found.append((f'slide {i} of the first deck', {'left out': ['(the whole slide)']}))
    return found


# ------------------------------------------------------------- the report
NAMES = [('left out', 'left out'), ('changed', 'changed'), ('added', 'added'),
         ('now skipped', 'now skipped'), ('equation', 'equation only on an earlier slide'),
         ('chart', 'not compared')]
QUIET = [('earlier', 'said on an earlier slide'), ('pointer', 'the companion\'s own')]


def clip(text, n=200):
    return text if len(text) <= n else text[:n].rstrip() + ' …'


def report(found, every=False):
    '''Print what was found, and return how many lines were left out, changed or added.'''
    total = dict.fromkeys([k for k, _ in NAMES + QUIET], 0)
    for label, kinds in found:
        shown = [(k, name) for k, name in NAMES + (QUIET if every else []) if kinds.get(k)]
        for k in kinds: total[k] += len(kinds[k])
        if shown: print(label)
        for k, name in shown:
            if k == 'now skipped' and not every:
                n = len(kinds[k])
                print(f'  {name} ({n} line{"s" if n > 1 else ""}): {clip(" | ".join(kinds[k]))}')
                continue
            for x in kinds[k]:
                if k == 'changed': print(f'  {name}: {clip(x[0])}\n       now: {clip(x[1])}')
                else: print(f'  {name}: {clip(x)}')
    tell = ', '.join(f'{total[k]} {k}' for k in ('left out', 'changed', 'added'))
    print(('\n' if any(total.values()) else '') + 'Lines: ' + tell)
    if total['now skipped']: print(f'{total["now skipped"]} line(s) a screen reader now skips')
    quiet = [f'{total[k]} {name}' for k, name in QUIET if total[k]]
    if quiet and not every: print('Not listed (--all lists them): ' + ', '.join(quiet))
    return total['left out'] + total['changed'] + total['added']


def main():
    ap = argparse.ArgumentParser(description='Compare the words of a deck with its Word companion, '
                                             'or with another copy of the deck.')
    ap.add_argument('deck', help='the .pptx (the earlier copy, for two decks)')
    ap.add_argument('other', help='the companion (.docx) or the later copy of the deck (.pptx)')
    ap.add_argument('--all', action='store_true', help='list the usual differences too')
    a = ap.parse_args()
    for path in (a.deck, a.other):
        if not os.path.isfile(path): sys.exit(f'compare_deck_text.py: not found: {path}')
    compare = deck_to_word if a.other.lower().endswith('.docx') else deck_to_deck
    sys.exit(1 if report(compare(a.deck, a.other), a.all) else 0)


if __name__ == '__main__':
    main()
