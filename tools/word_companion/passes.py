'''passes.py -- passes over the whole document, after the slides are written:
    spacing (tidy_spacing)
    large numbers (number_pass)
    ranges and signs (signs_pass)
    symbol keys and letter case (symbol_key_pass, letter_case_pass)
    the markers around code (add_code_markers)
slide_sections tells them which slide each paragraph came from.'''
import re
from lxml import etree
from docx.oxml.ns import qn
from docx.shared import Pt
from . import context as ctx
from .common import q, stats_inc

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
            out.append(_TENS[t] + (('-' if ctx.S.NUMBER_WORD_HYPHENS else ' ') + _ONES[o] if o else ''))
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
    elif ctx.S.NUMBER_RULE == 'words':
        s = number_words(whole)                                # two thousand four hundred thirteen
    else:
        s = f'{whole}'                                         # 'digits': 2413
    return s + (' dollars' if dollar else '')

NUM_RE = re.compile(r'(?<![\w.,$])(\$?)(\d{1,3}(?:,\d{3})+|\d{4,})(\.\d+)?(?![\w$]|,\d|\.\d)')

def number_pass(doc, code_id):
    '''Numbers of 1,000 or more outside code, equations, and R output tables. Records every change.'''
    W_P = qn('w:p')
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
                    ctx.notes.changes.append((where[0], 'left as a year', m.group(0), m.group(0)))
                    return m.group(0)
                if in_table and ',' not in digits: return m.group(0)
                # A number in arithmetic (next to =, +, −, ×, /, < or >) stays digits, as in a table.
                sums = bool(re.search(r'[=+−×÷/<>≤≥]', old[max(0, m.start() - 3):m.start()] + old[m.end():m.end() + 3]))
                said = number_said(whole, frac, bool(dollar), in_table or sums, bool(APPROX_RE.search(old[:m.start()])))
                if said is None or said == m.group(0): return m.group(0)
                if re.search(r'[.!?]\s+$', old[:m.start()]) or (not seen and not old[:m.start()].strip()):
                    said = said[0].upper() + said[1:]                # a sentence starts with it
                ctx.notes.changes.append((where[0], 'number', m.group(0), said)); stats_inc('numbers rewritten')
                return said
            new = NUM_RE.sub(rep, old)
            if new != old: t.text = new
            seen = seen or bool(old.strip())
    for where[0], e in slide_sections(doc):
        if e.tag == W_P:
            if style(e) == code_id: continue
            fix_para(e, False)
        elif e not in ctx.notes.out_tables:
            for p in e.iter(W_P): fix_para(p, True)

# ------------------------------------------------------------------ ranges and signs
_NUM = r'\$?−?(?:\d[\d,]*(?:\.\d+)?|\.\d+)%?k?'

# A comparison after a variable (p<0.05, x ≥ 2) is said with the variable kept in front.
COMPARED = {'<=': 'less than or equal to', '≤': 'less than or equal to',
            '>=': 'greater than or equal to', '≥': 'greater than or equal to',
            '<': 'less than', '>': 'greater than'}
# A lone letter, Latin or Greek, as a variable before a comparison sign.
_VARIABLE = r'(?<![\w.])([A-Za-z\u03b1-\u03c9\u0391-\u03a9])'
_COMPARE = r'(<=|≤|>=|≥|<(?![-=<])|>(?![=>]))'

def _compared(m):
    return f'{m.group(1)} {COMPARED[m.group(2)]} {m.group(3)}'

# (kind, pattern, replacement): comparison signs and the tilde before a number, then ranges. A
# replacement is a template for the match, or a function of it.
SIGN_RULES = [
    ('sign', re.compile(_VARIABLE + r'\s*' + _COMPARE + r'\s*(' + _NUM + r')(?!\w|\.\d)'), _compared),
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
            if kind == 'sign' and (re.match(r'\s*[-−+×*/]\s*\d', s[m.end():])
                                   or re.search(r'\d\s*[-−+×*/]\s*[\d.]+\s*$', s[:m.start()])):
                # a comparison with a sum on either side (x < 5-2, 5-2 < 4) is arithmetic: kept as
                # typed, and listed for checking
                record('kept as typed, in a sum', m.group(0).strip(), m.group(0).strip())
                return m.group(0)
            beside = (re.match(r'\s*[=<>≤≥]', s[m.end():])
                      or re.search(r'[=<>≤≥]\s*$', s[:m.start()]))
            if kind == 'range' and beside:
                # a hyphen between numbers right beside an equals or comparison sign (5-2 = 3,
                # x = 5-2) is arithmetic, not a range: kept as typed, and listed for checking
                record('kept as typed, in a sum', m.group(0).strip(), m.group(0).strip())
                return m.group(0)
            new = rep_(m) if callable(rep_) else m.expand(rep_)
            if not callable(rep_) and rep_.startswith(' is about'):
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
    def plus_minus(m):
        record('sign', m.group(0).strip(), 'plus or minus'); return ' plus or minus '
    full = apply(re.compile(r'\s*±\s*'), plus_minus)                 # 190 ± 6.5: plus or minus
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

SLIDE_HEADING_RE = re.compile(r'\s*Slides?\s+(\d+)(?:\s+to\s+(\d+))?')

def _style(e):
    ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
    return ps.get(qn('w:val')) if ps is not None else ''

def slide_sections(doc):
    '''Each body paragraph and table in order, with the slide it came from ("slide 7", "slide 7 to
    9"). The slide comes from the slide headings when the document has them. Otherwise it comes
    from what SlideWriter recorded (Notes.slide_of), as when slide headings are off or a course
    has its own heading format. What comes before the first slide is "the start".'''
    W_P, W_TBL = qn('w:p'), qn('w:tbl')
    def heading_label(e):
        if e.tag != W_P or not _style(e).lower().startswith(('heading', 'title')): return None
        m = SLIDE_HEADING_RE.match(''.join(x.text or '' for x in e.iter(qn('w:t'))))
        if not m: return None
        # the heading's numbers are the companion's: name PowerPoint's
        return ctx.slide_range_label(int(m.group(1)) - 1, int(m.group(2) or m.group(1)) - 1)
    els = list(doc.element.body.iterchildren(W_P, W_TBL))
    by_heading = any(heading_label(e) for e in els)
    where = 'the start'
    for e in els:
        if by_heading: where = heading_label(e) or where
        else: where = ctx.notes.slide_of.get(e, where)
        yield where, e

def _paragraphs_by_slide(doc, code_id):
    '''[(slide label, [paragraphs])] for the body's prose paragraphs (not headings, code, or figure
    descriptions), grouped by the slide they came from (slide_sections).'''
    W_P = qn('w:p'); out = [('the start', [])]
    for where, e in slide_sections(doc):
        if e.tag != W_P: continue
        if where != out[-1][0]: out.append((where, []))
        st = _style(e)
        txt = ''.join(x.text or '' for x in e.iter(qn('w:t')))
        if st.lower().startswith(('heading', 'title')): continue
        if st == code_id or (ctx.S.FIGURE_PREFIX.strip() and txt.startswith(ctx.S.FIGURE_PREFIX.strip())): continue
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
                    ctx.notes.changes.append((where, 'symbol key', full[:40], full[:m.end()].replace(' : ', ' means ').strip()))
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
    is said with its case: "capital N", "lowercase n" (rule F16). Left alone: a, A, i and I
    (words), a programming language's name (R), and anything in code, equations or figure
    descriptions.'''
    skip = {'a', 'A', 'i', 'I'} | {l for l in ctx.S.CODE_LANGUAGES if len(l) == 1}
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
        ctx.notes.changes.append((where, 'letter case', '/'.join(sorted(both)), ', '.join(f'capital {c.upper()}, lowercase {c.lower()}' for c in sorted({c.lower() for c in both}))))
        stats_inc('letters said with their case', len({c.lower() for c in both}))

def signs_pass(doc, code_id):
    '''Ranges and signs as words in the companion's sentences and tables; headings, code, equations
    and R output tables are left alone. Records every change.'''
    W_P = qn('w:p')
    where = ['the start']
    def style(e):
        ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
        return ps.get(qn('w:val')) if ps is not None else ''
    def record(kind, before, after):
        ctx.notes.changes.append((where[0], kind, before, after))
        if before != after: stats_inc('ranges and signs as words')
    def fix_para(e, in_table):
        seen = ''                                  # the paragraph's text before this run
        for t in e.iter(qn('w:t')):
            old = t.text or ''
            if re.search(r'[<>≤≥≠~∼≈±→↑↓⬆⬇✓✔✗✘]|\d\s*[-–]\s*\$?\d', old):
                new = signs_said(old, in_table, record, seen)
                if new != old: t.text = new
            seen += t.text or ''
    for where[0], e in slide_sections(doc):
        if e.tag == W_P:
            st = style(e)
            if st.lower().startswith(('heading', 'title')) or st == code_id: continue
            fix_para(e, False)
        elif e not in ctx.notes.out_tables:
            for p in e.iter(W_P): fix_para(p, True)

# ------------------------------------------------------------------ code markers
def in_label_re():
    '''A slide's own label before code ("In R:", "In Python:") for the course's languages; None if the
    house style names none.'''
    langs = '|'.join(re.escape(l) for l in ctx.S.CODE_LANGUAGES)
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
        if ctx.S.FIGURE_PREFIX.strip() and t.startswith(ctx.S.FIGURE_PREFIX.strip()): return False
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
        els[i].addprevious(marker(ctx.S.CODE_MARKERS[0])); nb += 1
        k = j + 1
        while k < len(els) and empty(els[k]): k += 1
        if needs_end(els[k] if k < len(els) else None):
            els[j].addnext(marker(ctx.S.CODE_MARKERS[1])); ne += 1
        i = j + 1
    return nb, ne
