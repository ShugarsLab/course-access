'''passes.py -- passes over the whole document, after the slides are written:
    spacing (tidy_spacing)
    large numbers (number_pass)
    ranges, signs and negative numbers (signs_pass)
    symbol keys and letter case (symbol_key_pass, letter_case_pass)
    the markers around code (add_code_markers)
    equations left aligned, without spaces around their symbols (equation_pass)
    spaces at the edge of a run kept (keep_spaces)
slide_sections tells them which slide each paragraph came from.'''
import difflib, re, unicodedata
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

APPROX_RE = re.compile(r'(?:\b(?:about|approximately|approx\.|around|roughly|nearly|almost|some|'
                       r'close to)|[~≈∼])\s*$', re.I)

def in_units(whole, size):
    '''A whole number of tenths of size, exactly: 170800 in thousands is 170.8.'''
    units, tenths = divmod(whole * 10 // size, 10)
    return f'{units}.{tenths}' if tenths else f'{units}'

def number_said(whole, frac, dollar, in_table, approx=False):
    '''The number rule: None when the number is left as it is. approx: the text before says the
    number is approximate (about $170,800), so it takes a word for its magnitude (about 170.8
    thousand dollars) rather than exact words, but only where that is the same number: 1,049 is
    never "1 thousand".'''
    if whole < 1000: return None
    if dollar and in_table and not frac:
        return f'${whole}'                                     # a table cell keeps its dollar sign: $34999
    round_to = 100 if whole < 10 ** 6 else 10 ** 5 if whole < 10 ** 9 else 10 ** 8
    if approx and not in_table and not frac.strip('.0') and whole % round_to == 0:
        size, name = {100: (1000, 'thousand'), 10 ** 5: (10 ** 6, 'million'),
                      10 ** 8: (10 ** 9, 'billion')}[round_to]
        s = f'{in_units(whole, size)} {name}'
    elif frac or in_table:
        s = f'{whole}{frac}'                                   # digits without the comma
    elif whole % 1000 == 0 and whole < 10 ** 6:
        k = whole // 1000                                      # 140 thousand; one thousand
        s = f'{number_words(k) if k < 10 else k} thousand'
    elif whole >= 10 ** 9 and whole % 10 ** 8 == 0:
        s = f'{in_units(whole, 10 ** 9)} billion'
    elif whole >= 10 ** 6 and whole % 10 ** 5 == 0:
        s = f'{in_units(whole, 10 ** 6)} million'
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
                # A number in arithmetic (next to =, +, −, ×, /, < or >, or a sign signs_said() has
                # already made a word) stays digits, as in a table.
                before, after = old[:m.start()], old[m.end():]
                sums = bool(re.search(r'[=+−×÷/<>≤≥]', before[-3:] + after[:3])
                            or '=' in old and (re.search(r'\b(?:minus|times) $', before)
                                               or re.match(r' (?:minus|times)\b', after)))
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
# A number without its sign: 1234, 1,234 (commas only between thousands, so "-2,-1" is two), 0.5, .5
_PLAIN = r'(?:(?:\d{1,3}(?:,\d{3})+(?!\d)|\d+)(?:\.\d+)?|\.\d+)'

# A number with its sign: a minus sign, a hyphen, or the en dash often typed for one
_NUM = r'\$?[−–-]?' + _PLAIN + r'%?k?'

# A comparison after a variable (p<0.05, x ≥ 2) is said with the variable kept in front.
COMPARED = {'<=': 'less than or equal to', '≤': 'less than or equal to',
            '>=': 'greater than or equal to', '≥': 'greater than or equal to',
            '<': 'less than', '>': 'greater than'}
# A lone letter, Latin or Greek, as a variable before a comparison sign.
_VARIABLE = r'(?<![\w.])([A-Za-z\u03b1-\u03c9\u0391-\u03a9])'
_COMPARE = r'(<=|≤|>=|≥|<(?![-=<])|>(?![=>]))'

# A comparison that touches the word, number or bracket before it (age≥18), or follows a number
# (5 ≥ 4).
_TOUCHING = r'(?:(?<=[\w)\]%])|(?<=\d)\s+)' + _COMPARE + r'\s*(' + _NUM + r')(?!\w|\.\d)'

def _touching(m): return f' {COMPARED[m.group(1)]} {m.group(2)}'

def _compared(m):
    return f'{m.group(1)} {COMPARED[m.group(2)]} {m.group(3)}'

# A minus sign, hyphen or en dash straight before a number, with no number, letter or closing
# bracket straight before it: -0.32, (-1.5, 2), [-2,-1], -$40, $-40; not code's x[,-1].
NEGATIVE_RE = re.compile(r'(?<![\w.)\]%−–-])(?<![\[(,],)(\$?)[−–-](\$?)(?=\.?\d)')

# A negative number straight after a range's en dash, where the range itself is kept as typed.
SECOND_NEGATIVE_RE = re.compile(r'(?<=[\d%]–)(\$?)[−-](\$?)(?=\.?\d)')

# What makes a negative number not one: a time before it (2pm -4pm) or after it (noon -2pm, -3:00).
TIME_BEFORE_RE = re.compile(r'\d\s*[ap]\.?m\.?\s*$', re.I)
TIME_AFTER_RE = re.compile(r'\d{1,2}(?::\d\d|\s*[ap]\.?m\b)', re.I)

# What says that numbers after an equals sign are a range: CI = (0.2-0.7).
RANGE_WORD_RE = re.compile(r'\b(?:CI|CrI|IQR|intervals?|ranges?)\s*=\s*[(\[]?'
                           r'\s*(?:negative\s+)?$', re.I)

# A subtraction from a lone letter: n-1, (n - 1), k−1, n -1. A lowercase letter or a capital N; a
# Greek letter only with a minus sign or spaces, since a hyphen may be in a name (ω-3). Not the
# article "a" before a negative number (a -1), part of a number (1e-5) or a longer code (b-12-4).
MINUS_RE = re.compile(r"(?<![\w.'’/−–-])(?:([b-zN]|a(?=[−–-]|\s+[−–-]\s))\s*[−–-]"
                      r'|([\u03b1-\u03c9])(?:\s*−|\s+[–-]))\s*(' + _PLAIN
                      + r')(?!\w|\.\d|\s?[−–-]\d)')

def _arithmetic(s, a, b):
    '''Whether the hyphen in s[a:b], two numbers and a hyphen, is a subtraction rather than a range:
        beside an equals or comparison sign, or in a longer sum (5-2 = 3, x = -2-4, x = 2 + 5-3)
        in parentheses that are multiplied, divided or raised to a power ((5-3)/2, 3*(5-2))
        in parentheses after an equals sign, or straight after a number (df = (10-1), 2(5-3))
        after a division in an equation (x = 2/5-3)
    An interval or range that is named is a range (CI = (0.2-0.7)), and so are dates (10/5-10/7).'''
    before, after = s[:a], s[b:]
    if RANGE_WORD_RE.search(before): return False
    if re.match(r'\s*(?:[=<>≤≥]|[+*×÷]\s*[\d(])', after): return True
    if re.search(r'(?:[=<>≤≥]|[\w)]\s*[+*×÷−])\s*(?:negative\s+)?$', before): return True
    if re.search(r'\(\s*(?:negative\s+)?$', before):
        if re.match(r'\s*\)\s*(?:[*×/÷^]|\+\s*\d|[²³]|squared|cubed|to the power)', after):
            return True
        if re.search(r'(?:[=*×/÷]\s*|\d)\(\s*(?:negative\s+)?$', before): return True
    return bool(re.search(r'\d\s*/\s*$', before) and re.search(r'[=<>≤≥]', s))

def _negative(m):
    '''"negative" before the number, spaced from a sign it touched (x=-3).'''
    gap = ' ' if re.search(r'[=<>≤≥+*/×–,]$', m.string[:m.start()]) else ''
    return f'{gap}negative {m.group(1) or m.group(2)}'

# (kind, pattern, replacement): subtractions from a lone letter, comparison signs and the tilde
# before a number, then ranges. A
# replacement is a template for the match, or a function of it.
SIGN_RULES = [
    ('minus', MINUS_RE, lambda m: f'{m[1] or m[2]} minus {m[3]}'),
    # two comparisons around a variable: 0 < p < 1, 18 ≤ age ≤ 24
    ('sign', re.compile(r'(?<![\w.,−–-])(' + _NUM + r')\s*' + _COMPARE
                        + r'\s*([A-Za-z\u03b1-\u03c9\u0391-\u03a9]\w*)\s*' + _COMPARE
                        + r'\s*(' + _NUM + r')(?!\w|\.\d)'),
     lambda m: f'{m[1]} {COMPARED[m[2]]} {m[3]} {COMPARED[m[4]]} {m[5]}'),
    ('sign', re.compile(_VARIABLE + r'\s*' + _COMPARE + r'\s*(' + _NUM + r')(?!\w|\.\d)'), _compared),
    ('sign', re.compile(_TOUCHING), _touching),
    ('sign', re.compile(r'(?:<=|≤)\s*(' + _NUM + r')(?=\s*(?:$|[),;:]|\.(?!\d)))'), r'\1 or less'),   # at the end: 34999 or less
    ('sign', re.compile(r'(?:>=|≥)\s*(' + _NUM + r')(?=\s*(?:$|[),;:]|\.(?!\d)))'), r'\1 or more'),
    ('sign', re.compile(r'(?:<=|≤)\s*(' + _NUM + r')(?!\w|\.\d)'), r'at most \1'),     # before a unit: at most 5 days
    ('sign', re.compile(r'(?:>=|≥)\s*(' + _NUM + r')(?!\w|\.\d)'), r'at least \1'),
    ('sign', re.compile(r'(?<![<\-=])<(?![-=<])\s*(' + _NUM + r')(?!\w|\.\d)'), r'less than \1'),
    ('sign', re.compile(r'(?<![\-=>])>(?![=>])\s*(' + _NUM + r')(?!\w|\.\d)'), r'greater than \1'),
    ('sign', re.compile(r'≠\s*(' + _NUM + r')(?!\w|\.\d)'), r'not equal to \1'),
    ('sign', re.compile(r'(?<=[\d)])\s*(?:~|∼|≈)\s*(' + _NUM + r')(?!\w|\.\d)'), r' is about \1'),   # 1 − 0.95 is about 0.40
    ('sign', re.compile(r'(?:~|∼|≈)\s*(' + _NUM + r')(?!\w|\.\d)'), r'about \1'),
    # a range whose second number is negative, with an en dash: -0.45 – -0.12; with any dash where
    # both are negative: -0.45--0.12
    ('range', re.compile(r'(?<![\w.,$)])([−–-]?\$?' + _PLAIN + r'%?)\s*–\s*([−–-]\$?' + _PLAIN
                         + r'%?k?)(?![\w.]*[-–]\d)(?![\w])'), r'\1 to \2'),
    ('range', re.compile(r'(?<![\w.$)−–-])([−–-]\$?' + _PLAIN + r'%?)[−-]([−–-]\$?' + _PLAIN
                         + r'%?k?)(?![\w.]*[-–]\d)(?![\w])'), r'\1 to \2'),
    ('negative', NEGATIVE_RE, _negative),
    ('negative', SECOND_NEGATIVE_RE, _negative),
    # a range: 18-44, 1822 – 1911, (1.28-3.00); not a date (2026-11-24), a name (COVID-19), or a
    # subtraction (a hyphen with spaces, or a minus sign)
    ('range', re.compile(r'(?<![\w.$−–-])(\$?' + _PLAIN + r'%?)(?:\s*–\s*|-)(\$?' + _PLAIN
                         + r'%?k?)(?![\w.]*[-–]\d)(?![\w])'), r'\1 to \2'),
]

# In a line with an equals sign, a minus with a space on each side, or an asterisk, between two
# numbers: 29.5 - 49.4 = -19.9, (-1.24 * 30) = -37.2. A hyphen with no spaces (5-2 = 3) stays, and
# so does a star against the number before it only, which marks significance: b = 0.45* (0.12).
WORKED_RE = re.compile(r'(?<=[\d)%])(?:\s+([−–-])\s+|\s+\*\s+|\*)(?=[(\$]?[−–-]?\.?\d)')
SUM_PART = r'[\d.,%$()\s+*/×÷−–-]*'

def subtracts(m, s):
    '''Whether a hyphen between two numbers (a WORKED_RE match in s) is a minus. The line's equals
    sign may belong to something else, and the hyphen to a range: n = 40, ages 18 - 24; or
    0.2 - 0.5 = small. It is a minus when the calculation it is in gives a number, or follows an
    equals sign and takes away the smaller number or a term (0.5 - 1.2x).'''
    if m.group(1) == '−': return True
    before, after = s[:m.start()], s[m.end():]
    if re.match(SUM_PART + r'=\s*(?:$|(?:negative )?[($]?[−–-]?\.?\d)', after): return True
    if not re.search('=' + SUM_PART + '$', before): return False
    a = re.search(r'[\d,]*\.?\d+$', before)
    b = re.match(r'\$?([\d,]*\.?\d+)(?!\d|\.\d|[A-Za-z]\b|\()', after)
    if not a or not b: return True
    a, b = (float(x.replace(',', '')) for x in (a.group(0), b.group(1)))
    return a >= b

ARROW_RE = re.compile(r'([↑↓⬆⬇])\s*([A-Za-z][\w-]*)?')

def signs_said(text, in_table, record, before='', signs=True, negatives=True):
    '''Text with its signs as words. signs (SIGNS_AS_WORDS): ranges with "to", "n minus 1", and
    comparison signs, the tilde, arrows and check marks. negatives (NEGATIVES_AS_WORD): "negative 0.32". before: the
    paragraph's text before this, read as context ("H1" before a check mark) but not changed.
    record(kind, before, after) lists each change.'''
    cut = len(before); full = before + text
    def in_sum(m, s):
        # A sign in a sentence with an equals sign (a sum or an equation in text) stays. The
        # sentence, not the paragraph: narration before it may hold an "x = 186" of its own.
        a = max(s.rfind(x, 0, m.start()) for x in ('. ', '? ', '! ', '; '))
        ends = [k for k in (s.find(x, m.end()) for x in ('. ', '? ', '! ', '; ')) if k >= 0]
        sentence = s[a + 1:min(ends) if ends else len(s)]
        return not in_table and '=' in re.sub(r'[<>]=', '', sentence)      # p<=0.05 is no sum
    def apply(rx, fn):
        return rx.sub(lambda m: m.group(0) if m.start() < cut else fn(m), full)
    for kind, rx, rep_ in SIGN_RULES:
        if not (negatives if kind == 'negative' else signs): continue
        def sub(m, rep_=rep_, kind=kind, s=full):
            if kind == 'negative':
                number = re.match(r'[\d.,]*\d', s[m.end():]).group(0)
                alone = s[m.end() + len(number):].lstrip()[:1] == ')'
                if re.search(r'<$', s[:m.start()]) and '-' in m.group(0):
                    # x<-2 may be a comparison, or R's assignment arrow
                    typed = '<' + m.group(0) + number
                    record('kept as typed, may be an assignment', typed, typed)
                    return m.group(0)
                if TIME_BEFORE_RE.search(s[:m.start()]) or TIME_AFTER_RE.match(s[m.end():]):
                    record('kept as typed, a time', m.group(0) + number, m.group(0) + number)
                    return m.group(0)
                if (re.search(r'(?:[\d)\]%]|(?<![^\W\d_])[^\W\d_])\s+$', s[:m.start()])
                        or alone and re.search(r'\([^\W\d_]+\s+$', s[:m.start()])):
                    # after a number or a lone letter (5 -3, B -1), or in parentheses with one word
                    # (columns -1), it may be a subtraction: kept as typed, and listed for checking.
                    # An en dash between two numbers (18 –44) is left for the range rule
                    if '–' in m.group(0) and re.search(r'\d%?\s+$', s[:m.start()]):
                        return m.group(0)
                    record('kept as typed, may be a subtraction', m.group(0) + number, m.group(0) + number)
                    return m.group(0)
                new = rep_(m); record(kind, m.group(0) + number, new.strip() + ('' if new.endswith('$') else ' ') + number)
                return new
            if kind == 'sign' and in_sum(m, s): return m.group(0)
            if kind == 'sign' and (re.match(r'\s*[-−–+×*/]\s*\d', s[m.end():])
                                   or re.search(r'\d\s*[-−–+×*/]\s*[\d.]+\s*$', s[:m.start()])):
                # a comparison with a sum on either side (x < 5-2, 5-2 < 4) is arithmetic: kept as
                # typed, and listed for checking
                record('kept as typed, in a sum', m.group(0).strip(), m.group(0).strip())
                return m.group(0)
            if kind == 'range' and _arithmetic(s, m.start(), m.end()):   # kept as typed, and listed
                record('kept as typed, in a sum', m.group(0).strip(), m.group(0).strip())
                return m.group(0)
            new = rep_(m) if callable(rep_) else m.expand(rep_)
            if kind == 'sign' and new[:1].isalpha() and re.search(r'[\w)\]%]$', s[:m.start()]):
                new = ' ' + new                           # x≠0: x not equal to 0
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
    if not signs: return full[cut:]
    def worked(m):
        if not in_sum(m, full) and not (in_table and '=' in full): return m.group(0)
        if m.group(1) and not subtracts(m, full):
            record('kept as typed, may be a range', m.group(0).strip(), m.group(0).strip())
            return m.group(0)
        new = 'minus' if m.group(1) else 'times'
        record('sign', m.group(0).strip(), new); return f' {new} '
    full = apply(WORKED_RE, worked)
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
    is said with its case: "capital N", "lowercase n" (rule F18). Left alone: a, A, i and I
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

def text_stretches(p):
    '''A paragraph's w:t elements, grouped into stretches read as one text whatever their
    formatting: (elements, whether it is a super- or subscript, whether a new line starts with it).
    An equation, a line break or a tab, or a change to or from a super- or subscript, ends a
    stretch.'''
    out, was, line = [], None, False
    for x in p.iter(qn('w:t'), qn('w:br'), qn('w:cr'), qn('w:tab'), q('m', 'oMath')):
        if x.tag != qn('w:t'):
            was = None; line = line or x.tag != q('m', 'oMath'); continue
        raised = x.getparent().find(qn('w:rPr') + '/' + qn('w:vertAlign')) is not None
        if raised == was: out[-1][0].append(x)
        else: out.append(([x], raised, line)); line = False
        was = raised
    return out

def put_text(ts, new):
    '''Write new over the text of the elements ts, each keeping what it had: a changed stretch goes
    to the element it started in, so formatting and links stay where they were.'''
    old = ''.join(x.text or '' for x in ts)
    owner = [k for k, x in enumerate(ts) for _ in x.text or '']
    parts = [''] * len(ts)
    for op, a, b, c, d in difflib.SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        if op == 'equal':
            for i in range(b - a): parts[owner[a + i]] += new[c + i]
        else: parts[owner[a - 1 if op == 'insert' and a else min(a, len(old) - 1)]] += new[c:d]
    for x, text in zip(ts, parts): x.text = text

SIGN_CHARS_RE = re.compile(r'[<>≤≥≠~∼≈±→↑↓⬆⬇✓✔✗✘]|\d\s*[-–]\s*\$?\d|' + MINUS_RE.pattern
                           + '|' + WORKED_RE.pattern)

def signs_pass(doc, code_id):
    '''Ranges, signs and negative numbers as words in the companion's sentences and tables. Headings,
    code and equations are left alone, and so are the numbers in a table made from program output,
    except that a negative one gets its word. Text is read across its formatting (an italic p in
    "p<0.05"). Records every change.'''
    W_P = qn('w:p')
    signs, negatives = ctx.S.SIGNS_AS_WORDS, ctx.S.NEGATIVES_AS_WORD
    where = ['the start']
    def style(e):
        ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
        return ps.get(qn('w:val')) if ps is not None else ''
    def record(kind, before, after):
        ctx.notes.changes.append((where[0], kind, before, after))
        if before != after:
            stats_inc('negative numbers as words' if kind == 'negative' else 'ranges and signs as words')
    def fix_para(e, in_table, signs=signs):
        seen = ''                                  # the paragraph's text before this stretch
        for ts, raised, line in text_stretches(e):
            old = ''.join(x.text or '' for x in ts)
            if line: seen = ''                     # a new line: what is above it isn't its context
            minus = negatives and not raised
            if (signs and SIGN_CHARS_RE.search(old)) or (minus and NEGATIVE_RE.search(old)):
                new = signs_said(old, in_table, record, seen, signs, minus)
                if new != old: put_text(ts, new)
                old = new
            seen += old
    for where[0], e in slide_sections(doc):
        if e.tag == W_P:
            st = style(e)
            if st.lower().startswith(('heading', 'title')) or st == code_id: continue
            fix_para(e, False)
        else:
            for p in e.iter(W_P): fix_para(p, True, signs and e not in ctx.notes.out_tables)

def paren_pass(doc, code_id):
    '''No space just inside parentheses: "( > 30 observations)" is "(greater than 30 observations)".
    Code and headings are left alone, and so is a gap that may be a blank to fill in.'''
    for _, e in slide_sections(doc):
        for p in [e] if e.tag == qn('w:p') else e.iter(qn('w:p')):
            st = _style(p)
            if st == code_id or st.lower().startswith(('heading', 'title')): continue
            for ts, _, _ in text_stretches(p):
                old = ''.join(x.text or '' for x in ts)
                new = re.sub(r'\( {1,2}(?=[^\s)])', '(', old)
                new = re.sub(r'(?<=[^\s(]) {1,2}\)', ')', new)
                if new != old: put_text(ts, new); stats_inc('spaces inside parentheses removed')

def list_pass(doc):
    '''Bullets as one Word list with levels, so a screen reader can say a bullet is under another,
    and Word leaves no gap between them. Word's own List Bullet 2 and 3 styles are separate lists. A
    level the slide skips is closed up (a first bullet is at the first level).'''
    W = lambda t: qn('w:' + t)
    names = {'ListBullet': 1, 'ListBullet2': 2, 'ListBullet3': 3}
    levels, held = [], []                       # [(paragraph, its level)], the levels open now
    for e in doc.element.body:
        name = _style(e) if e.tag == W('p') else ''
        if name not in names:
            held = [0] if name == 'ListNumber' else []       # bullets under a numbered step
            continue
        while held and held[-1] >= names[name]: held.pop()
        levels.append((e, len(held))); held.append(names[name])
    if not any(k for _, k in levels) and all(_style(e) == 'ListBullet' for e, _ in levels): return
    numbering = doc.part.numbering_part.element
    unused = lambda tag, i: max([int(x.get(W(i))) for x in numbering.findall(W(tag))] + [0]) + 1
    aid, nid = unused('abstractNum', 'abstractNumId'), unused('num', 'numId')
    an = etree.Element(W('abstractNum')); an.set(W('abstractNumId'), str(aid))
    etree.SubElement(an, W('multiLevelType')).set(W('val'), 'hybridMultilevel')
    for k in range(9):
        lvl = etree.SubElement(an, W('lvl')); lvl.set(W('ilvl'), str(k))
        for tag, val in (('start', '1'), ('numFmt', 'bullet'), ('lvlText', '\uf0b7'),
                         ('lvlJc', 'left')):
            etree.SubElement(lvl, W(tag)).set(W('val'), val)
        ind = etree.SubElement(etree.SubElement(lvl, W('pPr')), W('ind'))
        ind.set(W('left'), str(360 * (k + 1))); ind.set(W('hanging'), '360')
        fonts = etree.SubElement(etree.SubElement(lvl, W('rPr')), W('rFonts'))
        for a in ('ascii', 'hAnsi'): fonts.set(W(a), 'Symbol')
        fonts.set(W('hint'), 'default')
    first = numbering.find(W('num'))
    if first is not None: first.addprevious(an)
    else: numbering.append(an)
    num = etree.SubElement(numbering, W('num')); num.set(W('numId'), str(nid))
    etree.SubElement(num, W('abstractNumId')).set(W('val'), str(aid))
    for e, k in levels:
        ppr = e.get_or_add_pPr(); ppr.find(W('pStyle')).set(W('val'), 'ListBullet')
        numpr = ppr.get_or_add_numPr()
        numpr.get_or_add_ilvl().val = k; numpr.get_or_add_numId().val = nid
        if k: stats_inc('bullets nested in one list')

# ------------------------------------------------------------------ equations and spaces
LONG_GAP = 3                            # this many spaces in a row in an equation may be a blank to fill in

def equation_pass(doc):
    '''Every live equation in the document:
        left aligned, as the rest of the companion is (Word centers an equation on its own line)
        spaces around symbols removed (often left from LaTeX, and heard by some screen readers);
          a space beside a word of two letters or more is kept ("total effect", "0 if x > 3"),
          and so is one between two digits (1 2/3)
        a longer gap kept and flagged, since it may be a blank to fill in'''
    MR, MT = q('m', 'r'), q('m', 't')
    for para in doc.element.body.iter(q('m', 'oMathPara')):
        pr = para.find(q('m', 'oMathParaPr'))
        if pr is None: pr = etree.Element(q('m', 'oMathParaPr')); para.insert(0, pr)
        jc = pr.find(q('m', 'jc'))
        if jc is None: jc = etree.SubElement(pr, q('m', 'jc'))
        jc.set(q('m', 'val'), 'left')
    math_pr = doc.settings.element.find(q('m', 'mathPr'))
    jc = math_pr.find(q('m', 'defJc')) if math_pr is not None else None
    if jc is not None: jc.set(q('m', 'val'), 'left')
    def letters(text, at_end):
        t = unicodedata.normalize('NFKC', text)
        return re.search(r'[^\W\d_]{2,}$' if at_end else r'^[^\W\d_]{2,}', t) is not None
    def joins(text, at_end):
        t = unicodedata.normalize('NFKC', text)
        return bool(t) and (t[-1] if at_end else t[0]).isalnum()
    for where, block in slide_sections(doc):
        gaps = False
        for om in block.iter(q('m', 'oMath')):
            for parent in {r.getparent() for r in om.iter(MR)}:
                kids = [k for k in parent if not k.tag.endswith('Pr')]
                i = 0
                while i < len(kids):
                    if kids[i].tag != MR: i += 1; continue
                    j = i
                    while j < len(kids) and kids[j].tag == MR: j += 1
                    ts = [t for r in kids[i:j] for t in r.iter(MT)]
                    old = ''.join(t.text or '' for t in ts)
                    def space(m, old=old, first=i == 0, last=j == len(kids)):
                        nonlocal gaps
                        if len(m.group(0)) >= LONG_GAP: gaps = True; return m.group(0)
                        a, b = old[:m.start()], old[m.end():]
                        if a[-1:].isdigit() and b[:1].isdigit(): return ' '      # 1 2/3, not 12/3
                        # what is beside it: text, or a fraction, root or subscripted symbol
                        left = joins(a, True) if a else not first
                        right = joins(b, False) if b else not last
                        return ' ' if left and right and (letters(a, True) or letters(b, False)) else ''
                    new = re.sub(r'\s+', space, old)
                    if new != old and (new or len(kids) > j - i):
                        stats_inc('spaces around symbols in equations removed')
                        if new: put_text(ts, new)
                        else:                                   # nothing but a space between two parts
                            for r in kids[i:j]: parent.remove(r)
                    i = j
        if gaps:
            ctx.review.append(f'{where}: an equation has a long gap in it; if it is a blank to fill in, say so in words')

def keep_spaces(doc):
    '''Word drops a space at the start or end of a run's text unless the run says to keep it.'''
    for t in doc.element.body.iter(qn('w:t'), q('m', 't')):
        if t.text and t.text != t.text.strip():
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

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
