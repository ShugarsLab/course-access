'''mathtext.py -- short math in prose:
    whether an inline equation is short enough to say in words (is_short_math, math_words)
    superscripts and subscripts typed as characters or runs (superscript_words, typed_powers,
      join_exponents, subscript_said, subscripted_symbol)
    an equation split around a text minus, joined again (merge_split_math)'''
import copy, re
import mathspeech
from . import context as ctx
from .common import GREEK_LETTERS, MATH_STRUCT, NS, OPERATOR_TEXT, RELATION_RE, local, mrun, q, stats_inc

# ------------------------------------------------------------------ math
def math_text(el):
    return ''.join(x.text or '' for x in el.iter(q('m', 't')))

def is_short_math(om):
    '''Short math, written as words in a sentence because Word announces "begin equation" for each
    equation. Short means a symbol or two (mu, beta sub 1, alpha = 0.05): up to SHORT_MATH_CHARS
    characters, with no structure such as a fraction, root or sum. With SHORT_MATH 'single
    symbol', only a symbol with no sign or operator counts. Full equations stay live Word
    equations, and so does f(x), which could be f of x or f times x: it is flagged.'''
    lin = math_text(om).replace(' ', '')
    if not lin or len(lin) > ctx.S.SHORT_MATH_CHARS: return False
    if ctx.S.SHORT_MATH == 'single symbol' and (RELATION_RE.search(lin) or any(c in OPERATOR_TEXT for c in lin)):
        return False                                           # alpha = 0.05 stays an equation
    if any(local(e) in MATH_STRUCT for e in om.iter()
           if isinstance(e.tag, str) and e.tag.startswith('{%s}' % NS['m'])): return False
    for typed in mathspeech.unclear([om]):
        ctx.review.append(f'{ctx.notes.where}: "{typed}" stays an equation, since it could mean '
                          f'"{typed[0]} of ..." or "{typed[0]} times ..."; write the words if it '
                          'should be read in the sentence')
        return False
    return True

def math_words(om, where):
    '''Short math as words, read by mathspeech.py ("beta sub 0"); a symbol in a sentence's own
    parentheses keeps them ("observed (P sub o)").'''
    t = math_text(om).strip()
    if len(t) > 2 and t[0] == '(' and t[-1] == ')' and t[1:-1].count('(') == t[1:-1].count(')'):
        # A symbol in parentheses inside a sentence, "observed (P sub o)": the parentheses are the
        # sentence's, not a group, so they aren't read as a group.
        inner = copy.deepcopy(om)
        ts = [x for x in inner.iter(q('m', 't')) if x.text]
        ts[0].text = ts[0].text.lstrip()[1:]; ts[-1].text = ts[-1].text.rstrip()[:-1]
        return '(' + math_words(inner, where) + ')'
    s = mathspeech.speak([om]).strip()
    if 'is distributed as' in s:
        ctx.review.append(f'{where}: "{math_text(om)}" written as "{s}"; in a model formula say "tilde"')
    return s

def strip_trailing_colon(math_el):
    ts = [x for x in math_el.iter(q('m', 't')) if (x.text or '').strip()]
    if ts and ts[-1].text.rstrip().endswith(':'):
        ts[-1].text = ts[-1].text.rstrip()[:-1]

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

def not_a_power(before, after):
    '''Whether a superscript number isn't a power: a charge (Ca2+, its sign superscript too), or a
    number written before its word, as a mass number (14C) or a note mark. Read as a power, either
    would say something else.'''
    if re.match('[⁺⁻]', after): return True
    return bool(re.search(r'(?:^|[\s(])$', before) and re.match(r'[^\W\d_]', after))

def typed_powers(line, before, said, kept):
    '''A line with the superscript numbers typed as characters (x², 10⁻¹²) in words, and whether it
    ends on such words. before: the text before the line. said(typed, words) records each;
    kept(typed) flags one that isn't a power (not_a_power), which stays as typed.'''
    worded = False
    def words_for(m):
        nonlocal worded
        ahead, rest = before + line[:m.start()], line[m.end():]
        if not_a_power(ahead, rest):
            kept(m.group(0) + re.match('[⁺⁻]?', rest).group(0)); return m.group(0)
        words = superscript_words(m.group(0).translate(SUP_DIGITS), ahead)
        sym = (re.findall(r'\S+$', line[:m.start()]) or [''])[0]
        said(sym + m.group(0), sym + words)
        if not rest: worded = True
        return words + (' ' if re.match(r'\w', rest) else '')
    return SUP_CHARS_RE.sub(words_for, line), worded

def join_exponents(pieces, raised):
    '''A line's pieces, (text, formatting) pairs, with a superscript number typed in several pieces
    made one: a minus, 1 and 2 after 10 are −12, never "negative 1 squared". raised(piece) says
    whether a piece is superscript text.'''
    out, k = [], 0
    while k < len(pieces):
        end = k
        if raised(pieces[k]) and re.fullmatch(r'\s*[-−–]?\s*\d*', pieces[k][0]):
            end = k + 1
            while (end < len(pieces) and raised(pieces[end])
                   and re.fullmatch(r'\d+\s*', pieces[end][0])): end += 1
        text = ''.join(t for t, _ in pieces[k:end])
        if end - k > 1:
            out.append((re.sub(r'^\s*[-−–]\s*', '−', text), pieces[k][1])); k = end
        else:
            out.append(pieces[k]); k += 1
    return out

# a subscript run: i, j1, (i), or a word (Y with "predicted" under it)
SUB_RUN_RE = re.compile(r'\s*\(?([\w,]{1,4}|[A-Za-z]{5,15})\)?\s*')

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
    '''The text before a subscript run, split so "sub" can go in: (the text before the symbol, the
    symbol as said, the symbol as typed, a power typed before the subscript). A Greek letter is
    said by name, and a combining accent as its word (θ̂ -> theta hat). A power written between
    the symbol and its subscript (σ² then i) is returned to go after the subscript: sigma sub i
    squared.'''
    power = ''
    m = POWER_END_RE.search(tail)
    if m and m.start() > 0 and not tail[m.start() - 1].isspace():
        power, tail = m.group(0), tail[:m.start()]
    m = re.search(r'([^\s(\[{]*?)(\S)([' + re.escape(ACCENT_CHARS) + r']*)$', tail)   # (exp(β, Residual
    if not m or not m.group(0): return tail, '', '', power
    letter, acc = m.group(2), m.group(3)
    said = m.group(1) + GREEK_LETTERS.get(letter, letter) + ''.join(' ' + mathspeech.ACCENTS[a] for a in acc)
    return tail[:m.start()], said, m.group(0), power
