'''mathspeech.py -- spoken reading of Office Math, walked as a tree.

Used by pptx2word.py for a symbol or two inside a sentence, or for a symbol joined to
its meaning ("n means sample size"), within the Word companion. These improve the
listening experience, since symbols would otherwise be announced as an equation (E17
in the guide). Full equations stay live Word equations, navigable and read by the listener's
own screen reader.

It can also read a full equation, though live equations are better wherever they are
possible. equations.py --list uses this to draft a reading of each equation in a deck, to
compare with the reading PowerPoint writes into the PDF (E11, E19).

speak(math) -> str, where math is a list of m:oMath elements (ElementTree or lxml).

How it works: _node() turns each piece of the equation tree into Items (an operand, an
operator, a bracket); _join() turns a list of Items into words, deciding where to say
"times", "negative", "all of" and "all squared"; speak() runs the two over each equation.

Reading a linearized STRING of the math loses structure: a sub-and-superscript (d_i squared)
comes out as "di2", a summation's limits run together ("j equals 1nx"), and a bar over a
subscripted symbol breaks the parse. This script reads the m:oMath tree directly and applies the
equation-reading rules in the guide's equations chapter:

- operations spelled out ("minus", "times", "squared", "to the power of negative 8");
- fractions by length: "a divided by b" when short, otherwise "a fraction where the numerator
  is ... and the denominator is ...";
- where a root, a power or a subscript with more than one term stops, whenever more follows: "e to
  the power of a plus b, end of the power, equals c"; and after a short one, a comma: "e to the
  power of a, plus b". A long subscript's end is always said, since a comma after every short one
  would be too many;
- the same for the end of a fraction, a log or an absolute value, except that before an equals sign
  a comma is enough, since "equals" can't be part of it;
- a group in parentheses marked only where the order of operations doesn't give it already:
  "v sub i minus mu, all squared", "1 minus all of a plus b";
- implied multiplication read as "times", also in letters typed together (mx), but "P of A"
  and "P of A, given B" for a probability;
  E, Var and a few other names are read the same way; other letters before brackets, as in f(x)
  or c(age), could be either: unclear() lists them;
- ~ is "is distributed as" before a distribution, N(0, 1), and "tilde" in a model formula, y ~ x;
- a bar changes the symbol: mu bar, mu bar sub i.

What an item can leave open, for _join() to close: Item.scope is 'square root' (or another root),
'power', 'subscript', 'fraction', 'absolute value' or a function such as 'log', and Item.multi says
that it holds more than one term.
'''
import re
import unicodedata

# XML namespace for math
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'

GREEK = {
    'α': 'alpha', 'β': 'beta', 'γ': 'gamma', 'δ': 'delta', 'ε': 'epsilon', 'ζ': 'zeta',
    'η': 'eta', 'θ': 'theta', 'κ': 'kappa', 'λ': 'lambda', 'μ': 'mu', 'ν': 'nu', 'ξ': 'xi',
    'π': 'pi', 'ρ': 'rho', 'σ': 'sigma', 'τ': 'tau', 'φ': 'phi', 'ϕ': 'phi', 'χ': 'chi',
    'ψ': 'psi', 'ω': 'omega', 'Δ': 'capital delta', 'Σ': 'capital sigma', 'Ω': 'capital omega',
    'Φ': 'capital phi', 'Γ': 'capital gamma', 'Λ': 'capital lambda', 'Π': 'capital pi',
    'ϵ': 'epsilon', 'ϑ': 'theta', 'ι': 'iota', 'ο': 'omicron', 'υ': 'upsilon',
    'Θ': 'capital theta', 'Ξ': 'capital xi', 'Ψ': 'capital psi', 'Υ': 'capital upsilon',
}
OPS = {
    '=': 'equals', '≠': 'is not equal to', '<': 'is less than', '>': 'is greater than',
    '≤': 'is less than or equal to', '≥': 'is greater than or equal to', '≈': 'is approximately',
    '+': 'plus', '−': 'minus', '-': 'minus', '±': 'plus or minus', '×': 'times', '·': 'times',
    '⋅': 'times', '∗': 'times', '*': 'times', '/': 'divided by',
    '÷': 'divided by', '∈': 'is an element of',
    '∞': 'infinity', '→': 'goes to', '∝': 'is proportional to', '~': 'is distributed as',
    '∼': 'is distributed as', '∓': 'minus or plus', '≡': 'is equivalent to', '⇒': 'implies',
    '∉': 'is not an element of', '⊂': 'is a subset of', '⊆': 'is a subset of or equal to',
    '∪': 'union', '∩': 'intersection', '⊥': 'is perpendicular to',
}
UNITS = {'%': 'percent', '!': 'factorial', '′': 'prime'}        # said after what they follow
WORDS = {'∂': 'partial', '∇': 'nabla', '∀': 'for all', '∃': 'there exists', 'ℝ': 'the real numbers',
         'ℕ': 'the natural numbers', 'ℤ': 'the integers', 'ℚ': 'the rational numbers',
         'ℂ': 'the complex numbers'}
BARS = '|∣'                                     # P(A|B), or one side of |x|
RELATIONS = {'=', '≠', '<', '>', '≤', '≥', '≈', '∈', '→', '~', '∼', '∝', '≡', '⇒', '∉', '⊂', '⊆',
             '⊥'}
NARY = {'∑': 'sum', '∏': 'product', '∫': 'integral'}
FUNCS = {'min': 'the minimum of', 'max': 'the maximum of', 'log': 'the log of',
         'ln': 'the natural log of', 'exp': 'e to the power of', 'sin': 'sine of', 'cos': 'cosine of'}
UNDER = {'min': 'the minimum over', 'max': 'the maximum over', 'lim': 'the limit as'}
# names whose brackets hold what they are a function of: E[X], Var(X)
NAMES = {'E', 'Var', 'var', 'Cov', 'cov', 'Corr', 'corr', 'Cor', 'cor', 'SD', 'SE', 'sd', 'se',
         'odds', 'logit'}
# what follows ~ where it means "is distributed as"; anything else is a model formula, y ~ x
DISTRIBUTIONS = {'N', 'Normal', 'Bernoulli', 'Binomial', 'Poisson', 'Uniform', 'U', 'Beta',
                 'Gamma', 'Exponential', 'Multinomial', 'Dirichlet', 'iid'}
# what is closed in words even before an equals sign; for the rest, a comma is enough there
ENDS_ALWAYS = {'square root', 'root', 'power', 'subscript'}
ACCENTS = {'̂': 'hat', '̃': 'tilde', '̇': 'dot', '⃗': 'vector',
           '̄': 'bar', '̅': 'bar'}
OVER = {**ACCENTS, '^': 'hat', 'ˆ': 'hat', '¯': 'bar', '‾': 'bar', '˜': 'tilde'}  # typed above


# superscripts and subscripts typed as characters (x², β₁)
SUP_TYPED = '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻ⁿⁱ'
SUB_TYPED = '₀₁₂₃₄₅₆₇₈₉₊₋ₙᵢⱼₖₜ'
# a letter that means a probability when brackets follow it: P, Pr, p, P sub e
PROB_RE = re.compile(r'(?:P|Pr|Prob|prob|p)(?: sub \S+)?')
MARKS = {'prime': 'prime', '*': 'star', 'times': 'star', '†': 'dagger'}   # raised, but not powers
# two letters that are a name, a word or the start of one (lo and g), not a product
PAIRS = {'lo', 'df', 'ln', 'sd', 'se', 'or', 'if', 'of', 'in', 'is', 'to', 'at', 'as', 'by', 'no',
         'on'}
THOUSANDS_RE = re.compile(r'[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?')


def _norm(ch):
    n = unicodedata.normalize('NFKC', ch)
    return n if n else ch


class Item:
    '''One spoken piece. kind is "operand", "op" (operator/relation), "open"/"close", "comma",
    "bar", "prefix" (a sum), "postfix" (a power of a group) or "unit" (percent, factorial). typed
    marks characters typed one after another, so a number split over two runs can be rejoined.'''
    def __init__(self, text, kind='operand', simple=True, typed=False):
        self.text, self.kind, self.simple, self.typed = text, kind, simple, typed


def _local(e):
    return e.tag.split('}')[-1]


def _children(e, name):
    return e.find(M + name)


def _func_lead(name):
    '''How a function's name is said before what it is a function of, or None.'''
    return FUNCS.get(name) or (f'the {name} of' if name.startswith('log base ') else None)


def _func_scope(name):
    '''What a function leaves open, for "end of the log" once more of the equation follows.'''
    return 'power' if name == 'exp' else name.split()[0]


def _factors(buf):
    '''Letters typed together as a list: mx is m times x, and 2x is 2 times x. Longer ones are
    words or names, as are the pairs in PAIRS and the d of dx.'''
    pair = re.fullmatch(r'(\d*\.?\d+|[a-z])([a-z])', buf)
    return [pair[1], pair[2]] if pair and buf not in PAIRS and pair[1] != 'd' else [buf]


def _run_items(text, words=False):
    '''Characters of an m:r -> items. Letters and digits group into operands. words: the run is
    ordinary text, so its letters are never a product.'''
    items, buf, spaced = [], '', False
    plain = ''.join(n if len(n := _norm(c)) == 1 else c for c in text)
    for m in re.finditer(r'\blog[-−](?=[^\W\d_]{3})', plain):      # log-odds: a hyphen, not a minus
        text = text[:m.end() - 1] + '‐' + text[m.end():]

    def flush():
        nonlocal buf, spaced
        if buf:
            last = items[-1] if items else None
            if (spaced and last is not None and last.kind == 'operand' and last.text not in FUNCS
                    and re.search(r'[^\W\d_]{2}$', last.text) and re.match(r'[^\W\d_]{2}', buf)):
                last.text += f' {buf}'                      # "total effect": words, not a product
            else:
                parts = [buf] if words else _factors(buf)
                items.extend(Item(x, typed=not spaced) for x in parts)
            buf = ''
            spaced = False
    for ch in re.findall(f'(?<![\\d.]){THOUSANDS_RE.pattern}(?!\\d|,\\d)'
                         f'|[{SUP_TYPED}]+|[{SUB_TYPED}]+' r'|(?<=\d):(?=\d)|.', text, re.S):
        c = _norm(ch)
        if THOUSANDS_RE.fullmatch(ch):
            flush(); items.append(Item(ch, typed=True))
        elif ch in WORDS or c in WORDS:
            flush(); items.append(Item(WORDS.get(ch) or WORDS[c]))
        elif ch in ACCENTS and (buf or items):               # a hat typed after its letter
            flush(); items[-1].text += f' {ACCENTS[ch]}'
        elif c == '‐':                                       # a hyphen inside a word
            buf += '-'
        elif ch == ':' and buf[-1:].isdigit() and not text.rstrip().endswith(buf + ':'):
            buf += ch                                       # 3:1, a ratio
        elif ch[0] in SUP_TYPED or ch[0] in SUB_TYPED:
            flush()
            said = _join(_run_items(c))
            if ch[0] in SUB_TYPED: said = f'sub {said}'
            elif c[-1] not in '+−': said = _power(said)          # not a charge, Ca²⁺
            if items and items[-1].text == 'log' and ch[0] in SUB_TYPED:
                items[-1].text = f'log base {said[4:]}'
            elif items and items[-1].kind == 'operand' and not spaced: items[-1].text += f' {said}'
            else: items.append(Item(said, 'postfix'))
        elif c in OPS:
            flush()
            items.append(Item(c, 'op'))
        elif c in UNITS:
            flush(); items.append(Item(UNITS[c], 'unit'))
        elif c in BARS:
            flush(); items.append(Item(c, 'bar'))
        elif c in GREEK:
            flush()
            items.append(Item(GREEK[c]))
        elif c in '([{':
            flush(); items.append(Item(c, 'open'))
        elif c in ')]}':
            flush(); items.append(Item(c, 'close'))
        elif c == ',':
            flush(); items.append(Item(',', 'comma'))
        elif c == ':':
            flush(); items.append(Item(':', 'comma'))       # H0: a pause, not a product
        elif c.isspace():
            flush(); spaced = True
        elif c in NARY:
            flush(); items.append(Item(f'the {NARY[c]} of', 'prefix'))
        else:
            buf += c
    flush()
    return items


def _items(e):
    out = []
    if e is None:
        return out
    for c in e:
        out.extend(_node(c))
    return out


def _hold(it, other):
    '''Let an item that ends in another (a sum, in its last term) pass on what that leaves open.'''
    it.scope, it.multi = getattr(other, 'scope', None), getattr(other, 'multi', False)
    return it


def _lim(text):
    return text.replace('is not equal to', 'not equal to')


def _sum_lead(word, lo, hi):
    if lo and hi:
        return f'the {word} from {lo} to {hi} of'
    if lo:
        return f'the {word} over {lo} of'
    if hi:
        return f'the {word} to {hi} of'
    return f'the {word} of'


def _seq(e):
    '''Speak the children of a container (m:e, m:num, m:sub, m:oMath ...) as one phrase.'''
    return _join(_items(e))


def _closing(items, i):
    '''The index of the bracket that closes the one open at items[i], or the end of the list.'''
    depth = 0
    for k in range(i + 1, len(items)):
        if items[k].kind == 'open':
            depth += 1
        elif items[k].kind == 'close':
            if depth == 0:
                return k
            depth -= 1
    return len(items)


def _rejoin(items):
    '''Items with what a formatting change split put back together: a number (0. and 05), or a
    letter and the number typed after it (C and 1 sub Yes).'''
    out = []
    for it in items:
        last = out[-1] if out else None
        if (last is not None and last.kind == it.kind == 'operand' and last.typed and it.typed
                and re.match(r'[\d.]', it.text) and re.fullmatch(r'[\d.]+|[A-Za-z]', last.text)):
            out[-1] = Item(last.text + it.text, typed=True)
        elif (last is not None and last.kind == it.kind == 'operand' and last.typed and it.typed
                and last.text == 'lo' and re.match(r'g(?: sub |$)', it.text)):
            out[-1] = Item('log' + it.text[1:].replace(' sub ', ' base '), typed=True)
        elif (last is not None and last.text == 'log' and it.kind == 'postfix'
                and it.text.startswith('sub ')):            # log and a typed base, in two pieces
            out[-1] = Item(f'log base {it.text[4:]}', typed=True)
        elif (it.kind == 'operand' and it.typed and re.fullmatch(r'\d{3}(?:\.\d+)?', it.text)
                and len(out) > 1 and last.text == ',' and out[-2].typed
                and re.fullmatch(r'[1-9]\d{0,2}(?:,\d{3})*', out[-2].text)):
            out[-2:] = [Item(f'{out[-2].text},{it.text}', typed=True)]      # 27, comma, 755
        else:
            out.append(it)
    return out


def _parameters(items):
    '''Items with N(50,100) read as two numbers, not fifty thousand: a grouped number that is alone
    in the brackets after a letter. N(1,000, 25), log(1,000) and P(X > 1,000) keep theirs.'''
    out = list(items)
    for i in range(len(items) - 3, 0, -1):
        name, start, held, end = items[i - 1:i + 3]
        if (start.kind == 'open' and end.kind == 'close' and name.kind == 'operand'
                and re.fullmatch(r'[^\W\d_](?: sub \S+)?', name.text)
                and THOUSANDS_RE.fullmatch(held.text) and not re.search(',000', held.text)):
            parts = held.text.split(',')
            if hasattr(start, 'args'):                              # brackets PowerPoint built
                start.args, start.nargs = parts, len(parts)
                out[i + 1:i + 2] = [Item(', '.join(parts))]
            else:
                out[i + 1:i + 2] = [x for part in parts for x in (Item(',', 'comma'), Item(part))][1:]
    return out


def _with_respect(items):
    '''The dx that ends an integral, as "with respect to x".'''
    out = []
    for it in items:
        letter = re.fullmatch(r'(d)?([^\W\d_]|' + '|'.join(GREEK.values()) + ')', it.text)
        if it.kind == 'operand' and letter and letter[1]:
            out.append(Item(f', with respect to {letter[2]}', 'unit'))
        elif it.kind == 'operand' and letter and out and out[-1].text == 'd':
            out[-1] = Item(f', with respect to {letter[2]}', 'unit')
        else:
            out.append(it)
    return out


def _tilde(items, i):
    '''How ~ at items[i] is said: "is distributed as" before a distribution, and "tilde" in a
    model formula, y ~ x.'''
    after = items[i + 1:i + 3]
    if not after or after[0].kind != 'operand': return 'tilde'
    if after[0].text.split(' sub ')[0] in DISTRIBUTIONS: return OPS['~']
    listed = (len(after) > 1 and after[1].kind == 'open' and not after[1].has_sum
              and getattr(after[1], 'nargs', 1) > 1)
    return OPS['~'] if listed else 'tilde'


def _is_function(prev, inside):
    '''Whether the brackets after the item prev hold what it is a function of, as in P(A), rather
    than something multiplied by it. inside: the items in the brackets.

    - One bar in them, a condition, always does: P(visit|women), odds(visit|men).
    - After the name of a function, such as Var or E, they do too.
    - After P, Pr or p, so does a relation, P(Y = k), and anything with no sum in it, P(A).
      p(p + 1) and p(2) are products.'''
    name = getattr(prev, 'tail', prev.text)              # the P of "the log of P"
    if sum(x.kind == 'bar' for x in inside) == 1 or name in NAMES: return True
    if not PROB_RE.fullmatch(name) or not inside: return False
    ops = [x.text for x in inside if x.kind == 'op' and x.text not in '∪∩']
    if any(o in RELATIONS for o in ops): return True
    if name[0] == 'p' and re.fullmatch(r'[\d.]+', inside[0].text): return False
    return not ops


def _group(items, i, prev):
    '''How the group in brackets that opens at items[i] is marked aloud: (the words before it,
    whether a comma closes it). prev is the item before it.

    - A power: "v sub i minus mu, all squared". After an operation, the start is said too: "1 minus
      all of a plus b, squared". In a sum, "each" keeps the square on each term: "the sum of each
      v sub i minus mu, all squared". The square of a whole sum is "the whole sum squared".
    - A plus, a minus or an equals sign inside: "all of", where leaving it out would change the
      meaning ("n times all of n minus 1", "all of a plus b, times c"). Nothing where it wouldn't.
    - Anything else: nothing. The order of operations already groups it ("190 plus or minus 1
      times 6.5"), or it is a single symbol ("beta sub 1 times age").'''
    end = _closing(items, i)
    after, then = (items[end + 1:end + 3] + [None, None])[:2]
    held = items[i + 1:end]
    inside = _join(held)
    if len(held) == 1: held = getattr(held[0], 'inside', held)
    # a single sum or fraction opens with its own words, and needs no "all of"
    whole = ('' if re.match(r'(?:the|a fraction)\s', inside)
             and not any(x.kind == 'op' for x in held[1:]) else 'all of')
    adds = re.search(r'\b(?:plus|minus|equals)\s|\bis (?:less|greater|not equal)', inside)
    starts = (prev is None or prev.kind in ('open', 'comma')
              or prev.kind == 'op' and prev.text in RELATIONS)
    if after is not None and after.kind == 'postfix':
        in_sum = getattr(items[i], 'in_sum', False) or getattr(prev, 'in_sum', False)
        one_sum = (inside.startswith('the sum ')
                   and not re.search(r'\b(?:plus|minus) the sum\b', inside))
        if one_sum and not in_sum:
            after.said = f'the whole sum {after.text}' + (',' if then is not None else '')
            return '', True
        if not adds and not re.search(r'\s(?:times|divided|to the power of|squared|cubed)\b'
                                       r'|^(?:negative|a|the)\s', inside):
            return '', False
        if starts or in_sum:
            after.said = f'all {after.text}' + (',' if then is not None else '')
            each = in_sum and adds and not re.match(r'(?:a|the)\s', inside)
            return ('each' if each else ''), True
        return whole, True
    if not adds:
        divides = prev is not None and prev.kind == 'op' and prev.text in ('/', '÷')
        divisor = divides and bool(re.search(r'\s(?:times|divided)\s', inside))
        relation = after is not None and after.kind == 'op' and after.text in RELATIONS
        return (whole if divisor else ''), after is not None and (
            divisor and not relation                                  # a divided by all of b times c, plus d
            or bool(re.match(r'the\s', inside)))                       # (the sum of x) times b
    multiplied = after is not None and (after.kind in ('operand', 'open', 'prefix')
                                        or after.kind == 'op' and after.text in '×·⋅∗*/÷'
                                        or after.kind == 'unit')
    if not multiplied and (starts and not getattr(items[i], 'in_sum', False)
                           or prev is not None and prev.kind == 'op' and prev.text == '+'):
        return '', after is not None
    return whole, True


def _adds(items):
    '''Whether items hold more than one term or factor, so that their end has to be said.'''
    return (len(items) > 1 and not (len(items) == 2 and items[0].kind == 'op')
            or any(re.search(r'\b(?:plus|minus|times)\b', x.text) for x in items))


def _bar_words(items):
    '''How each bar in a list of items is said, by its place: one on its own in a group is a
    condition ("given"; "such that" in braces), and two are an absolute value.'''
    groups, said = [('', [])], {}

    def close():
        opened, at = groups.pop()
        if len(at) == 1 and at[0] > 0:
            said[at[0]] = ', such that' if opened == '{' else ', given'
        elif len(at) == 2:
            said[at[0]], said[at[1]] = 'the absolute value of', ','
    for k, it in enumerate(items):
        if it.kind == 'open': groups.append((it.text, []))
        elif it.kind == 'close' and len(groups) > 1: close()
        elif it.kind == 'bar': groups[-1][1].append(k)
    while groups: close()
    return said


def _join(items):
    '''Items -> text: operators spelled out, unary minus as "negative", juxtaposed operands as "times".'''
    items = _parameters(_rejoin(items))
    if any(x.text.startswith('the integral') for x in items): items = _with_respect(items)
    bars = _bar_words(items)
    out, prev = [], None
    commas = []       # for each group still open, whether a comma closes it
    dist = 0          # after ~: 1, then 2 at the distribution's name, 3 inside its brackets
    fn_args = None                  # 'list' after "N of": the next operand's commas become "and"
    # Brackets typed as characters, N ( mu , sigma ): mark an opening bracket whose group holds a
    # comma, so it reads as a function's list like a built one.
    for i, it in enumerate(items):
        if it.kind == 'open':
            # a sum in the brackets makes them a group, not a distribution's parameters
            inside = items[i + 1:]
            ends = next((k for k, x in enumerate(inside) if x.kind == 'close'), len(inside))
            it.has_sum = any(x.text in ('+', '×', '·', '*')
                             or re.search(r' (?:plus|times) ', x.text) for x in inside[:ends])
        if it.kind == 'open' and not hasattr(it, 'nargs'):
            depth = 0
            for later in items[i + 1:]:
                if later.kind == 'open': depth += 1
                elif later.kind == 'close':
                    if depth == 0: break
                    depth -= 1
                elif later.text == ',' and depth == 0:
                    it.nargs = 2; break
    for i, it in enumerate(items):
        scope = getattr(prev, 'scope', None)
        relation = it.kind == 'op' and it.text in RELATIONS
        if scope and getattr(prev, 'multi', False):
            if relation and scope not in ENDS_ALWAYS:
                out.append(',')                              # "equals" can't be part of it
            elif any(x.kind != 'close' for x in items[i:]):  # more follows: say where it stops
                out.append(f', end of the {scope.replace(" with a comma", "")},')
        elif it.kind == 'open' and getattr(prev, 'named', False):
            pass                     # log P(A), min f(x): the brackets belong to the letter
        elif scope and (it.kind in ('operand', 'open', 'prefix')
                        or it.kind == 'op' and it.text not in RELATIONS):
            out.append(',')          # "e to the power of a, plus b": the plus isn't in the power
        divided = it.kind == 'op' and it.text in ('/', '÷')
        if getattr(prev, 'frac', False) and (it.kind in ('operand', 'open', 'prefix') or divided):
            out.append(',')          # "1 divided by n, times the sum ...": the comma closes the fraction
        if prev is not None and getattr(prev, 'pause', False) and it.kind != 'close':
            out.append(',')          # a sum whose last term ends in a group
        if it.kind == 'op':
            unary = it.text in '−-' and (prev is None or prev.kind in ('op', 'open', 'comma'))
            if unary:
                out.append('negative')
                prev = Item('', 'op')
                continue
            if it.text == '+' and (prev is None or prev.kind in ('op', 'open', 'comma')):
                continue
            said = _tilde(items, i) if it.text in '~∼' else OPS[it.text]
            out.append(said); dist = 1 if said == OPS['~'] else 0
        elif it.kind == 'open':
            # Grouping is spoken, not punctuated (parentheses read badly aloud): _group() says how
            if (prev is not None and prev.kind == 'operand' and _func_lead(prev.text)
                    and out and out[-1] == prev.text):
                # exp(b0) typed as letters, not built as a function: read as one, "e to the power of"
                scope = _func_scope(prev.text)
                out[-1] = _func_lead(prev.text); fn_args = 'one'
                held = items[i + 1:_closing(items, i)]
                more = items[i + len(held) + 2] if i + len(held) + 2 < len(items) else None
                if len(held) == 1: held[0].scope = None     # "end of the log" says both have ended
                if len(held) == 1: held = getattr(held[0], 'inside', held)
                if more is None or more.kind == 'close': commas.append(False)
                elif _adds(held) and (scope in ENDS_ALWAYS or more.text not in RELATIONS):
                    commas.append(f', end of the {scope},')
                elif _adds(held): commas.append(True)
                else: commas.append(more.kind != 'op' or more.text not in RELATIONS)
                prev = it
                continue
            if dist == 2 and not it.has_sum:
                # X ~ N(0,1): a distribution and its parameters, "N of 0, 1"
                out.append('of'); prev = it; dist = 3; fn_args = None; commas.append(True)
                continue
            held = items[i + 1:_closing(items, i)]
            if len(held) == 1: held = getattr(held[0], 'inside', held)
            if (prev is not None and prev.kind == 'operand'
                    and any(x.kind == 'op' and x.text in RELATIONS for x in held)
                    and not _is_function(prev, held)):
                # e sub k (k = 1, 2, 3): a condition on what comes before it
                out.append(', where'); prev = it; commas.append(True)
                continue
            if prev is not None and prev.kind == 'operand' and getattr(it, 'nargs', 1) > 1 and out and out[-1] == prev.text:
                # N(mu, sigma): a letter with a list in brackets is a function of it, "N of mu and sigma"
                out.append('of'); prev = it; commas.append(True)
                fn_args = 'chars' if not hasattr(it, 'args') else 'list'   # typed brackets: commas are items
                continue
            end = _closing(items, i)
            inside = items[i + 1:end]
            if len(inside) == 1: inside = getattr(inside[0], 'inside', inside)
            after = items[end + 1] if end + 1 < len(items) else None
            if (prev is not None and prev.kind == 'operand' and out and out[-1] == prev.text
                    and _is_function(prev, inside)):
                # P(A), P(visit|women): "P of A", "P of visit, given women"; a comma closes it only
                # where what comes next could be taken as part of it
                ends = after is None or after.kind == 'op' and after.text in RELATIONS
                out.append('of'); commas.append(not (len(inside) == 1 and ends)); prev = it
                continue
            lead, comma = _group(items, i, prev)
            if prev is not None and prev.kind in ('operand', 'close', 'postfix', 'unit'):
                out.append('times')
            out.append(lead); commas.append(comma)
        elif it.kind == 'close':
            if fn_args == 'chars': fn_args = None
            ends = commas.pop() if commas else True
            if ends: out.append(ends if isinstance(ends, str) else ',')
            it.ends_dist = dist == 3; dist = 0
        elif it.kind == 'comma':
            out.append('and' if fn_args == 'chars' and it.text == ',' else it.text)
        elif it.kind == 'unit':
            out.append(it.text)
        elif it.kind == 'bar':
            first = bars.get(i) == 'the absolute value of'
            if first and prev is not None and prev.kind in ('operand', 'close', 'postfix', 'unit'):
                out.append('times')
            out.append(bars.get(i, 'vertical bar'))
            prev = Item('', 'close' if bars.get(i) == ',' else 'op')
            continue
        elif it.kind == 'prefix':
            if prev is not None and prev.kind in ('operand', 'close', 'postfix', 'unit'):
                out.append(', times' if prev.kind == 'postfix' else 'times')
            out.append(it.text)
            prev = Item('', 'op'); prev.in_sum = not getattr(it, 'derivative', False)
            continue
        elif it.kind == 'postfix':
            out.append(getattr(it, 'said', it.text))
        else:
            if prev is not None and prev.kind == 'operand' and prev.text == 'S' and \
                    (it.text in ('E', 'D') or it.text.startswith(('E ', 'D '))):
                out[-1] = 'S' + it.text
                prev = Item(out[-1])
                continue
            if (prev is not None and prev.kind == 'operand' and out and out[-1] == prev.text == 'P'
                    and re.match(r'C sub \d', it.text)):
                out[-1] = 'P' + it.text                  # PC1, a principal component
                prev = it
                continue
            if (prev is not None and prev.kind == 'operand' and out and out[-1] == prev.text
                    and prev.text not in ('min', 'max') and _func_lead(prev.text)):
                if getattr(it, 'scope', None) != 'power' or not it.multi:
                    it.named = bool(re.fullmatch(r'[^\W\d_]|Pr', it.text))
                    it.scope = _func_scope(prev.text)
                out[-1] = _func_lead(prev.text)         # log typed as letters: "the log of price"
            elif getattr(prev, 'ends_dist', False):
                out.append(', and')                      # a second statement on the same line
            elif prev is not None and prev.text in ('for all', 'there exists', 'partial'):
                pass
            elif it.text in ('for all', 'there exists') and prev is not None:
                out.append(',')
            elif prev is not None and prev.kind in ('operand', 'close', 'postfix', 'unit'):
                out.append(', times' if prev.kind == 'postfix' else 'times')
            txt = it.text
            if getattr(it, 'frac', False) and out and out[-1] == OPS['/']:
                out.append('all of')                     # a divided by all of b divided by c
            if txt in ('...', '…', '⋯'):
                txt = 'and so on'
            if re.fullmatch(r'\.\d+', txt):
                txt = '0' + txt
            if fn_args == 'list':
                txt = txt.replace(', ', ' and ')
            if fn_args != 'chars': fn_args = None
            out.append(txt)
            dist = 2 if dist == 1 and re.search(r'[^\W\d_]', txt) else dist if dist == 3 else 0
        prev = it
    if items and getattr(items[-1], 'derivative', False): out[-1] = out[-1][:-len(' of')]
    s = ' '.join(x for x in out if x)
    s = re.sub(r'([(\[{]) ', r'\1', s)
    s = re.sub(r' ([)\]}])', r'\1', s)
    s = re.sub(r' ([,:])', r'\1', s)
    s = re.sub(r',(\s*,)+', ',', s)
    return s.strip().rstrip(',').strip()


def _is_simple(text):
    '''Short enough to read as "a divided by b" without losing the scope.'''
    if re.fullmatch(r'the square root of \S+', text):
        return True
    words = text.split()
    return len(words) <= 3 and not any(w in ('plus', 'minus', 'times', 'fraction', 'sum') for w in words)


# What an equation is built with, other than plain letters: accents, bars, scripts, fractions, ...
BUILT = {'acc', 'bar', 'box', 'borderBox', 'd', 'eqArr', 'f', 'func', 'groupChr', 'limLow',
         'limUpp', 'm', 'nary', 'phant', 'rad', 'sPre', 'sSub', 'sSup', 'sSubSup'}


def _index(e):
    '''The words under or over a sum, or in a subscript, where letters together are indices: ij.
    Only for letters and numbers typed plainly: in sigma sub x bar, the bar is read too.'''
    if any(_local(x) in BUILT for x in e.iter()): return _seq(e)
    typed = ''.join(_norm(c) for t in e.iter(M + 't') for c in t.text or '').strip()
    return typed if re.fullmatch('[A-Za-z0-9]{1,3}', typed) else _seq(e)


def _sub(sub):
    '''A subscript's words, and whether it has more than one term. Letters and numbers typed apart
    are one subscript, "x sub 1ij", not a product.'''
    if re.fullmatch('[A-Za-z0-9]{1,3}', _index(sub)): return _index(sub), False
    items = _items(sub)
    if len(items) > 1 and all(x.typed and re.fullmatch('[A-Za-z0-9]{1,3}', x.text) for x in items):
        return ''.join(x.text for x in items), False
    said = _join(items)
    return said, bool(re.search(r'\b(?:plus|minus|times|divided)\b', said))


def _power(sup):
    s = sup.strip()
    if s == '2':
        return 'squared'
    if s == '3':
        return 'cubed'
    if s in MARKS:
        return MARKS[s]
    return f'to the power of {s}'


def _derivative(top, bottom):
    '''d/dx or a partial derivative, written as a fraction: "the derivative with respect to x of".
    None for any other fraction.'''
    words = {'d': 'derivative', 'partial': 'partial derivative'}
    if not top or not bottom: return None
    mark = 'partial' if bottom[0].text == 'partial' else 'd' if bottom[0].text[:1] == 'd' else None

    def rest(items):
        '''What follows the d, or None if there is no d.'''
        if items[0].kind != 'operand': return None
        if items[0].text == mark: return _join(items[1:])
        if mark == 'd' and re.fullmatch(r'd[^\W\d_]', items[0].text):
            return _join([Item(items[0].text[1:])] + items[1:])
        return None
    if mark is None: return None
    of, by = rest(top), rest(bottom)
    if of is None or not by or not re.match(r'[^\W\d_]', by) or len(by.split()) > 3: return None
    it = Item(f'the {words[mark]}' + (f' of {of}' if of else '') + f' with respect to {by}'
              + ('' if of else ' of'), 'operand' if of else 'prefix')
    it.derivative = not of
    return it


def _node(e):
    '''One element of the equation tree -> a list of Items. Each branch below handles one
    kind of structure: a run of characters, a fraction, a root, scripts (sub, sup), an
    accent or bar, a large operator (sum, product), brackets, a function, limits.'''
    tag = _local(e)
    if tag in ('rPr', 'ctrlPr', 'oMathParaPr', 'fPr', 'radPr', 'dPr', 'naryPr', 'sSubPr',
               'sSupPr', 'sSubSupPr', 'barPr', 'accPr', 'funcPr', 'eqArrPr', 'boxPr',
               'borderBoxPr', 'limLowPr', 'limUppPr', 'groupChrPr', 'mPr', 'sPrePr'):
        return []
    if tag == 'r':                                   # a run of characters
        t = ''.join(x.text or '' for x in e.iter(M + 't'))
        return _run_items(t, words=e.find(M + 'rPr/' + M + 'nor') is not None)
    if tag == 'f':                                   # a fraction: short ones as "a divided by b"
        top, bottom = _items(_children(e, 'num')), _items(_children(e, 'den'))
        slope = _derivative(top, bottom)
        if slope: return [slope]
        num, den = _join(top), _join(bottom)
        ends = getattr(top[-1], 'scope', None) if top else None
        if _is_simple(num) and _is_simple(den):
            # "the square root of n, divided by sigma": the root is only over n
            it = Item(f'{num}{"," * (ends == "square root")} divided by {den}', simple=False)
            it.frac = True
        else:
            pause = ',' if ',' in num else ''       # the last comma in it needs a partner
            if ends and getattr(top[-1], 'multi', False): pause = f', end of the {ends},'
            it = Item(f'a fraction where the numerator is {num}{pause} '
                      f'and the denominator is {den}', simple=False)
            inner = bottom and getattr(bottom[-1], 'scope', '') in ('fraction', 'whole fraction')
            it.scope, it.multi = 'whole fraction' if inner else 'fraction', True
        return [it]
    if tag == 'rad':                                 # a root
        inner = _seq(_children(e, 'e'))
        deg = _children(e, 'deg')
        dtxt = _seq(deg) if deg is not None else ''
        root = 'the square root of' if not dtxt else f'the {dtxt} root of'
        it = Item(f'{root} {inner}', simple=False)
        it.multi = not _is_simple(inner)
        it.scope = 'square root' if not dtxt else 'root'
        return [it]
    if tag in ('sSup', 'sSub', 'sSubSup'):          # sub- and superscripts: "x sub i squared"
        base_items = _items(_children(e, 'e'))
        sub = _children(e, 'sub')
        sup = _children(e, 'sup')
        if len(base_items) == 1 and base_items[0].kind == 'prefix':      # a sum written as a symbol with scripts
            word = base_items[0].text[len('the '):-len(' of')]
            lo = _lim(_index(sub)) if sub is not None else ''
            hi = _seq(sup) if sup is not None else ''
            return [Item(_sum_lead(word, lo, hi), 'prefix')]
        if base_items and base_items[-1].kind == 'close' and sup is not None and sub is None:
            said = _seq(sup)                         # (a minus b) split as ( ... )^2
            it = Item(_power(said), 'postfix')
            if said not in ('2', '3', *MARKS): it.scope, it.multi = 'power', not _is_simple(said)
            return base_items + [it]
        base = _join(base_items)
        if base == WORDS['ℝ']: base = 'R'                # R to the power of n
        text = base
        typed = len(base_items) == 1 and base_items[0].typed
        if sub is not None:
            said, long = _sub(sub)
            pair = ',' in said and not long    # beta sub 2, j
            if base in ('log', 'ln'):
                it = Item(f'log base {said}', typed=typed)
                if sup is None: return [it]
            text += f' sub {said}' + (', end of the subscript' + ',' * (sup is not None)) * (
                long or pair and sup is not None)
        it = Item(text, typed=typed)
        if sup is not None:
            said = _seq(sup)
            if getattr(base_items[-1] if base_items else None, 'scope', '') == 'absolute value':
                it.text += ', all' if base_items[-1].multi else ','     # |a - b| squared
            it.text += f' {_power(said)}'
            if said not in ('2', '3', *MARKS): it.scope, it.multi = 'power', not _is_simple(said)
        elif sub is not None and long: it.scope = 'subscript'        # a comma, if more follows
        elif sub is not None and pair: it.scope, it.multi = 'subscript with a comma', True
        return [it]
    if tag in ('bar', 'acc'):                       # a bar or accent: "mu bar", "y hat"
        word = 'bar'
        if tag == 'acc':
            ch = e.find(M + 'accPr/' + M + 'chr')
            word = ACCENTS.get(ch.get(M + 'val') if ch is not None else '̂', 'accent')
        else:
            pos = e.find(M + 'barPr/' + M + 'pos')
            if pos is not None and pos.get(M + 'val') == 'bot':
                word = 'underbar'
        base_el = _children(e, 'e')
        # mu-bar sub i: the accent belongs to the symbol, the subscript to the accented symbol
        kids = [k for k in base_el if _local(k) not in ('ctrlPr',)] if base_el is not None else []
        if len(kids) == 1 and _local(kids[0]) == 'sSub':
            b = _seq(_children(kids[0], 'e')); s = _seq(_children(kids[0], 'sub'))
            return [Item(f'{b} {word} sub {s}')]
        return [Item(f'{_seq(base_el)} {word}')]
    if tag == 'nary':                               # a sum, product or integral with its limits
        chr_el = e.find(M + 'naryPr/' + M + 'chr')
        ch = chr_el.get(M + 'val') if chr_el is not None else '∫'
        word = NARY.get(ch, 'sum')
        sub = _children(e, 'sub'); sup = _children(e, 'sup')
        st = _index(sub) if sub is not None else ''
        su = _seq(sup) if sup is not None else ''
        inside = _items(_children(e, 'e'))
        if word == 'integral': inside = _with_respect(inside)
        if inside and inside[0].kind == 'open':
            inside[0].in_sum = True
        body = _join(inside)
        lead = _sum_lead(word, _lim(st), su)
        it = _hold(Item(f'{lead} {body}', simple=False), inside[-1] if inside else None)
        it.pause = bool(inside) and inside[-1].kind in ('close', 'postfix')
        return [it]
    if tag == 'd':                                   # brackets; |x| as "the absolute value of"
        beg = e.find(M + 'dPr/' + M + 'begChr')
        end = e.find(M + 'dPr/' + M + 'endChr')
        b = beg.get(M + 'val') if beg is not None else '('
        en = end.get(M + 'val') if end is not None else ')'
        parts = [_seq(x) for x in e.findall(M + 'e')]
        if b == '|' and en == '|':
            it = Item(f'the absolute value of {" , ".join(parts)}')
            held = [x for y in e.findall(M + 'e') for x in _items(y)]
            it.scope, it.multi = 'absolute value', _adds(held)
            return [it]
        inside = [_rejoin(_items(x)) for x in e.findall(M + 'e')]
        sep = e.find(M + 'dPr/' + M + 'sepChr')
        if len(parts) == 2 and sep is not None and (sep.get(M + 'val') or '') in BARS and b != '|':
            inside = [inside[0] + [Item('|', 'bar')] + inside[1]]      # P(A|B), built as two parts
            parts = [_join(inside[0])]
        elif len(parts) == 1 and b == '{' and sum(x.kind == 'bar' for x in inside[0]) == 1:
            parts = [parts[0].replace(', given', ', such that')]
        inner = ', '.join(parts)
        if not b: return [_hold(Item(inner), inside[-1][-1] if inside and inside[-1] else None)]
        op = Item(b, 'open'); op.args = parts
        op.nargs = max(len(parts), 1 + any(x.text == ',' for x in inside[0]))
        held = _hold(Item(inner), inside[-1][-1] if inside and inside[-1] else None)
        if len(parts) == 1: held.inside = _rejoin(inside[0])
        return [op, held, Item(en, 'close')]
    if tag == 'func':                               # a named function: log, min, max …
        name = _seq(_children(e, 'fName')).strip()
        arg_el = _children(e, 'e')
        # min(k-1, r-1): read the arguments joined by "and"
        dk = [k for k in arg_el if _local(k) == 'd'] if arg_el is not None else []
        if len(dk) == 1 and len([k for k in arg_el if _local(k) not in ('ctrlPr',)]) == 1:
            args = ' and '.join(_seq(x) for x in dk[0].findall(M + 'e'))
        else:
            args = _seq(arg_el)
        lead = _func_lead(name) or f'{name} of'
        under = _children(e, 'fName').find(M + 'limLow')
        if under is not None and _seq(_children(under, 'e')) in UNDER:
            lead = f'{UNDER[_seq(_children(under, "e"))]} {_seq(_children(under, "lim"))} of'
        last = _items(arg_el)[-1:] if len(dk) != 1 else _items(dk[0].find(M + 'e'))[-1:]
        it = _hold(Item(f'{lead} {args}', simple=False), last[0] if last else None)
        inside = _items(dk[0].find(M + 'e')) if len(dk) == 1 else _items(arg_el)
        if _adds(inside) or not (it.scope and it.multi):
            it.named = bool(re.fullmatch(r'[^\W\d_]|Pr', args))
            if it.named: it.tail = args
            it.scope, it.multi = _func_scope(name or 'function'), _adds(inside)
        return [it]
    if tag in ('limLow', 'limUpp'):                 # a limit written under or over a symbol
        base_items = _items(_children(e, 'e'))
        above = ''.join(x.text or '' for x in _children(e, 'lim').iter(M + 't')).strip()
        if tag == 'limUpp' and above in OVER:            # a hat typed over a letter
            return [Item(f'{_join(base_items)} {OVER[above]}')]
        lim = _index(_children(e, 'lim'))
        if len(base_items) == 1 and base_items[0].kind == 'prefix':
            t = base_items[0].text
            if tag == 'limLow':
                word = t[len('the '):-len(' of')]
                return [Item(_sum_lead(word, _lim(lim), ''), 'prefix')]
            if ' over ' in t:                        # the sum over j equals 1 of -> from ... to n
                head, lo = t[:-len(' of')].split(' over ', 1)
                return [Item(f'{head} from {lo} to {lim} of', 'prefix')]
            return [Item(t[:-len(' of')] + f' to {lim} of', 'prefix')]
        return [Item(f'{_join(base_items)} {"under" if tag == "limLow" else "over"} {lim}')]
    if tag == 'eqArr':                              # equations on lines of their own
        return [Item('; '.join(x for x in map(_seq, e.findall(M + 'e')) if x))]
    if tag in ('oMath', 'e', 'num', 'den', 'sub', 'sup', 'deg', 'fName', 'box', 'borderBox',
               'oMathPara', 'groupChr', 'limLow', 'limUpp', 'lim'):
        sub_items = _items(e)
        if len(sub_items) == 1 or (sub_items and all(i.kind == 'op' for i in sub_items)):
            return sub_items
        txt = _join(sub_items)
        return [Item(txt)] if txt else []
    items = []
    for c in e:
        items.extend(_node(c))
    return items


def _as_typed(e):
    '''An equation's characters in a row, with the brackets PowerPoint builds around a group.'''
    if e.tag == M + 't': return ''.join(_norm(c) for c in e.text or '')
    inside = [_as_typed(c) for c in e]
    if e.tag != M + 'd': return ''.join(inside)
    ends = [e.find(f'{M}dPr/{M}{x}') for x in ('begChr', 'endChr')]
    a, b = (x.get(M + 'val') if x is not None else y for x, y in zip(ends, '()'))
    return a + ''.join(inside) + b


def unclear(math):
    '''Letters before brackets that could be a function or a product, in a list of m:oMath elements:
    f(x) is f of x, and c(age) may be c times age. As typed, for a person to decide; speak() reads
    them as products, except p(x), which it reads as a probability. P(A) is clear enough to leave
    out, and so are a condition, a list and n(n - 1), where the letter is in the brackets too.'''
    text, found = ''.join(_as_typed(m) for m in math), []
    for m in re.finditer(r'(?<![A-Za-z])([A-Za-z])\s*\(([^()]+)\)', text):
        name, inside = m.groups()
        if name == 'E' or any(c in BARS or c == ',' or c in RELATIONS for c in inside): continue
        adds = any(c in OPS for c in inside)
        if not adds and name == 'P' or adds and re.search(f'(?<![A-Za-z]){name}(?![A-Za-z])', inside):
            continue
        found.append(m[0])
    return found


def unread(said):
    '''The signs left in a reading that have no words here, for a person to put into words.'''
    return sorted({c for c in said if not c.isascii() and not c.isalpha()})


def speak(math):
    '''List of m:oMath elements -> spoken reading.'''
    parts = []
    for m in math:
        parts.append(_join([it for c in m for it in _node(c)]))
    s = ' '.join(p for p in parts if p)
    s = re.sub(r'\s+', ' ', s).replace(' ,', ',').replace(',,', ',').strip(' ,')
    return s
