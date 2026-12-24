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
- "end of the square root" only when nothing else marks where the radical stops;
- a group in parentheses marked only where the order of operations doesn't give it already:
  "v sub i minus mu, all squared", "1 minus all of a plus b";
- implied multiplication read as "times";
- a bar changes the symbol: mu bar, mu bar sub i.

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
    '⋅': 'times', '∗': 'times', '/': 'divided by', '÷': 'divided by', '∈': 'is an element of',
    '∞': 'infinity', '→': 'goes to', '∝': 'is proportional to', '~': 'is distributed as',
    '∼': 'is distributed as', '%': 'percent',
}
RELATIONS = {'=', '≠', '<', '>', '≤', '≥', '≈', '∈', '→', '~', '∼', '∝'}
NARY = {'∑': 'sum', '∏': 'product', '∫': 'integral'}
FUNCS = {'min': 'the minimum of', 'max': 'the maximum of', 'log': 'the log of',
         'ln': 'the natural log of', 'exp': 'e to the power of', 'sin': 'sine of', 'cos': 'cosine of'}
ACCENTS = {'̂': 'hat', '̃': 'tilde', '̇': 'dot', '⃗': 'vector',
           '̄': 'bar', '̅': 'bar'}


def _norm(ch):
    n = unicodedata.normalize('NFKC', ch)
    return n if n else ch


class Item:
    '''One spoken piece: kind is "op" (operator/relation), "operand", or "open"/"close".'''
    def __init__(self, text, kind='operand', simple=True):
        self.text, self.kind, self.simple = text, kind, simple


def _local(e):
    return e.tag.split('}')[-1]


def _children(e, name):
    return e.find(M + name)


def _run_items(text):
    '''Characters of an m:r -> items. Letters and digits group into operands.'''
    items, buf = [], ''

    def flush():
        nonlocal buf
        if buf:
            items.append(Item(buf))
            buf = ''
    for ch in text:
        c = _norm(ch)
        if c in OPS:
            flush()
            items.append(Item(c, 'op'))
        elif c in GREEK:
            flush()
            items.append(Item(GREEK[c]))
        elif c in '([{':
            flush(); items.append(Item(c, 'open'))
        elif c in ')]}':
            flush(); items.append(Item(c, 'close'))
        elif c == ',':
            flush(); items.append(Item(',', 'comma'))
        elif c.isspace():
            flush()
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
    inside = _join(items[i + 1:end])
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
        if not adds and not re.search(r'\s(?:times|divided)\s|^(?:negative|a|the)\s', inside):
            return '', False
        if starts or in_sum:
            after.said = f'all {after.text}' + (',' if then is not None else '')
            each = in_sum and adds and not re.match(r'(?:a|the)\s', inside)
            return ('each' if each else ''), True
        return 'all of', True
    if not adds:
        divides = prev is not None and prev.kind == 'op' and prev.text in '/÷'
        return ('all of' if divides and re.search(r'\s(?:times|divided)\s', inside) else ''), False
    multiplied = after is not None and (after.kind in ('operand', 'open', 'prefix')
                                        or after.kind == 'op' and after.text in '×·⋅∗/÷')
    if not multiplied and (starts or prev.kind == 'op' and prev.text == '+'):
        return '', after is not None
    return 'all of', True


def _join(items):
    '''Items -> text: operators spelled out, unary minus as "negative", juxtaposed operands as "times".'''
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
                elif later.kind == 'comma' and depth == 0:
                    it.nargs = 2; break
    for it in items:
        if prev is not None and getattr(prev, 'rad', False) and getattr(prev, 'multi', False) \
                and not prev.text.endswith('square root,'):
            out.append(', end of the square root,')   # a multi-term radical followed by more math
        if prev is not None and getattr(prev, 'frac', False) and it.kind in ('operand', 'open', 'prefix'):
            out.append(',')          # "1 divided by n, times the sum ...": the comma closes the fraction
        if it.kind == 'op':
            unary = it.text in '−-' and (prev is None or prev.kind in ('op', 'open', 'comma'))
            if unary:
                out.append('negative')
                prev = Item('', 'op')
                continue
            if it.text == '+' and (prev is None or prev.kind in ('op', 'open', 'comma')):
                continue
            out.append(OPS[it.text]); dist = 1 if it.text in '~∼' else 0
        elif it.kind == 'open':
            # Grouping is spoken, not punctuated (parentheses read badly aloud): _group() says how
            if prev is not None and prev.kind == 'operand' and prev.text in FUNCS and out and out[-1] == prev.text:
                # exp(b0) typed as letters, not built as a function: read as one, "e to the power of"
                out[-1] = FUNCS[prev.text]; prev = it; fn_args = 'one'; commas.append(True)
                continue
            if dist == 2 and not it.has_sum:
                # X ~ N(0,1): a distribution and its parameters, "N of 0, 1"
                out.append('of'); prev = it; dist = 3; fn_args = None; commas.append(True)
                continue
            if prev is not None and prev.kind == 'operand' and getattr(it, 'nargs', 1) > 1 and out and out[-1] == prev.text:
                # N(mu, sigma): a letter with a list in brackets is a function of it, "N of mu and sigma"
                out.append('of'); prev = it; commas.append(True)
                fn_args = 'chars' if not hasattr(it, 'args') else 'list'   # typed brackets: commas are items
                continue
            lead, comma = _group(items, items.index(it), prev)
            if prev is not None and prev.kind in ('operand', 'close', 'postfix'):
                out.append('times')
            out.append(lead); commas.append(comma)
        elif it.kind == 'close':
            if fn_args == 'chars': fn_args = None
            if not commas or commas.pop(): out.append(',')
            dist = 0
        elif it.kind == 'comma':
            out.append('and' if fn_args == 'chars' else ',')
        elif it.kind == 'prefix':
            if prev is not None and prev.kind in ('operand', 'close', 'postfix'):
                out.append(', times' if prev.kind == 'postfix' else 'times')
            out.append(it.text)
            prev = Item('', 'op'); prev.in_sum = True
            continue
        elif it.kind == 'postfix':
            out.append(getattr(it, 'said', it.text))
        else:
            if prev is not None and prev.kind == 'operand' and prev.text == 'S' and \
                    (it.text in ('E', 'D') or it.text.startswith(('E ', 'D '))):
                out[-1] = 'S' + it.text
                prev = Item(out[-1])
                continue
            if prev is not None and prev.kind in ('operand', 'close', 'postfix'):
                out.append(', times' if prev.kind == 'postfix' else 'times')
            txt = it.text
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
    s = ' '.join(x for x in out if x)
    s = re.sub(r'([(\[{]) ', r'\1', s)
    s = re.sub(r' ([)\]}])', r'\1', s)
    s = re.sub(r' ,', ',', s)
    s = re.sub(r',(\s*,)+', ',', s)
    # a group that already opens with its own scope word needs no "all of"
    s = re.sub(r'\ball of (the |a fraction)', r'\1', s)
    return s.strip().rstrip(',').strip()


def _is_simple(text):
    '''Short enough to read as "a divided by b" without losing the scope.'''
    if re.fullmatch(r'the square root of \S+', text):
        return True
    words = text.split()
    return len(words) <= 3 and not any(w in ('plus', 'minus', 'times', 'fraction', 'sum') for w in words)


def _power(sup):
    s = sup.strip()
    if s == '2':
        return 'squared'
    if s == '3':
        return 'cubed'
    return f'to the power of {s}'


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
        return _run_items(t)
    if tag == 'f':                                   # a fraction: short ones as "a divided by b"
        num = _seq(_children(e, 'num'))
        den = _seq(_children(e, 'den'))
        if _is_simple(num) and _is_simple(den):
            it = Item(f'{num} divided by {den}', simple=False)
        else:
            pause = ',' if ',' in num else ''       # the last comma in it needs a partner
            it = Item(f'a fraction where the numerator is {num}{pause} '
                      f'and the denominator is {den}', simple=False)
        it.frac = True
        return [it]
    if tag == 'rad':                                 # a root
        inner = _seq(_children(e, 'e'))
        deg = _children(e, 'deg')
        dtxt = _seq(deg) if deg is not None else ''
        root = 'the square root of' if not dtxt else f'the {dtxt} root of'
        it = Item(f'{root} {inner}', simple=False)
        it.multi = not _is_simple(inner)
        it.rad = True
        return [it]
    if tag in ('sSup', 'sSub', 'sSubSup'):          # sub- and superscripts: "x sub i squared"
        base_items = _items(_children(e, 'e'))
        sub = _children(e, 'sub')
        sup = _children(e, 'sup')
        if len(base_items) == 1 and base_items[0].kind == 'prefix':      # a sum written as a symbol with scripts
            word = base_items[0].text[len('the '):-len(' of')]
            lo = _lim(_seq(sub)) if sub is not None else ''
            hi = _seq(sup) if sup is not None else ''
            return [Item(_sum_lead(word, lo, hi), 'prefix')]
        if base_items and base_items[-1].kind == 'close' and sup is not None and sub is None:
            return base_items + [Item(_power(_seq(sup)), 'postfix')]   # (a minus b) split as ( ... )^2
        base = _join(base_items)
        text = base
        if sub is not None:
            text += f' sub {_seq(sub)}'
        if sup is not None:
            text += f' {_power(_seq(sup))}'
        return [Item(text)]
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
        st = _seq(sub) if sub is not None else ''
        su = _seq(sup) if sup is not None else ''
        inside = _items(_children(e, 'e'))
        if inside and inside[0].kind == 'open':
            inside[0].in_sum = True
        body = _join(inside)
        lead = _sum_lead(word, _lim(st), su)
        return [Item(f'{lead} {body}', simple=False)]
    if tag == 'd':                                   # brackets; |x| as "the absolute value of"
        beg = e.find(M + 'dPr/' + M + 'begChr')
        end = e.find(M + 'dPr/' + M + 'endChr')
        b = beg.get(M + 'val') if beg is not None else '('
        en = end.get(M + 'val') if end is not None else ')'
        parts = [_seq(x) for x in e.findall(M + 'e')]
        if b == '|' and en == '|':
            return [Item(f'the absolute value of {" , ".join(parts)}')]
        inner = ', '.join(parts)
        if not b: return [Item(inner)]
        op = Item(b, 'open'); op.nargs = len(parts); op.args = parts
        return [op, Item(inner), Item(en, 'close')]
    if tag == 'func':                               # a named function: log, min, max …
        name = _seq(_children(e, 'fName')).strip()
        arg_el = _children(e, 'e')
        # min(k-1, r-1): read the arguments joined by "and"
        dk = [k for k in arg_el if _local(k) == 'd'] if arg_el is not None else []
        if len(dk) == 1 and len([k for k in arg_el if _local(k) not in ('ctrlPr',)]) == 1:
            args = ' and '.join(_seq(x) for x in dk[0].findall(M + 'e'))
        else:
            args = _seq(arg_el)
        lead = FUNCS.get(name, f'{name} of')
        return [Item(f'{lead} {args}', simple=False)]
    if tag in ('limLow', 'limUpp'):                 # a limit written under or over a symbol
        base_items = _items(_children(e, 'e'))
        lim = _seq(_children(e, 'lim'))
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
    if tag in ('oMath', 'e', 'num', 'den', 'sub', 'sup', 'deg', 'fName', 'box', 'borderBox',
               'eqArr', 'oMathPara', 'groupChr', 'limLow', 'limUpp', 'lim'):
        sub_items = _items(e)
        if len(sub_items) == 1 or (sub_items and all(i.kind == 'op' for i in sub_items)):
            return sub_items
        txt = _join(sub_items)
        return [Item(txt)] if txt else []
    items = []
    for c in e:
        items.extend(_node(c))
    return items


def speak(math):
    '''List of m:oMath elements -> spoken reading.'''
    parts = []
    for m in math:
        items = []
        kids = [c for c in m]
        for i, c in enumerate(kids):
            got = _node(c)
            # "end of the square root" only when a multi-term radical is followed by more math
            for it in got:
                if getattr(it, 'rad', False) and getattr(it, 'multi', False) and \
                        any(_node(x) for x in kids[i + 1:]):
                    it.text += ', end of the square root,'
            items.extend(got)
        parts.append(_join(items))
    s = ' '.join(p for p in parts if p)
    s = re.sub(r'\s+', ' ', s).replace(' ,', ',').replace(',,', ',').strip(' ,')
    return s
