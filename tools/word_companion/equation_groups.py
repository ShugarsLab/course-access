'''equation_groups.py -- equations built from pieces:
    groups of text boxes and small equations, written as one live equation (is_equation_group,
      emit_equation_group)
    figures that are equations, rebuilt as equations (emit_equation_figure): a drawn fraction,
      or rows of equations with pictures in the gaps'''
import re
from lxml import etree
from . import context as ctx
from .common import EMU_PT, GENERIC_NAME_RE, GROUP_TOKEN_RE, M, RELATION_RE, abs_box, clean_math, descr, is_decorative, local, math_shape, mrun, q, stats_inc, unwrap
from .mathtext import math_text
from .document import flush_symbol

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
    p = ctx.notes.para(None, 'EQG|' + math_shape(om))
    if p is None: return
    mp = M('oMathPara'); mp.append(om); p._p.append(mp)
    ctx.notes.stats['equations'] += 1; stats_inc('equation groups as live equations')
    ctx.review.append(f'{where}: equation group written as one live equation from its pieces; check it against its reading: "{d[:90]}"')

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
    '''A fraction built by hand (Z = mu bar minus mu, a drawn line, and a term below it): one
    horizontal line, and every other piece an equation or a short term left of it, right of it,
    above it or below it. Returns the pieces, or None.'''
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
    '''Rows of equations, each with a gap holding a named icon: P( [icon] in s) = 15% = .15, where
    the icon is a picture named for what it shows. Every text piece must be an equation (a
    relation sign, no words), and every other piece a picture whose name is a word. Returns one
    oMath per row, top to bottom, or None.'''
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
    if d and ctx.notes.same_title and all('EQF|' + math_shape(om) in ctx.notes.prev_slide for om in oms):
        return False      # a repeat whose description says what changed (66: the denominator boxed in red)
    flush_symbol()
    for om in oms:
        p = ctx.notes.para(None, 'EQF|' + math_shape(om))
        if p is None: continue
        mp = M('oMathPara'); mp.append(om); p._p.append(mp)
        ctx.notes.stats['equations'] += 1
    stats_inc('equation-shaped figures as live equations')
    ctx.review.append(f'{where}: figure written as {len(oms)} live equation(s) instead of its description; check against it: "{d[:90]}"')
    return True
