#!/usr/bin/env python3
'''
live_equation.py -- put a live PowerPoint equation in place of a typed or pictured one.

An equation typed as ordinary text, or pasted as a picture, holds no math for a screen reader. You
write it in LaTeX, and this puts it in the same place, in the same size and color, built the way
PowerPoint builds its own. An equation written into a deck by hand can look right in a render and
still stop PowerPoint from saving the deck, so use this rather than writing the XML.

Usage:
    python3 live_equation.py lecture.pptx --slide 5 --id 12 --latex '\\bar{x} = \\frac{a}{n}'
    python3 live_equation.py lecture.pptx --slide 5 --id 12 --latex '...' --size 32 --color FFFFFF
                                                                           [-o lecture_new.pptx]

It takes the everyday part of LaTeX: letters, numbers and Greek letters; ^ and _; \\frac, \\sqrt,
\\bar, \\hat, \\tilde and \\vec; \\sum, \\prod and \\int, with or without limits; parentheses and
brackets, which it pairs; \\log, \\exp, \\min and the like; \\text{...}; and common signs. For
anything else (a matrix, cases, several lines) it stops and says so: use PowerPoint's own equation
tool, which takes LaTeX too.

It prints what it replaced and how the new equation reads, so compare the two. A live equation is
often wider than the typed one, and some programs can't draw it, so it also says when the box looks
too small. It writes a new file (-o, or <deck>_equation.pptx), never over an existing one. Then open
the deck in PowerPoint, look at the equation, and save.

The new equation gets no description, since PowerPoint reads its own equations in the PDF. A
picture's color and size can't be read from the file: the equation takes the theme's text color and
the largest size that should fit, unless --color and --size say otherwise.
'''
import argparse, copy, os, re, sys, unicodedata
from lxml import etree
from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import contrast, mathspeech, ooxml
from ooxml import A, MC, P, local

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
M, A14 = '{%s}' % M_NS, '{%s}' % A14_NS
EMU = 12700             # one point

GREEK = dict([('lambda', 'λ')], alpha='α', beta='β', gamma='γ', delta='δ', epsilon='ϵ',
             varepsilon='ε', zeta='ζ',
             eta='η', theta='θ', iota='ι', kappa='κ', mu='μ', nu='ν', xi='ξ', pi='π', rho='ρ',
             sigma='σ', tau='τ', upsilon='υ', phi='ϕ', varphi='φ', chi='χ', psi='ψ', omega='ω')
SIGNS = dict([('in', '∈')], Gamma='Γ', Delta='Δ', Theta='Θ', Lambda='Λ', Xi='Ξ', Pi='Π',
             Sigma='Σ', Phi='Φ', Psi='Ψ', Omega='Ω', cdot='⋅', times='×', div='÷', pm='±', mp='∓',
             le='≤', leq='≤',
             ge='≥', geq='≥', ne='≠', neq='≠', approx='≈', sim='∼', equiv='≡', propto='∝',
             infty='∞', partial='∂', nabla='∇', forall='∀', exists='∃', notin='∉', subset='⊂',
             subseteq='⊆', cup='∪', cap='∩', to='→', rightarrow='→', Rightarrow='⇒', mid='|',
             ldots='…', dots='…', cdots='⋯', perp='⊥', prime='′')
BIG = dict(sum='∑', prod='∏', int='∫')
ACCENTS = dict(hat='\u0302', widehat='\u0302', tilde='\u0303', vec='\u20d7', dot='\u0307')
FUNCTIONS = ('log', 'ln', 'exp', 'sin', 'cos', 'tan', 'min', 'max', 'lim', 'arg', 'Pr', 'det')
UNDER = ('min', 'max', 'lim')           # their subscript goes underneath
CLOSES = {'(': ')', '[': ']', '{': '}', '|': '|'}
SPACES = (',', ';', ':', '!', ' ', 'quad', 'qquad', 'limits', 'displaystyle')
# A sum's or integral's terms run up to one of these.
ENDS_TERM = set('+-−=<>,;') | {'≤', '≥', '≠', '≈', '∼', '≡', '∝', '±', '∓', '→', '⇒'}

# Words kept as typed, with their spaces: \text{total effect}.
WORDS = re.compile(r'\\(?:text|textrm|mathrm|operatorname)\s*\{[^{}]*\}')


class CantRead(Exception):
    '''LaTeX this doesn't take, with the reason.'''


def tokens(latex):
    '''The LaTeX as a list: commands ('\\\\frac'), numbers, and single characters.'''
    return re.findall(WORDS.pattern + r'|\\[A-Za-z]+|\\.|\d+(?:\.\d+)?|\.\d+|\S',
                      latex.strip().strip('$'))


def slanted(c):
    '''A letter in the mathematical italic alphabet, which PowerPoint uses in equations.'''
    if c == 'h': return 'ℎ'
    for first, last, start in (('a', 'z', 0x1D44E), ('A', 'Z', 0x1D434), ('α', 'ω', 0x1D6FC)):
        if first <= c <= last: return chr(start + ord(c) - ord(first))
    return {'ϵ': '\U0001D716', 'ϕ': '\U0001D719'}.get(c, c)


class Builder:
    '''Turns LaTeX into PowerPoint's equation XML, in one size and color.'''
    def __init__(self, latex, size, fill=None):
        self.todo, self.at = tokens(latex), 0
        self.size, self.fill = size, fill

    # ---- the pieces of the XML
    def style(self, italic):
        '''The size, color and font PowerPoint writes on every piece of an equation.'''
        el = etree.Element(A + 'rPr', lang='en-US', sz=str(round(self.size * 100)),
                           i='1' if italic else '0')
        if self.fill is not None: el.append(copy.deepcopy(self.fill))
        etree.SubElement(el, A + 'latin', typeface='Cambria Math',
                         panose='02040503050406030204', pitchFamily='18', charset='0')
        return el

    def run(self, text, italic=False, kind=None):
        '''One piece of text: a slanted letter, an upright sign or number, a function's name
        (kind 'sty') or ordinary words (kind 'nor').'''
        r = etree.Element(M + 'r')
        if kind:
            mark = etree.SubElement(etree.SubElement(r, M + 'rPr'), M + kind)
            if kind == 'sty': mark.set(M + 'val', 'p')
        r.append(self.style(italic))
        etree.SubElement(r, M + 't').text = text
        return r

    def build(self, tag, settings=(), **parts):
        '''A structure such as a fraction: its settings, then its parts, each a list of pieces.'''
        el = etree.Element(M + tag)
        pr = etree.SubElement(el, M + tag + 'Pr')
        for name, value in settings: etree.SubElement(pr, M + name).set(M + 'val', value)
        etree.SubElement(pr, M + 'ctrlPr').append(self.style(True))
        for name, pieces in parts.items():
            etree.SubElement(el, M + name).extend(pieces)
        return el

    # ---- reading the LaTeX
    def peek(self):
        return self.todo[self.at] if self.at < len(self.todo) else None

    def take(self, wanted=None):
        t = self.peek()
        if t is None: raise CantRead(f'it ends where {wanted or "something"} should follow')
        if wanted and t != wanted: raise CantRead(f'{t} where {wanted} should be')
        self.at += 1
        return t

    def row(self, *stops, term=False):
        '''Pieces up to one of stops, which is left to read. With term, up to a sign that ends a
        sum's terms.'''
        out = []
        while self.peek() is not None and self.peek() not in stops:
            t = self.peek()
            if term and (t in ENDS_TERM or SIGNS.get(t[1:]) in ENDS_TERM or t in (')', ']', '}')
                         or t in ('\\right', '\\}')): break
            out += self.scripted()
        if stops and self.peek() is None: raise CantRead(f'no {stops[0]} to close it')
        return out

    def argument(self):
        '''What a command or a script applies to: {...}, or the next piece alone.'''
        if self.peek() == '{':
            self.take()
            inside = self.row('}')
            self.take('}')
            return inside
        if re.fullmatch(r'\d*\.?\d+', self.peek() or '') and len(self.peek()) > 1:
            raise CantRead(f'{self.peek()} needs braces, {{{self.peek()}}}: without them LaTeX '
                           'takes only its first digit')
        return self.atom()

    def scripts(self):
        '''The subscript and superscript that follow, each a list of pieces or None.'''
        sub = sup = None
        while self.peek() in ('_', '^', "'") or self.peek() in ('\\limits',):
            t = self.take()
            if t == '\\limits': continue
            if t == '_':
                if sub is not None: raise CantRead('two subscripts on one symbol')
                sub = self.argument()
            else:
                if sup is not None: raise CantRead('two superscripts on one symbol')
                sup = [self.run('′')] if t == "'" else self.argument()
        return sub, sup

    def attach(self, base, sub, sup):
        '''A base with its scripts.'''
        if sub and sup: return [self.build('sSubSup', e=base, sub=sub, sup=sup)]
        if sub: return [self.build('sSub', e=base, sub=sub)]
        if sup: return [self.build('sSup', e=base, sup=sup)]
        return base

    def scripted(self):
        '''The next piece with its scripts.'''
        t = self.peek()
        if t in ('_', '^'): raise CantRead(f'{t} with nothing before it')
        name = t[1:] if t.startswith('\\') else ''
        if name in BIG:
            self.take()
            sub, sup = self.scripts()
            if sub is None and sup is None: return [self.run(BIG[name])]
            settings = [('chr', BIG[name]), ('limLoc', 'subSup' if name == 'int' else 'undOvr')]
            if sub is None: settings.append(('subHide', '1'))
            if sup is None: settings.append(('supHide', '1'))
            body = self.row(term=True)
            if not body: raise CantRead(f'{t} with limits and nothing after them')
            return [self.build('nary', settings, sub=sub or [], sup=sup or [], e=body)]
        if name in FUNCTIONS:
            self.take()
            label = [self.run(name, kind='sty')]
            sub, sup = self.scripts()
            if sub and name in UNDER:
                label, sub = [self.build('limLow', e=label, lim=sub)], None
            label = self.attach(label, sub, sup)
            after = self.peek()
            if after is None or after in ENDS_TERM or after in (')', ']', '}', '\\right'):
                return label
            return [self.build('func', fName=label, e=self.scripted())]
        base = self.atom()
        return self.attach(base, *self.scripts()) if base else []

    def atom(self):
        '''One piece without its scripts.'''
        t = self.take()
        if t == '{':
            self.at -= 1
            return self.argument()
        if t in ('(', '['): return self.fenced(t, CLOSES[t])
        if t in (')', ']', '}'): raise CantRead(f'{t} with nothing that opens it')
        if t in ('&', '#', '%', '~'): raise CantRead(f'{t} isn\'t something this takes')
        if not t.startswith('\\'):
            if t == '-': return [self.run('−')]
            return [self.run(slanted(t), True) if t.isalpha() else self.run(t)]
        if WORDS.fullmatch(t): return [self.run(t[t.index('{') + 1:-1], kind='nor')]
        name = t[1:]
        if name in SPACES: return []
        if name in GREEK: return [self.run(slanted(GREEK[name]), True)]
        if name in SIGNS: return [self.run(SIGNS[name])]
        if name == '%': return [self.run('%')]
        if name == '{': return self.fenced('{', '\\}')
        if name == 'left':
            opens = self.take().lstrip('\\')
            if opens not in CLOSES: raise CantRead(f'\\left{opens}')
            inside = self.row('\\right')
            self.take('\\right')
            closes = self.take().lstrip('\\')
            if closes != CLOSES[opens]: raise CantRead(f'\\left{opens} closed by \\right{closes}')
            return [self.fence(opens, inside)]
        if name in ('frac', 'dfrac', 'tfrac'):
            return [self.build('f', num=self.argument(), den=self.argument())]
        if name == 'sqrt':
            root = None
            if self.peek() == '[':
                self.take()
                root = self.row(']')
                self.take(']')
            settings = [] if root else [('degHide', '1')]
            return [self.build('rad', settings, deg=root or [], e=self.argument())]
        if name in ('bar', 'overline'):
            return [self.build('bar', [('pos', 'top')], e=self.argument())]
        if name in ACCENTS: return [self.build('acc', [('chr', ACCENTS[name])], e=self.argument())]
        raise CantRead(f'{t} isn\'t something this takes')

    def fenced(self, opens, stop):
        inside = self.row(stop)
        self.take(stop)
        return [self.fence(opens, inside)]

    def fence(self, opens, inside):
        '''Pieces in brackets, as one structure, so a power applies to the whole.'''
        settings = [] if opens == '(' else [('begChr', opens), ('endChr', CLOSES[opens])]
        return self.build('d', settings, e=inside)

    def math(self):
        '''The whole equation, as an oMathPara.'''
        pieces = self.row()
        if not pieces: raise CantRead('it is empty')
        para = etree.Element(M + 'oMathPara', nsmap={'m': M_NS})
        etree.SubElement(para, M + 'oMath').extend(pieces)
        return para


def size_of(el):
    '''About how wide and high a piece of an equation is, as multiples of its font size.'''
    tag, kids = local(el), [k for k in el if not local(k).endswith('Pr')]
    if tag == 'r':
        text = unicodedata.normalize('NFKC', ''.join(t.text or '' for t in el.iter(M + 't')))
        pad = 0.5 if text in ENDS_TERM else 0           # PowerPoint sets space around a sign
        return contrast.text_width(text) + pad, 1.2
    parts = {local(k): size_of(k) for k in kids if local(k) not in ('r',)} if tag in (
        'f', 'sSub', 'sSup', 'sSubSup', 'nary', 'limLow') else {}
    if tag == 'f':
        (a, b), (c, d) = parts['num'], parts['den']
        return max(a, c) + 0.2, b + d + 0.1
    if tag in ('sSub', 'sSup', 'sSubSup'):
        w, h = parts.pop('e')
        return w + 0.72 * max(x for x, _ in parts.values()), h + 0.3 * len(parts)
    if tag == 'nary':
        w, h = parts.pop('e')
        side = max([0.72 * x for x, _ in parts.values()] + [1])
        return w + side, max(h, 1.6 + sum(0.72 * y for x, y in parts.values() if x))
    if tag == 'limLow':
        (a, b), (c, d) = parts['e'], parts['lim']
        return max(a, 0.72 * c), b + 0.72 * d
    sizes = [size_of(k) for k in kids] or [(0, 0)]
    return (sum(w for w, _ in sizes) + {'d': 0.8, 'rad': 0.8}.get(tag, 0),
            max(h for _, h in sizes) + {'rad': 0.2, 'bar': 0.1, 'acc': 0.1}.get(tag, 0))


# ---------------------------------------------------------------- on the slide
def find(slide, sid):
    '''The object with an id: a text box, shape or picture, inside groups too.'''
    for c in slide.shapes._spTree.iter(P + 'cNvPr'):
        el = c.getparent().getparent()
        if c.get('id') != str(sid) or local(el) not in ('sp', 'pic', 'grpSp', 'cxnSp',
                                                        'graphicFrame'): continue
        if any(a.tag == MC + 'AlternateContent' for a in el.iterancestors()):
            sys.exit(f'id {sid} is a live equation already; change it in PowerPoint')
        if local(el) not in ('sp', 'pic'):
            sys.exit(f'id {sid} is a {local(el)}; this replaces a text box, a shape or a picture')
        return el
    sys.exit(f'no object with id {sid} on that slide')


def plain(c):
    '''Take the description and the decorative flag off an object's cNvPr.'''
    c.attrib.pop('descr', None)
    for d in list(c.iter(ooxml.DECORATIVE)):
        ext = d.getparent()
        ext.getparent().remove(ext)
    for lst in c.findall(A + 'extLst'):
        if not len(lst): c.remove(lst)


def text_box_for(pic):
    '''An empty text box where a picture is, with its id.'''
    sp = etree.fromstring(
        f'<p:sp xmlns:p="{ooxml.NS["p"]}" xmlns:a="{ooxml.NS["a"]}"><p:nvSpPr>'
        '<p:cNvPr id="0" name="Equation"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody>'
        '<a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>'
        '<a:p/></p:txBody></p:sp>')
    ooxml.cnvpr(sp).set('id', ooxml.cnvpr(pic).get('id'))
    xf = pic.find(P + 'spPr/' + A + 'xfrm')
    if xf is not None: sp.find(P + 'spPr').insert(0, copy.deepcopy(xf))
    return sp


def replace(slide, sid, latex, size=None, color=None):
    '''
    Primary function: put a live equation where object sid is, in memory. The original stays in the
    file as the fallback for programs that can't draw equations, as PowerPoint does it. Returns
    (the text replaced, the new equation's reading, its size in points, a warning or None).
    '''
    old = find(slide, sid)
    was = [p for p in old.iter(A + 'p') if ''.join(t.text or '' for t in p.iter(A + 't')).strip()]
    if len(was) > 1:
        sys.exit(f'id {sid} holds {len(was)} lines of text; put the equation in a box of its own '
                 'first')
    text = ''.join(t.text or '' for t in was[0].iter(A + 't')) if was else ''
    new = text_box_for(old) if local(old) == 'pic' else copy.deepcopy(old)
    fill = None
    if color:
        fill = etree.Element(A + 'solidFill')
        etree.SubElement(fill, A + 'srgbClr', val=color.lstrip('#').upper())
    if was:
        body, run = old.find(P + 'txBody'), next(was[0].iter(A + 'r', A + 'fld'))
        styles = contrast.styles_for(old, slide)
        if fill is None: fill = contrast.run_fill(run, was[0], body, styles)
        if size is None: size = contrast.size_bold(run, was[0], styles, body)[0]
    room = ooxml.own_box(old)
    if room is not None:
        room = ((room[2] - room[0]) / EMU, (room[3] - room[1]) / EMU)
    try:
        math = Builder(latex, size or 18, fill).math()
        wide, high = size_of(math)
        if size is None:
            size = max(8, min(room[0] / wide, room[1] / high) // 1) if room else 18
            math = Builder(latex, size, fill).math()
    except CantRead as err:
        sys.exit(f'can\'t write this equation: {err}. Nothing written. PowerPoint\'s own equation '
                 'tool takes LaTeX too')
    body = new.find(P + 'txBody')
    if body is None:
        sys.exit(f'id {sid} is a shape that holds no text; use a text box or a picture')
    align = was[0].find(A + 'pPr') if was else None
    align = align.get('algn') if align is not None else None
    for p in body.findall(A + 'p'): body.remove(p)
    para = etree.SubElement(body, A + 'p')
    etree.SubElement(para, A + 'pPr', algn=align or 'ctr')
    etree.SubElement(para, A14 + 'm', nsmap={'a14': A14_NS}).append(math)
    wrap = etree.Element(MC + 'AlternateContent',
                         nsmap={'mc': ooxml.NS['mc'], 'a14': A14_NS, 'm': M_NS})
    old.addprevious(wrap)
    etree.SubElement(wrap, MC + 'Choice', Requires='a14').append(new)
    etree.SubElement(wrap, MC + 'Fallback').append(old)         # moves it here
    for el in (new, old): plain(ooxml.cnvpr(el))
    etree.cleanup_namespaces(para, keep_ns_prefixes=['a14', 'm'])
    warning = None
    if room and (wide * size > room[0] or high * size > room[1]):
        warning = (f'it needs about {wide * size:.0f} by {high * size:.0f} points, and its box is '
                   f'{room[0]:.0f} by {room[1]:.0f}: check that it doesn\'t wrap or cover anything')
    said = mathspeech.speak([math.find(M + 'oMath')])
    return text, said, size, warning


def main():
    ap = argparse.ArgumentParser(description='Put a live PowerPoint equation in place of a typed '
                                             'or pictured one.')
    ap.add_argument('deck')
    ap.add_argument('--slide', type=int, required=True, help='the slide, counted from 1')
    ap.add_argument('--id', required=True, help='the object to replace, by its id')
    ap.add_argument('--latex', required=True, help='the equation, in LaTeX')
    ap.add_argument('--size', type=float, help='its font size in points (default: the text\'s)')
    ap.add_argument('--color', help='its color, six digits (default: the text\'s)')
    ap.add_argument('-o', '--out', help='the file to write (default <deck>_equation.pptx)')
    a = ap.parse_args()
    if a.color and not re.fullmatch(r'#?[0-9A-Fa-f]{6}', a.color):
        sys.exit('--color is six digits, such as FFFFFF')
    if a.size is not None and not 1 <= a.size <= 400: sys.exit('--size is in points, 1 to 400')
    out = a.out or os.path.splitext(a.deck)[0] + '_equation.pptx'
    ooxml.check_output(out, [a.deck])
    if os.path.exists(out): sys.exit(f'{out} exists; refusing to overwrite')
    prs = Presentation(a.deck)
    text, said, size, warning = replace(ooxml.get_slide(prs, a.slide), a.id, a.latex, a.size,
                                        a.color)
    prs.save(out)
    print(f'slide {a.slide}, id {a.id}: replaced {repr(text) if text else "a picture"}')
    print(f'  reads (a draft): {said}')
    signs = mathspeech.unread(said)
    if signs: print(f'  check: no words here for {" ".join(signs)}')
    print(f'  at {size:g} points')
    if warning: print(f'  check: {warning}')
    print(f'wrote {out}. Open it in PowerPoint, look at the equation, and save')


if __name__ == '__main__':
    main()
