'''common.py -- helpers the other modules share:
    XML namespaces and q(), and constants
    text cleaned for listening (clean_text, clean_title)
    a shape's description, placeholder, position and fonts (descr, ph_info, abs_box, is_mono)
    alternate content unwrapped, and equation runs built (unwrap, clean_math, mrun)
    counts for the report (stats_inc)'''
import copy, re
from lxml import etree
import mathspeech
import ooxml
from . import context as ctx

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

QUOTES = set('“”"‘')

CODE_QUOTES = {'‘': "'", '’': "'", '“': '"', '”': '"'}

# Words lowercased after a colon that became a comma ("Note: You'll" -> "Note, you'll"); a name or
# any other word keeps its capital.
AFTER_COLON_LOWER = {'an', 'the', 'this', 'that', 'these', 'those', 'it', 'its', 'we', 'you',
                     'they', 'there', 'here', 'our', 'your', 'their', 'each', 'every', 'some',
                     'all', 'most', 'many', 'no', 'not', 'if', 'when', 'what', 'how', 'why', 'in', 'on',
                     'for', 'with', 'from', 'of', 'to', 'is', 'are', 'was', 'were', 'do', 'does',
                     'don', 'one', 'two', 'three'}

def local(e): return etree.QName(e).localname

def clean_chars(chars, colons=None):
    '''chars: a list of (ch, seg). Drop quote marks, and turn colons into commas or drop them.
    Kept:
        apostrophes (a right single quote within or after a word)
        colons between digits, inside names (Gr_Liv_Area:Bldg_Type) or before "=" (:=)
        a colon standing alone ("joined by :")'''
    if colons is None: colons = ctx.S.COLONS_TO_COMMAS
    out = []
    n = len(chars)
    open_single = False                 # inside a ‘…’ quotation, whose ’ closes it
    quote_gone = False                  # a quote mark was just removed
    lower_next = False                  # a colon just became a comma
    for i, (c, seg) in enumerate(chars):
        prev = chars[i - 1][0] if i > 0 else ''
        nxt = chars[i + 1][0] if i + 1 < n else ''
        after = chars[i + 2][0] if i + 2 < n else ''
        if quote_gone and c == ' ' and nxt in ('?', '!', ':') and not after.isalnum():
            quote_gone = False; continue            # “many” ?? -> many??: no space before the sign
        quote_gone = False
        if c in QUOTES and ctx.S.REMOVE_QUOTES:
            if c == '‘': open_single = True
            quote_gone = True
            continue
        if c == '’' and ctx.S.REMOVE_QUOTES and not (prev.isalpha() and nxt.isalpha()):
            # An apostrophe after a word, a digit or “)” is kept (students’, 1990’s, f(x)’s),
            # unless it closes a ‘…’ quotation; a ’ after a space or at the start is a quote mark.
            if open_single or not (prev.isalnum() or prev == ')'):
                open_single = False; quote_gone = True
                continue
        if lower_next and not c.isspace() and not c.isalpha():
            lower_next = False                      # a number or a sign comes first: leave the rest
        if lower_next and c.isalpha():
            lower_next = False
            word = re.match(r"[A-Za-z]+(?:[’'][a-z]+)?", ''.join(ch for ch, _ in chars[i:i + 20]))
            w = word.group(0) if word else ''
            base = re.split(r"[’']", w)[0]
            common = base.lower() in AFTER_COLON_LOWER
            if len(base) > 1 and base[0].isupper() and base[1:].islower() and common:
                out.append((c.lower(), seg)); continue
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
            out.append((',', seg)); lower_next = True
            if nxt not in (' ', '\n'): out.append((' ', seg))
            continue
        out.append((c, seg))
    return out

def clean_text(t, colons=None):
    t = t.replace('\u2028', ' ')
    return ''.join(c for c, _ in clean_chars([(c, 0) for c in t], colons)).strip()

def clean_title(t):
    '''A slide title for its heading: as on the slide, quote marks removed, colons kept.'''
    return ' '.join(clean_text(t, colons=False).split())

def clip(text, n):
    '''text, cut to n characters with … when it is longer.'''
    return text if len(text) <= n else text[:n] + '…'

def stats_inc(k, n=1):
    if ctx.notes is not None: ctx.notes.stats[k] = ctx.notes.stats.get(k, 0) + n

def lower_first(t):
    if len(t) > 1 and t[0].isupper() and t[1].islower() or re.match(r'A [a-z]', t):
        return t[0].lower() + t[1:]
    return t

def is_decorative(el):
    '''PowerPoint's decorative flag on the shape's cNvPr. Not for a repeat that is written again all
    the same (REPEATS_IN_FULL): it was marked only because the slide before says it. What else is in
    a decorative group with such a repeat stays decorative.'''
    if ctx.notes is None or not (ctx.notes.said_again or ctx.notes.opened):
        return ooxml.is_decorative(el)
    if el in ctx.notes.said_again or el in ctx.notes.opened: return False
    group = next(el.iterancestors(q('p', 'grpSp')), None)
    return ooxml.is_decorative(el) or group is not None and group in ctx.notes.opened

def descr(el):
    cnv = ooxml.cnvpr(el)
    return (cnv.get('descr') or '').strip() if cnv is not None else ''

def ph_info(sp):
    ph = sp.find('.//' + q('p', 'ph'))
    if ph is None: return None
    return ph.get('type', 'body'), ph.get('idx', '0')

SHAPE = '\x1f'                          # in a repeat's key, comes before its shape (shape_of)

def math_shape(el):
    '''An equation's characters with how they are built: x squared and x sub 2 differ here, and so
    do a fraction and its parts in a row. Formatting is left out, and so is how the text is cut into
    runs.'''
    tag = local(el)
    if tag == 't': return ''.join((el.text or '').split())
    if tag in ('rPr', 'ctrlPr'): return ''
    if tag.endswith('Pr'):                      # an accent's or a bracket's character, a bar's side
        return ''.join(f'[{local(c)} {c.get(q("m", "val"))}]' for c in el
                       if local(c) in ('chr', 'begChr', 'endChr', 'sepChr', 'pos', 'type'))
    inside = ''.join(math_shape(c) for c in el if isinstance(c.tag, str))
    return inside if tag in ('r', 'oMath', 'oMathPara') else f'{tag}({inside})'

def shape_of(el):
    '''What the characters of a slide's paragraph, table cell or figure don't show, for telling a
    changed formula from a repeat: its superscripts and subscripts, and how its equations are built.
    Empty where it has none.'''
    out, plain = [], True
    def walk_(e):
        nonlocal plain
        for c in e:
            if not isinstance(c.tag, str): continue
            if c.tag == q('mc', 'AlternateContent'):
                c = unwrap(c)
                if c is None: continue
            if c.tag in (q('a', 'r'), q('a', 'fld')):
                text = ''.join(''.join(x.text or '' for x in c.iter(q('a', 't'))).split())
                rpr = c.find(q('a', 'rPr'))
                up = int(rpr.get('baseline', '0')) if rpr is not None else 0
                if text and up: plain = False
                level = '^' if up > 0 else '_' if up < 0 else ''
                if text and out and out[-1][0] == level: out[-1][1] += text
                elif text: out.append([level, text])
            elif c.tag == q('a14', 'm'):
                plain = False; out.append(['=', math_shape(c)])
            else: walk_(c)
    walk_(el)
    return '' if plain else SHAPE + ''.join(f'{level}{{{text}}}' for level, text in out)

def unwrap(child):
    '''mc:AlternateContent -> the element inside mc:Choice; for a pen drawing, its picture.'''
    if child.tag == q('mc', 'AlternateContent'):
        ch = child.find(q('mc', 'Choice'))
        if ch is not None and len(ch) and local(ch[0]) != 'contentPart': return ch[0]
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
    if bool(faces) and all(f in ctx.S.MONO or ctx.S.MONO_RE.search(f) for f in faces):
        if ctx.notes is not None: ctx.notes.code_fonts.update(faces)
        return True
    return False
