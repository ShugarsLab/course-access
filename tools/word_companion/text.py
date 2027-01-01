'''text.py -- text boxes as paragraphs:
    bullets and numbered lists (bullet_info, emit_textbody)
    lines Keynote broke that are one sentence, joined again (continues)
    each paragraph's text, adjusted for listening (emit_text_paragraph)
    a held label written on its own (flush_label)'''
import copy, re
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
import mathspeech
from . import context as ctx
from .common import BULLET_STYLES, CODE_QUOTES, RELATION_START_RE, SHAPE, abs_box, clean_chars, clean_math, is_mono, local, lower_first, q, run_face, shape_of, stats_inc, unwrap
from .mathtext import ACCENTED_RE, SUB_RUN_RE, SUP_CHARS_RE, is_short_math, join_exponents
from .mathtext import math_words, merge_split_math, not_a_power, subscript_said, subscripted_symbol
from .mathtext import superscript_words, typed_powers

SAME_LEVEL_EMU = 274320          # 0.3 inch: margins this close are one list level (Keynote's hand-set margins drift)

def para_key(ap):
    '''A slide paragraph as a key for finding repeats: its text, "|", its equations' characters, and
    how its sub- and superscripts and equations are built, if it has any (shape_of).'''
    t = ''.join(x.text or '' for x in ap.iter(q('a', 't')))
    mt = ''.join(x.text or '' for x in ap.iter(q('m', 't')))
    key = re.sub(r'\s+', ' ', (t + '|' + mt)).strip()
    return key + shape_of(ap) if key.strip('|') else key

def key_text(key):
    '''A key's text and equation characters, without the shape after them.'''
    return key.split(SHAPE)[0].replace('|', ' ')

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
    bullet_info() does (a text box that isn't a placeholder ends at the master's otherStyle).
    Return None if no indentation is specified or inherited.'''
    lvl = para_level(ap)
    ppr = ap.find(q('a', 'pPr'))
    if ppr is not None and ppr.get('marL') is not None: return int(ppr.get('marL'))
    tb = sp.find(q('p', 'txBody')) if sp is not None else None
    chain = [_lvl_ppr(tb.find(q('a', 'lstStyle')) if tb is not None else None, lvl)]
    slide = ctx.notes.slide if ctx.notes is not None else None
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
    '''(kind, level) of a slide paragraph; kind is 'none', 'char' or 'auto'. Follows PowerPoint's
    inheritance, in order: the paragraph, the text box's list style, the layout's placeholder,
    the master's placeholder, the master's text styles. A text box that isn't a placeholder has
    no bullets unless it says so.'''
    lvl = para_level(ap)
    ppr = _bullet_source(ap, sp)
    return (_bu_kind(ppr) or 'none'), lvl

def _bullet_source(ap, sp):
    '''The paragraph properties that decide a slide paragraph's bullet or number: the first of the
    places in bullet_info()'s order that says. None if none does.'''
    lvl = para_level(ap)
    ppr = ap.find(q('a', 'pPr'))
    if _bu_kind(ppr): return ppr
    tb = sp.find(q('p', 'txBody')) if sp is not None else None
    ppr = _lvl_ppr(tb.find(q('a', 'lstStyle')) if tb is not None else None, lvl)
    if _bu_kind(ppr): return ppr
    ph = sp.find('.//' + q('p', 'ph')) if sp is not None else None
    slide = ctx.notes.slide if ctx.notes is not None else None
    if ph is None or slide is None: return None
    typ, idx = ph.get('type', 'body'), ph.get('idx')
    if typ in ('title', 'ctrTitle', 'sldNum', 'dt', 'ftr', 'hdr'): return None
    master_typ = 'body' if typ in ('obj', 'body') else typ
    layout = slide.slide_layout; master = layout.slide_master
    lay_ph = _ph_match(layout._element, typ, idx, True)
    if lay_ph is None: lay_ph = _ph_match(layout._element, typ, idx, False)
    chain = [lay_ph,
             _ph_match(master._element, master_typ, None, False)]
    for base in chain:
        if base is None: continue
        btb = base.find(q('p', 'txBody'))
        ppr = _lvl_ppr(btb.find(q('a', 'lstStyle')) if btb is not None else None, lvl)
        if _bu_kind(ppr): return ppr
    styles = master._element.find('.//' + q('p', 'txStyles'))
    body = styles.find(q('p', 'bodyStyle')) if styles is not None else None
    return _lvl_ppr(body, lvl)

def autonum_of(ap, sp):
    '''(type, startAt) for a paragraph PowerPoint numbers automatically, whether the paragraph says
    so or the text box, layout or master it is in does (_bullet_source); else None.'''
    ppr = _bullet_source(ap, sp)
    if _bu_kind(ppr) != 'auto': return None
    an = ppr.find(q('a', 'buAutoNum'))
    return an.get('type', 'arabicPeriod'), int(an.get('startAt', '1'))

def para_level(ap):
    ppr = ap.find(q('a', 'pPr'))
    return int(ppr.get('lvl', '0')) if ppr is not None else 0

# Characters typed in a symbol font, as PowerPoint's bullet list offers them, stored as private-use
# code points (U+F0xx) that a screen reader can't name: the character each shows, by font.
SYMBOL_FONT_CHARS = {('symbol', 0xF0B7): '•',
                     ('wingdings', 0xF0A7): '▪', ('wingdings', 0xF0D8): '➢',
                     ('wingdings', 0xF0FC): '✓', ('wingdings', 0xF071): '❑',
                     ('wingdings', 0xF076): '❖', ('wingdings', 0xF06C): '●',
                     ('wingdings', 0xF06E): '■'}


def symbol_font_chars(flat):
    '''The paragraph's characters, each private-use character typed in a symbol font replaced by the
    character it shows (SYMBOL_FONT_CHARS), as a listed change; one the table doesn't know is kept
    and goes on the review list.'''
    out, unknown = [], []
    for ch, info in flat:
        rpr = info[1] if info else None
        if 0xF000 <= ord(ch) <= 0xF0FF:
            font = ''
            for tag in ('sym', 'latin'):
                e = rpr.find(q('a', tag)) if rpr is not None else None
                if e is not None and e.get('typeface'): font = e.get('typeface'); break
            shown = SYMBOL_FONT_CHARS.get((font.lower(), ord(ch)))
            if shown:
                ctx.notes.changes.append((ctx.notes.where, 'symbol-font character',
                                          f'U+{ord(ch):04X} ({font})', shown))
                stats_inc('symbol-font characters replaced')
                out.append((shown, info)); continue
            unknown.append(f'U+{ord(ch):04X}' + (f' ({font})' if font else ''))
        out.append((ch, info))
    for u in dict.fromkeys(unknown):
        ctx.review.append(f'{ctx.notes.where}: a character typed in a symbol font, {u}, that a '
                          'screen reader can\'t name; check what it shows and type that character '
                          'instead')
    return out


R_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'

def link_target(rpr):
    '''The web address a slide run links to (its a:hlinkClick, through the slide's relationships),
    or None: no link, or one to another slide or file inside the deck.'''
    h = rpr.find(q('a', 'hlinkClick')) if rpr is not None else None
    slide = ctx.notes.slide if ctx.notes is not None else None
    if h is None or slide is None or not h.get(R_ID): return None
    try: rel = slide.part.rels[h.get(R_ID)]
    except KeyError: return None
    return rel.target_ref if rel.is_external else None

def link_run(p, r, rpr):
    '''Make Word run r, in paragraph p, a link to the address its slide run linked to, if any, and
    record the address as kept.'''
    url = link_target(rpr)
    if not url: return
    h = OxmlElement('w:hyperlink')
    h.set(qn('r:id'), p.part.relate_to(url, RT.HYPERLINK, is_external=True))
    r._r.addprevious(h); h.append(r._r)
    try: r.style = 'Hyperlink'
    except KeyError: r.font.underline = True
    ctx.notes.links_kept.add((ctx.notes.slide.slide_id, url))

def emit_text_paragraph(ap, placeholder_body, tb=None, bold=False, force=False, into=None, num=None, bu=None):
    '''Write one slide paragraph; returns the Word paragraph, or None if skipped as a repeat.
        into   an existing Word paragraph to continue (a fragment joined to the line before it)
        num    (type, number, sequence key) for a numbered step
        bu     (kind, level), from bullet_info'''
    key = para_key(ap)
    if key.strip('|') == '': return None
    if bu is None:
        lvl = bullet_level(ap, placeholder_body); kind = 'char' if lvl is not None else 'none'
    else:
        kind, lvl = bu
    style = 'Code' if is_mono(ap, tb) else None
    if style is None:
        txt = ''.join(x.text or '' for x in ap.iter(q('a', 't')))
        m = ctx.S.CODE_LIKE_RE.search(txt)
        if m and not any(ctx.S.MONO_RE.search(f) or f in ctx.S.MONO for f in (run_face(r, ap, tb).lower() for r in ap.iter(q('a', 'r')))):
            ctx.review.append(f'{ctx.notes.where}: "{txt.strip()[:50]}" has what looks like code ({m.group(0).strip()}…) in no code font, so it is read as prose; if it is a line of code, give it a monospace font in the deck')
    if into is not None:
        p = into; ctx.notes.heard(key); lead_in = False
        if not p.text.endswith((' ', '\u00a0')): p.add_run(' ')
        ap = copy.deepcopy(ap)
        first = next((x for x in ap.iter(q('a', 't'), q('m', 't')) if (x.text or '').strip()), None)
        if first is not None and first.tag == q('a', 't'):   # not the space after an equation
            first.text = first.text.lstrip()                          # one space between the two
        stats_inc('fragments joined')
    else:
        lead_in = bool(ctx.notes.prefix) or ctx.notes.pending_symbol is not None
        prefix_was = ctx.notes.prefix
        p = ctx.notes.para(style, key, force=force,
                       redo=lambda: emit_text_paragraph(ap, placeholder_body, tb, bold, force=True, num=num, bu=bu))
        if p is None: return None
        if prefix_was and len(key_text(key).strip()) <= 2:
            ctx.review.append(f'{ctx.notes.where}: narration "{prefix_was[:60]}" joined to a lone symbol "{key_text(key).strip()}"; check what the arrow points to')
        if num is None and style is None and ctx.notes.pending_number is not None:
            num = ('arabicPeriod', ctx.notes.pending_number, (ctx.notes.where, 'lone numbers'))
            ctx.notes.pending_number = ctx.notes.number_el = None; stats_inc('number boxes as list numbers')
        if num is not None and style is None:
            ctx.notes.number(p, num[0], num[1], num[2], lvl or 0)
        elif kind == 'char' and style is None and ctx.S.REAL_BULLETS:
            p.style = ctx.notes.doc.styles[BULLET_STYLES[min(lvl or 0, len(BULLET_STYLES) - 1)]]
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
                if ch == '\u2028': ch = ' '
                if style == 'Code': ch = CODE_QUOTES.get(ch, ch)
                chars.append((ch, rpr))
        elif c.tag == q('a', 'br'):
            # Keynote breaks lines for layout; in prose they become spaces. Code keeps its line
            # breaks.
            chars.append(('\n' if style == 'Code' or not ctx.S.SOFT_BREAKS_AS_SPACES else ' ', None))
        elif c.tag == q('a14', 'm'):
            flush()
            for om in c:
                if om.tag == q('m', 'oMathPara') and not only_math:
                    for inner in om.iter(q('m', 'oMath')): items.append(('math', clean_math(inner)))
                else:
                    items.append(('math', clean_math(om)))
            ctx.notes.stats['equations'] += 1
    flush()
    items = merge_split_math(items)
    # short inline equations become words (only inside a sentence; an equation on its own line stays)
    if not only_math and style != 'Code':
        for k, it in enumerate(items):
            if it[0] != 'math': continue
            om = it[1] if local(it[1]) == 'oMath' else next(it[1].iter(q('m', 'oMath')), None)
            if om is not None and is_short_math(om):
                # A space where the words would touch the text beside them (190±(1 x 6.5)), but not
                # before a plural's s (the betas)
                last = items[k - 1] if k else ('', None)
                left = ''.join(ch for ch, _ in last[1])[-1:] if last[0] == 't' else ''
                nxt = items[k + 1] if k + 1 < len(items) else ('', None)
                right = ''.join(ch for ch, _ in nxt[1]) if nxt[0] == 't' else ''
                words = math_words(om, ctx.notes.where)
                if re.match(r'[\w)%]', left): words = ' ' + words
                if re.match(r'(?!s\b)[\w(]', right): words += ' '
                items[k] = ('t', [(ch, None) for ch in words])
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
    if style != 'Code': flat = symbol_font_chars(flat)
    if style != 'Code' and ctx.S.REMOVE_QUOTES:
        # listed, since quote marks can carry meaning (a word as a word, a loose use)
        for m in re.finditer(r'[“"]([^“”"]+)[”"]', ''.join(ch for ch, _ in flat)):
            ctx.notes.changes.append((ctx.notes.where, 'quote marks removed', m.group(0), m.group(1)))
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
    def flag_not_a_power(typed):
        ctx.review.append(f'{ctx.notes.where}: "{typed}" in "{key.split("|")[0][:60]}" looks like a charge, a mass number or a note number, not a power, so it is left as typed (a screen reader may not say it; consider words)')
    worded = False              # the last run ended in words written for a sub- or superscript
    def add_run(text, rpr, after=''):
        nonlocal worded
        if not text: return
        # A letter or digit straight after those words needs a space: H sub 2 O, beta sub 1 x sub 1.
        if worded and re.match(r'\w', text): text = ' ' + text
        worded = False
        lines = text.split('\n')
        for k, line in enumerate(lines):
            if k: p.add_run().add_break()
            if not line: continue
            base = int(rpr.get('baseline', '0')) if rpr is not None else 0
            if style != 'Code':
                if ctx.S.TIMES_AS_WORD and '×' in line:
                    new_line = re.sub(r'\s*×\s*', ' times ', line)
                    ctx.notes.changes.append((ctx.notes.where, 'times sign', line.strip(), new_line.strip()))
                    line = new_line; stats_inc('times signs as words')
                if ctx.S.SUPERSCRIPTS_AS_WORDS and SUP_CHARS_RE.search(line):
                    def said(typed, words):     # ² typed as a character
                        ctx.notes.changes.append((ctx.notes.where, 'superscript', typed, words))
                        stats_inc('superscripts as words')
                    line, worded = typed_powers(line, p.text, said, flag_not_a_power)
                if base > 0 and ctx.S.SUPERSCRIPTS_AS_WORDS and re.fullmatch(r'\s*[−-]?\d+\s*', line):
                    before = p.text
                    if not_a_power(before, after):
                        flag_not_a_power(line.strip()); r = p.add_run(line); r.font.superscript = True
                        if bold: r.bold = True
                        continue
                    words = superscript_words(line.strip(), before)
                    sym = (re.findall(r'\S+$', before) or [''])[0]
                    ctx.notes.changes.append((ctx.notes.where, 'superscript', f'{sym}^{line.strip()}', f'{sym}{words}'))
                    r = p.add_run(words); stats_inc('superscripts as words'); worded = True
                    if bold: r.bold = True
                    continue
                if base < 0 and ctx.S.SUBSCRIPTS_AS_WORDS and SUB_RUN_RE.fullmatch(line):
                    # theta-hat sub i, sigma sub i squared, lambda sub j 1: see subscripted_symbol
                    # and subscript_said
                    runs = p.runs
                    tail = runs[-1].text if runs else ''
                    head, said, typed, power = subscripted_symbol(tail)
                    if runs and head + said != tail: runs[-1].text = head + said
                    sub = subscript_said(SUB_RUN_RE.fullmatch(line).group(1))
                    ctx.notes.changes.append((ctx.notes.where, 'subscript', f'{typed}{power}_{line.strip()}', f'{said} sub {sub}{power}'.strip()))
                    r = p.add_run(' sub ' + sub + power); stats_inc('subscripts as words'); worded = True
                    if bold: r.bold = True
                    continue
            r = p.add_run(line)
            if bold: r.bold = True
            link_run(p, r, rpr)
            if base > 0:
                r.font.superscript = True
                ctx.review.append(f'{ctx.notes.where}: superscript "{line}" in "{key.split("|")[0][:60]}" (a screen reader may not say it; consider words)')
            elif base < 0:
                r.font.subscript = True
    segs = []                   # (text, its run properties) or (None, an equation)
    for ch, (idx, rpr) in cleaned:
        if ch == '⁣':
            segs.append((run_text, run_rpr if run_rpr != 'unset' else None)); run_text, run_rpr = '', 'unset'
            segs.append((None, items[idx][1]))
        elif run_rpr == 'unset' or rpr is run_rpr:
            run_text += ch; run_rpr = rpr
        else:
            segs.append((run_text, run_rpr)); run_text, run_rpr = ch, rpr
    segs.append((run_text, run_rpr if run_rpr != 'unset' else None))
    if style != 'Code':
        segs = join_exponents(segs, lambda s: s[0] and s[1] is not None
                              and int(s[1].get('baseline', '0')) > 0)
    def lifted(seg):
        '''The start of the next run, with a superscript + or - as its character (Ca, 2, + in three runs).'''
        text, rpr = seg
        up = text and rpr is not None and int(rpr.get('baseline', '0')) > 0
        return text.translate({ord('+'): '⁺', ord('-'): '⁻', ord('−'): '⁻'}) if up else text or ''
    for k, (text, rpr) in enumerate(segs):
        if text is None: p._p.append(rpr); worded = False
        else: add_run(text, rpr, after=lifted(segs[k + 1]) if k + 1 < len(segs) else '')
    if style != 'Code' and re.search(r'_{3,}', p.text):
        ctx.review.append(f'{ctx.notes.where}: a fill-in line (____) in "{p.text.strip()[:60]}" may be read as underscores or skipped; write the word blank in its place')
    if style != 'Code':
        for m in ACCENTED_RE.finditer(p.text):     # θ̂ with no subscript stays as typed: flag it
            ctx.review.append(f'{ctx.notes.where}: "{m.group(0)}" in "{p.text.strip()[:60]}" has a combining accent a screen reader may not say; consider words ({subscripted_symbol(m.group(0))[1]})')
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

def colon_pair(a, b, tb, bu_a, bu_b):
    '''A text box of two plain lines, the first a few words ending in a colon ("Step 1:" / "Extract
    patterns from data"): one line.'''
    paras = [ap for ap in tb.findall(q('a', 'p')) if para_key(ap).strip('|')]
    if len(paras) != 2 or any(bu is not None and bu[0] != 'none' for bu in (bu_a, bu_b)):
        return False
    if any(True for ap in paras for _ in ap.iter(q('m', 'oMath'))): return False
    first = ''.join(x.text or '' for x in a.iter(q('a', 't'))).strip()
    return first.endswith(':') and len(first.split()) <= 5

def lowercase_after(p, n_runs):
    for r_ in p.runs[n_runs:]:
        if r_.text.strip():
            r_.text = re.sub(r'^(\s*)([A-Z])(?=[a-z])', lambda m: m.group(1) + m.group(2).lower(), r_.text); break

def continues(a, b, tb, placeholder_body, bu_a=None, bu_b=None):
    '''Whether paragraph b is the rest of a sentence Keynote broke over two lines (same box).
    Joined:
        when a doesn't end a sentence, and b starts with '(' or with a lowercase word that isn't
          a symbol being defined ("sigma is", "x = 0", "n, the number", "exp() undoes")
        when a ends on "if", "where" and the like, and b starts with a short equation
          ("Residuals if" / "beta sub 1 = .1")
    The rules come from an instructor's hand edits of generated Word versions.'''
    if is_mono(a, tb) or is_mono(b, tb): return False
    if ellipsis_continues(a, b) and (bu_a is None or bu_a == bu_b): return True   # "... values of y…" / "…that are"
    numbered = autonum_of(b, tb.getparent()) is not None
    if lead_into_relation(a, b) and (bu_a is None or bu_a == bu_b) and not numbered: return True
    if colon_pair(a, b, tb, bu_a, bu_b): return True
    if numbered: return False                                  # a numbered step starts its own line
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
    '''Write a text box's paragraphs:
        bullets become a real Word bulleted list, nested by left margin as on the slide
          (REAL_BULLETS; off, indented paragraphs)
        numbered steps become a Word numbered list, numbered as on the slide, with steps under a
          step as the next level of the same list
        a sentence Keynote split over two paragraphs is joined back, unless the second is a
          bulleted item (JOIN_FRAGMENTS, continues)
        line breaks in prose become spaces (SOFT_BREAKS_AS_SPACES)
        a line starting with a relation sign ("= 42") joins the line before
        code (a monospace font, MONO) keeps its lines, and a code box is skipped as a repeat only
          when the whole box repeats
    A repeated line that a new line continues is kept, so the new half doesn't stand alone.'''
    tb = sp.find(q('p', 'txBody'))
    if tb is None: return False
    any_text = False; last_ap = last_p = last_bu = None; first_p = None
    n_repeated = len(ctx.notes.repeated)
    led, led_into = bool(ctx.notes.prefix), None      # whether a lead-in runs into this box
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
            if steps and v - steps[-1][-1] <= SAME_LEVEL_EMU: steps[-1].append(v)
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
        if bkey in ctx.notes.prev_slide and ctx.notes.same_title:
            ctx.notes.this_slide.add(bkey); ctx.notes.stats['repeats skipped'] += len(paras)
            for ap in paras: ctx.notes.heard(para_key(ap))
            return True
        ctx.notes.this_slide.add(bkey); force_all = True
    # A repeated line that a new line continues ("Residuals if" / "beta sub 1 = .6") is kept, or
    # the new half would stand alone. Worked from the end, so a sentence over three lines holds.
    bus = [bu_of(ap) for ap in paras]
    keep = set()
    keys, new = [para_key(ap) for ap in paras], []
    for i, key in enumerate(keys): new.append(ctx.notes.is_new(key, keys[:i].count(key)))
    for i in range(len(paras) - 2, -1, -1):
        nxt = paras[i + 1]
        if (ctx.S.JOIN_FRAGMENTS and ctx.notes.same_title and not new[i]
                and (new[i + 1] or id(nxt) in keep)
                and continues(paras[i], nxt, tb, placeholder_body, bus[i], bus[i + 1])):
            keep.add(id(paras[i]))
    # So is a repeated bullet that gets a new item under it, or the item would be read under the
    # wrong one. A plain line over a list counts too, where the box has two or more.
    over = [i for i in range(len(paras) - 1) if bus[i][0] == 'none' != bus[i + 1][0]]
    for i in range(len(paras)):
        if bus[i][0] == 'none' or not new[i]: continue
        level = bus[i][1]
        for j in range(i - 1, -1, -1):
            if j in over:
                if len(over) > 1: keep.add(id(paras[j]))
                break
            if bus[j][0] != 'none' and bus[j][1] < level:
                keep.add(id(paras[j])); level = bus[j][1]
    for ap in tb.findall(q('a', 'p')):
        if not para_key(ap).strip('|'): continue
        lvl, an, num = para_level(ap), autonum_of(ap, sp), None
        for L in list(counters):            # a shallower paragraph, or an unnumbered one at the
            if L > lvl or (L == lvl and an is None): del counters[L]   # same level, ends a sequence
        if an is not None:
            c = counters.get(lvl)
            if c is None or c[0] != an[0]:
                ctx.notes.num_seq += 1
                c = counters[lvl] = [an[0], an[1], (ctx.notes.where, ctx.notes.num_seq)]
                up = [L for L in counters if L < lvl]
                if up:          # numbered steps under a numbered step: one list with levels
                    ctx.notes.num_parent[c[2]] = counters[max(up)][2]
            num = (c[0], c[1], c[2]); c[1] += 1
        bu = bu_of(ap)
        if (led_into is not None and last_p is led_into and bu[0] == 'none' and num is None
                and not is_mono(ap, tb)):
            # "v sub i means a single observed value. For the mean we summed all of these!": the
            # rest of a label that a lead-in names stays on its line, or "these" has nothing to refer to
            emit_text_paragraph(ap, placeholder_body, tb, into=last_p, bu=bu)
        elif ctx.S.JOIN_FRAGMENTS and last_p is not None and continues(last_ap, ap, tb, placeholder_body, last_bu, bu):
            if colon_pair(last_ap, ap, tb, last_bu, bu) and not last_p.text.rstrip().endswith(':'):
                last_p.add_run(',')             # the house style drops a colon at a line's end
            n_runs = len(last_p.runs)
            emit_text_paragraph(ap, placeholder_body, tb, into=last_p, bu=bu)
            if ellipsis_continues(last_ap, ap): join_ellipsis(last_p, n_runs)
            elif lead_into_relation(last_ap, ap): lowercase_after(last_p, n_runs)
        else:
            last_p = emit_text_paragraph(ap, placeholder_body, tb, num=num, force=force_all or id(ap) in keep, bu=bu)
            if first_p is None and last_p is not None:
                first_p = last_p
                said = ''.join(x.text or '' for x in ap.iter(q('a', 't')))
                ends = re.search(r'[.!?][”"’)]*\s*$', said)
                if led and ends and len(paras) <= 3: led_into = last_p
        last_ap = ap; last_bu = bu; any_text = True
    for p, _ in ctx.notes.repeated[n_repeated:]: ctx.notes.box_of[p] = abs_box(sp)
    if first_p is not None:
        b = abs_box(sp)
        if b is not None:
            ctx.notes.slide_shapes.append((b, first_p._p)); ctx.notes.slide_items.append((b, first_p._p))
    return any_text

TILE_RE = re.compile(r'[A-Z]{1,2}')

QUESTION_RE = re.compile(r'(?:Q|Question)\s*\d+\b', re.I)   # a question's label: Q2, Question 3

def put_tile(p):
    '''Write the held letter tile, if any, at the start of Word paragraph p ("G, Generative").'''
    tile, ctx.notes.label_tile = ctx.notes.label_tile, None
    if not tile or p is None: return
    ts = [x for x in p.iter(qn('w:t')) if x.text]
    if ts: ts[0].text = f'{tile}, {ts[0].text.lstrip()}'

def flush_label():
    '''A held label with nothing to join: written as its own line, as any text box is, after the
    letter tile held with it.'''
    if ctx.notes.pending_label is None: return
    el, _, info = ctx.notes.pending_label; ctx.notes.pending_label = None
    said = ''.join(x.text or '' for x in el.iter(q('a', 't'))).strip()
    if QUESTION_RE.fullmatch(said.rstrip('.:')):
        ctx.review.append(f'{ctx.notes.where}: the label "{said}" is not read just before a '
                          'question beside it; check that each label comes before its question in '
                          'the reading order')
    before = set(ctx.notes.doc.element.body)
    emit_textbody(el, placeholder_body=bool(info and info[0] in ('body', 'obj')))
    body = ctx.notes.doc.element.body
    put_tile(next((e for e in body if e.tag == qn('w:p') and e not in before), None))
