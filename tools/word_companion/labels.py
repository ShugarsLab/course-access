'''labels.py -- labels, narration and annotations:
    a short label joined to the text or value it names (label_text, label_joins, join_label)
    arrows and highlight boxes read as narration (is_narration_group, place_trailing_narration)
    labels beside a table, added to its cells (table_edge_math, annotate_table_row)'''
import re
from lxml import etree
from docx.oxml.ns import qn
from . import context as ctx
from .common import EMU_PT, NARRATION_GEOMS, RELATION_RE, SHAPE
from .common import abs_box, clean_text, descr, is_decorative, is_mono, local
from .common import lower_first, ph_info, q, stats_inc, unwrap
from .mathtext import math_text, math_words
from .text import bullet_info, para_key
from .tables import add_cell_words, add_to_pointer, text_boxes
from .equation_groups import has_omath, leaf_text, leaves

# ------------------------------------------------------------------ labels, narration, annotations
def word_stems(text):
    return {w[:-1] if len(w) > 3 and w.endswith('s') else w for w in re.findall(r'[a-z]+', text.lower())}

def box_gap(a, b):
    '''Distance between two boxes (0 if they overlap).'''
    dx = max(b[0] - (a[0] + a[2]), a[0] - (b[0] + b[2]), 0)
    dy = max(b[1] - (a[1] + a[3]), a[1] - (b[1] + b[3]), 0)
    return max(dx, dy)

def collect_figures(slide):
    '''Described figures on the slide, for labels laid over them.'''
    for el in slide.shapes._spTree.iter(q('p', 'grpSp'), q('p', 'pic')):
        d = descr(el)
        if d and not is_decorative(el):
            b = abs_box(el)
            if b is not None: ctx.notes.fig_boxes.append((b, word_stems(d), d))

def covered_label(el, paras, math_els, text_only):
    '''A short label inside a described figure whose words its description already says (two
    Tail labels over a chart described as having arrows pointing to the tails). It should have
    been grouped with the figure; the description covers it either way. A label with a number the
    description doesn't give ("Mean = 52") says more, so it stays.'''
    words = re.findall(r'[A-Za-z]+', text_only)
    if math_els or len(paras) != 1 or not 1 <= len(words) <= 3: return False
    b = abs_box(el)
    if b is None: return False
    cx, cy = b[0] + b[2] / 2, b[1] + b[3] / 2
    number = r'\d+(?:[.,]\d+)*'
    for fb, stems, d in ctx.notes.fig_boxes:
        if not set(re.findall(number, text_only)) <= set(re.findall(number, d)): continue
        if fb[0] <= cx <= fb[0] + fb[2] and fb[1] <= cy <= fb[1] + fb[3] and word_stems(text_only) <= stems:
            return True
    return False

# Words a short equation's reading uses between its symbols and numbers.
MATH_JOINERS = {'equals', 'plus', 'minus', 'times', 'over', 'divided', 'by', 'sub', 'squared',
                'cubed', 'to', 'the', 'power', 'of', 'is', 'less', 'greater', 'than', 'or', 'equal',
                'not', 'about', 'approximately', 'hat', 'bar', 'and', 'capital', 'lowercase'}

# A comparison a figure's description may make about a value (spatial words such as under or
# above count only before a number).
COMPARE_WORDS = (r'\b(?:greater|less|more|fewer|larger|smaller|higher|lower)\s+than\b'
                 r'|\bat (?:least|most)\b|\bnot equal|\bexceeds?\b'
                 r'|\b(?:approximately|about|roughly|nearly|around|almost)\s+\d'
                 r'|\b(?:above|below|over|under)\s+\d')

def figure_label_math(el, paras, math_els, text_only):
    '''A short equation alone in a box on a described figure, or touching it ("mu = 190" just
    above a normal curve's peak): a label of the figure, not a line of the slide. Returns (its
    words, whether the figure's description already says it), or None. The description says it
    only when the equation is an equality, each name and each whole number in it is in the
    description (190 is not 190.1), and the description makes no comparison of its own (greater
    than, at most), which could contradict it: when unsure, the label is kept.'''
    if not math_els or text_only or len(paras) != 1: return None
    sym = ''.join(math_text(m) for m in math_els).strip()
    # Only a relation (mu = 190): a lone symbol, or one with a colon, is a symbol key waiting for
    # its meaning, and a model formula (y ~ x) is part of the lesson.
    if ':' in sym or '∼' in sym or '~' in sym or not RELATION_RE.search(sym): return None
    b = abs_box(el)
    if b is None: return None
    for fb, stems, d in ctx.notes.fig_boxes:
        if box_gap(b, fb) <= b[3]:                   # on it, or within a line's height of it
            words = ' '.join(math_words(m, ctx.notes.where) for m in math_els).strip()
            if not words or len(words.split()) > 6: return None
            names = {w for w in re.findall(r'[a-z]+', words.lower()) if w not in MATH_JOINERS}
            nums = re.findall(r'\d+(?:\.\d+)?', words)
            in_d = lambda x: re.search(r'(?<![\d.])' + re.escape(x) + r'(?!\d|\.\d)', d)
            equality = re.fullmatch(r'[^=<>≤≥≠≈]+=[^=<>≤≥≠≈]+', sym)
            compares = re.search(COMPARE_WORDS, d, re.I) or re.search(r'[<>≤≥≠≈]', d)
            said = bool(equality) and not compares and names <= stems and all(in_d(x) for x in nums)
            # The description has these very words ("where mu equals 190"): said, whatever else it
            # compares
            said = said or bool(re.search(r'\b' + re.escape(words) + r'(?![\w]|\.\d)', d, re.I))
            return words, said
    return None

def is_lead_label(el):
    if local(el) != 'sp' or (ph_info(el) or ('', ''))[0] in ('title', 'ctrTitle'): return False
    paras = [ap for ap in el.iter(q('a', 'p')) if para_key(ap).strip('|')]
    if len(paras) != 1 or any(True for _ in el.iter(q('m', 'oMath'))): return False
    t = ''.join(x.text or '' for x in paras[0].iter(q('a', 't'))).strip()
    return t.endswith(':') and 1 <= len(t.split()) <= 5

def reorder_lead_labels(children):
    '''A label ending in a colon just above a text box, but read after it (Two-tailed test:
    above An observation in the left or right tail ...), is moved before it and leads into it.
    Header before body; the deck's own order is still wrong
    for the PDF.'''
    els = [unwrap(c) for c in children]
    order = list(range(len(els)))
    for i, el in enumerate(els):
        if el is None or is_decorative(el) or not is_lead_label(el): continue
        lb = abs_box(el)
        if lb is None: continue
        best = None
        for j in range(i):
            t = els[j]
            if t is None or local(t) != 'sp' or is_decorative(t) or not any(para_key(ap).strip('|') for ap in t.iter(q('a', 'p'))): continue
            tb = abs_box(t)
            if tb is None: continue
            gap = tb[1] - (lb[1] + lb[3])
            overlap = min(lb[0] + lb[2], tb[0] + tb[2]) - max(lb[0], tb[0])
            if -5 * EMU_PT <= gap <= 80 * EMU_PT and overlap >= 0.5 * lb[2]:
                if best is None or gap < best[0]: best = (gap, j)
        if best is not None:
            j = best[1]; order.remove(i); order.insert(order.index(j), i)
            ctx.notes.lead_labels.add(id(el))
    return [children[k] for k in order]

OUTLINE_GEOMS = {'rect', 'roundRect', 'ellipse'}

def outline_only(sp):
    '''A shape drawn as an outline with no fill: a highlight box around part of the slide.'''
    sppr = sp.find(q('p', 'spPr'))
    if sppr is None or sppr.find(q('a', 'ln')) is None or sppr.find(q('a', 'ln') + '/' + q('a', 'noFill')) is not None:
        return False
    if sppr.find(q('a', 'noFill')) is not None: return True
    if any(sppr.find(q('a', t)) is not None for t in ('solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill')): return False
    ref = sp.find(q('p', 'style') + '/' + q('a', 'fillRef'))
    return ref is None or ref.get('idx') == '0'

def is_narration_group(g):
    '''A group of bare arrows or lines carrying alt text (two arrows from two steps of a list,
    The comparison and decision is:) is narration, like a single narrated arrow.'''
    ls = list(leaves(g))
    if not ls: return False
    for l in ls:
        if local(l) not in ('sp', 'cxnSp') or leaf_text(l).strip() or has_omath(l): return False
        if l.find('.//' + q('a', 'blipFill')) is not None: return False
        geom = l.find('.//' + q('a', 'prstGeom'))
        if geom is None: return False
        if geom.get('prst') not in NARRATION_GEOMS and not (geom.get('prst') in OUTLINE_GEOMS and outline_only(l)
                                                            and re.match(r'\s*[a-z]', descr(g) or '')):
            return False                         # a highlight box counts only with a lead-in ("referring to ...")
    return True

def line_ends(el):
    '''Both ends of a narrated line, or of every line in a narrated group.'''
    pts = []
    for l in ([el] if local(el) != 'grpSp' else list(leaves(el))):
        b = abs_box(l); sppr = l.find(q('p', 'spPr'))
        x = sppr.find(q('a', 'xfrm')) if sppr is not None else None
        if b is None or x is None: continue
        fh, fv = x.get('flipH') == '1', x.get('flipV') == '1'
        pts.append((b[0] + (b[2] if fh else 0), b[1] + (b[3] if fv else 0)))
        pts.append((b[0] + (0 if fh else b[2]), b[1] + (0 if fv else b[3])))
    return pts

def point_gap(pt, b):
    dx = max(b[0] - pt[0], 0, pt[0] - (b[0] + b[2])); dy = max(b[1] - pt[1], 0, pt[1] - (b[1] + b[3]))
    return (dx * dx + dy * dy) ** 0.5

def touched(box):
    '''Whether a line or arrow drawn on the slide, described or not, ends at a text box or runs
    under its text.'''
    if box is None or ctx.notes.slide is None: return False
    near = 0.015 * ctx.notes.slide.part.package.presentation_part.presentation.slide_width
    for el in ctx.notes.slide.shapes._spTree.iter(q('p', 'sp'), q('p', 'cxnSp')):
        shape = el.find('.//' + q('a', 'prstGeom'))
        drawn = local(el) == 'cxnSp' or shape is not None and re.search(
            r'line|arrow|connector', shape.get('prst'), re.I)
        if (drawn and not leaf_text(el).strip()
                and any(point_gap(e, box) <= near for e in line_ends(el))): return True
    return False

def place_trailing_narration(where):
    '''Narration with nothing after it on the slide goes before the item nearest its arrow (The
    comparison and decision is / (This is where p-values come in)). Returns whether it did; if not,
    the caller writes it on a line of its own.'''
    if not ctx.notes.prefix or ctx.notes.prefix_box is None or not ctx.notes.slide_items: return False
    ends = ctx.notes.prefix_points
    if ends:
        # The narration joins the items at its ends; it goes before the one read later, where a
        # narrated arrow belongs in reading order. A table can't take it.
        near = [p for b, p in ctx.notes.slide_items if min(point_gap(e, b) for e in ends) <= 40 * EMU_PT]
        if not near: return False
        p = near[-1]
        if p is None or p in ctx.notes.prefixed: return False
    else:
        if not ctx.notes.slide_shapes: return False
        gap, p = min(((box_gap(ctx.notes.prefix_box, b), p) for b, p in ctx.notes.slide_shapes), key=lambda x: x[0])
        if gap > 60 * EMU_PT or p in ctx.notes.prefixed: return False
    if p.getparent() is None: return False      # a label since joined to its question
    runs = p.findall(qn('w:r'))
    first_t = next((t for r in runs for t in r.iter(qn('w:t')) if t.text), None)
    if first_t is not None:
        lead = '(' if first_t.text.startswith('(') else ''
        first_t.text = lead + lower_first(first_t.text[len(lead):])
    r = etree.Element(qn('w:r')); t = etree.SubElement(r, qn('w:t')); t.text = ctx.notes.prefix + ' '
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    ppr = p.find(qn('w:pPr'))
    if ppr is not None: ppr.addnext(r)
    else: p.insert(0, r)
    ctx.review.append(f'{where}: narration "{ctx.notes.prefix[:60]}" had nothing after it; placed before the nearest item, "{"".join(x.text or "" for x in p.iter(qn("w:t")))[:60]}"')
    stats_inc('trailing narration placed'); ctx.notes.prefix = ''; ctx.notes.prefix_box = None
    return True

def table_edge_math(el, math_els):
    '''An equation laid on a table's edge labels part of it, so it goes into the cell it labels,
    where the listener meets that part; written loose, it would come before or after the table
    with nothing to label. Where it goes:
        over the header row or just above a column: that column's header (beta sub 1 over
          "Single-family slope")
        on the last row or just below a column: that column's last cell (sigma sub 1 squared
          under a Variance row)
        just right of a row: that row's last cell
    True if placed, now or when the table is written.'''
    b = abs_box(el)
    if b is None or ctx.notes.slide is None or b[3] > 1.25 * 914400: return False      # a small box
    cx, cy, top_b, bottom = b[0] + b[2] / 2, b[1] + b[3] / 2, b[1], b[1] + b[3]
    for gf in ctx.notes.slide.shapes._spTree.iter(q('p', 'graphicFrame')):
        tbl = gf.find('.//' + q('a', 'tbl')); tb = abs_box(gf)
        if tbl is None or tb is None: continue
        rows = tbl.findall(q('a', 'tr'))
        if not rows: continue
        hs = [int(r_.get('h', '0')) for r_ in rows]
        top, end = tb[1], tb[1] + sum(hs)
        widths = [int(gc.get('w', '0')) for gc in tbl.findall(q('a', 'tblGrid') + '/' + q('a', 'gridCol'))]
        col, x = None, tb[0]
        for j, w in enumerate(widths):
            if x <= cx < x + w: col = j; break
            x += w
        right = tb[0] + sum(widths)
        row = None
        if col is not None and (top <= cy <= top + hs[0] or top - 0.4 * 914400 <= bottom <= top + 0.25 * hs[0]):
            row = 0
        elif col is not None and len(rows) > 1 and (end - hs[-1] <= cy <= end or end - 0.25 * hs[-1] <= top_b <= end + 0.4 * 914400):
            row = -1
        elif right - 10 * EMU_PT <= b[0] <= right + 80 * EMU_PT and top + hs[0] <= cy < end:
            y = top
            for k, h in enumerate(hs):
                if y <= cy < y + h: row, col = k, -1; break
                y += h
        if row is None: continue
        words = ' and '.join(math_words(m, ctx.notes.where) for m in math_els)
        written = [t_ for bx, _, t_ in ctx.notes.slide_tables if bx == tb]
        if written and written[-1] in ctx.notes.pointers:
            add_to_pointer(written[-1], words, ctx.notes.pointers[written[-1]][0])
        elif written: add_cell_words(written[-1], row, col, words)
        elif col == -1: continue                    # beside a row of a table not yet written
        else:
            nv = gf.find('.//' + q('p', 'cNvPr'))
            ctx.notes.header_math.setdefault(nv.get('id') if nv is not None else None, []).append((row, col, words))
        stats_inc('symbols on a table edge put in its cells')
        return True
    return False

def annotate_table_row(el, text_only):
    '''A wordless annotation beside a table row (< 0.01 to the right of a row)
    goes at the end of that row's last cell, where it sits on the slide.'''
    b = abs_box(el)
    if b is None: return False
    cy = b[1] + b[3] / 2
    for tb, heights, tbl in ctx.notes.slide_tables:
        right = tb[0] + tb[2]
        if not (right - 10 * EMU_PT <= b[0] <= right + 80 * EMU_PT): continue
        y = tb[1]
        for k, h in enumerate(heights):
            if y <= cy < y + h and tbl in ctx.notes.pointers:
                key, data = ctx.notes.pointers[tbl]
                if k == 0 or k >= len(data): return False
                row = data[k][0].split(SHAPE)[0]
                note = clean_text(text_only)
                if not ctx.S.REMOVE_QUOTES: note = f'"{note}"'
                where = f'the row for {row}' if row else f'row {k}'
                add_to_pointer(tbl, f'{note} beside {where}', key)
                return True
            if y <= cy < y + h:
                trs = tbl.findall(qn('w:tr'))
                if k >= len(trs) or k == 0: return False
                cell_p = trs[k].findall(qn('w:tc'))[-1].findall(qn('w:p'))[-1]
                r = etree.SubElement(cell_p, qn('w:r')); t = etree.SubElement(r, qn('w:t'))
                t.text = ' ' + clean_text(text_only)
                t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                row_text = ''.join(x.text or '' for x in trs[k].iter(qn('w:t')))
                ctx.review.append(f'{ctx.notes.where}: annotation "{text_only}" beside the table added to its row: "{row_text[:60]}"')
                stats_inc('table annotations into rows')
                return True
            y += h
    return False

# ------------------------------------------------------------------ walk
LABEL_LOWER = {'of', 'in', 'on', 'at', 'for', 'with', 'from', 'were', 'was', 'are', 'is', 'had', 'have',
               'used', 'use', 'said', 'say', 'reported', 'report', 'more', 'less', 'fewer', 'than', 'who',
               'that', 'which', 'did', 'do', 'does', 'not',
               'the', 'a', 'an', 'this', 'these', 'those', 'it', 'its', 'we', 'our', 'they', 'their'}

def label_text(el, paras, math_els, text_only, info, quiet=False):
    '''A label: one short line (four words or fewer, no sentence end) alone in a box at the top
    level of the slide, not code, a list item or a placeholder's title. Its text, or None.'''
    if math_els or len(paras) != 1 or not text_only or len(text_only) > 32 or len(text_only.split()) > 4: return None
    if info and info[0] in ('title', 'ctrTitle', 'subTitle'): return None
    if re.search(r'[.!?;,]$', text_only) or text_only.endswith('…'): return None
    if re.search(r'[=<>≤≥≈]', text_only) or re.fullmatch(r'\(.*\)', text_only): return None   # a sum; an aside
    b = abs_box(el)
    if b is not None and ctx.notes.slide is not None:
        # A tag laid over another text box (a verdict beside a bullet) belongs to that text, not
        # to the text below it.
        if ctx.notes.label_boxes is None: ctx.notes.label_boxes = list(text_boxes(ctx.notes.slide.shapes._spTree, None))
        x, y, w, h = b
        for ox, oy, ow, oh in ctx.notes.label_boxes:
            if (ox, oy, ow, oh) == (x, y, w, h): continue
            iw, ih = min(x + w, ox + ow) - max(x, ox), min(y + h, oy + oh) - max(y, oy)
            if iw > 0 and ih > 0 and iw * ih >= 0.25 * w * h:
                # Which of that box's lines it sits beside isn't stored in the deck, so it is
                # written where it is read and flagged for a join by hand.
                if quiet: return None
                ctx.review.append(f'{ctx.notes.where}: "{text_only}" is laid over another text box, beside one of its lines; '
                              'it is written after that box: join it to the line it belongs to')
                return None
    if not re.search(r'[A-Za-z]', text_only) and not re.fullmatch(r'\$?[\d.,]+%?', text_only): return None
    tb = el.find(q('p', 'txBody'))
    if is_mono(paras[0], tb) or bullet_info(paras[0], el)[0] != 'none': return None
    return text_only

def label_joins(lab_box, el, paras, tb):
    '''How a held label joins this text box: (separator, lowercase the first word) when the box sits
    just below the label or just right of it and starts with a sentence or a value; None if not, or
    if the box also sits under another box in the label's row (a line under a row of choices).'''
    b = abs_box(el)
    if lab_box is None or b is None or not paras: return None
    lx, ly, lw, lh = lab_box; x, y, w, h = b
    gap_below, gap_right = y - (ly + lh), x - (lx + lw)
    h_overlap = min(lx + lw, x + w) - max(lx, x); v_overlap = min(ly + lh, y + h) - max(ly, y)
    below = -0.3 * lh <= gap_below <= max(1.2 * lh, 457200) and h_overlap >= 0.5 * min(lw, w)
    right = -0.3 * lw <= gap_right <= 1828800 and v_overlap >= 0.5 * min(lh, h)
    if not (below or right): return None
    if right and abs(y - ly) <= 0.1 * lh and abs(h - lh) <= 0.1 * lh and abs(w - lw) <= 0.1 * lw:
        return None                   # two boxes of one size side by side: a row of headings
    if below and ctx.notes.slide is not None:
        # A line under a whole row of like boxes (choices side by side) belongs to none of them.
        if ctx.notes.label_boxes is None: ctx.notes.label_boxes = list(text_boxes(ctx.notes.slide.shapes._spTree, None))
        for ox, oy, ow, oh in ctx.notes.label_boxes:
            if (ox, oy, ow, oh) == tuple(lab_box): continue
            peer = abs(oy - ly) <= 0.25 * lh and abs(oh - lh) <= 0.25 * lh and (ox >= lx + lw or ox + ow <= lx)
            if peer and min(ox + ow, x + w) - max(ox, x) >= 0.5 * ow:
                stats_inc('labels not joined to a line under their row'); return None
    first = paras[0]
    if bullet_info(first, el)[0] != 'none' or is_mono(first, tb): return None
    rel = [ap for ap in paras if re.match(r'\s*\w{1,3}\s*[=<>≤≥]', ''.join(x.text or '' for x in ap.iter(q('a', 't'))))]
    if len(paras) > 1 and len(rel) == len(paras):
        return None                              # a list of definitions (x = 0 when ..., x = 1 when ...), not the label's value
    if not ''.join(x.text or '' for x in first.iter(q('a', 't'))).strip(): return None   # an equation: the label leads into it
    if ctx.notes.prefix: return None                 # narration leads into this text
    return True

def join_label(label, value_text, colon=False):
    '''The separator between a label and the text it introduces, as (label, separator, whether to
    lowercase the text's first word):
        ', '   the label ended in a colon ("Example, Black vs White ...")
        ' '    the text starts with "(" ("Numeric (Is a number)"), or the label has no letters
               and the two make one phrase ("38.78% of adults ...")
        '. '   the text is a sentence ("H1. More frequent contact ...")
        ', '   otherwise ("H sub 0, Null Hypothesis")'''
    v = value_text.lstrip(); first = (re.findall(r'[A-Za-z]+', v) or [''])[0]
    lower = first[:1].isupper() and first[1:].islower() and first.lower() in LABEL_LOWER
    if colon: return label, ', ', lower                   # Example: Black vs White -> Example, Black vs White
    if v.startswith('('): return label, ' ', False        # Numeric (Is a number)
    if not re.search(r'[A-Za-z]', label) and (lower or v[:1].islower()):
        return label, ' ', lower                          # one phrase over two boxes: 38.78% / of adults
    if v[:1].isupper() and (len(v.split()) > 3 or re.search(r'[.!?]\s*$', v)): return label, '. ', False
    return label, ', ', lower
