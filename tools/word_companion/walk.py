'''walk.py -- each slide's shapes in reading order (walk), handed to the function that writes
each kind.'''
import re
from lxml import etree
from docx.oxml.ns import qn
import ooxml
from . import context as ctx
from .common import LONE_NUMBER_RE, RELATION_RE, RELATION_START_RE, SKIP_PH, abs_box, beside, clean_math, clean_text, descr, is_decorative, is_mono, local, ph_info, q, stats_inc, unwrap
from .mathtext import math_text, strip_trailing_colon
from .document import emit_figure, flush_number, flush_symbol, replay_skipped
from .text import TILE_RE, emit_textbody, flush_label, para_key, put_tile
from .tables import emit_grid_table, emit_table, table_data
from .equation_groups import emit_equation_figure, emit_equation_group, has_omath, is_equation_group, leaf_text, leaves
from .labels import annotate_table_row, covered_label, figure_label_math, is_narration_group, join_label, label_joins, label_text, line_ends, reorder_lead_labels, table_edge_math

def new_paras(before):
    '''The Word paragraphs added to the document since `before` (a set of its elements) was taken.'''
    return [e for e in ctx.notes.doc.element.body if e.tag == qn('w:p') and e not in before]

def frame_kind(el):
    '''What a graphic frame that isn't a table holds, for the review list: a chart, a SmartArt
    diagram, an embedded object, or (anything else) a graphic.'''
    gd = el.find('.//' + q('a', 'graphicData'))
    uri = gd.get('uri', '') if gd is not None else ''
    return ('chart' if uri.endswith('/chart') else 'SmartArt diagram' if uri.endswith('/diagram')
            else 'embedded object' if uri.endswith('/ole') else 'graphic')

def walk(container, where, title_el, skip=None):
    '''Write a slide's (or a group's) shapes in reading order, skipping the title, decorative shapes
    and the slide-number, date and footer boxes. Each kind goes to its own function:
        groups       narration, equations, figures or their pieces (walk_group)
        text boxes   emit_textbody
        tables       emit_table
        pictures     emit_figure
    skip: the ids of shapes already written (the title slide's text, by front_matter).'''
    children = list(container)
    if container.tag == q('p', 'spTree'): children = reorder_lead_labels(children)
    for child in children:
        el = unwrap(child)
        if el is None: continue
        tag = local(el)
        if tag in ('nvGrpSpPr', 'grpSpPr', 'extLst'): continue
        if el is title_el: continue
        if skip and ooxml.cnvpr(el) is not None and ooxml.cnvpr(el).get('id') in skip: continue
        if is_decorative(el): continue
        info = ph_info(el) if tag == 'sp' else None
        if info and info[0] in SKIP_PH: continue
        d = descr(el)
        if ctx.notes.grid is not None and id(el) in ctx.notes.grid[1]:
            if not ctx.notes.grid_done: emit_grid_table(where)
            continue
        if ctx.notes.pending_label is not None and not (tag == 'sp' and any(para_key(ap).strip('|') for ap in el.iter(q('a', 'p')))):
            flush_label()                       # anything but text ends the label's wait
        if tag == 'grpSp':
            walk_group(el, where, title_el, d)
        elif tag == 'pic':
            emit_figure(d, where)
        elif tag == 'graphicFrame':
            if el.find('.//' + q('a', 'tbl')) is not None: emit_table(el, where)
            else: emit_figure(d, where, kind=frame_kind(el))   # a chart, SmartArt or object: described or flagged
        elif tag in ('sp', 'cxnSp'):
            has_text = tag == 'sp' and any(para_key(ap).strip('|') for ap in el.iter(q('a', 'p')))
            if has_text:
                walk_text(el, where, info, container)
            elif d and el.find(q('p', 'spPr') + '/' + q('a', 'blipFill')) is not None:
                emit_figure(d, where)                   # a shape filled with a picture is a picture
            elif d:
                if ctx.notes.last_skipped is not None:      # the narration continues from a repeated item: keep it
                    replay_skipped()
                    stats_inc('repeats kept before narration')
                ctx.notes.prefix = (ctx.notes.prefix + ' ' + clean_text(d)).strip()   # narrated arrow / labeled shape
                ctx.notes.prefix_box = abs_box(el); ctx.notes.prefix_points = line_ends(el)

def walk_group(el, where, title_el, d):
    '''A group: narration (an arrow or highlight with a description), an equation built from
    pieces, an equation-shaped figure, a described figure, or (none of these) its pieces, each
    walked in turn.'''
    if d and is_narration_group(el):
        if ctx.notes.last_skipped is not None:
            replay_skipped()
            stats_inc('repeats kept before narration')
        ctx.notes.prefix = (ctx.notes.prefix + ' ' + clean_text(d)).strip(); ctx.notes.prefix_box = abs_box(el)
        ctx.notes.prefix_points = line_ends(el)
        stats_inc('narration groups')
    elif is_equation_group(el): emit_equation_group(el, where, d)
    elif emit_equation_figure(el, where, d): pass
    elif d: emit_figure(d, where)
    else:
        ls = list(leaves(el))
        tbls = [t for x in ls if local(x) == 'graphicFrame' for t in [x.find('.//' + q('a', 'tbl'))] if t is not None]
        if tbls and ctx.notes.same_title and all('TBL|' + repr(table_data(t)) in ctx.notes.prev_slide for t in tbls):
            # A table repeated from the slide before, with loose labels on its cells: the
            # labels repeat with it, or they would be heard with nothing to label.
            for t in tbls: ctx.notes.this_slide.add('TBL|' + repr(table_data(t)))
            for x in ls:
                for ap in x.iter(q('a', 'p')):
                    if para_key(ap).strip('|'): ctx.notes.this_slide.add(para_key(ap))
            ctx.notes.stats['repeats skipped'] += 1; stats_inc('labels repeated with their table')
            return
        if any(local(x) in ('graphicFrame', 'pic') for x in ls):
            for l in ls:
                t = leaf_text(l).strip()
                if t and len(t.split()) <= 2 and not has_omath(l) and not is_decorative(l):
                    ctx.review.append(f'{where}: label "{t}" comes from a group with no description (a table or picture with loose labels); describe the group, or mark the label decorative')
        walk(el, where, title_el)

def walk_text(el, where, info, container):
    '''A shape with text: a symbol or label waiting for what it names, a lone step number, a label
    joined to its value, an annotation, or (most often) its paragraphs (emit_textbody).'''
    paras = [ap for ap in el.iter(q('a', 'p')) if para_key(ap).strip('|')]
    math_els = [m for ap in paras for m in ap.iter(q('m', 'oMath'))]
    text_only = ''.join(x.text or '' for ap in paras for x in ap.iter(q('a', 't'))).strip()
    sym = ''.join(math_text(m) for m in math_els).replace(':', '').strip()
    # A symbol's meaning is never left to a figure's description: the symbol would stand alone.
    if math_els and not text_only and table_edge_math(el, math_els): return
    if ctx.notes.pending_symbol is None and covered_label(el, paras, math_els, text_only):
        stats_inc('labels left to the figure description'); return
    fig_math = None
    if ctx.notes.pending_symbol is None:
        fig_math = figure_label_math(el, paras, math_els, text_only)
    if fig_math:
        words, said = fig_math
        flush_label()
        if said:
            ctx.review.append(f'{where}: the label "{words}" on a figure is left out; its '
                              'description already says it')
            stats_inc('labels left to the figure description'); return
        p = ctx.notes.para(None, para_key(paras[0]))
        if p is not None: p.add_run(words)
        ctx.review.append(f'{where}: the label "{words}" on a figure is written as words; '
                          'consider putting it in the figure\'s description, or grouping it with the '
                          'figure')
        stats_inc('figure labels as words'); return
    m = LONE_NUMBER_RE.match(text_only) if not math_els and len(paras) == 1 else None
    if m and ctx.notes.pending_symbol is None:
        # A box holding only a number (a step in a designed list): the next paragraph
        # becomes that item of a numbered list.
        flush_label()                       # a held label before it was an item of its own
        if ctx.notes.pending_number is not None: flush_number()
        ctx.notes.pending_number = int(m.group(1)); return
    may_label = (ctx.S.JOIN_LABELS and id(el) not in ctx.notes.lead_labels
                 and ctx.notes.pending_symbol is None and not ctx.notes.prefix)
    held = ctx.notes.pending_label
    tile = (held is not None and ctx.notes.label_tile is None
            and TILE_RE.fullmatch(label_text_of(held[0])))
    top = container.tag == q('p', 'spTree')
    # Inside a group, only a letter tile and the word it starts are labels (G, then Generative).
    letters = tile.group(0) if tile else ''
    starts = bool(tile) and text_only[:len(letters)].upper() == letters != text_only.upper()
    if may_label and (top or TILE_RE.fullmatch(text_only) or starts):
        lab = label_text(el, paras, math_els, text_only, info, quiet=not top)
    else:
        lab = None
    # A letter tile beside the word it starts (G beside Generative): the two make one label.
    tile_word = (lab is not None and starts
                 and label_joins(held[1], el, paras, el.find(q('p', 'txBody'))))
    if lab is not None and tile_word:
        ctx.notes.label_tile = letters; ctx.notes.pending_label = (el, abs_box(el), info)
        ctx.notes.changes.append((where, 'letter tile joined', letters, f'{letters}, {lab}'))
        stats_inc('letter tiles joined to their words'); return
    if lab is not None:
        flush_label(); ctx.notes.pending_label = (el, abs_box(el), info); return
    if ctx.notes.pending_label is not None:
        lab_el, lab_box, lab_info = ctx.notes.pending_label
        tb_ = el.find(q('p', 'txBody'))
        if not label_joins(lab_box, el, paras, tb_):
            flush_label()
        else:
            join_held_label(lab_el, lab_info, el, info, where)
            return
    if id(el) in ctx.notes.lead_labels:
        ctx.notes.prefix = (ctx.notes.prefix + ' ' + clean_text(text_only.rstrip().rstrip(':')) + ',').strip()
        ctx.notes.prefix_box = None
        stats_inc('labels read before the text below them')
        ctx.review.append(f'{where}: label "{text_only}" read after the text below it; written as its lead-in (fix the reading order in the deck for the PDF)')
        return
    if (not math_els and len(paras) == 1 and RELATION_START_RE.match(text_only)
            and not re.search(r'[A-Za-z]{2,}', text_only)):
        if annotate_table_row(el, text_only): return
        ctx.review.append(f'{where}: "{text_only}" stands alone (an annotation with no words); say what it refers to in the deck')
    if math_els and not text_only and 0 < len(sym) <= 4 and not RELATION_RE.search(sym):
        flush_symbol()
        ms = [clean_math(m) for m in math_els]
        strip_trailing_colon(ms[-1])
        ctx.notes.pending_symbol = ms; ctx.notes.pending_box = abs_box(el)
        return
    if ctx.notes.pending_symbol is not None:
        tb = el.find(q('p', 'txBody'))
        words = re.search(r'[A-Za-z]{2,}', text_only)
        code = bool(paras) and is_mono(paras[0], tb)
        if not words or code or not beside(ctx.notes.pending_box, abs_box(el)):
            flush_symbol()
    emit_textbody(el, placeholder_body=bool(info and info[0] in ('body', 'obj')))

def label_text_of(el):
    '''A held label's text, as typed.'''
    return ''.join(x.text or '' for x in el.iter(q('a', 't'))).strip()

def join_held_label(lab_el, lab_info, el, info, where):
    '''The held label and the text it names written together: the value's first paragraph moves
    into the label's, "H1. More frequent ...".'''
    ctx.notes.pending_label = None
    n0 = set(ctx.notes.doc.element.body)
    emit_textbody(lab_el, placeholder_body=bool(lab_info and lab_info[0] in ('body', 'obj')))
    lp = new_paras(n0)
    put_tile(lp[0] if lp else None)
    n1 = set(ctx.notes.doc.element.body)
    emit_textbody(el, placeholder_body=bool(info and info[0] in ('body', 'obj')))
    vp = new_paras(n1)
    if len(lp) == 1 and vp:
        # The value's first paragraph moves into the label's: "H1. More frequent ..."
        label_t = ''.join(x.text or '' for x in lp[0].iter(qn('w:t'))).strip()
        value_t = ''.join(x.text or '' for x in vp[0].iter(qn('w:t')))
        raw = ''.join(x.text or '' for x in lab_el.iter(q('a', 't'))).strip()
        text, sep, lower = join_label(label_t, value_t, colon=raw.endswith(':'))
        ts = [x for x in lp[0].iter(qn('w:t')) if x.text]
        if ts: ts[-1].text = ts[-1].text.rstrip().rstrip(':').rstrip()
        r = etree.SubElement(lp[0], qn('w:r')); t_ = etree.SubElement(r, qn('w:t'))
        t_.text = sep; t_.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        moved = [c for c in vp[0] if c.tag != qn('w:pPr')]
        for c in moved: lp[0].append(c)
        if lower:
            for x in lp[0].iter(qn('w:t')):
                if x is t_ or x in ts: continue
                if (x.text or '').strip():
                    x.text = re.sub(r'^(\s*)([A-Z])', lambda m: m.group(1) + m.group(2).lower(), x.text, 1); break
        vp[0].getparent().remove(vp[0]); ctx.notes.stats['paragraphs'] -= 1
        joined = ''.join(x.text or '' for x in lp[0].iter(qn('w:t')))
        ctx.notes.changes.append((where, 'label joined', label_t, joined[:70]))
        stats_inc('labels joined to their text')
