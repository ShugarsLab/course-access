'''walk.py -- each slide's shapes in reading order (walk), handed to the function that writes
each kind.'''
import re
from lxml import etree
from docx.oxml.ns import qn
import mathspeech, ooxml
from alt_audit import LEADS_ON, classify, is_mark
from . import context as ctx
from .common import LONE_NUMBER_RE, RELATION_RE, RELATION_START_RE, SKIP_PH, abs_box, beside, clean_math, clean_text, clip, descr, is_decorative, is_mono, local, ph_info, q, stats_inc, unwrap
from .mathtext import math_text, strip_trailing_colon
from .document import emit_figure, flush_number, flush_symbol, replay_skipped
from .text import QUESTION_RE, TILE_RE, bullet_info, emit_textbody, flush_label, para_key, put_tile
from .tables import emit_grid_table, emit_table, table_data
from .equation_groups import emit_equation_figure, emit_equation_group, has_omath, is_equation_group, leaf_text, leaves
from .labels import annotate_table_row, covered_label, figure_label_math, is_narration_group
from .labels import join_label, label_joins, label_text, line_ends, point_gap, reorder_lead_labels
from .labels import table_edge_math

SENTENCE_RE = re.compile(r'[.!?][”"’)]*$')               # a description that is a whole sentence

def emit_sentence(d, where, el):
    '''A line's or arrow's description that is a whole sentence ("The person types through the
    letter g."): a figure of its own, after "Figure.", so it isn't heard as the slide's text. Only a
    lead-in, with no period ("The comparison is"), runs on into the text read next.'''
    flush_number()
    emit_figure(d, where, kind='line or arrow', el=el)
    stats_inc('descriptions of a line or arrow as their own line')

def join_label_to_line(el, d, where):
    '''A short label held for its text, then the line drawn under or beside what it names, described
    in a sentence: one line, "Human-entered text: The person types through the letter g." Not a
    question's label or a letter tile. Returns whether it was written.'''
    lab_el, lab_box, _ = ctx.notes.pending_label
    said = label_text_of(lab_el).rstrip(':').rstrip()
    if QUESTION_RE.fullmatch(said.rstrip('.')) or TILE_RE.fullmatch(said) or lab_box is None:
        return False
    def drawn(x):
        shape = x.find('.//' + q('a', 'prstGeom'))
        return local(x) == 'cxnSp' or shape is not None and re.search(
            r'line|arrow|connector|brace|bracket', shape.get('prst'), re.I)
    lines = [el] if local(el) != 'grpSp' else list(leaves(el))
    if not lines or not all(drawn(x) for x in lines): return False
    if any(leaf_text(x).strip() for x in lines): return False
    ends = line_ends(el)
    if not ends or min(point_gap(e, lab_box) for e in ends) > FAR * slide_width(): return False
    before = set(ctx.notes.doc.element.body); flush_label(); written = new_paras(before)
    if len(written) != 1: return False      # the label is a repeat, so the line is read alone
    ts = [t for t in written[0].iter(qn('w:t')) if t.text]
    text = clean_text(d)
    if text.lower().startswith(said.lower()): ts[0].text = ''
    else: ts[-1].text = ts[-1].text.rstrip().rstrip(':') + ': '
    ts[-1].set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    r = etree.SubElement(written[0], qn('w:r')); etree.SubElement(r, qn('w:t')).text = text
    ctx.notes.this_slide.add(f'FIG|{d}|')
    ctx.notes.changes.append((where, 'label joined to a described line', said,
                              f'{said}: {text}'[:70]))
    stats_inc('labels joined to a described line')
    return True

FAR = 0.2           # of the slide's width: too far for an arrow to lead into a text

def slide_width():
    return ctx.notes.slide.part.package.presentation_part.presentation.slide_width

def far_from_ends(el):
    '''Whether a text box is far from both ends of the arrow whose description waits to lead into
    it, so the arrow is about something else.'''
    b = abs_box(el)
    if not ctx.notes.prefix_points or b is None: return False
    return min(point_gap(e, b) for e in ctx.notes.prefix_points) > FAR * slide_width()

def drop_named_symbol():
    '''A bare symbol just written, when the description waiting starts with its name: "β", then
    "Beta refers to Type II error". The description says it, so the symbol's line goes.'''
    last = [e for e in ctx.notes.doc.element.body if e.tag == qn('w:p')][-1:]
    said = ''.join(x.text or '' for x in last[0].iter(qn('w:t'))).strip() if last else ''
    name = mathspeech.GREEK.get(said)
    if name and re.match(re.escape(name) + r'\b', ctx.notes.prefix, re.I):
        last[0].getparent().remove(last[0]); ctx.notes.stats['paragraphs'] -= 1
        ctx.notes.slide_shapes = [x for x in ctx.notes.slide_shapes if x[1] is not last[0]]
        ctx.notes.slide_items = [x for x in ctx.notes.slide_items if x[1] is not last[0]]

def hold_lead_in(d, points):
    '''A description that leads into the text read next ("x sub i means"), kept for it. points: the
    ends of its arrow, to tell a text it isn't about (far_from_ends), or None.'''
    if ctx.notes.last_skipped is not None:      # it continues from a repeated item: keep that
        replay_skipped()
        stats_inc('repeats kept before narration')
    ctx.notes.prefix = (ctx.notes.prefix + ' ' + clean_text(d)).strip()
    ctx.notes.prefix_points = points

def described_text(d, where, el):
    '''A text box that has a description too. PowerPoint's PDF reads the description and then the
    words, and so does this. Not for an equation, which is written live in place of its description,
    or a description that has the box's own words in it, which is listed instead.'''
    if any(True for _ in el.iter(q('m', 'oMath'))): return
    if classify(d, '') in ('FILENAME', 'GENERIC'): return
    words = lambda s: set(re.findall(r'\w+', s.lower()))
    if words(leaf_text(el)) <= words(d):
        ctx.review.append(f'{where}: a text box has a description, which isn\'t in the companion: '
                          f'"{clip(d, 200)}"; its words are: "{clip(leaf_text(el), 60)}"')
        return
    flush_label()
    if LEADS_ON.search(d):
        hold_lead_in(d, None); ctx.notes.prefix_box = abs_box(el)
    else: emit_figure(d, where, kind='text box', el=el)
    ctx.review.append(f'{where}: a text box has a description and words; both are written, as the '
                      f'PDF reads them: "{clip(d, 80)}", then "{clip(leaf_text(el), 60)}"')

def flush_narration():
    '''Narration waiting to lead into the next line, written as its own line.'''
    pre = ctx.notes.prefix.rstrip(); ctx.notes.prefix = ''; ctx.notes.prefix_box = None
    ctx.notes.doc.add_paragraph(pre if re.search(r'[.!?:…]$', pre) else pre + '.')
    ctx.notes.stats['paragraphs'] += 1; stats_inc('narration before a question label')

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
        if el in ctx.notes.point_back:          # a repeated figure whose description was cleared
            flush_label(); flush_symbol()
            ctx.notes.doc.add_paragraph(f'{ctx.S.FIGURE_PREFIX}The same as on slide '
                                        f'{ctx.notes.point_back[el]}.')
            stats_inc('repeated figures and tables as one line'); continue
        if is_decorative(el): continue
        if any(el is x for x in ctx.notes.axis_shapes) and id(el) not in ctx.notes.axes:
            for ap in el.iter(q('a', 'p')):         # written with its table (table_axes)
                if para_key(ap).strip('|'): ctx.notes.heard(para_key(ap))
            continue
        info = ph_info(el) if tag == 'sp' else None
        if info and info[0] in SKIP_PH: continue
        d = descr(el)
        if ctx.notes.grid is not None and id(el) in ctx.notes.grid[1]:
            if not ctx.notes.grid_done: emit_grid_table(where)
            continue
        if ctx.notes.pending_label is not None and not (tag == 'sp' and any(para_key(ap).strip('|') for ap in el.iter(q('a', 'p')))):
            if d and SENTENCE_RE.search(d) and join_label_to_line(el, d, where): continue
            flush_label()                       # anything but text ends the label's wait
        if tag == 'grpSp':
            walk_group(el, where, title_el, d)
        elif tag == 'pic' and LEADS_ON.search(d):       # a brace: "The square root is the"
            hold_lead_in(d, None); ctx.notes.prefix_box = abs_box(el)
        elif tag == 'pic':
            emit_figure(d, where, el=el)
        elif tag == 'graphicFrame':
            if el.find('.//' + q('a', 'tbl')) is not None:
                if d:
                    ctx.review.append(f'{where}: a table has a description, which isn\'t in the '
                                      f'companion: "{clip(d, 200)}"; if the table only illustrates '
                                      'an idea, write the description in place of its cells; if '
                                      'its cells matter, empty the description in the deck')
                emit_table(el, where)
            else:                           # a chart, SmartArt or object: described or flagged
                emit_figure(d, where, kind=frame_kind(el), el=el)
        elif tag in ('sp', 'cxnSp'):
            has_text = tag == 'sp' and any(para_key(ap).strip('|') for ap in el.iter(q('a', 'p')))
            if has_text:
                if d: described_text(d, where, el)
                walk_text(el, where, info, container)
            elif d and el.find(q('p', 'spPr') + '/' + q('a', 'blipFill')) is not None:
                emit_figure(d, where, el=el)        # a shape filled with a picture is a picture
            elif d and SENTENCE_RE.search(d):
                emit_sentence(d, where, el)
            elif d:                                     # narrated arrow / labeled shape
                if not is_mark(el) and not LEADS_ON.search(d):
                    ctx.review.append(f'{where}: the description of a shape, "{clip(d, 60)}", runs '
                                      'on into the text after it, since it has no period; if it '
                                      'isn\'t a lead-in, end it with a period in the deck')
                hold_lead_in(d, line_ends(el)); ctx.notes.prefix_box = abs_box(el)

def walk_group(el, where, title_el, d):
    '''A group: narration (an arrow or highlight with a description), an equation built from
    pieces, an equation-shaped figure, a described figure, or (none of these) its pieces, each
    walked in turn.'''
    if d and is_narration_group(el) and SENTENCE_RE.search(d):
        emit_sentence(d, where, el)
    elif d and is_narration_group(el):
        hold_lead_in(d, line_ends(el)); ctx.notes.prefix_box = abs_box(el)
        stats_inc('narration groups')
    elif is_equation_group(el): emit_equation_group(el, where, d)
    elif emit_equation_figure(el, where, d): pass
    elif d: emit_figure(d, where, el=el)
    else:
        ls = list(leaves(el))
        tbls = [t for x in ls if local(x) == 'graphicFrame' for t in [x.find('.//' + q('a', 'tbl'))] if t is not None]
        old = all(para_key(ap) in ctx.notes.prev_slide for x in ls if local(x) != 'graphicFrame'
                  for ap in x.iter(q('a', 'p')) if para_key(ap).strip('|'))
        if (old and tbls and ctx.notes.same_title
                and all('TBL|' + repr(table_data(t)) in ctx.notes.prev_slide for t in tbls)):
            # A table repeated from the slide before, with loose labels on its cells: the
            # labels repeat with it, or they would be heard with nothing to label.
            for t in tbls: ctx.notes.this_slide.add('TBL|' + repr(table_data(t)))
            for x in ls:
                for ap in x.iter(q('a', 'p')):
                    if para_key(ap).strip('|'): ctx.notes.heard(para_key(ap))
            ctx.notes.stats['repeats skipped'] += 1; stats_inc('labels repeated with their table')
            return
        if any(local(x) in ('graphicFrame', 'pic') for x in ls):
            for l in ls:
                t = leaf_text(l).strip()
                if (t and len(t.split()) <= 2 and not has_omath(l) and not is_decorative(l)
                        and not any(l is x for x in ctx.notes.axis_shapes)):
                    ctx.review.append(f'{where}: label "{t}" comes from a group with no description (a table or picture with loose labels); describe the group, or mark the label decorative')
        walk(el, where, title_el)

def walk_text(el, where, info, container):
    '''A shape with text: a symbol or label waiting for what it names, a lone step number, a label
    joined to its value, an annotation, or (most often) its paragraphs (emit_textbody).'''
    paras = [ap for ap in el.iter(q('a', 'p')) if para_key(ap).strip('|')]
    math_els = [m for ap in paras for m in ap.iter(q('m', 'oMath'))]
    text_only = ''.join(x.text or '' for ap in paras for x in ap.iter(q('a', 't'))).strip()
    sym = ''.join(math_text(m) for m in math_els).replace(':', '').strip()
    lone = LONE_NUMBER_RE.match(text_only) if not math_els and len(paras) == 1 else None
    read_before, ctx.notes.last_read = ctx.notes.last_read, text_only
    if ctx.notes.number_el is not None and not lone and paras and not numbers(el):
        # The number held is an answer or a value ("Probability of rolling a 7?", "0"), not this
        # line's step number, so it is a line of its own.
        answer = ctx.notes.number_el
        ctx.notes.number_el = ctx.notes.pending_number = None
        emit_textbody(answer, placeholder_body=False)
    if ctx.notes.prefix and (QUESTION_RE.match(text_only) or far_from_ends(el)):
        # A description before a question's label belongs to what came before it ("Selected, Agree."
        # and then "Q2"), so it is a line of its own. So does an arrow's, when neither of its ends
        # is near this text.
        drop_named_symbol()
        flush_narration()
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
    if lone and ctx.notes.pending_symbol is None:
        # A box holding only a number (a step in a designed list): the next paragraph
        # becomes that item of a numbered list, if it is that line's number (numbers()).
        flush_label()                       # a held label before it was an item of its own
        if ctx.notes.pending_number is not None: flush_number()
        ctx.notes.pending_number, ctx.notes.number_el = int(lone.group(1)), el
        ctx.notes.number_typed, ctx.notes.number_after = text_only, read_before; return
    may_label = (ctx.S.JOIN_LABELS and id(el) not in ctx.notes.lead_labels
                 and ctx.notes.pending_symbol is None and not ctx.notes.prefix)
    held = ctx.notes.pending_label
    tile = (held is not None and ctx.notes.label_tile is None
            and TILE_RE.fullmatch(label_text_of(held[0])))
    top = container.tag == q('p', 'spTree')
    # Inside a group, only a letter tile and the word it starts are labels (G, then Generative).
    letters = tile.group(0) if tile else ''
    starts = bool(tile) and text_only[:len(letters)].upper() == letters != text_only.upper()
    question = QUESTION_RE.fullmatch(text_only.rstrip('.:')) is not None
    if may_label and question and len(paras) == 1 and not math_els:
        lab = text_only                 # Q2 is always the label of the question read next
    elif may_label and (top or TILE_RE.fullmatch(text_only) or starts):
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
        asks = QUESTION_RE.fullmatch(label_text_of(lab_el).rstrip('.:'))
        if not (asks and question_joins(lab_box, el, paras, tb_)
                or label_joins(lab_box, el, paras, tb_)):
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

def numbers(el):
    '''Whether the number held is the step number of this text box, and not a value or an answer.
    It is never 0, and the text is to its right or just below. Right after a question or an equals
    sign ("How many?", "42") it is an answer, though one typed as a step ("01", "2.") still counts
    when the slide has the number before or after it in a box too. Elsewhere, one typed as a step
    counts, and any other does when the text is level with it or it has such a neighbor. When the
    file doesn't say where one of the boxes is, the place counts as right.'''
    n, typed = ctx.notes.pending_number, ctx.notes.number_typed
    if not n: return False
    a, b = abs_box(ctx.notes.number_el), abs_box(el)
    if a is not None and b is not None and not beside(a, b): return False
    as_step = typed != str(n)
    answers = re.search(r'[?=\u2026]$', ctx.notes.number_after.strip()) is not None
    if answers and not as_step: return False
    if not answers and (as_step or a is None or b is None or b[1] < a[1] + a[3]): return True
    others = [LONE_NUMBER_RE.match(leaf_text(x).strip())
              for x in ctx.notes.slide.shapes._spTree.iter(q('p', 'sp'))]
    return bool({n - 1, n + 1} & {int(m.group(1)) for m in others if m})

def question_joins(lab_box, el, paras, tb):
    '''Whether a text box is the question a label like "Q2" is for: a sentence just to its right,
    level with it. A label read after its question is left alone, never joined to the next one.'''
    b = abs_box(el); text = ''.join(x.text or '' for x in paras[0].iter(q('a', 't'))).strip()
    if lab_box is None or b is None or len(text.split()) <= 3 or ctx.notes.prefix: return False
    if is_mono(paras[0], tb) or bullet_info(paras[0], el)[0] != 'none': return False
    level = min(lab_box[1] + lab_box[3], b[1] + b[3]) - max(lab_box[1], b[1])
    return (-0.3 * lab_box[2] <= b[0] - (lab_box[0] + lab_box[2]) <= 1828800
            and level >= 0.5 * min(lab_box[3], b[3]))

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
