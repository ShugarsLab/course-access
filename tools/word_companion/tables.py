'''tables.py -- tables:
    PowerPoint tables as Word tables, with color-coded cells flagged (emit_table, color_flags)
    schedules laid out in text boxes, written as tables (grid_table)
    words added to a cell (add_cell_words)
    a note that explains a table's marks, moved before the table (table_notes)'''
import re
from lxml import etree
from docx.oxml.ns import qn
from . import context as ctx
from .common import EMU_PT, LONE_NUMBER_RE, SKIP_PH, abs_box, clean_math, clean_text, descr, is_decorative, is_mono, local, ph_info, q, shape_of, stats_inc, unwrap
from .mathtext import SUP_CHARS_RE, is_short_math, join_exponents, math_words, not_a_power
from .mathtext import superscript_words, typed_powers
from .document import flush_number, flush_symbol, same_as_before
from .text import flush_label

def text_boxes(container, title_el):
    '''The boxes of a slide's text shapes, looking inside groups that aren't figures.'''
    for child in container:
        el = unwrap(child)
        if el is None or el is title_el or is_decorative(el): continue
        tag = local(el)
        if tag == 'grpSp':
            if not descr(el): yield from text_boxes(el, title_el)
        elif tag == 'sp' and ''.join(x.text or '' for x in el.iter(q('a', 't'))).strip():
            info = ph_info(el)
            if info and info[0] in SKIP_PH: continue
            tb = el.find(q('p', 'txBody'))
            aps = [ap for ap in el.iter(q('a', 'p')) if ''.join(x.text or '' for x in ap.iter(q('a', 't'))).strip()]
            if aps and all(is_mono(ap, tb) for ap in aps): continue      # code beside its output isn't a table
            if LONE_NUMBER_RE.match(''.join(x.text or '' for x in el.iter(q('a', 't'))).strip()): continue   # a list number
            b = abs_box(el)
            if b is not None: yield b

def looks_like_grid(slide, title_el):
    '''Text laid out in rows and columns, which may read better as a table: three or more rows of
    two or more boxes side by side, with a column whose left edge lines up in at least three rows.'''
    tol = 30 * EMU_PT
    rows = []                                   # [top, [left, ...]]
    for x, y, w, h in sorted(text_boxes(slide.shapes._spTree, title_el), key=lambda b: b[1]):
        r = next((r for r in rows if abs(r[0] - y) <= tol), None)
        if r is None: rows.append([y, [x]])
        else: r[1].append(x)
    wide = [sorted(r[1]) for r in rows if len(r[1]) >= 2]
    if len(wide) < 3: return False
    lefts = [x for r in wide for x in r]
    return any(sum(any(abs(x - c) <= tol for x in r) for r in wide) >= 3 for c in lefts)

def text_shapes(container, title_el):
    '''(shape, box) for a slide's text shapes, looking inside groups that aren't figures.'''
    for child in container:
        el = unwrap(child)
        if el is None or el is title_el or is_decorative(el): continue
        tag = local(el)
        if tag == 'grpSp':
            if not descr(el): yield from text_shapes(el, title_el)
        elif tag == 'sp' and ''.join(x.text or '' for x in el.iter(q('a', 't'))).strip():
            info = ph_info(el)
            if info and info[0] in SKIP_PH: continue
            b = abs_box(el)
            if b is not None: yield el, b

def box_grid(shapes):
    '''Rows of text boxes that line up as a table with no gaps (what a phrase is, how often it
    occurs, its percentage): three or more rows, each with one box in each of two or more columns.
    The top row may miss a cell. Returns the boxes row by row (None for a missing cell), or None.'''
    E = EMU_PT; ltol, ttol = 30 * E, 12 * E
    cols = []                                   # [left edge, [(top, shape), ...]]
    for el, b in sorted(shapes, key=lambda t: t[1][1]):
        c = next((c for c in cols if abs(c[0] - b[0]) <= ltol), None)
        if c is None: cols.append([b[0], [(b[1], el)]])
        else: c[1].append((b[1], el))
    cols = sorted((c for c in cols if len(c[1]) >= 3), key=lambda c: c[0])
    best = None
    for c in cols:
        def match(o):
            '''The rows of column o beside column c's, or None if they don't line up one to one.'''
            row = {}
            for top, el in o[1]:
                k = [i for i, (t, _) in enumerate(c[1]) if abs(t - top) <= ttol]
                if len(k) != 1 or k[0] in row: return None
                row[k[0]] = el
            return row if set(range(1, len(c[1]))) <= set(row) else None
        rows = [m for m in map(match, cols) if m is not None]
        if len(rows) >= 2 and (best is None or len(rows) > len(best[0])):
            best = [[m.get(i) for m in rows] for i in range(len(c[1]))]
    return best

def grid_table(slide, title_el):
    '''Text boxes laid out as a table, as table rows. Returns (rows of cells, each a list of
    paragraphs, and the shapes used), or None. Two layouts count.

    Boxes that line up in three or more columns and three or more rows with no gaps (box_grid), the
    first column in words and no two rows the same (a rating scale repeats its rows).

    A schedule (week by week: what happens, what's due), which needs:
        a column of three or more different short row labels with the same left edge and width, starting
          with the same word, or a number or month (Week 12, Week 13)
        text beside each label, and none to its left
        at least one row with two or more boxes beside its label (with fewer, it's a label and
          its text, joined by JOIN_LABELS)
        no equation, code, superscript or subscript in any of the boxes (the first layout too)
    Each other text box goes into the row whose band holds its middle, in the column whose left
    edge it shares with another row's box, or else the nearest column to its left.'''
    E, tol = EMU_PT, 15 * EMU_PT
    shapes = list(text_shapes(slide.shapes._spTree, title_el))
    def words(el): return ' '.join(''.join(x.text or '' for x in el.iter(q('a', 't'))).split())
    def plain(used):
        '''No equation, code, superscript or subscript in any of the boxes (a cell is plain text).'''
        return not (any(el.find('.//' + q('m', 'oMath')) is not None or shape_of(el) for el in used)
                    or any(is_mono(ap, el.find(q('p', 'txBody'))) for el in used for ap in el.iter(q('a', 'p'))))
    def paras(el):
        out = []
        for ap in el.iter(q('a', 'p')):
            t = ''.join(x.text or '' for x in ap.iter(q('a', 't'))).replace('\x0b', ' ').replace('\u2028', ' ')
            if t.strip(): out.append(clean_text(' '.join(t.split())))
        return out
    boxes = box_grid(shapes)
    if boxes and len(boxes[0]) >= 3:
        text = [[words(el) if el is not None else '' for el in r] for r in boxes]
        used = [el for r in boxes for el in r if el is not None]
        if (all(re.search(r'[^\W\d_]{2,}', r[0]) for r in text) and len({tuple(r) for r in text}) == len(text)
                and plain(used)):
            return [[paras(el) if el is not None else [] for el in r] for r in boxes], used
    cands = {}
    for el, b in shapes:
        if len(words(el).split()) <= 4:
            key = next((k for k in cands if abs(k[0] - b[0]) <= tol and abs(k[1] - b[2]) <= tol), (b[0], b[2]))
            cands.setdefault(key, []).append((el, b))
    for key, heads in sorted(cands.items(), key=lambda kv: kv[0][0]):
        heads.sort(key=lambda t: t[1][1])
        if len(heads) < 3 or len({h[1][1] // (10 * E) for h in heads}) < len(heads): continue
        # Row labels of a schedule: Week 12, Week 13, ...; Day 1, Day 2; dates. Not a diagram's labels.
        if len({words(h[0]) for h in heads}) < len(heads): continue     # one label repeated: a rating scale
        firsts = [words(h[0]).split()[0].lower() for h in heads]
        if len(set(firsts)) > 1 and not all(re.match(r'\W*\d|(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)', f) for f in firsts): continue
        tops = [h[1][1] for h in heads]
        step = (tops[-1] - tops[0]) / (len(tops) - 1)
        bands = [(tops[i] - 0.25 * step, (tops[i + 1] if i + 1 < len(tops) else tops[i] + step) - 0.25 * step) for i in range(len(tops))]
        head_ids = {id(h[0]) for h in heads}
        right = key[0] + key[1] - 2 * tol
        rows = [[] for _ in heads]
        for el, b in shapes:
            if id(el) in head_ids: continue
            mid = b[1] + b[3] / 2
            k = next((i for i, (lo, hi) in enumerate(bands) if lo <= mid < hi), None)
            if k is None: continue
            if b[0] < right: rows[k] = None if b[0] + b[2] <= key[0] + tol else rows[k]   # text left of a row label: not a schedule
            elif rows[k] is not None: rows[k].append((el, b))
        if not all(rows) or max(len(r) for r in rows) < 2: continue
        lefts = []
        for r in rows:
            for el, b in r:
                c = next((c for c in lefts if abs(c[0] - b[0]) <= 120 * E), None)
                if c is None: lefts.append([b[0], 1])
                else: c[1] += 1
        cols = sorted(c[0] for c in lefts if c[1] >= 2) or [min(c[0] for c in lefts)]
        def col_of(x):
            near = [i for i, c in enumerate(cols) if abs(c - x) <= 120 * E]
            if near: return near[0]
            left = [i for i, c in enumerate(cols) if c <= x]
            return left[-1] if left else 0
        used = [h[0] for h in heads] + [el for r in rows for el, _ in r]
        if not plain(used): return None
        table = []
        for (hel, _), r in zip(heads, rows):
            cells = [paras(hel)] + [[] for _ in cols]
            for el, b in sorted(r, key=lambda t: (t[1][1], t[1][0])):
                cells[1 + col_of(b[0])].extend(paras(el))
            table.append(cells)
        return table, used
    return None

def asides_joined(rows):
    '''A column with no heading whose every value is in parentheses ("(40%)" after "40 times") is an
    aside to the column before it: each value goes in that column's cell.'''
    j = 1
    while rows and all(len(r) == len(rows[0]) for r in rows) and j < len(rows[0]):
        values = [' '.join(r[j]) for r in rows[1:]]
        asides = values and all(re.fullmatch(r'\([^()]+\)', v) for v in values)
        if asides and not rows[0][j] and all(r[j - 1] for r in rows):
            rows = [r[:j - 1] + [r[j - 1][:-1] + [' '.join([r[j - 1][-1]] + r[j])]] + r[j + 1:]
                    for r in rows]
        else:
            j += 1
    return rows

def emit_grid_table(where):
    '''Write the slide's text boxes laid out as a table (grid_table) as a Word table, where the first
    of them is read. The top row is marked as headers when it has no numbers and a column under it
    has one in every row.'''
    flush_label(); flush_symbol(); flush_number()
    rows = asides_joined(ctx.notes.grid[0]); ctx.notes.grid_done = True
    def number(ps): return any(re.search(r'\d', p) for p in ps)
    header = (not any(map(number, rows[0]))
              and any(all(j < len(r) and number(r[j]) for r in rows[1:]) for j in range(len(rows[0]))))
    t = ctx.notes.doc.add_table(rows=len(rows), cols=max(len(r) for r in rows)); t.style = 'Table Grid'
    for i, r in enumerate(rows):
        for j, ps in enumerate(r):
            cell = t.cell(i, j)
            for k, text in enumerate(ps):
                par = cell.paragraphs[0] if k == 0 else cell.add_paragraph()
                par.add_run(text)
                if i == 0 and header:
                    for r_ in par.runs: r_.bold = True
            if ps: ctx.notes.this_slide.add('GRID|' + '|'.join(ps))
    if header: mark_header_row(t)
    ctx.notes.doc.add_paragraph()
    ctx.notes.stats['tables'] += 1; stats_inc('text grids made tables')
    ctx.review.append(f'{where}: text laid out in rows and columns made a table, '
                      + ('its top row marked as headers; check it, and name any column without one' if header else
                         'without a header row (the slide doesn\'t name its columns); add one if the columns need names'))

def mark_header_row(t):
    '''Mark a Word table's first row as a header row that repeats.'''
    h = etree.SubElement(t.rows[0]._tr.get_or_add_trPr(), qn('w:tblHeader')); h.set(qn('w:val'), 'true')

def keep_rows_whole(doc):
    '''Every table row stays on one page. A row split over two pages reads as two rows.'''
    for tr in doc.element.body.iter(qn('w:tr')):
        props = tr.get_or_add_trPr()
        if props.find(qn('w:cantSplit')) is None: etree.SubElement(props, qn('w:cantSplit'))

# ------------------------------------------------------------------ marks and their notes
NOTE_MARKS = '*∗†‡§'                    # what a table's note is keyed to (* p < .05)
NOTE_LABEL_RE = re.compile(r'^\s*notes?\s*[.:]\s*', re.I)      # "Note. * p < .05"
# A line starting with a mark, after any "Note.", and not emphasis (*must*)
NOTE_RE = re.compile(r'\s*(?:[Nn][Oo][Tt][Ee][Ss]?\s*[.:]\s*)?([*∗†‡§])(?!\w+[*∗])')

def _said(el): return ''.join(x.text or '' for x in el.iter(qn('w:t')))

def _note_mark(el):
    '''The mark a table note explains, its "Table notes." label left out; None if it isn't one.'''
    m = NOTE_RE.match(_said(el).replace('Table notes. ', '', 1))
    return m[1] if m else None

def _relabel(el, label):
    '''Start a note with label in place of its own ("Note."), which may be typed in several runs.'''
    said = _said(el)
    m = NOTE_LABEL_RE.match(said)
    start = m.end() if m else len(said) - len(said.lstrip())
    texts = [x for x in el.iter(qn('w:t')) if x.text]
    for x in texts:
        cut = min(start, len(x.text)); start -= cut
        x.text = x.text[cut:]
    texts[0].text = label + texts[0].text

def table_notes(where):
    '''After a slide is written: a note that explains a table's marks is moved from after the table to
    just before it, labeled "Table notes", so a listener knows what * means before hearing it. Only
    a line that starts with a mark found in a cell counts, up to the slide's next table. Flagged:
        a mark that no note explains, each on its own (* explained and † not); not stars, which
          students can be expected to know where the slide has no key
        a note that another table on the slide may share, which is left where it is'''
    body = ctx.notes.doc.element.body
    def is_note(e):
        return e is not None and e.tag == qn('w:p') and bool(NOTE_RE.match(_said(e)))
    tables = []                             # [(table, the notes after it, its unexplained marks)]
    for _, tbl in ctx.notes.this_slide_tables:
        if tbl.getparent() is not body: continue
        cells = ''.join(_said(tc) for tc in tbl.iter(qn('w:tc')))
        marks = [m for m in NOTE_MARKS if re.search(r'[\w.)%]\s?' + re.escape(m), cells)]
        if not marks: continue
        notes = []
        for e in tbl.itersiblings():
            if e.tag == qn('w:tbl'): break
            if is_note(e) and NOTE_RE.match(_said(e))[1] in marks: notes.append(e)
        before = _lead(tbl).getprevious()
        while before is not None and before.tag == qn('w:p') and not _said(before).strip():
            before = before.getprevious()
        # a note under a table that this one fills in comes along with it (carry_notes)
        earlier = ctx.notes.table_notes.get(tbl, []) + [
            e for old, new in ctx.notes.filled_by.items() if new is tbl
            for e in ctx.notes.table_notes.get(old, [])]
        said = ''.join(map(_said, notes + earlier)) + (_said(before) if is_note(before) else '')
        tables.append((tbl, notes, [m for m in marks if m not in said]))
    for tbl, notes, missing in tables:
        others = {m for t, _, left in tables if t is not tbl for m in left}
        shared = [e for e in notes if NOTE_RE.match(_said(e))[1] in others]
        for e in shared:
            ctx.review.append(f'{where}: the note "{_said(e).strip()[:60]}" may explain more than '
                              'one table, so it is left where it is; put it before the first '
                              'table it explains')
        notes = [e for e in notes if e not in shared]
        for k, e in enumerate(notes):
            if k == 0:
                _relabel(e, 'Table notes. ')
            _lead(tbl).addprevious(e)
        if notes:
            ctx.notes.table_notes[tbl] = ctx.notes.table_notes.get(tbl, []) + notes
            said = _said(notes[0])
            ctx.notes.changes.append((where, 'table notes moved before the table',
                                      said[13:73], said[:73]))
            stats_inc('table notes moved before their table')
        missing = [m for m in missing if m not in '*∗']     # stars with no key are a convention
        if missing:
            ctx.review.append(f'{where}: a table cell has a mark ({" ".join(missing)}) that no '
                              'line on the slide starts with; say what it means before the table')

def carry_notes(els):
    '''Move the notes of tables a build has filled in (els, the slide before's copies) to just
    before the table that completes each, so a mark is explained where the full table is heard.'''
    for old_el in els:
        notes, new_el = ctx.notes.table_notes.pop(old_el, []), ctx.notes.filled_by.get(old_el)
        if new_el is None or new_el.getparent() is None: continue
        own = ctx.notes.table_notes.get(new_el, [])
        moved = [e for e in notes if e.getparent() is not None
                 and _note_mark(e) not in {_note_mark(o) for o in own}]
        lead = _lead(new_el)
        for e in moved:
            lead.addprevious(e); ctx.notes.slide_of[e] = ctx.notes.where
        if moved:
            ctx.notes.table_notes[new_el] = moved + own
            stats_inc('table notes kept with the full table')

# ------------------------------------------------------------------ tables
def _take_out(el):
    '''Remove an element from the document, if it is there.'''
    if el is not None and el.getparent() is not None: el.getparent().remove(el)

def _lead(tbl):
    '''The first of the lines just before a table that belong to it: its columns and rows named, and
    what it adds. The table itself if it has none.'''
    own = {ctx.notes.step_lines.get(tbl), ctx.notes.axis_lines.get(tbl)} - {None}
    first = tbl
    while first.getprevious() is not None and first.getprevious() in own:
        first = first.getprevious()
    return first

def _listed(names):
    '''Names in a sentence: "a", "a and b", "a, b and c".'''
    return names[0] if len(names) == 1 else ', '.join(names[:-1]) + ' and ' + names[-1]

MANY_CELLS = 6                          # more new values than this are counted, not read out

def table_step(tbl, old=None):
    '''What a table shows that the step before it (old) didn't, in words, for a table revealed a
    piece at a time: "Fail to reject Null, Null is true: Correct inference". With no old, what the
    first step shows: its columns, its rows, and any values.'''
    data, shown, headed = ctx.notes.shown[tbl]
    before = ctx.notes.shown[old][0] if old is not None else []
    def new(i, j):
        return bool(shown.get((i, j))) and not (i < len(before) and before[i][j])
    cols = [shown[0, j] for j in range(len(data[0])) if headed and new(0, j) and (j or data[0][0])]
    rows, values = [], []
    corner = shown.get((0, 0), '') if headed else ''
    for i in range(1 if headed else 0, len(data)):
        label = shown.get((i, 0), '')
        if label and corner and re.match(r'[\d.,−-]+$', label): label = f'{corner} {label}'
        cells = [j for j in range(1, len(data[i])) if new(i, j)]
        if new(i, 0) and not cells: rows.append(shown[i, 0])
        for j in cells:
            col = shown.get((0, j), '') if headed else ''
            where = ', '.join(x for x in (label, col) if x)
            values.append((j, f'{where}: {shown[i, j]}' if where else shown[i, j]))
    parts = []
    def named(what, names, said):
        lead = f'{what.capitalize()}s: ' if old is None else f'the {what}{"s" * (len(names) > 1)} '
        parts.append(lead + said)
    if cols: named('column', cols, _listed(cols))
    if rows:
        many = len(rows) > 12
        named('row', rows, f'{len(rows)} in all, {rows[0]} to {rows[-1]}' if many
              else _listed(rows))
    if values and len(values) <= MANY_CELLS:
        parts.append(('So far: ' if old is None else '') + '; '.join(v for _, v in values))
    elif values:
        only = {j for j, _ in values}
        col = shown.get((0, min(only)), '') if headed and len(only) == 1 else ''
        parts.append((f'So far, {len(values)} values' if old is None else f'{len(values)} values')
                     + (f' under {col}' if col else ''))
    if old is None: return ' '.join(p.rstrip('.') + '.' for p in parts)
    return '; '.join(parts).rstrip('.')

def table_axes(slide):
    '''Two-way tables whose headings for the columns and the rows are text boxes: one just above the
    table, and one just to its left ("Any fireplace" over the columns, "Central air" beside the
    rows). Both have to be there, and the table's corner cell blank, since one alone may be a
    caption ("Our training set"). Sets Notes.axes and axis_shapes.
    A bare label just right of a table or below it (a symbol, a word) is tied to a cell only by its
    place. Grouped with the table, it is said with the cell it is next to (Notes.edge_labels);
    loose on the slide it is flagged, since it may be about the whole table or something else.'''
    n = ctx.notes; n.axes = {}; n.axis_shapes = []; n.edge_labels = {}
    width = slide.part.package.presentation_part.presentation.slide_width
    for tree in [slide.shapes._spTree] + list(slide.shapes._spTree.iter(q('p', 'grpSp'))):
        kids = [e for e in map(unwrap, tree) if e is not None and not is_decorative(e)]
        labels = []
        for e in kids:
            if local(e) != 'sp' or (ph_info(e) or ('', ''))[0] in ('title', 'ctrTitle'): continue
            paras = [cell_text(ap) for ap in e.iter(q('a', 'p')) if cell_text(ap)]
            b = abs_box(e)
            if (len(paras) == 1 and b is not None and len(paras[0].split()) <= 5
                    and not re.search(r'[.:;!?=<>]$', paras[0])):
                labels.append((e, b, paras[0]))
        for gf in kids:
            tbl = gf.find('.//' + q('a', 'tbl')) if local(gf) == 'graphicFrame' else None
            tb = abs_box(gf) if tbl is not None else None
            if tb is None: continue
            left, top = tb[0], tb[1]
            widths = tbl.findall(q('a', 'tblGrid') + '/' + q('a', 'gridCol'))
            right = left + sum(int(c.get('w', '0')) for c in widths)
            end = top + sum(int(r.get('h', '0')) for r in tbl.findall(q('a', 'tr')))
            near = 0.03 * width
            across = lambda b: left <= b[0] + b[2] / 2 <= right       # its middle, over the columns
            down = lambda b: top <= b[1] + b[3] / 2 <= end            # its middle, beside the rows
            over = [x for x in labels if across(x[1]) and abs(top - x[1][1] - x[1][3]) <= near]
            side = [x for x in labels if down(x[1]) and abs(left - x[1][0] - x[1][2]) <= near]
            corner = tbl.find(q('a', 'tr') + '/' + q('a', 'tc'))
            if len(over) == len(side) == 1 and corner is not None and not cell_text(corner):
                a, b = over[0], side[0]
                n.axes[id(gf)] = (a[2], b[2]); n.axis_shapes += [gf, a[0], b[0]]
                labels = [x for x in labels if x[0] is not a[0] and x[0] is not b[0]]
            if tree is not slide.shapes._spTree:
                found = []
                for e, b, text in labels:
                    if (len(text) > 12 or len(text.split()) > 2
                            or e.find('.//' + q('m', 'oMath')) is not None): continue
                    cx, cy, cell = b[0] + b[2] / 2, b[1] + b[3] / 2, None
                    if abs(b[0] - right) <= near and down(b):
                        cell = _band(cy - top, [r.get('h', '0') for r in tbl.findall(q('a', 'tr'))])
                        said, place = next_to(tbl, cell, -1), (0, cell)
                    elif abs(b[1] - end) <= near and across(b):
                        cell = _band(cx - left, [c.get('w', '0') for c in widths])
                        if cell is not None and b[2] > int(widths[cell].get('w', '0')): cell = None
                        said, place = next_to(tbl, -1, cell), (1, cell)
                    if cell is not None and said:       # else walk_group writes and flags it
                        found.append((place, f'{said} labeled {clean_text(text)}'))
                        n.axis_shapes.append(e)
                if found: n.edge_labels[gf] = [said for _, said in sorted(found)]
                continue
            for _, b, text in labels:
                right_of = abs(b[0] - right) <= near and down(b)
                below = abs(b[1] - end) <= near and across(b)
                if (right_of or below) and len(text) <= 12 and len(text.split()) <= 2:
                    ctx.review.append(f'{n.where}: the label "{text}" is beside a table, and only '
                                      'its place says what it labels; say which row, column or '
                                      'cell it belongs to')

def _band(at, sizes):
    '''Which row or column a distance from the table's edge falls in, given their sizes; or None.'''
    for k, size in enumerate(sizes):
        at -= int(size)
        if at < 0: return k
    return None

def next_to(tbl, i, j):
    '''What a label on a table's edge is next to, in words: the cell beside it (row i, last column)
    or above it (last row, column j), "Type II error", with the row or column named too if another
    cell says the same; or just the row or column, for a number or a blank. None if nothing names
    it.'''
    if i is None or j is None: return None
    text = [[clean_text(cell_text(tc)) for tc in r] for r in merged_cells(tbl)[1]]
    beside = j == -1
    if beside and i == 0: return None
    name = text[i][0] if beside else text[0][j]
    line = f'the row for {name}' if beside else f'the column for {name}'
    cell = text[i][j]
    if wordy(cell) and sum(cell == t for r in text for t in r) == 1: return cell
    if not name: return None
    return f'{cell} in {line}' if wordy(cell) else line

def say_edge_labels(gf, key, tbl=None, pointer=None):
    '''The labels grouped with a table and the cells they are next to (table_axes): after the table
    just written (tbl), or in the line pointing back to it (pointer), or, where a build shows the
    same table again, on a line of their own if any is new.'''
    n = ctx.notes; labels = n.edge_labels.get(gf)
    if not labels: n.labels_on.pop(key, None); return
    slide, before = n.labels_on.get(key, (None, []))
    said = _listed(labels)
    if pointer is not None and labels == before:        # said on a slide before: say which
        if slide != n.first_on.get(key):
            add_to_pointer(pointer, f'the labels from slide {slide}', key)
        return
    n.labels_on[key] = (n.number_now, labels)
    if pointer is not None:
        add_to_pointer(pointer, said, key)
    elif tbl is not None or any(x not in before for x in labels):
        if tbl is None: said = _listed([x for x in labels if x not in before])
        p = n.doc.add_paragraph(f'On the table: {said}.')
        if tbl is not None: n.label_lines[tbl] = p._p
    names = '; '.join(x.rsplit(' labeled ', 1)[1] for x in labels)
    n.changes.append((n.where, 'labels on a table', names, said))
    stats_inc('labels on a table said with their cells', len(labels))

def drop_filled_tables(els=None):
    '''Drop the slide before's copies of tables this slide filled in (a build's earlier steps):
    those given, or all of them.'''
    for old_el in (ctx.notes.filled_els if els is None else els):
        if old_el.getparent() is None: continue
        for lines in (ctx.notes.step_lines, ctx.notes.axis_lines):
            _take_out(lines.pop(old_el, None))
        if ctx.notes.filled_by.get(old_el) in ctx.notes.label_lines:    # said with the full table
            _take_out(ctx.notes.label_lines.pop(old_el, None))
        spacer = old_el.getnext()
        old_el.getparent().remove(old_el)
        if spacer is not None and spacer.tag == qn('w:p') and not ''.join(spacer.itertext()).strip():
            spacer.getparent().remove(spacer)
        ctx.notes.stats['tables'] -= 1; stats_inc('build tables merged')
    ctx.notes.filled_els = [e for e in ctx.notes.filled_els if e.getparent() is not None]

def point_to_filled_tables(n):
    '''Where the slides keep their own headings, the slide before's copy of a table this slide (n)
    filled in becomes one line. The first step's says what the table starts with and where the full
    one is; a later step's, what it adds. The full table is heard once, on the slide that completes
    it, after a line saying what that slide adds.'''
    for old_el in ctx.notes.filled_els:
        if old_el.getparent() is None: continue
        new_el = ctx.notes.filled_by.get(old_el)
        line, first = ctx.notes.step_lines.pop(old_el, None), ctx.notes.fill_lines.pop(old_el, None)
        if line is not None:                    # a later step: its line stays, without the table
            t = next(line.iter(qn('w:t'))); t.text = t.text.replace(FULL_TABLE, '')
        else:
            p = ctx.notes.doc.add_paragraph('.'); _lead(old_el).addprevious(p._p)
            ctx.notes.slide_of[p._p] = ctx.notes.slide_of.get(old_el, ctx.notes.where)
            first = (p, table_step(old_el))
        if first is not None:
            said = f'A table starts here; the full table is on slide {n}. {first[1]}'
            first[0].text = said.rstrip()
            ctx.notes.fill_lines[new_el] = first
    drop_filled_tables()

def drop_step_lines():
    '''Where a build shares one heading, the full table is enough: no line for each step.'''
    for old_el in ctx.notes.filled_els:
        _take_out(ctx.notes.step_lines.pop(ctx.notes.filled_by.get(old_el), None))

FULL_TABLE = ' The full table:'         # ends the line before a table that completes a build

def add_step_line(tbl, old):
    '''Before a table that fills in the step before it, a line saying what it adds.'''
    said = table_step(tbl, old)
    if not said: return
    p = ctx.notes.doc.add_paragraph(f'Added to the table: {said}.{FULL_TABLE}')
    tbl.addprevious(p._p); ctx.notes.step_lines[tbl] = p._p
    stats_inc('table steps said in words')

def cell_fill(tc):
    '''A table cell's own fill: a hex color (upper case), a theme color's name, or "picture" and the
    image's name for a picture fill (Keynote's textures); None if none.'''
    bf = tc.find(q('a', 'tcPr') + '/' + q('a', 'blipFill'))
    if bf is not None:
        blip = bf.find(q('a', 'blip'))
        rid = blip.get('{%s}embed' % RELS) if blip is not None else None
        try: return 'picture ' + str(ctx.notes.slide.part.related_part(rid).partname).rsplit('/', 1)[-1]
        except Exception: return 'picture'
    sf = tc.find(q('a', 'tcPr') + '/' + q('a', 'solidFill'))
    if sf is None or not len(sf): return None
    v = sf[0].get('val')
    return v.upper() if v and re.fullmatch(r'[0-9A-Fa-f]{6}', v) else v

PLAIN_FILLS = {None, 'FFFFFF', 'bg1', 'lt1'}

def wordy(t):
    '''Text that is mostly words (two letters or more, most of what isn't a space: Yes, No).'''
    letters = sum(c.isalpha() for c in t)
    return letters >= 2 and letters >= 0.6 * len(t.replace(' ', ''))

RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

def color_flags(grid, text, has_header, where):
    '''Flag body cells whose fill sets them apart, since the color may carry a meaning their text
    doesn't say (color is never the only signal). Rows in two or more colors are flagged: the
    colors sort them into kinds (a training set shown only by color). Not flagged:
        plain fills, and the house style's header, body and total fills
        a first column filled alike (row headers)
        a whole row or column in a color no other whole row or column uses (banding or emphasis),
          or that its header shares (the header names it)
        blank cells
        a color whose cells are all words (they name what they are: a confusion matrix's Correct
          inference)
        a color whose cells all say the same word, which no other cell says (the text already
          says it)'''
    first = 1 if has_header else 0
    body = [(i, j) for i in range(first, len(grid)) for j in range(len(grid[i]))]
    if not body: return
    fills = {(i, j): cell_fill(grid[i][j]) for i, j in body}
    plain = set(PLAIN_FILLS) | {f for f, name in ctx.S.TABLE_PALETTE.items() if re.search(r'header|body|total', name, re.I)}
    col0 = {fills[c] for c in body if c[1] == 0}
    groups = {}
    for (i, j), f in fills.items():
        if f in plain or (j == 0 and len(col0) == 1): continue
        groups.setdefault(f, []).append((i, j))
    def whole_rows(f, cells): return all(fills.get((i, j)) == f for i in {i for i, _ in cells} for j in range(1, len(grid[i])))
    def whole_cols(f, cells): return all(fills[c] == f for c in body if c[1] in {j for _, j in cells})
    row_colors = {f for f, cells in groups.items() if whole_rows(f, cells)}
    col_colors = {f for f, cells in groups.items() if f not in row_colors and whole_cols(f, cells)}
    flagged, names = 0, set()
    for f, cells in groups.items():
        rs, cs = {i for i, _ in cells}, {j for _, j in cells}
        if f in row_colors and (len(row_colors) == 1 or all(cell_fill(grid[i][0]) == f for i in rs)): continue
        if f in col_colors and (len(col_colors) == 1 or all(j < len(grid[0]) and cell_fill(grid[0][j]) == f for j in cs)): continue
        words = {text[i][j] for i, j in cells}
        if words <= {''}: continue
        if all(wordy(w) for w in words if w): continue      # the cells name what they are: Correct inference
        if len(words) == 1 and not any(text[i][j] in words for (i, j) in body if (i, j) not in cells): continue
        flagged += len(cells)
        if ctx.S.TABLE_PALETTE.get(f): names.add(ctx.S.TABLE_PALETTE[f])
    if flagged:
        # One line per table, worded the same on every slide, so a build's slides are listed together.
        pal = f" (the house style's {', '.join(sorted(names))})" if names else ''
        ctx.review.append(f'{where}: table cells set apart by color{pal}; if a color means something their text '
                      "doesn't say, add the word in the companion")
        stats_inc('color-coded table cells flagged', flagged)

def cell_pieces(tc):
    '''A table cell's text runs and equations, in order: ('run', a:r) or ('math', m:oMath), and
    ('line', None) where a new line starts (a paragraph or a line break). An equation's fallback
    (the text PowerPoint stores beside it for older readers) is left out.'''
    def walk_(el):
        for c in el:
            if c.tag == q('mc', 'AlternateContent'):
                c = unwrap(c)
                if c is None: continue
            if c.tag in (q('a', 'p'), q('a', 'br')): yield ('line', None)
            if c.tag == q('a', 'r'): yield ('run', c)
            elif c.tag == q('a14', 'm'):
                for om in c.iter(q('m', 'oMath')): yield ('math', om)
            elif c.tag != q('mc', 'Fallback'): yield from walk_(c)
    yield from walk_(tc)

def _raised(piece):
    '''Whether one of a cell's text runs is a superscript: (text, its a:r).'''
    rpr = piece[1].find(q('a', 'rPr')) if piece[1].tag == q('a', 'r') else None
    return rpr is not None and int(rpr.get('baseline', '0')) > 0

def cell_lines(tc):
    '''A cell's pieces (cell_pieces) as (kind, text, element), with a superscript number typed in
    several runs joined into one.'''
    out, runs = [], []
    def flush():
        out.extend(('run', text, r) for text, r in join_exponents(runs, _raised)); runs.clear()
    for kind, el in cell_pieces(tc):
        if kind == 'run': runs.append((''.join(x.text or '' for x in el.iter(q('a', 't'))), el))
        else: flush(); out.append((kind, '', el))
    flush()
    return out

def cell_text(tc):
    '''A table cell's text on one line, a space between its lines: its runs and fields, and its
    equations' text; not an equation's fallback.'''
    FB = q('mc', 'Fallback')
    return ' '.join(''.join((x.text or '') if x.tag in (q('a', 't'), q('m', 't')) else ' '
                            for x in tc.iter(q('a', 't'), q('m', 't'), q('a', 'p'), q('a', 'br'))
                            if next(x.iterancestors(FB), None) is None).split())

def merged_cells(tbl):
    '''A slide table's cells, row by row, twice: as they are, and with each cell a merge covers
    (vMerge, hMerge) replaced by the merge's first cell, so every row reads complete on its own.'''
    grid = [tr.findall(q('a', 'tc')) for tr in tbl.findall(q('a', 'tr'))]
    src = []
    for i, r in enumerate(grid):
        src.append([])
        for j, tc in enumerate(r):
            if tc.get('vMerge') in ('1', 'true') and i > 0 and j < len(src[i - 1]):
                src[i].append(src[i - 1][j])
            elif tc.get('hMerge') in ('1', 'true') and j > 0:
                src[i].append(src[i][j - 1])
            else:
                src[i].append(tc)
    return grid, src

def table_data(tbl):
    '''A slide table's cells, row by row, for finding repeats: each one's text, and how its formulas
    are built if it has any (shape_of). A merged cell's text is in every cell it covers, as in the
    Word table, so two tables that differ only in a merge aren't taken for the same one.'''
    return [[cell_text(tc) + shape_of(tc) for tc in r] for r in merged_cells(tbl)[1]]

def related(a, b):
    '''Whether two tables' data look like versions of one table: the same header row, or the same
    first column.'''
    first = lambda data: [r[0] for r in data[1:] if r]
    return bool(a and b and (any(a[0]) and a[0] == b[0] or any(first(a)) and first(a) == first(b)))

def header_marked(tbl):
    '''Whether the slide's table has a header row marked (Table Design > Header Row).'''
    tpr = tbl.find(q('a', 'tblPr'))
    return tpr is not None and tpr.get('firstRow') in ('1', 'true')

def flag_no_header(where):
    ctx.review.append(f'{where}: a table with no header row marked; if its first row holds '
                      'headers, mark it in the deck')

def check_look(tbl, key, where):
    '''For a table that isn't written again, since its words are the same: list what looks different
    from the last time it was shown (its cells' colors, or a header row no longer marked).'''
    grid, src = merged_cells(tbl)
    now = header_marked(tbl), [[cell_fill(tc) for tc in r] for r in grid]
    was = ctx.notes.looks.get(key, now); ctx.notes.looks[key] = now
    if was[0] and not now[0]: flag_no_header(where)
    if was[1] != now[1]:
        color_flags(grid, [[cell_text(tc) for tc in r] for r in src], now[0], where)

def emit_table(gf, where):
    '''A slide table as a Word table:
        a header row, bold and repeating, only where the slide's table has one (a table without
          one is flagged)
        a merged cell's value repeated in each row or column it spans
        an empty spacer row left out
        each line of a cell kept as its own paragraph
        a short equation in a cell said in words; a longer one kept as a live equation
        color-coded cells flagged (color_flags)
        the headings of a two-way table's columns and rows, in text boxes, named before it
          (table_axes)
    A table a build fills in appears once, complete, where the slides share a title, and each step
    says what it adds (drop_filled_tables, point_to_filled_tables). A table heard already is a line
    saying where (same_as_before).'''
    flush_symbol()
    tbl = gf.find('.//' + q('a', 'tbl'))
    rows = tbl.findall(q('a', 'tr'))
    if not rows: return
    data = table_data(tbl)
    key = 'TBL|' + repr(data); ctx.notes.table_rows[key] = data
    if key in ctx.notes.prev_slide and ctx.notes.same_title:
        check_look(tbl, key, where); say_edge_labels(gf, key)
        ctx.notes.stats['repeats skipped'] += 1; ctx.notes.this_slide.add(key); return
    nv = gf.find('.//' + q('p', 'cNvPr')); box = abs_box(gf)
    heights = [int(tr.get('h', '0')) for tr in rows]
    axes = ctx.notes.axes.get(id(gf)); axis_key = 'AXES|%s|%s' % axes if axes else None
    axis_new = axes is not None and axis_key not in ctx.notes.prev_slide
    if axes: ctx.notes.this_slide.add(axis_key)
    again = same_as_before(key, 'Table')
    if again is not None:
        check_look(tbl, key, where)
        if axis_new: add_axis_line(again, axes, where)
        for _, _, words in ctx.notes.header_math.pop(nv.get('id') if nv is not None else None, []):
            add_to_pointer(again, words, key)
        say_edge_labels(gf, key, pointer=again)
        ctx.notes.pointers[again] = (key, data)
        if box is not None: ctx.notes.slide_tables.append((box, heights, again))
        return
    ctx.notes.this_slide.add(key); ctx.notes.run_tables.add(key); ctx.notes.last_skipped = None
    steps = []
    for old_data, old_el in list(ctx.notes.prev_tables) if ctx.notes.same_title or ctx.notes.in_full else ():
        # A table revealed over a build appears once, complete: when this one fills in the slide
        # before's empty cells, or adds rows, that copy is dropped if the two slides share a
        # heading, and otherwise becomes a line pointing to this one (decided after the slide, in
        # join_build).
        same_shape = len(old_data) <= len(data) and all(len(a) == len(b) for a, b in zip(old_data, data))
        if same_shape and all(o == '' or o == n for ro, rn in zip(old_data, data) for o, n in zip(ro, rn)):
            old_key = 'TBL|' + repr(old_data); ctx.notes.tables_filled.add(old_key)
            ctx.notes.prev_tables.remove((old_data, old_el))
            if old_key != key:      # that copy goes, so no later slide can point back to it
                ctx.notes.run_tables.discard(old_key); ctx.notes.first_on.pop(old_key, None)
            steps.append(old_el)
            if ctx.S.SLIDE_HEADINGS: ctx.notes.filled_els.append(old_el)
            else: drop_filled_tables([old_el])
    ncol = max(len(r) for r in data)
    # A header row only where the slide's table has one marked.
    has_header = header_marked(tbl)
    if not has_header and len(data) > 1: flag_no_header(where)
    # A merged cell's value is repeated in each row or column it spans.
    grid, src = merged_cells(tbl)
    ctx.notes.looks[key] = has_header, [[cell_fill(tc) for tc in r] for r in grid]
    for r, whole in zip(grid, src):
        for tc, first in zip(r, whole):
            if tc is not first and cell_text(first): stats_inc('merged cells repeated')
    text = [[cell_text(tc) for tc in r] for r in src]
    # A spacer row (empty, between rows with text) is left out; the slide keeps it.
    filled = [any(r) for r in text]
    keep = [i for i in range(len(rows)) if filled[i] or not (any(filled[:i]) and any(filled[i + 1:]))]
    if len(keep) < len(rows): stats_inc('spacer rows left out', len(rows) - len(keep))
    color_flags(grid, text, has_header, where)
    t = ctx.notes.doc.add_table(rows=len(keep), cols=ncol); t.style = 'Table Grid'
    for k, i in enumerate(keep):
        for j, tc in enumerate(src[i]):
            par = t.cell(k, j).paragraphs[0]
            worded = False      # whether the last piece was math or a power, written as words
            pieces = cell_lines(tc)
            def not_a_power_here(typed):
                ctx.review.append(f'{where}: "{typed.strip()}" in a table cell looks like a '
                                  'charge, a mass number or a note number, not a power, so it is '
                                  'left as typed (a screen reader may not say it; consider words)')
            def power_said(typed, words):
                ctx.notes.changes.append((where, 'superscript', typed, words))
                stats_inc('superscripts as words')
            for at, (kind, txt, ar) in enumerate(pieces):
                if kind == 'line':
                    if any(par._p.find(tag) is not None for tag in (qn('w:r'), q('m', 'oMath'))):
                        par = t.cell(k, j).add_paragraph()
                    worded = False; continue
                if kind == 'math':
                    # As in prose: short math in words ("beta sub 0"); a longer equation stays live.
                    ctx.notes.stats['equations'] += 1
                    if is_short_math(ar):
                        run = par.add_run(math_words(ar, where)); stats_inc('inline equations to words')
                        if i == 0 and has_header: run.bold = True
                        worded = True
                    else:
                        par._p.append(clean_math(ar)); worded = False
                    continue
                if not txt: continue
                rpr = ar.find(q('a', 'rPr'))
                base = int(rpr.get('baseline', '0')) if rpr is not None else 0
                # the next run's text, and whether it's superscript
                nxt = pieces[at + 1] if at + 1 < len(pieces) else ('', '', None)
                after = nxt[1]; up = nxt[0] == 'run' and _raised(nxt[1:])
                if worded and re.match(r'\w', txt): txt = ' ' + txt
                worded = False
                if base > 0 and ctx.S.SUPERSCRIPTS_AS_WORDS and re.fullmatch(r'\s*[−-]?\d+\s*', txt):
                    # A power in a cell reads as in prose (10 to the power of negative 6): "10 -6"
                    # isn't clear if the superscript isn't announced.
                    if up: after = after.translate({ord('+'): '⁺', ord('-'): '⁻', ord('−'): '⁻'})
                    if not_a_power(par.text, after):
                        run = par.add_run(txt); run.font.superscript = True
                        not_a_power_here(txt)
                        continue
                    words = superscript_words(txt.strip(), par.text)
                    sym = (re.findall(r'\S+$', par.text) or [''])[0]
                    power_said(f'{sym}^{txt.strip()}', f'{sym}{words}')
                    run = par.add_run(words); worded = True
                    if i == 0 and has_header: run.bold = True
                    continue
                if ctx.S.SUPERSCRIPTS_AS_WORDS and SUP_CHARS_RE.search(txt):     # typed as ² or ⁻¹²
                    txt, worded = typed_powers(txt, par.text, power_said, not_a_power_here)
                # the spaces around a run's text are kept: they may part it from a formatted word
                edge = re.fullmatch(r'(\s*)(.*?)(\s*)', txt, re.S)
                run = par.add_run(edge[1] + clean_text(edge[2]) + edge[3] if txt.strip() else txt)
                if i == 0 and has_header: run.bold = True
                if base > 0:
                    run.font.superscript = True
                    ctx.review.append(f'{where}: superscript "{txt}" in a table cell (a screen reader may not say it)')
                elif base < 0:
                    run.font.subscript = True
    if has_header: mark_header_row(t)
    if ctx.notes.prefix:
        ctx.review.append(f'{where}: narration "{ctx.notes.prefix}" led into a table; placed before it')
    ctx.notes.doc.add_paragraph()
    ctx.notes.stats['tables'] += 1
    ctx.notes.this_slide_tables.append((data, t._tbl)); ctx.notes.table_at[key] = t._tbl
    shown = {(i, j): cell_said(t.cell(k, j)._tc)
             for k, i in enumerate(keep) for j in range(len(src[i]))}
    ctx.notes.shown[t._tbl] = (data, shown, has_header or not data[0][0])
    ctx.notes.kept_rows[t._tbl] = keep
    if axes: add_axis_line(t._tbl, axes, where)
    for old_el in steps: ctx.notes.filled_by[old_el] = t._tbl
    if steps and ctx.S.SLIDE_HEADINGS: add_step_line(t._tbl, steps[-1])
    if not ctx.S.SLIDE_HEADINGS: carry_notes(steps)
    for row, col, words in ctx.notes.header_math.pop(nv.get('id') if nv is not None else None, []):
        add_cell_words(t._tbl, row, col, words)
    for old_el in steps:            # a symbol beside a cell of the copy this table replaces
        for i, j, words in ctx.notes.cell_words.get(old_el, []):
            if words not in shown.get((i, j), ''): add_cell_words(t._tbl, keep.index(i), j, words)
    say_edge_labels(gf, key, tbl=t._tbl)
    if box is not None:
        ctx.notes.slide_tables.append((box, heights, t._tbl))
        ctx.notes.slide_items.append((box, None))

def cell_said(tc):
    '''A Word cell's text on one line, a longer equation in it as "an equation".'''
    said = {qn('w:br'): ' ', q('m', 'oMath'): 'an equation'}
    lines = [''.join(said.get(x.tag, x.text or '') for x in p.iter(qn('w:t'), *said))
             for p in tc.findall(qn('w:p'))]
    return ' '.join(' '.join(lines).split())

def add_axis_line(before, axes, where):
    '''The line naming a two-way table's columns and rows, just before the table (or the line that
    stands in for it).'''
    said = f'Columns: {clean_text(axes[0])}. Rows: {clean_text(axes[1])}.'
    p = ctx.notes.doc.add_paragraph(said); before.addprevious(p._p)
    ctx.notes.axis_lines[before] = p._p
    ctx.notes.changes.append((where, 'table labels named', '; '.join(axes), said))
    stats_inc('labels of a table\'s columns and rows named')

def add_to_pointer(p, words, key):
    '''A symbol or note beside a table that is only a line pointing back ("The same as on slide
    47"): what it labels, added to that line, unless the table pointed to already has it.'''
    at = ctx.notes.table_at.get(key)
    if at is not None and words in _said(at): return
    t = next(p.iter(qn('w:t')))
    t.text = t.text.rstrip('.') + (' and ' if ', with ' in t.text else ', with ') + words + '.'
    stats_inc('new labels added to a line pointing back to a table')

def add_cell_words(tbl, row, col, words):
    '''Words for a symbol on a table's edge, added to the cell it labels: a header ("Single-family
    slope, beta sub 1"), a last-row value ("5.67, sigma sub 1 squared") or a row's last cell.
    Just the words if the cell is empty. row and col may be -1, the last.'''
    trs = tbl.findall(qn('w:tr'))
    if not trs: return
    tr = trs[row] if -len(trs) <= row < len(trs) else None
    tcs = tr.findall(qn('w:tc')) if tr is not None else []
    if not tcs or not -len(tcs) <= col < len(tcs): return
    tc = tcs[col]
    p = tc.findall(qn('w:p'))[-1]
    had = ''.join(x.text or '' for x in tc.iter(qn('w:t'))).strip()
    r = etree.SubElement(p, qn('w:r'))
    if tr is trs[0] and tr.find(qn('w:trPr') + '/' + qn('w:tblHeader')) is not None:
        etree.SubElement(etree.SubElement(r, qn('w:rPr')), qn('w:b'))
    t = etree.SubElement(r, qn('w:t')); t.text = (', ' if had else '') + words
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    ctx.notes.changes.append((ctx.notes.where, 'symbol into a table cell', words, (had + ', ' + words) if had else words))
    if tbl in ctx.notes.kept_rows:          # so that a line standing in for this table says it too
        i, j = ctx.notes.kept_rows[tbl][trs.index(tr)], tcs.index(tc)
        ctx.notes.shown[tbl][1][i, j] = cell_said(tc)
        ctx.notes.cell_words.setdefault(tbl, []).append((i, j, words))
