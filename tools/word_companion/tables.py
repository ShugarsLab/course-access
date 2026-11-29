'''tables.py -- tables:
    PowerPoint tables as Word tables, with color-coded cells flagged (emit_table, color_flags)
    schedules laid out in text boxes, written as tables (grid_table)
    words added to a cell (add_cell_words)'''
import re
from lxml import etree
from docx.oxml.ns import qn
from . import context as ctx
from .common import EMU_PT, LONE_NUMBER_RE, SKIP_PH, abs_box, clean_math, clean_text, descr, is_decorative, is_mono, local, ph_info, q, stats_inc, unwrap
from .mathtext import is_short_math, math_words, superscript_words
from .document import flush_number, flush_symbol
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

def grid_table(slide, title_el):
    '''A schedule laid out in text boxes (week by week: what happens, what's due) as table rows.
    Returns (rows of cells, each a list of paragraphs, and the shapes used), or None. It needs:
        a column of three or more short row labels with the same left edge and width, starting
          with the same word, or a number or month (Week 12, Week 13)
        text beside each label, and none to its left
        at least one row with two or more boxes beside its label (with fewer, it's a label and
          its text, joined by JOIN_LABELS)
        no equation or code in any of the boxes
    Each other text box goes into the row whose band holds its middle, in the column whose left
    edge it shares with another row's box, or else the nearest column to its left.'''
    E, tol = EMU_PT, 15 * EMU_PT
    shapes = list(text_shapes(slide.shapes._spTree, title_el))
    def words(el): return ' '.join(''.join(x.text or '' for x in el.iter(q('a', 't'))).split())
    cands = {}
    for el, b in shapes:
        if len(words(el).split()) <= 4:
            key = next((k for k in cands if abs(k[0] - b[0]) <= tol and abs(k[1] - b[2]) <= tol), (b[0], b[2]))
            cands.setdefault(key, []).append((el, b))
    for key, heads in sorted(cands.items(), key=lambda kv: kv[0][0]):
        heads.sort(key=lambda t: t[1][1])
        if len(heads) < 3 or len({h[1][1] // (10 * E) for h in heads}) < len(heads): continue
        # Row labels of a schedule: Week 12, Week 13, ...; Day 1, Day 2; dates. Not a diagram's labels.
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
        if any(el.find('.//' + q('m', 'oMath')) is not None for el in used): return None
        if any(is_mono(ap, el.find(q('p', 'txBody'))) for el in used for ap in el.iter(q('a', 'p'))): return None
        def paras(el):
            out = []
            for ap in el.iter(q('a', 'p')):
                t = ''.join(x.text or '' for x in ap.iter(q('a', 't'))).replace('\x0b', ' ').replace('\u2028', ' ')
                if t.strip(): out.append(clean_text(' '.join(t.split())))
            return out
        table = []
        for (hel, _), r in zip(heads, rows):
            cells = [paras(hel)] + [[] for _ in cols]
            for el, b in sorted(r, key=lambda t: (t[1][1], t[1][0])):
                cells[1 + col_of(b[0])].extend(paras(el))
            table.append(cells)
        return table, used
    return None

def emit_grid_table(where):
    '''Write the slide's schedule (grid_table) as a Word table, where its first box is read.'''
    flush_label(); flush_symbol(); flush_number()
    rows = ctx.notes.grid[0]; ctx.notes.grid_done = True
    t = ctx.notes.doc.add_table(rows=len(rows), cols=max(len(r) for r in rows)); t.style = 'Table Grid'
    for i, r in enumerate(rows):
        for j, ps in enumerate(r):
            cell = t.cell(i, j)
            for k, text in enumerate(ps):
                par = cell.paragraphs[0] if k == 0 else cell.add_paragraph()
                par.add_run(text)
            if ps: ctx.notes.this_slide.add('GRID|' + '|'.join(ps))
    ctx.notes.doc.add_paragraph()
    ctx.notes.stats['tables'] += 1; stats_inc('text grids made tables')
    ctx.review.append(f'{where}: text laid out in rows and columns made a table, without a header row (the slide doesn\'t name its columns); add one if the columns need names')

# ------------------------------------------------------------------ tables
def drop_filled_tables(els=None):
    '''Drop the slide before's copies of tables this slide filled in (a build's earlier steps):
    those given, or all of them.'''
    for old_el in (ctx.notes.filled_els if els is None else els):
        if old_el.getparent() is None: continue
        spacer = old_el.getnext()
        old_el.getparent().remove(old_el)
        if spacer is not None and spacer.tag == qn('w:p') and not ''.join(spacer.itertext()).strip():
            spacer.getparent().remove(spacer)
        ctx.notes.stats['tables'] -= 1; stats_inc('build tables merged')
    ctx.notes.filled_els = [e for e in ctx.notes.filled_els if e.getparent() is not None]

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
    '''A table cell's text runs and equations, in order: ('run', a:r) or ('math', m:oMath). An
    equation's fallback (the text PowerPoint stores beside it for older readers) is left out.'''
    def walk_(el):
        for c in el:
            if c.tag == q('mc', 'AlternateContent'):
                c = unwrap(c)
                if c is None: continue
            if c.tag == q('a', 'r'): yield ('run', c)
            elif c.tag == q('a14', 'm'):
                for om in c.iter(q('m', 'oMath')): yield ('math', om)
            elif c.tag != q('mc', 'Fallback'): yield from walk_(c)
    yield from walk_(tc)

def cell_text(tc):
    '''A table cell's text on one line: its runs and fields, and its equations' text; not an
    equation's fallback.'''
    FB = q('mc', 'Fallback')
    return ' '.join(''.join(x.text or '' for x in tc.iter(q('a', 't'), q('m', 't'))
                            if next(x.iterancestors(FB), None) is None).split())

def table_data(tbl):
    '''A slide table's cell texts, row by row.'''
    return [[cell_text(tc) for tc in tr.findall(q('a', 'tc'))] for tr in tbl.findall(q('a', 'tr'))]

def emit_table(gf, where):
    '''A slide table as a Word table:
        a header row, bold and repeating, only where the slide's table has one (a table without
          one is flagged)
        a merged cell's value repeated in each row or column it spans
        an empty spacer row left out
        a short equation in a cell said in words; a longer one kept as a live equation
        color-coded cells flagged (color_flags)
    A table a build fills in appears once, complete (drop_filled_tables).'''
    flush_symbol()
    tbl = gf.find('.//' + q('a', 'tbl'))
    rows = tbl.findall(q('a', 'tr'))
    if not rows: return
    data = table_data(tbl)
    key = 'TBL|' + repr(data)
    if key in ctx.notes.prev_slide and ctx.notes.same_title:
        ctx.notes.stats['repeats skipped'] += 1; ctx.notes.this_slide.add(key); return
    ctx.notes.this_slide.add(key); ctx.notes.last_skipped = None
    for old_data, old_el in list(ctx.notes.prev_tables):
        # A table revealed over a build appears once, complete. When this one fills in the slide
        # before's empty cells, that copy (heard with "blank" cells) is dropped. When it only adds
        # rows, that copy is dropped if the two slides share a heading (decided after the slide).
        same_shape = len(old_data) <= len(data) and all(len(a) == len(b) for a, b in zip(old_data, data))
        if same_shape and all(o == '' or o == n for ro, rn in zip(old_data, data) for o, n in zip(ro, rn)):
            ctx.notes.tables_filled.add('TBL|' + repr(old_data)); ctx.notes.prev_tables.remove((old_data, old_el))
            if len(old_data) == len(data) or not (ctx.S.SLIDE_HEADINGS and ctx.S.BUILD_RANGES): drop_filled_tables([old_el])
            else: ctx.notes.filled_els.append(old_el)
    ncol = max(len(r) for r in data)
    # A header row only where the slide's table has one marked (Table Design > Header Row).
    tpr = tbl.find(q('a', 'tblPr'))
    has_header = tpr is not None and tpr.get('firstRow') in ('1', 'true')
    if not has_header and len(data) > 1:
        ctx.review.append(f'{where}: a table with no header row marked; if its first row holds headers, mark it in the deck')
    # A merged cell's value is repeated in each row or column it spans, so every row reads
    # complete on its own: a cell a merge covers (vMerge, hMerge) takes its origin's runs.
    grid = [tr.findall(q('a', 'tc')) for tr in rows]
    src = []
    for i, r in enumerate(grid):
        src.append([])
        for j, tc in enumerate(r):
            if tc.get('vMerge') in ('1', 'true') and i > 0 and j < len(src[i - 1]):
                src[i].append(src[i - 1][j])
            elif tc.get('hMerge') in ('1', 'true') and j > 0:
                src[i].append(src[i][j - 1])
            else:
                src[i].append(tc); continue
            if cell_text(src[i][j]): stats_inc('merged cells repeated')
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
            for kind, ar in cell_pieces(tc):
                if kind == 'math':
                    # As in prose: short math in words ("beta sub 0"); a longer equation stays live.
                    ctx.notes.stats['equations'] += 1
                    if is_short_math(ar):
                        run = par.add_run(math_words(ar, where)); stats_inc('inline equations to words')
                        if i == 0 and has_header: run.bold = True
                    else:
                        par._p.append(clean_math(ar))
                    continue
                txt = ''.join(x.text or '' for x in ar.iter(q('a', 't')))
                if not txt: continue
                rpr = ar.find(q('a', 'rPr'))
                base = int(rpr.get('baseline', '0')) if rpr is not None else 0
                if base > 0 and ctx.S.SUPERSCRIPTS_AS_WORDS and re.fullmatch(r'\s*[−-]?\d+\s*', txt):
                    # A power in a cell reads as in prose (10 to the power of negative 6): "10 -6"
                    # isn't clear if the superscript isn't announced.
                    words = superscript_words(txt.strip(), par.text)
                    sym = (re.findall(r'\S+$', par.text) or [''])[0]
                    ctx.notes.changes.append((where, 'superscript', f'{sym}^{txt.strip()}', f'{sym}{words}'))
                    run = par.add_run(words); stats_inc('superscripts as words')
                    if i == 0 and has_header: run.bold = True
                    continue
                run = par.add_run(clean_text(txt) if txt.strip() else txt)
                if i == 0 and has_header: run.bold = True
                if base > 0:
                    run.font.superscript = True
                    ctx.review.append(f'{where}: superscript "{txt}" in a table cell (a screen reader may not say it)')
                elif base < 0:
                    run.font.subscript = True
    if has_header:
        trpr = t.rows[0]._tr.get_or_add_trPr()
        h = etree.SubElement(trpr, qn('w:tblHeader')); h.set(qn('w:val'), 'true')
    if ctx.notes.prefix:
        ctx.review.append(f'{where}: narration "{ctx.notes.prefix}" led into a table; placed before it')
    ctx.notes.doc.add_paragraph()
    ctx.notes.stats['tables'] += 1
    ctx.notes.this_slide_tables.append((data, t._tbl))
    nv = gf.find('.//' + q('p', 'cNvPr'))
    for row, col, words in ctx.notes.header_math.pop(nv.get('id') if nv is not None else None, []):
        add_cell_words(t._tbl, row, col, words)
    b = abs_box(gf)
    if b is not None:
        ctx.notes.slide_tables.append((b, [int(tr.get('h', '0')) for tr in rows], t._tbl))
        ctx.notes.slide_items.append((b, None))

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
