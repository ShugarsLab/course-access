'''output_tables.py -- program output that is a table, written as a real Word table.
R's only, so far: coefficient tables, ANOVA tables, lavaan estimates, named vectors and matrices.'''
import re
from lxml import etree
from docx.oxml.ns import qn
from . import context as ctx

# ------------------------------------------------------------------ program output as tables
# Recognizers by language. R's are the only set so far; another language (Python's pandas
# data frames or statsmodels summaries, say) would add its own patterns and a branch in
# output_tables() below.
R_STARS = re.compile(r'^[*.]+$')

R_NAME = re.compile(r'^(?:\(Intercept\)|[A-Za-z.][\w.]*)$')

R_NUM = re.compile(r'^[<>]?-?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?$|^NA$', re.I)

R_KINDS = [
    ('coef', re.compile(r'^\s*Estimate\s+Std\.\s*Error\s+([tz])\s+value\s+Pr\(>\|[tz]\|\)\s*$')),
    ('aov', re.compile(r'^\s*Df\s+Sum\s+Sq\s+Mean\s+Sq\s+F\s+value\s+Pr\(>F\)\s*$')),
    ('anova', re.compile(r'^\s*Res\.Df\s+RSS\s+Df\s+Sum\s+of\s+Sq\s+F\s+Pr\(>F\)\s*$')),
    ('lavaan', re.compile(r'^\s*Estimate\s+Std\.Err\s+z-value\s+P\(>\|z\|\)')),
]

R_NOT_ROW = ('Signif', '---', 'Residual standard error', 'F-statistic', 'Multiple R-squared', 'Begin ', 'End ')

def _r_toks(line): return re.sub(r'([<>])\s+', r'\1', line.strip()).split()

def _r_split_stars(tk): return (tk[:-1], tk[-1]) if tk and R_STARS.match(tk[-1]) else (tk, '')

def r_kind(line):
    for kind, rx in R_KINDS:
        m = rx.match(line)
        if m: return kind, m
    return None, None

def is_named_vector(head, values):
    h, v = _r_toks(head), _r_toks(values)
    return (len(h) >= 2 and len(h) == len(v) and all(R_NAME.match(x) for x in h)
            and all(R_NUM.match(x) for x in v) and not head.lstrip().startswith(('#', '>')))

def is_matrix_row(head, row):
    '''A printed R matrix or data frame, such as cor() output, fa()'s variance table or a small data
    frame: a header of column names, then rows of a row name and one number per column. A row
    name may be a number, or several words ("SS loadings").'''
    h, v = _r_toks(head), _r_toks(row)
    n = len(h)
    if n < 2 or len(v) < n + 1 or not all(R_NAME.match(x) for x in h) or head.lstrip().startswith(('#', '>')):
        return False
    name, vals = v[:-n], v[-n:]
    return (all(R_NUM.match(x) for x in vals) and all(R_NAME.match(x) for x in name[1:])
            and (R_NAME.match(name[0]) or name[0].isdigit()) and not any(R_NUM.match(x) for x in name[1:]))

def under_columns(head, row, n, wide, tol=2):
    '''The last n values of a printed row, each in the column whose heading ends where it does, with
    '' for the blanks between: lavaan leaves blanks for a fixed loading. None if a value isn't
    within tol characters of a heading's end, or two are under one, so nothing is guessed.'''
    ends, cells = [m.end() for m in re.finditer(r'\S+', head)], [''] * wide
    if len(ends) != wide: return None
    for v in list(re.finditer(r'\S+', row))[-n:] if n else []:
        j = min(range(wide), key=lambda k: abs(ends[k] - v.end()))
        if abs(ends[j] - v.end()) > tol or cells[j]: return None
        cells[j] = v.group()
    return cells

def aligned_row(head, row, tol=1):
    '''Read a row of a printed R matrix with blanks by position.

    For example, print(loadings, cutoff=0.3) leaves out small values.
    Match each value to a column by comparing its position with the
    column heading, allowing a difference of up to tol characters.
    Try aligning all values by their starts, then by their ends.

    Return the row name followed by the cell values, or None if the
    row cannot be read or its values cannot be aligned.'''
    hc = [(m.start(), m.end(), m.group()) for m in re.finditer(r'\S+', head)]
    rc = [(m.start(), m.end(), m.group()) for m in re.finditer(r'\S+', row)]
    if len(hc) < 2 or len(rc) < 2 or head.lstrip().startswith(('#', '>')): return None
    if not all(R_NAME.match(t) for _, _, t in hc): return None
    name, vals = rc[0][2], rc[1:]
    if not (R_NAME.match(name) or name.isdigit()) or len(vals) > len(hc): return None
    if not all(R_NUM.match(t) for _, _, t in vals): return None
    for key in (0, 1):
        cells = [''] * len(hc)
        for v in vals:
            j = min(range(len(hc)), key=lambda k: abs(hc[k][key] - v[key]))
            if abs(hc[j][key] - v[key]) > tol or cells[j]: break
            cells[j] = v[2]
        else:
            return [name] + cells
    return None

OUTPUT_LANGUAGES = {'R'}            # languages whose output formats are recognized

def output_tables(doc, code_id):
    '''Table-like program output in Code paragraphs becomes a real Word table, after a lead-in line
    ("R output as a table"). Returns the number of tables made. Output is recognized by its
    printed format, only R's so far. With the course's programming languages named
    (CODE_LANGUAGES), only their formats are tried and the lead-in names the language. With none
    named, every format is tried, the lead-in is "Output as a table", and the review list asks
    for the language.'''
    langs = [o for o in OUTPUT_LANGUAGES for l in ctx.S.CODE_LANGUAGES if l.lower() == o.lower()]
    if ctx.S.CODE_LANGUAGES and not langs:
        has_code = any(e.find(qn('w:pPr') + '/' + qn('w:pStyle')) is not None and
                       e.find(qn('w:pPr') + '/' + qn('w:pStyle')).get(qn('w:val')) == code_id
                       for e in doc.element.body.iter(qn('w:p')))
        if has_code:
            ctx.review.append(f'program output stays as code: no recognizer for {", ".join(ctx.S.CODE_LANGUAGES)} output yet')
        return 0
    lang = langs[0] if langs else None      # None: no language named, every recognizer tried
    from docx.text.paragraph import Paragraph
    W_P = qn('w:p'); body = doc.element.body
    def is_code(e):
        if e is None or e.tag != W_P: return False
        ppr = e.find(qn('w:pPr')); ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
        return ps is not None and ps.get(qn('w:val')) == code_id
    def text(e): return Paragraph(e, doc).text
    def new_p(text_, style_id, before):
        el = etree.Element(W_P); ppr = etree.SubElement(el, qn('w:pPr'))
        if style_id: etree.SubElement(ppr, qn('w:pStyle')).set(qn('w:val'), style_id)
        r = etree.SubElement(el, qn('w:r')); t = etree.SubElement(r, qn('w:t')); t.text = text_
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        before.addprevious(el); return el
    # a Code paragraph holding several lines of table-like output is split into one per line
    for e in list(body.iterchildren(W_P)):
        if not is_code(e): continue
        lines = text(e).split('\n')
        if len(lines) < 2: continue
        if (not any(r_kind(l)[0] for l in lines) and not any(is_named_vector(a, b) for a, b in zip(lines, lines[1:]))
                and not any(is_matrix_row(a, b) for a, b in zip(lines, lines[1:]))):
            continue
        for l in lines: new_p(l, code_id, e)
        body.remove(e)
    made = 0
    for e in list(body.iterchildren()):
        if e.getparent() is None or not is_code(e): continue
        h = text(e)
        kind, m = r_kind(h)
        nxt = e.getnext()
        if kind is None and is_code(nxt) and is_named_vector(h, text(nxt)):
            kind = 'vector'
        if kind is None and is_code(nxt) and is_matrix_row(h, text(nxt)) and is_code(nxt.getnext()) \
                and is_matrix_row(h, text(nxt.getnext())):
            kind = 'matrix'                 # two rows at least
        if kind is None and is_code(nxt) and aligned_row(h, text(nxt)) and is_code(nxt.getnext()) \
                and aligned_row(h, text(nxt.getnext())):
            kind = 'aligned'                # a matrix with blanks, read by position
        if kind is None: continue
        lines, cur = [], e.getnext()
        if kind == 'matrix':
            while is_code(cur) and is_matrix_row(h, text(cur)):
                lines.append(cur); cur = cur.getnext()
        elif kind == 'aligned':
            while is_code(cur) and aligned_row(h, text(cur)):
                lines.append(cur); cur = cur.getnext()
            # Only where the blanks fall differently from row to row (a cutoff): the same count in
            # every row is a header of several words ("Std. Error", "t value") or a labeled
            # confusion matrix, not blanks.
            if len({len(_r_toks(text(x))) for x in lines}) < 2: continue
        elif kind == 'vector':
            lines, cur = [nxt], nxt.getnext()
            # R wraps a long named vector: more pairs of names and values lines belong to it
            while is_code(cur) and is_code(cur.getnext()) and is_named_vector(text(cur), text(cur.getnext())):
                lines += [cur, cur.getnext()]; cur = cur.getnext().getnext()
        else:
            while is_code(cur):
                t = text(cur)
                if not t.strip() or t.strip().startswith(R_NOT_ROW) or r_kind(t)[0]: break
                if not (re.search(r'\d', t) or t.rstrip().endswith('~')): break
                lines.append(cur); cur = cur.getnext()
        if not lines: continue
        rl = [text(x) for x in lines]
        rows, stars = [], []
        if kind == 'coef':
            header = ['Term', 'Estimate', 'Std. Error', f'{m.group(1)} value', 'p-value']
            for l in rl:
                tk, s_ = _r_split_stars(_r_toks(l))
                if len(tk) < 2: continue
                n_vals = min(4, len(tk) - 1)
                rows.append([' '.join(tk[:-n_vals])] + tk[-n_vals:] + [''] * (4 - n_vals)); stars.append(s_)
        elif kind in ('aov', 'anova'):
            header = (['Term', 'Df', 'Sum Sq', 'Mean Sq', 'F value', 'p-value'] if kind == 'aov' else
                      ['Model', 'Res.Df', 'RSS', 'Df', 'Sum of Sq', 'F', 'p-value'])
            for l in rl:
                tk, s_ = _r_split_stars(_r_toks(l))
                k = len(tk)             # the numbers at the end; what is before them is the term
                while k > 1 and len(tk) - k < len(header) - 1 and R_NUM.match(tk[k - 1]): k -= 1
                rows.append(([' '.join(tk[:k])] + tk[k:] + [''] * len(header))[:len(header)])
                stars.append(s_)
        elif kind == 'lavaan':
            cols = ['p-value' if c.startswith('P(>') else c for c in _r_toks(h)]
            paths = any(l.rstrip().endswith('~') for l in rl)
            header = (['Path', 'Label'] if paths else ['Quantity']) + cols
            lhs = ''
            for l in rl:
                tk = _r_toks(l)
                if tk[-1] in ('~', '=~', '~~'): lhs = f'{tk[0]} {tk[-1]}'; continue
                lab = tk[1].strip('()') if len(tk) > 1 and tk[1].startswith('(') else ''
                vals = tk[2:] if lab else tk[1:]
                if len(vals) < len(cols): vals = under_columns(h, l, len(vals), len(cols)) or vals
                first = f'{lhs} {tk[0]}' if (paths and lhs) else tk[0]
                rows.append(([first, lab] if paths else [first]) + vals); stars.append('')
            header += [''] * (max(len(r) for r in rows) - len(header))
        elif kind == 'aligned':
            header = [''] + _r_toks(h)
            rows = [aligned_row(h, l) for l in rl]; stars = [''] * len(rows)
            ctx.review.append(f'R output with blanks read by column position and made a table (blank cells where R '
                          f'printed nothing): {" ".join(header).strip()[:60]}; check each value is in its column')
        elif kind == 'matrix':
            header = [''] + _r_toks(h)
            n = len(header) - 1
            rows = [[' '.join(_r_toks(l)[:-n])] + _r_toks(l)[-n:] for l in rl]; stars = [''] * len(rows)
            ctx.review.append(f'R output read as a matrix and made a table: {" ".join(header).strip()[:60]}; check it')
        else:   # a named vector: names across the top, or one row per name when there are many
            names = _r_toks(h) + [x for l in rl[1::2] for x in _r_toks(l)]
            values = [x for l in rl[0::2] for x in _r_toks(l)]
            if len(names) <= ctx.S.VECTOR_WIDE_MAX:
                header = names; rows = [values]; stars = ['']
            else:
                header = ['Name', 'Value']; rows = [[a, b] for a, b in zip(names, values)]; stars = [''] * len(rows)
            ctx.review.append(f'R output read as a named vector and made a table: {" ".join(names)[:60]}; check it')
        if any(stars):
            header = header + ['Significance']
            rows = [r + [s_] for r, s_ in zip(rows, stars)]
        width = len(header)
        rows = [(r + [''] * width)[:width] for r in rows]
        # what follows: the R-squared line of a summary() becomes a sentence after the table
        rsq_el = cur if (kind == 'coef' and is_code(cur) and text(cur).strip().startswith('Multiple R-squared')) else None
        anchor = rsq_el.getnext() if rsq_el is not None else cur
        if anchor is None:
            anchor = new_p('', None, body[-1]) if body[-1].tag == qn('w:sectPr') else etree.SubElement(body, W_P)
        prev = e.getprevious()
        label = text(prev).strip() if is_code(prev) else ''
        lead = f'{lang} output as a table' if lang else 'Output as a table'
        if label.endswith(':') and len(label.split()) <= 3:
            if label != 'Coefficients:': lead += ', ' + label.rstrip(':')
            body.remove(prev)
        new_p(lead, None, anchor)
        t = doc.add_table(rows=1 + len(rows), cols=width); t.style = 'Table Grid'
        for j, c in enumerate(header):
            t.rows[0].cells[j].paragraphs[0].add_run(c).bold = True
        for i, r in enumerate(rows, 1):
            for j, v in enumerate(r): t.rows[i].cells[j].paragraphs[0].add_run(v)
        trpr = t.rows[0]._tr.get_or_add_trPr()
        etree.SubElement(trpr, qn('w:tblHeader')).set(qn('w:val'), 'true')
        tp = t._tbl.tblPr; look = tp.find(qn('w:tblLook'))
        if look is None: look = etree.SubElement(tp, qn('w:tblLook'))
        look.set(qn('w:firstRow'), '1'); look.set(qn('w:firstColumn'), '1')
        anchor.addprevious(t._tbl)
        ctx.notes.out_tables.add(t._tbl)
        if rsq_el is not None:
            vals = re.findall(r'-?(?:\d*\.\d+|\d+)(?:e[-+]?\d+)?', text(rsq_el))
            if len(vals) >= 2:
                new_p(f'Multiple R-squared {vals[0]}, adjusted R-squared {vals[1]}', None, anchor)
                body.remove(rsq_el)
        for x in [e] + lines: body.remove(x)
        made += 1
    if made and lang is None:
        ctx.review.append('program output recognized by its format as R\'s and made a table; name the course\'s '
                      'programming language in the house style (The course and its students, Programming language)')
    return made
