#!/usr/bin/env python3
'''
remediate_rmd_pdf.py -- the first pass over an Acrobat-Autotagged PDF knitted from R Markdown.

pdfTeX writes no tags, so a knitted PDF gets its first tags from Acrobat's Autotag, which guesses
wrong in consistent ways: a chart, an equation and a line of code all become figures, and code and
console output become tables and lists (the guide's rmarkdown.md, steps 4b and 4c). This pass
corrects those from a config file of approved texts. rmd_pdf.py runs it with the other passes;
it can also be run on its own.

This script has one main function, Fixer.run() (see its docstring for what it changes), run from
main(), which then rebuilds any code block whose reading order still jumps back.

Usage:
    python3 remediate_rmd_pdf.py in.pdf out.pdf config.json [--dry-run]

config.json (the texts approved by the instructor before they are written):
  chart_alts    list of alt texts, one per chart, in document order (the approved fig.alt text)
  formula_alts  list of alt texts, one per display equation, in document order
  headings      {"2": [...], "3": [...], "4": [...]}  heading text by tag level
  keep_lists    substrings identifying real lists to leave as lists (optional)
  keep_tables   substrings identifying real tables (e.g. modelsummary) to keep as tables; their
                first row becomes column headers and first column row headers (optional). A table
                that starts with ##, as R's printed output does, is never kept
  merge_fragments  [[fragment, target], ...]  the start of a sentence Autotag split off (optional)
  skip_text     [...]  text no tag holds that is right to skip, such as a running head (optional)

--dry-run prints what would change without writing. Afterwards, compare the printed counts of tags
before and after; qpdf --check, a separate program, is optional.
'''
import json, os, re, sys, collections, tempfile
import pikepdf
from pikepdf import Name, Dictionary, Array

# Terms used below:
#   tag (structure element)  an entry in the PDF's structure tree (/P, /Figure, /H2), which a screen
#                            reader reads in order; its kids are other tags or pieces of page content
#   marked content, MCID     a piece of a page's drawing commands, numbered on its page (MCID), that
#                            a tag owns; drawn between a BDC and its matching EMC
#   parent tree              the reverse map: for each page, which tag owns each MCID
#   content stream           a page's drawing commands (operators), which pikepdf parses into a list

# Drawing operators that draw lines and shapes (a chart is mostly these), and those that show text.
PATH_OPS = {'re', 'm', 'l', 'c', 'v', 'y'}
TEXT_OPS = {'Tj', 'TJ', "'", '"'}
# A figure with at least this many path operators (or an embedded image) is a chart.
CHART_MIN_PATHS = 30
# How far from the top or bottom edge a page number may sit, as a share of the page's height.
MARGIN = 0.08
# Tags Autotag gives code and console output, which become plain text (neutralize()).
CONV = {'/Aside', '/L', '/LI', '/LBody', '/Lbl', '/Footnote', '/Table', '/TR', '/TH', '/TD',
        '/THead', '/TBody', '/TFoot', '/Caption'}
# Tags that hold blocks of content, and tags that sit inside a line of text.
BLOCK = {'/P', '/Div', '/L', '/LI', '/Table', '/TR', '/THead', '/TBody', '/Aside',
         '/H1', '/H2', '/H3', '/H4', '/H5', '/H6', '/Figure', '/Formula'}
INLINE = {'/P', '/Span', '/H1', '/H2', '/H3', '/H4', '/H5', '/H6', '/Link', '/Reference',
          '/Lbl', '/Code', '/Quote'}


def norm(s):
    '''Text reduced for comparing: lowercase letters and digits only. Text read straight from the
    content stream drops TeX's fi/ff/ffi/fl ligature glyphs, so those letters are dropped on both
    sides.'''
    s = re.sub(r'[^a-z0-9]', '', s.lower())
    for lig in ('ffi', 'ffl', 'ff', 'fi', 'fl'):
        s = s.replace(lig, '')
    return s


class Fixer:
    '''One PDF open for correcting: its structure tree, its parent tree, and a log of what changed.
    The pass scripts (rmd_pdf_postfix.py, rmd_pdf_inline_math.py) use its helpers too.'''

    def __init__(self, path):
        self.path, self._pos = path, None
        self.pdf = pikepdf.open(path)
        self.root = self.pdf.Root.StructTreeRoot
        self.pidx = {p.objgen: i for i, p in enumerate(self.pdf.pages)}
        self.parent_tree = self._load_parent_tree()
        self.log = []

    # ---------- parent tree ----------
    def _load_parent_tree(self):
        '''{key: array of owning tags by MCID}, one array per page (a page's /StructParents key).'''
        pt = {}
        def walk(node):
            if '/Nums' in node:
                nums = node.Nums
                for i in range(0, len(nums), 2):
                    pt[int(nums[i])] = nums[i + 1]
            for k in node.get('/Kids', []):
                walk(k)
        walk(self.root.ParentTree)
        return pt

    def pt_array(self, page):
        '''The page's array in the parent tree: which tag owns each MCID on it.'''
        return self.parent_tree[int(page.StructParents)]

    # ---------- structure helpers ----------
    def kids(self, e):
        '''A tag's kids as a list (the PDF stores one kid on its own, several as an array).'''
        k = e.get('/K')
        if k is None:
            return []
        return list(k) if isinstance(k, Array) else [k]

    def set_kids(self, e, kids):
        '''Replace a tag's kids (one kid is stored on its own).'''
        e.K = Array(kids) if len(kids) != 1 else kids[0]

    def is_elem(self, c):
        '''Whether a kid is a tag (rather than a piece of marked content).'''
        return isinstance(c, Dictionary) and '/S' in c

    def elems(self, e=None, parent=None):
        '''Every tag under e (the whole tree by default), with its parent, in document order.'''
        if e is None:
            e = self.root
        if self.is_elem(e):
            yield e, parent
        for c in self.kids(e):
            if self.is_elem(c):
                yield from self.elems(c, e)

    def refs(self, e, pg=None):
        '''[(page index, MCID, the kid, the tag that owns it)] for every piece of marked content under
        e, at any depth. Pages count from 0.'''
        out = []
        if '/Pg' in e:
            pg = self.pidx.get(e.Pg.objgen, pg)
        for c in self.kids(e):
            if isinstance(c, int):
                out.append((pg, int(c), c, e))
            elif isinstance(c, Dictionary) and c.get('/Type') == '/MCR':
                p = self.pidx.get(c.Pg.objgen, pg) if '/Pg' in c else pg
                out.append((p, int(c.MCID), c, e))
            elif self.is_elem(c):
                out += self.refs(c, pg)
        return out

    # ---------- content-stream analysis ----------
    def ops(self, pidx):
        '''A page's content stream as a list of (operands, operator).'''
        return list(pikepdf.parse_content_stream(self.pdf.pages[pidx]))

    def mc_span(self, ops, mcid):
        '''(start, end): the positions in ops of the BDC that opens mcid and the EMC that closes it.'''
        for i, (operands, op) in enumerate(ops):
            if str(op) == 'BDC' and isinstance(operands[1], Dictionary) and \
                    operands[1].get('/MCID') == mcid:
                depth = 0
                for j in range(i, len(ops)):
                    o = str(ops[j][1])
                    if o in ('BDC', 'BMC'):
                        depth += 1
                    elif o == 'EMC':
                        depth -= 1
                        if depth == 0:
                            return i, j
        return None

    def mc_stats(self, pidx, mcid):
        '''What one piece of marked content draws: counts of path, image (xobj) and text operators,
        and the fonts its text uses. A chart is mostly paths or an image; an equation, math fonts.'''
        page = self.pdf.pages[pidx]
        ops = self.ops(pidx)
        span = self.mc_span(ops, mcid)
        st = collections.Counter()
        fonts = set()
        if span is None:
            return st, fonts
        fontres = page.Resources.get('/Font', {})
        for operands, op in ops[span[0] + 1:span[1]]:
            o = str(op)
            if o in PATH_OPS:
                st['path'] += 1
            elif o == 'Do':
                st['xobj'] += 1
            elif o in TEXT_OPS:
                st['text'] += 1
            elif o == 'Tf':
                f = fontres.get(str(operands[0]))
                if f is not None:
                    fonts.add(str(f.get('/BaseFont', '')))
        return st, fonts

    def split_leading_text(self, pidx, mcid, new_tag='/P'):
        '''If mcid opens with text (BT..ET) before its first path or image, give that text a new
        MCID tagged new_tag: code Autotag put inside a chart's marked content. Returns the new MCID
        or None.'''
        page = self.pdf.pages[pidx]
        ops = self.ops(pidx)
        s, e = self.mc_span(ops, mcid)
        # the chart starts at the first XObject or the first run of 10+ path operators
        # (a code block's 1-path background box can come before its text)
        first_draw, run = None, 0
        for i in range(s + 1, e):
            o = str(ops[i][1])
            if o == 'Do':
                first_draw = i; break
            if o in PATH_OPS:
                run += 1
                if run >= 10:
                    first_draw = i - run + 1; break
            elif o in TEXT_OPS or o in ('BT', 'ET'):
                run = 0
        if first_draw is None:
            return None
        seg = ops[s + 1:first_draw]
        if not any(str(op) in TEXT_OPS for _, op in seg):
            return None
        last_et = max((i for i in range(s + 1, first_draw) if str(ops[i][1]) == 'ET'), default=None)
        if last_et is None:
            return None
        # nesting check: no open BDC/BMC between s and last_et
        depth = 0
        for _, op in ops[s + 1:last_et + 1]:
            o = str(op)
            depth += o in ('BDC', 'BMC')
            depth -= o == 'EMC'
        if depth != 0:
            return None
        arr = self.pt_array(page)
        used = [int(operands[1].MCID) for operands, op in ops
                if str(op) == 'BDC' and isinstance(operands[1], Dictionary) and '/MCID' in operands[1]]
        new = max(max(used) + 1, len(arr))
        old_tag = ops[s][0][0]
        new_ops = ops[:s] + [
            pikepdf.ContentStreamInstruction([Name(new_tag), Dictionary(MCID=new)], pikepdf.Operator('BDC'))
        ] + ops[s + 1:last_et + 1] + [
            pikepdf.ContentStreamInstruction([], pikepdf.Operator('EMC')),
            pikepdf.ContentStreamInstruction([old_tag, Dictionary(MCID=mcid)], pikepdf.Operator('BDC')),
        ] + ops[last_et + 1:]
        page.Contents = self.pdf.make_stream(pikepdf.unparse_content_stream(new_ops))
        while len(arr) <= new:
            arr.append(None)
        return new


    def split_first_part(self, pidx, mcid, cut, new_tag):
        '''Give ops from the start of mcid to cut (inclusive) a new MCID tagged new_tag; the rest
        keeps mcid. Marked content may sit inside a text object, so cut can fall between BT and ET.
        Returns the new MCID.'''
        page = self.pdf.pages[pidx]
        ops = self.ops(pidx)
        s, e = self.mc_span(ops, mcid)
        arr = self.pt_array(page)
        used = [int(operands[1].MCID) for operands, op in ops
                if str(op) == 'BDC' and isinstance(operands[1], Dictionary) and '/MCID' in operands[1]]
        new = max(max(used) + 1, len(arr))
        old_tag = ops[s][0][0]
        new_ops = ops[:s] + [
            pikepdf.ContentStreamInstruction([Name(new_tag), Dictionary(MCID=new)], pikepdf.Operator('BDC'))
        ] + ops[s + 1:cut + 1] + [
            pikepdf.ContentStreamInstruction([], pikepdf.Operator('EMC')),
            pikepdf.ContentStreamInstruction([old_tag, Dictionary(MCID=mcid)], pikepdf.Operator('BDC')),
        ] + ops[cut + 1:]
        page.Contents = self.pdf.make_stream(pikepdf.unparse_content_stream(new_ops))
        while len(arr) <= new:
            arr.append(None)
        return new

    def op_text(self, operands, op):
        '''The text one show-text operator draws ('' for any other operator).'''
        if str(op) == 'Tj':
            return bytes(operands[0]).decode('latin-1')
        if str(op) == 'TJ':
            return ''.join(bytes(x).decode('latin-1') for x in operands[0] if isinstance(x, pikepdf.String))
        return ''

    def split_heading(self, e, parent, title, level):
        '''A heading that shares its tag with the text after it (a run-in LaTeX heading): move the
        heading's content into its own /H tag just before e, splitting marked content if the
        heading ends inside it. Returns False if the heading's text can't be found at e's start.'''
        target = norm(title)
        refs = self.refs(e)
        acc, take = '', []
        for pg, mc, kid, owner in refs:
            t = norm(acc + self.text_of_mcid(pg, mc))
            if target.startswith(t) and t != target:
                acc += self.text_of_mcid(pg, mc); take.append((pg, mc, owner)); continue
            if t == target:
                take.append((pg, mc, owner)); acc = None; break
            # the heading ends inside this MCID: split it
            ops = self.ops(pg); s, en = self.mc_span(ops, mc)
            run = acc
            for i in range(s + 1, en):
                run += self.op_text(*ops[i])
                if norm(run) == target:
                    new = self.split_first_part(pg, mc, i, f'/H{level}')
                    take.append((pg, new, None)); acc = None
                    break
            break
        if acc is not None:
            return False
        for pg, mc, owner in take:
            if owner is not None:
                self.set_kids(owner, [k for k in self.kids(owner)
                                      if not ((isinstance(k, int) and int(k) == mc) or
                                              (isinstance(k, Dictionary) and k.get('/Type') == '/MCR' and int(k.MCID) == mc))])
        pg = take[0][0]
        h = self.new_elem(f'/H{level}', parent, pg, [m for p, m, _ in take if p == pg])
        self.insert_sibling(e, parent, h, after=False)
        return True

    def text_of_mcid(self, pidx, mcid):
        '''The text one piece of marked content draws.'''
        ops = self.ops(pidx); span = self.mc_span(ops, mcid)
        if not span:
            return ''
        return ''.join(self.op_text(*o) for o in ops[span[0] + 1:span[1]])

    def new_elem(self, tag, parent, pidx, mcids):
        '''A new tag owning these MCIDs on one page, recorded in the parent tree. Not yet placed in
        the structure tree (insert_sibling() does that).'''
        el = self.pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name(tag), P=parent,
                                               Pg=self.pdf.pages[pidx].obj))
        self.set_kids(el, [m for m in mcids])
        arr = self.pt_array(self.pdf.pages[pidx])
        for m in mcids:
            while len(arr) <= m:
                arr.append(None)
            arr[m] = el
        return el

    def insert_sibling(self, elem, parent, new, after):
        '''Put the tag new just before (or after) elem among parent's kids.'''
        ks = self.kids(parent)
        idx = next(i for i, k in enumerate(ks) if self.is_elem(k) and k.objgen == elem.objgen)
        ks.insert(idx + 1 if after else idx, new)
        self.set_kids(parent, ks)

    # ---------- steps ----------
    def classify_figures(self):
        '''[(figure tag, parent, kind, operator counts)] for every /Figure, kind being chart (an
        image, or at least CHART_MIN_PATHS paths), formula (text in a math font) or text.'''
        out = []
        for e, parent in list(self.elems()):
            if str(e.S) != '/Figure':
                continue
            st = collections.Counter(); fonts = set()
            for pg, mc, _, _ in self.refs(e):
                s, f = self.mc_stats(pg, mc)
                st.update(s); fonts |= f
            mathy = any(re.search(r'Math|CMSY|CMEX|LMSy|LMEx|Symbol|CMMI', f) for f in fonts)
            if st['xobj'] or st['path'] >= CHART_MIN_PATHS:
                kind = 'chart'
            elif mathy and st['text']:
                kind = 'formula'
            else:
                kind = 'text'
            out.append((e, parent, kind, dict(st)))
        return out

    def fix_chart(self, e, parent, alt):
        '''Give a chart its approved alt text, and move out what isn't the chart: code text at the
        start of the chart's marked content is split off, and text-only content becomes /P tags
        before or after the chart, in content order.'''
        refs = self.refs(e)
        before, after, chart_seen = [], [], False
        for pg, mc, kid, owner in refs:
            st, _ = self.mc_stats(pg, mc)
            drawn = st['xobj'] or st['path'] >= CHART_MIN_PATHS
            if drawn:
                new = self.split_leading_text(pg, mc)
                if new is not None:
                    before.append((pg, new))
                    self.log.append(f'  split code text off page {pg + 1} MCID {mc} -> new MCID {new}')
                chart_seen = True
            elif st['text'] or not st:
                # text-only content inside the figure: move it out
                def same(k):
                    if isinstance(k, int):
                        return int(k) == mc
                    return isinstance(k, Dictionary) and k.get('/Type') == '/MCR' and int(k.MCID) == mc
                self.set_kids(owner, [k for k in self.kids(owner) if not same(k)])
                (after if chart_seen else before).append((pg, mc))
        # one /P per moved item, in content order
        for pg, m in before:
            self.insert_sibling(e, parent, self.new_elem('/P', parent, pg, [m]), after=False)
        anchor = e
        for pg, m in after:
            p_el = self.new_elem('/P', parent, pg, [m])
            self.insert_sibling(anchor, parent, p_el, after=True)
            anchor = p_el
        if before or after:
            self.log.append(f'  moved {len(before)} text item(s) before and {len(after)} after the chart into /P')
        e.Alt = pikepdf.String(alt)

    def spans(self, cell, *keys):
        '''Whether a table cell covers more than one row or column (or one of keys, if given).'''
        a = cell.get('/A')
        return any(int(x.get(k, 1)) > 1 for x in (a if isinstance(a, Array) else [a])
                   if isinstance(x, Dictionary) for k in keys or ('/RowSpan', '/ColSpan'))

    def fix_table(self, t):
        '''A real table (modelsummary) kept as a table. Autotag leaves out empty cells (the corner, a
        coefficient a model doesn't have), which shifts every later cell in that row one column left.
        Put each cell in the column whose center is nearest, fill gaps with empty cells, then make
        the first row column headers and the first column row headers. A table with a heading
        over several columns, or another cell merged that way, is left as it was, and the log says
        so: filling its gaps would break the heading. A row's label over two rows is not one.'''
        if self._pos is None: self._pos = self.char_positions(self.path)
        rows = []
        def collect(e):
            for c in self.kids(e):
                if self.is_elem(c):
                    if str(c.S) == '/TR':
                        rows.append(c)
                    elif str(c.S) in ('/THead', '/TBody', '/TFoot'):
                        collect(c)
        collect(t)
        tpg = self.pidx.get(t.Pg.objgen) if '/Pg' in t else None
        rpg = {r.objgen: (self.pidx.get(r.Pg.objgen, tpg) if '/Pg' in r else tpg) for r in rows}
        def center(c, r):
            xs = [x for pg, mc, _, _ in self.refs(c, rpg[r.objgen])
                  for (_, _, x, ch) in self._pos.get((pg, mc), []) if ch.strip()]
            return (min(xs) + max(xs)) / 2 if xs else None
        # a row's label over two rows (an estimate, and the interval under it) is fine to fill
        merged = [c for r in rows for j, c in enumerate(x for x in self.kids(r) if self.is_elem(x))
                  if self.spans(c, '/ColSpan') or j and self.spans(c, '/RowSpan')]
        if merged:
            where = f'page {tpg + 1}: ' if tpg is not None else ''
            self.log.append(f'  LOOK: {where}a table with merged cells, such as '
                            f'{self.text(merged[0]).strip()[:40]!r}, is left as Autotag tagged it. '
                            'Check its rows and header cells by hand, in Acrobat')
            return
        cells = [[c for c in self.kids(r) if self.is_elem(c) and str(c.S) in ('/TH', '/TD')] for r in rows]
        ncols = max(len(cs) for cs in cells)
        full = [cs for cs in cells if len(cs) == ncols]
        full_rows = [r for r, cs in zip(rows, cells) if len(cs) == ncols]
        cols = []
        for j in range(ncols):
            xs = [x for x in (center(cs[j], r) for r, cs in zip(full_rows, full)) if x is not None]
            cols.append(sum(xs) / len(xs) if xs else None)
        filled = 0
        for i, (r, cs) in enumerate(zip(rows, cells)):
            if len(cs) < ncols:
                slots = [None] * ncols
                for c in cs:
                    x = center(c, r)
                    free = [j for j in range(ncols) if slots[j] is None]
                    near = [j for j in free if cols[j] is not None]
                    j = min(near, key=lambda j: abs(cols[j] - x)) if x is not None and near else free[0]
                    slots[j] = c
                for j in range(ncols):
                    if slots[j] is None:
                        slots[j] = self.pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.TD, P=r))
                        filled += 1
                others = [k for k in self.kids(r) if not (self.is_elem(k) and str(k.S) in ('/TH', '/TD'))]
                self.set_kids(r, others + slots)
                cs = slots
            for j, c in enumerate(cs):
                empty = not self.refs(c, rpg[r.objgen])
                if (i == 0 or j == 0) and not (i == 0 and j == 0 and empty):
                    c.S = Name.TH
                    c.A = Dictionary(O=Name.Table, Scope=Name.Column if i == 0 else Name.Row)
                else:
                    c.S = Name.TD
                    if '/A' in c:
                        del c['/A']
        self.log.append(f'table kept: {len(rows)} rows x {ncols} columns, {filled} empty cells restored; '
                        f'header row: {norm(self.text(rows[0]))[:40] if rows else ""}')

    def neutralize(self, e, inline):
        '''Retag a code or console block, and everything in it, as plain text: list, table and
        aside tags become /Div or /P (or /Span inside a line), so the block reads as text, as in
        the knitted HTML.'''
        s = str(e.S)
        if s in CONV:
            if inline:
                e.S = Name.Span
            else:
                block_kids = any(self.is_elem(k) and str(k.S) in BLOCK for k in self.kids(e))
                e.S = Name.Div if block_kids else Name.P
            if '/A' in e:
                del e['/A']
        child_inline = inline or str(e.S) in INLINE
        for k in self.kids(e):
            if self.is_elem(k):
                self.neutralize(k, child_inline)

    def run(self, cfg):
        '''
        Primary function: the corrections, in order. Changes the open PDF (main() saves it).
          - every /Figure sorted into a chart (an image or many paths), a display equation (math
            fonts) or misfiled text; their numbers must match the config's lists;
          - charts: code text Autotag put inside the chart split off, text-only content moved to
            a /P beside it, the approved alt text written (fix_chart());
          - equations: /Figure becomes /Formula, with the approved reading as its alt text;
          - misfiled text: /Figure becomes /P;
          - code blocks (/Aside) and console output tagged as tables or lists retagged as text
            (neutralize()), except the real lists and tables the config names (fix_table());
          - headings checked against the config, retagged or split where possible, the rest
            reported (check_headings());
          - sentence fragments put back (merge_fragment()); page numbers and other content no tag
            owns made artifacts, stopping at any that isn't furniture (artifact_orphans()); empty
            tags removed (drop_empty()).
        '''
        # Sort the figures, and check there is an approved text for each.
        figs = self.classify_figures()
        charts = [f for f in figs if f[2] == 'chart']
        formulas = [f for f in figs if f[2] == 'formula']
        texts = [f for f in figs if f[2] == 'text']
        self.log.append(f'Figures: {len(figs)} = {len(charts)} charts, {len(formulas)} equations, {len(texts)} misfiled text')
        # The counts must match, or an approved text would land on the wrong figure. (A raise, not
        # an assert: Python run with -O skips asserts.)
        if len(charts) != len(cfg['chart_alts']):
            raise SystemExit(f"{len(charts)} charts found, {len(cfg['chart_alts'])} alt texts in the config; nothing written")
        if len(formulas) != len(cfg['formula_alts']):
            raise SystemExit(f"{len(formulas)} equations found, {len(cfg['formula_alts'])} alt texts in the config; nothing written")
        for (e, parent, _, st), alt in zip(charts, cfg['chart_alts']):
            self.log.append(f'chart {st}: {alt[:60]}...')
            self.fix_chart(e, parent, alt)
        for (e, parent, _, _), alt in zip(formulas, cfg['formula_alts']):
            e.S = Name.Formula
            e.Alt = pikepdf.String(alt)
        for e, parent, _, _ in texts:
            e.S = Name.P
        # Code blocks and console output: retag as text, except the real lists and tables named.
        keep = cfg.get('keep_lists', [])
        keep_t = cfg.get('keep_tables', [])
        kept_tables = []
        n = collections.Counter()
        for e, parent in list(self.elems()):
            s = str(e.S)
            console_note = s == '/Footnote' and self.text(e).lstrip().startswith('##')  # R output Autotag took for a footnote
            if s == '/Aside' or console_note or (s in ('/Table', '/L') and str(parent.S) in ('/Document', '/Div', '/Sect')):
                if s == '/L' and any(norm(k) in norm(self.text(e)) for k in keep):
                    continue
                if s == '/Table' and not self.text(e).lstrip().startswith('##') \
                        and any(norm(k) in norm(self.text(e)) for k in keep_t):   # ##: R's output
                    kept_tables.append(e)
                    continue
                n[s] += 1
                self.neutralize(e, inline=False)
        self.log.append(f'Code and console blocks retagged as text: {dict(n)}')
        for t in kept_tables:
            self.fix_table(t)
        self.check_headings(cfg['headings'])
        for frag, target in cfg.get('merge_fragments', []):
            self.merge_fragment(frag, target)
        self.artifact_orphans(cfg.get('skip_text', []))
        self.drop_empty()

    def text(self, e):
        '''A tag's text, decoded from each piece of its marked content (rough: no spacing).'''
        out = []
        cache = {}
        for pg, mc, _, _ in self.refs(e):
            if pg not in cache:
                cache[pg] = self.ops(pg)
            ops = cache[pg]
            span = self.mc_span(ops, mc)
            if not span:
                continue
            for operands, op in ops[span[0] + 1:span[1]]:
                if str(op) == 'Tj':
                    out.append(bytes(operands[0]).decode('latin-1'))
                elif str(op) == 'TJ':
                    for x in operands[0]:
                        if isinstance(x, pikepdf.String):
                            out.append(bytes(x).decode('latin-1'))
        return ''.join(out)

    def check_headings(self, headings):
        '''Each heading in the config tagged at its level: a heading at the wrong level is
        retagged; one tagged as a paragraph becomes a heading; one sharing a tag with the text after
        it is split off (split_heading()); anything else is reported for fixing by hand.'''
        found = {}
        for e, _ in self.elems():
            s = str(e.S)
            if re.match(r'/H\d$', s):
                found.setdefault(norm(self.text(e)), []).append((s, e))
        allp = None
        for level, titles in headings.items():
            for t in titles:
                hit = found.get(norm(t))
                if hit:
                    for s, e in hit:
                        if s != f'/H{level}':
                            e.S = Name(f'/H{level}')
                            self.log.append(f'  heading {t!r}: {s} -> /H{level}')
                    continue
                # tagged as something else?
                if allp is None:
                    allp = [(norm(self.text(e)), e) for e, _ in self.elems() if str(e.S) in ('/P', '/Span')]
                cand = [e for tx, e in allp if tx == norm(t)]
                pref = [e for tx, e in allp if tx.startswith(norm(t)) and tx != norm(t)]
                if len(cand) == 1:
                    cand[0].S = Name(f'/H{level}')
                    self.log.append(f'  heading {t!r}: /P -> /H{level}')
                elif len(pref) == 1 and self.split_heading(pref[0], self.parent_of(pref[0]), t, level):
                    self.log.append(f'  heading {t!r}: split from the text after it -> /H{level}')
                    allp = None
                else:
                    self.log.append(f'  HEADING NOT FIXABLE AUTOMATICALLY: {t!r} (H{level}); shares a tag with other text')


    def merge_fragment(self, frag, target):
        '''Autotag sometimes splits the start of a sentence off into its own /P, placed after the
        rest. Put it back at the front of the paragraph it belongs to (target: that paragraph's
        start).'''
        ps = [(e, p) for e, p in self.elems() if str(e.S) == '/P']
        fr = [(e, p) for e, p in ps if norm(self.text(e)) == norm(frag)]
        tg = [(e, p) for e, p in ps if norm(self.text(e)).startswith(norm(target))]
        if len(fr) != 1 or len(tg) != 1:
            self.log.append(f'  FRAGMENT NOT MERGED: {frag!r} ({len(fr)} found) -> {target!r} ({len(tg)} found)')
            return
        (fe, fp), (te, _) = fr[0], tg[0]
        moved = []
        for pg, mc, kid, owner in self.refs(fe):
            if isinstance(kid, int) and ('/Pg' not in te or te.Pg.objgen != self.pdf.pages[pg].obj.objgen):
                kid = Dictionary(Type=Name.MCR, MCID=mc, Pg=self.pdf.pages[pg].obj)
            moved.append(kid)
            self.pt_array(self.pdf.pages[pg])[mc] = te
        self.set_kids(te, moved + self.kids(te))
        self.set_kids(fp, [k for k in self.kids(fp) if not (self.is_elem(k) and k.objgen == fe.objgen)])
        self.log.append(f'  merged fragment {frag!r} into the start of {target!r}...')

    def is_page_number(self, pidx, mcid):
        '''Whether a piece of marked content is a page number: digits alone on their line, in the
        page's top or bottom margin, with nothing beyond them. A number anywhere else is content (a
        count in R's output, an answer), whatever the page.'''
        if self._pos is None: self._pos = self.char_positions(self.path)
        mine = [c for c in self._pos.get((pidx, mcid), []) if c[3].strip()]
        if not mine or not ''.join(c[3] for c in mine).isdigit(): return False
        box = self.pdf.pages[pidx].mediabox
        height = float(box[3]) - float(box[1])
        middle = lambda c: (c[0] + c[1]) / 2
        at = middle(mine[0])
        others = [middle(c) for (pg, m), cs in self._pos.items() if pg == pidx and m != mcid
                  for c in cs if c[3].strip()]
        if at > height * (1 - MARGIN): return not any(y > at - 6 for y in others)
        if at < height * MARGIN: return not any(y < at + 6 for y in others)
        return False

    def artifact_orphans(self, skip=()):
        '''Marked content that no tag owns becomes an artifact, so it is neither read nor flagged,
        if it is page furniture: blank, a page number (is_page_number()), or text listed in skip
        (the config's skip_text). Anything else is content a listener would lose without a word, so
        this stops, naming each piece by page and MCID; nothing is written.'''
        n = 0; lost = []
        skip = {norm(t) for t in skip}
        for i, page in enumerate(self.pdf.pages):
            arr = self.pt_array(page)
            ops = self.ops(i); changed = False
            for j, (operands, op) in enumerate(ops):
                if str(op) == 'BDC' and isinstance(operands[1], Dictionary) and '/MCID' in operands[1]:
                    m = int(operands[1].MCID)
                    if m >= len(arr) or not isinstance(arr[m], Dictionary):
                        txt = self.text_of_mcid(i, m).strip()
                        number = txt.isdigit() and self.is_page_number(i, m)
                        if txt and not number and norm(txt) not in skip:
                            lost.append(f'page {i + 1}, MCID {m}: {txt[:60]!r}'); continue
                        paths, images = self.drawn(ops, m)
                        if not txt and (images or paths >= CHART_MIN_PATHS):
                            lost.append(f'page {i + 1}, MCID {m}: a picture or drawing'); continue
                        props = Dictionary(Type=Name.Pagination) if number else Dictionary()
                        ops[j] = pikepdf.ContentStreamInstruction([Name.Artifact, props], pikepdf.Operator('BDC'))
                        changed = True; n += 1
            if changed:
                page.Contents = self.pdf.make_stream(pikepdf.unparse_content_stream(ops))
        if lost:
            raise SystemExit('content that no tag holds, so a screen reader would skip it:\n  '
                             + '\n  '.join(lost) + '\nTag it in Acrobat, or list text that is '
                             'right to skip (a running head) under "skip_text" in the config; '
                             'nothing written')
        self.log.append(f'Untagged marked content made artifacts: {n}')

    def drawn(self, ops, mcid):
        '''(path operators, images) that one piece of marked content draws.'''
        span = self.mc_span(ops, mcid)
        inside = [str(o[1]) for o in ops[span[0] + 1:span[1]]] if span else []
        images = ('Do', 'BI', 'INLINE IMAGE')
        return sum(o in PATH_OPS for o in inside), sum(o in images for o in inside)


    # ---------- reading order inside code blocks ----------
    def char_positions(self, path):
        '''{(page, MCID): [(top, bottom, left, character), ...]}, each character's place on the page,
        in content order (from pdfplumber).'''
        import pdfplumber, logging
        logging.getLogger('pdfminer').setLevel(logging.ERROR)
        pos = {}
        with pdfplumber.open(path) as pl:
            for i, pg in enumerate(pl.pages):
                for c in pg.chars:
                    if c.get('mcid') is not None:
                        pos.setdefault((i, c['mcid']), []).append((c['top'], c['bottom'], c['x0'], c['text']))
        return pos

    def skipped_text(self, path, skip=()):
        '''[(page from 1, text)], a line at a time, for text marked as decoration (an artifact) in
        the body of a page, away from its top and bottom margins. Autotag sometimes marks a line of
        code or output that way, and a screen reader then skips it. Text listed in skip (the
        config's skip_text) is left out, and so are the pieces large brackets are drawn from.'''
        import pdfplumber
        skip = {norm(t) for t in skip}; out = []
        with pdfplumber.open(path) as pl:
            for i, pg in enumerate(pl.pages, 1):
                lines = collections.defaultdict(list)
                for c in pg.chars:
                    if c.get('tag') == 'Artifact' and c['text'].strip() \
                            and MARGIN < c['top'] / pg.height < 1 - MARGIN:
                        lines[round(c['top'])].append((c['x0'], c['text']))
                for _, line in sorted(lines.items()):
                    text = ''.join(t for _, t in sorted(line))
                    if norm(text) in skip and norm(text): continue
                    if any(not '\ue000' <= ch <= '\uf8ff' for ch in text): out.append((i, text))
        return out

    def leaf_refs(self, e, pg=None):
        '''[(page, MCID)] under e in reading order, skipping figures and formulas (their content
        is read as their alt text, not in order).'''
        if '/Pg' in e:
            pg = self.pidx[e.Pg.objgen]
        out = []
        if str(e.get('/S', '')) in ('/Figure', '/Formula'):
            return out
        for k in self.kids(e):
            if self.is_elem(k):
                out += self.leaf_refs(k, pg)
            elif isinstance(k, Dictionary) and k.get('/Type') == '/MCR':
                out.append((self.pidx[k.Pg.objgen] if '/Pg' in k else pg, int(k.MCID)))
            elif isinstance(k, int):
                out.append((pg, int(k)))
        return out

    def backward_jumps(self, pos):
        '''Pairs of consecutive pieces of marked content (in reading order, on one page) where the
        second starts above the first, or to its left on the same line: places where a screen
        reader would jump back.'''
        keys = [k for k in self.leaf_refs(self.root) if k in pos and ''.join(c[3] for c in pos[k]).strip()]
        bad = []
        for a, b in zip(keys, keys[1:]):
            if a[0] != b[0]:
                continue
            la = [c for c in pos[a] if c[3].strip()][-1]
            fb = [c for c in pos[b] if c[3].strip()][0]
            mid_a, mid_b = (la[0] + la[1]) / 2, (fb[0] + fb[1]) / 2
            if fb[1] < la[0] - 1 or (abs(mid_a - mid_b) < 3 and fb[2] < la[2] - 1):
                bad.append((a, b))
        return bad

    def block_of(self, page_mcid):
        '''The top-level tag (a kid of /Document) whose content includes page_mcid, and /Document.'''
        doc = self.kids(self.root)[0]
        for k in self.kids(doc):
            if self.is_elem(k) and page_mcid in self.leaf_refs(k):
                return k, doc
        return None, None

    def rebuild_lines(self, block, pos):
        '''Rebuild a block as one /P per printed line, in visual order (top to bottom, then left to
        right), so a code block reads in the order it is printed.'''
        refs = self.leaf_refs(block)
        items = []
        for pg, mc in refs:
            cs = [c for c in pos.get((pg, mc), []) if c[3].strip()] or pos.get((pg, mc), [])
            if not cs:
                continue
            items.append((pg, (cs[0][0] + cs[0][1]) / 2, cs[0][2], mc))
        items.sort(key=lambda t: (t[0], round(t[1] / 3), t[2]))
        lines = []
        for it in items:
            if lines and lines[-1][-1][0] == it[0] and abs(lines[-1][-1][1] - it[1]) < 3:
                lines[-1].append(it)
            else:
                lines.append([it])
        kids = []
        for ln in lines:
            pg = ln[0][0]
            kids.append(self.new_elem('/P', block, pg, [m for _, _, _, m in sorted(ln, key=lambda t: t[2])]))
        block.S = Name.Div
        if '/Pg' in block:
            del block['/Pg']
        self.set_kids(block, kids)
        self.log.append(f'  code block rebuilt as {len(kids)} lines in visual order')

    def drop_empty(self):
        '''Remove tags left with no content, except figures, formulas and table cells (an empty
        cell holds its table's columns in place).'''
        n = 0
        changed = True
        while changed:
            changed = False
            for e, parent in list(self.elems()):
                # empty table cells hold a table's columns in place: keep them
                if parent is not None and not self.kids(e) and str(e.S) not in ('/Figure', '/Formula', '/TD', '/TH'):
                    self.set_kids(parent, [k for k in self.kids(parent) if not (self.is_elem(k) and k.objgen == e.objgen)])
                    n += 1; changed = True
        self.log.append(f'Empty elements removed: {n}')

    def parent_of(self, e):
        '''A tag's parent tag.'''
        return e.P

    def audit(self):
        '''How many tags of each kind the PDF has, for the before-and-after counts.'''
        c = collections.Counter(str(e.S) for e, _ in self.elems())
        return dict(c)


TEMP_PDFS = []

def temp_pdf():
    '''A new, empty temporary .pdf path (made safely, without a race), removed by remove_temp_pdfs().'''
    fd, path = tempfile.mkstemp(suffix='.pdf'); os.close(fd)
    TEMP_PDFS.append(path)
    return path

def remove_temp_pdfs():
    '''Remove the temporary .pdf files temp_pdf() made; one still open elsewhere is left.'''
    while TEMP_PDFS:
        try: os.remove(TEMP_PDFS.pop())
        except OSError: pass

def refuse_existing(out):
    '''Stop before writing over a file.'''
    if os.path.exists(out): sys.exit(f'{out} exists; refusing to overwrite')

def main():
    '''Run the corrections, then rebuild any code block whose reading order still jumps back (up
    to three rounds), and save. With --dry-run, print the corrections without saving.'''
    if len(sys.argv) < 4 or {'-h', '--help'} & set(sys.argv[1:]):
        sys.exit('usage: python3 remediate_rmd_pdf.py in.pdf out.pdf config.json [--dry-run]\n'
                 'Usually run by rmd_pdf.py fix, which runs every pass in order: '
                 'python3 rmd_pdf.py fix --help')
    src, dst, cfgp = sys.argv[1:4]
    if '--dry-run' not in sys.argv: refuse_existing(dst)
    with open(cfgp, encoding='utf-8') as fh: cfg = json.load(fh)
    f = Fixer(src)
    before = f.audit()
    f.run(cfg)
    print('\n'.join(f.log))
    print('before:', before)
    print('after: ', f.audit())
    if '--dry-run' in sys.argv:
        return
    tmp = temp_pdf()
    f.pdf.save(tmp)
    # Rebuild the blocks that still hold a reading-order jump, and look again.
    for _ in range(3):
        g = Fixer(tmp)
        pos = g.char_positions(tmp)
        bad = g.backward_jumps(pos)
        if not bad:
            break
        blocks = {}
        for a, b in bad:
            blk, _ = g.block_of(a)
            if blk is not None:
                blocks[blk.objgen] = blk
        g.log = []
        for blk in blocks.values():
            g.rebuild_lines(blk, pos)
        print('\n'.join(g.log))
        tmp = temp_pdf(); g.pdf.save(tmp)
    final = Fixer(tmp)
    left = final.backward_jumps(final.char_positions(tmp))
    print('reading-order jumps left:', len(left))
    final.pdf.save(dst)
    print('saved', dst)
    remove_temp_pdfs()


if __name__ == '__main__':
    main()
