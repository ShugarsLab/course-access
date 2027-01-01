#!/usr/bin/env python3
'''
fix_tags.py -- correct the tags of a PDF that already has some, from a list of fixes. Experimental.

Acrobat's Autotag gives a reading most of its tags, and gets some of them wrong: an author's name as
a heading, headings a level off, a sideways table with its cells scrambled, running heads in no tag.
This drafts the list of fixes, you check it, and this makes them. What is drawn never changes.

Usage:
    python3 fix_tags.py list reading.pdf [--full]               # every tag: page, kind, first words
    python3 fix_tags.py draft reading.pdf -o fixes.json         # a list of fixes to check
    python3 fix_tags.py marks reading.pdf 8 [--turned]         # the text on page 8, and where it is
    python3 fix_tags.py table reading.pdf 8 [--turned]          # a table's lines, drafted
    python3 fix_tags.py fix reading.pdf fixes.json --original download.pdf -o new.pdf
                                                                # make the fixes

fixes.json has "title", "lang", "to_check" and "fixes".

"to_check" is what draft wasn't sure of. Look at each one on the page, correct the fix it is about,
and delete it: fix makes nothing while any is left. It can't tell a logo from a picture that
matters, or an author's name from a section, so this is the part that needs a person or an assistant
that can see the page.

"fixes" is a list, done in order. Each finds tags by "is" (the kind of tag), "page", "starts" (its
first words), "matches" (a pattern for all its words), "has_alt", "under" (the kind of tag it is
in) and "nth" (the 2nd of those found). "count" is how many there should be: 1 unless it says so, or
"any". If there are more or fewer, nothing is saved. What to do with them:

    "tag": "H2"              make it this kind of tag
    "alt": "words"           describe it
    "caption": true          give a figure's caption, which is in the figure, a tag of its own
    "artifact": true         a running head, a logo or an ornament: a screen reader skips it
    "after": {...}           move it after the tag that this finds
    "out": true              it is inside a paragraph: move it to just after that paragraph
    "join": true             join it to the tag before it
    "no_dots": true          a line of a contents list: read it without the row of dots
    "scope": "Column"        the direction of a table header; what else the cell says stays
    "row_headers": true      make the first cell of each row a header
    "plain": true            a table that isn't one: each row becomes a paragraph
    "table": {...}           build a table again, as below

"table" builds rows and cells from where the text is, for a table whose tags are wrong or that has
none. "cols" and "rows" are the lines between the columns and between the rows, in the positions
marks prints; the table command drafts them. "header_rows" and "header_cols" say how many are
headers, or list the rows. "spans" lists the cells that cover several, as [row, column, rows,
columns], from 1. "caption" is a line above which the text is the caption. "hanging": true gives
each entry with a hanging indent its own paragraph. "turned": true is for a table printed sideways.
Text that crosses a line, an empty row and an empty column each stop it. For a table with no tag of
its own, find the first of its tags, and "to": {...} finds the last.

Three fixes find no tag:

    {"orphans": true}        text marked on the page but in no tag is made a running head. It stops
                             at any that isn't at the edge of the page, or that doesn't repeat from
                             page to page, since that may be part of the reading. "also" lists more
                             to skip, by their words. draft lists what this will skip
    {"loose": "words", "page": 1, "tag": "P", "before": {...}}
                             gives such text a tag, before the tag that this finds
    {"whole_page": 1}        gives a page with no tags, such as a publisher's cover, a paragraph for
                             each block of text. It stops at words that are part of a drawing

"--original" is the file as downloaded, before Autotag. If its publisher tagged it, give that same
file twice. Autotag can damage the words stored under a page that still looks right: in one chapter,
"define" became "defne" wherever the letters f and i were printed as one. So fix first compares
the letters, numbers and minus signs of each page with the original's. It ignores their order,
spaces and other hyphens. If some differ, it puts back the original's table of letters for each
font, and stops if that doesn't mend them.

Afterward, empty tags are removed, headings become the bookmarks, and the title shows in the window.
Then it checks its work: every page's picture and letters are the same as before, and all the text
is in one tag, or skipped on purpose. If a check fails, no file is kept. It refuses a file where two
drawings on a page number their text the same way, since it can't tell them apart.

It doesn't write a description, read the page aloud, or tag a file from nothing: use Autotag for
that. Then run pdf_audit.py --check, and compare_reading_text.py on the original and the new file,
which compares the words themselves, in order. Needs pikepdf, pdfplumber and poppler's pdftoppm.
'''
import argparse, collections, filecmp, glob, json, os, re, shutil, subprocess, sys, tempfile
import unicodedata

try:
    import pdfplumber, pdfplumber.page, pikepdf
    from pikepdf import Array, Dictionary, Name, Operator
except ImportError:
    sys.exit('fix_tags.py needs pikepdf and pdfplumber: python3 -m pip install -r '
             'tools/requirements.txt')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml
from alt_audit import classify
from pdf_audit import LANGUAGE, spaced

EDGE = 0.17                     # how much of a page's height or width counts as its edge
HEADING = re.compile(r'H([1-6])?|Title')

FINDS = {'is', 'page', 'starts', 'matches', 'has_alt', 'under', 'nth', 'count'}
DOES = {'tag', 'alt', 'caption', 'artifact', 'after', 'out', 'join', 'no_dots', 'scope',
        'row_headers', 'plain', 'table', 'to'}
ALONE = {'orphans': {'also'}, 'loose': {'page', 'tag', 'before'}, 'whole_page': set()}


class Marks(pdfplumber.page.PDFPageAggregatorWithMarkedContent):
    '''pdfplumber forgets the mark a letter is in after a mark inside it ends. This keeps count.'''
    def begin_tag(self, tag, props=None):
        self.stack = getattr(self, 'stack', []) + [(self.cur_tag, self.cur_mcid)]
        name = str(tag.name)
        if name == 'Artifact': self.cur_tag, self.cur_mcid = 'Artifact', None
        elif isinstance(props, dict) and 'MCID' in props:
            self.cur_tag, self.cur_mcid = name, props['MCID']
        elif not self.cur_tag: self.cur_tag = None if name in ('Span', 'OC') else name

    def end_tag(self):
        if getattr(self, 'stack', None): self.cur_tag, self.cur_mcid = self.stack.pop()


pdfplumber.page.PDFPageAggregatorWithMarkedContent = Marks


def is_tag(x): return isinstance(x, Dictionary) and '/S' in x


def kids(x):
    k = x.get('/K')
    return [] if k is None else list(k) if isinstance(k, Array) else [k]


def kind(x): return str(x.S)[1:]


class Pdf:
    '''A tagged PDF. A piece of text is named by its mark: (page counted from 0, number).'''
    def __init__(self, path):
        self.f = pikepdf.open(path)
        if self.f.Root.get('/StructTreeRoot') is None:
            sys.exit(f'{path} has no tags; run Acrobat\'s Autotag on it first. If these are '
                     'slides, ask for the deck before that (guide/slide-pdf.md)')
        self.root = self.f.Root.StructTreeRoot
        self.pages = {p.objgen: i for i, p in enumerate(self.f.pages)}
        self.box, self.size = {}, {}
        self.chars = collections.defaultdict(list)          # each mark's letters
        self.loose = collections.defaultdict(str)           # text in no mark, by page from 1
        self.in_forms = set()
        with pdfplumber.open(path) as p:
            for i, page in enumerate(p.pages):
                self.size[i] = (float(page.width), float(page.height))
                for c in page.chars:
                    if c.get('mcid') is not None: self.add(i, c)
                    elif c.get('tag') != 'Artifact' and c['text'].strip():
                        self.loose[i + 1] += c['text']
        self.text = {m: ''.join(c['text'] for c in cs) for m, cs in self.chars.items()}

    def add(self, i, c):
        m = i, c['mcid']
        self.chars[m].append(c)
        if c['text'].strip():
            b = self.box.setdefault(m, [9999, 9999, -9999, -9999])
            b[:] = [min(b[0], c['x0']), min(b[1], c['top']),
                    max(b[2], c['x1']), max(b[3], c['bottom'])]

    # ---- reading the tags
    def marks(self, x, page=None):
        '''The marks under a tag, in order; a link or a form counts as (page, None).'''
        if isinstance(x, int): return [(page, int(x))]
        if not isinstance(x, Dictionary): return []
        if '/Pg' in x: page = self.pages.get(x.Pg.objgen, page)
        if not is_tag(x): return [(page, int(x.MCID))] if '/MCID' in x else [(page, None)]
        return [m for k in kids(x) for m in self.marks(k, page)]

    def all(self):
        '''(depth, tag, the tag it is in) for every tag, in reading order.'''
        def walk(x, d, up):
            if is_tag(x):
                yield d, x, up
                for k in kids(x): yield from walk(k, d + 1, x)
        for k in kids(self.root): yield from walk(k, 0, self.root)

    def tree(self):
        '''Every mark that a tag holds, as many times as one does.'''
        return collections.Counter(m for k in kids(self.root) for m in self.marks(k))

    def words(self, x):
        '''A tag's text. Many publishers store no spaces, so a gap counts as one.'''
        return ' '.join(spaced([c for m in self.marks(x) for c in self.chars.get(m, [])]).split())

    def says(self, m): return ' '.join(spaced(self.chars.get(m, [])).split())

    def page_of(self, x):
        '''The page a tag starts on, from 1.'''
        m = self.marks(x)
        return m[0][0] + 1 if m and m[0][0] is not None else None

    def find(self, q):
        '''The tags a fix is about: [(tag, the tag it is in)].'''
        same = lambda a, b: re.sub(r'\s+', '', a) == re.sub(r'\s+', '', b)
        out = []
        for _, x, up in self.all():
            if 'is' in q and kind(x) != q['is']: continue
            if 'under' in q and str(up.get('/S')) != '/' + q['under']: continue
            if 'page' in q and self.page_of(x) != q['page']: continue
            if 'has_alt' in q and str(x.get('/Alt', '')) != q['has_alt']: continue
            if 'starts' in q:                       # spaces aside: they may not be stored
                n = len(re.sub(r'\s+', '', q['starts']))
                if not same(re.sub(r'\s+', '', self.words(x))[:n], q['starts']): continue
            if 'matches' in q and not re.fullmatch(q['matches'], self.words(x)): continue
            out.append((x, up))
        if 'nth' in q: out = out[q['nth'] - 1:q['nth']]
        if q.get('count') != 'any' and len(out) != q.get('count', 1):
            sys.exit(f'{len(out)} tags found, not {q.get("count", 1)}: {q}')
        return out

    def place(self, m, turned=False):
        '''Where a mark's text is: (left, top, right, bottom). Text printed sideways, to be read
        with the page's right side up, is given as it is read.'''
        x0, top, x1, bottom = self.box[m]
        high = self.size[m[0]][1]
        return (high - bottom, x0, high - top, x1) if turned else (x0, top, x1, bottom)

    def running(self, marks):
        '''Which pieces of text are running heads: the same on three pages or more, page numbers
        aside, or numbers that count up with the pages, and at the edge of the page. Anything else
        may be the reading's: "Hypothesis 1", "Hypothesis 2".'''
        even = lambda s: re.sub(r'\b[ivxl]+\b', '#', re.sub(r'\d+', '#', s))
        seen, steps = collections.defaultdict(set), collections.defaultdict(set)
        for page, n in marks:
            s = self.text[page, n].strip()
            seen[s].add(page); seen[even(s)].add(page)
            if s.isdigit(): steps[int(s) - page].add(page)
        out = set()
        for m in marks:
            s = self.text[m].strip()
            if not s or self.at_edge(m) and (
                    len(seen[s]) > 2 or not s.isdigit() and len(seen[even(s)]) > 2
                    or s.isdigit() and len(steps[int(s) - m[0]]) > 2): out.add(m)
        return out

    def at_edge(self, m):
        '''Whether a piece of text is at the top, the foot or the side of its page.'''
        x0, top, x1, bottom = self.box[m]; wide, high = self.size[m[0]]
        return (bottom < EDGE * high or top > (1 - EDGE) * high
                or x1 < EDGE * wide or x0 > (1 - EDGE) * wide)

    def orphans(self, skipped=()):
        '''(running heads, other text) that is marked on the page and in no tag.'''
        tree = self.tree()
        found = [m for m in self.text if m not in tree and m not in skipped]
        heads = self.running(found)
        return heads, [m for m in found if m not in heads]

    # ---- changing them
    def new(self, tag, up, page, marks=()):
        '''A new tag for marks on a page, which then belong to it.'''
        x = self.f.make_indirect(Dictionary(
            Type=Name.StructElem, S=Name('/' + tag), P=up, Pg=self.f.pages[page].obj,
            K=Array(list(marks))))
        if marks:
            index = self.owners()[int(self.f.pages[page].StructParents)]
            for n in marks: index[n] = x
        return x

    def set_kids(self, x, ks): x.K = Array(ks)

    def index(self, up, x):
        return next(i for i, k in enumerate(kids(up))
                    if isinstance(k, Dictionary) and k.objgen == x.objgen)

    def take(self, x, up):
        ks = kids(up); ks.pop(self.index(up, x)); self.set_kids(up, ks)

    def put_after(self, x, spot, up):
        ks = kids(up); ks.insert(self.index(up, spot) + 1, x); self.set_kids(up, ks); x.P = up

    def owners(self):
        '''The file's index from marks to tags: {a page's or drawing's number in it: its entry}.'''
        out = {}
        def walk(t):
            for k in t.get('/Kids', []): walk(k)
            a = t.get('/Nums', [])
            for i in range(0, len(a), 2): out[int(a[i])] = a[i + 1]
        walk(self.root.ParentTree)
        return out

    def streams(self, page):
        '''The marks in each thing drawn on a page: [(the page or a drawing in it, {number})].'''
        out, done = [], set()
        def look(holder, content):
            res = holder.get('/Resources') or {}
            props, found = res.get('/Properties') or {}, set()
            for ins in pikepdf.parse_content_stream(content):
                if str(ins.operator) != 'BDC': continue
                d = ins.operands[1]
                if isinstance(d, Name): d = props.get(str(d))
                if isinstance(d, Dictionary) and '/MCID' in d: found.add(int(d.MCID))
            out.append((content, found))
            for _, form in (res.get('/XObject') or {}).items():     # older pikepdf has no values()
                if form.get('/Subtype') == Name.Form and form.objgen not in done:
                    done.add(form.objgen); look(form, form)
        look(self.f.pages[page].obj, self.f.pages[page])
        return out

    def skip(self, page, numbers):
        '''Mark text on a page as decoration, in the page itself or in a drawing it uses.'''
        numbers, own = set(numbers), self.owners()
        mine = self.streams(page)[0][1] & numbers
        if mine: self.edit_marks(page, lambda n: 'artifact' if n in mine else None)
        for n in mine:
            entry = own[int(self.f.pages[page].StructParents)]
            if n < len(entry): entry[n] = None
        if numbers - mine != self.skip_in_forms(page, numbers - mine, own):
            sys.exit(f'page {page + 1}: a mark was not found')

    def skip_in_forms(self, page, numbers, own):
        '''The same, for text in a drawing that several pages share, such as a footer.'''
        found = set()
        for form, _ in self.streams(page)[1:]:
            ops = []
            for ins in pikepdf.parse_content_stream(form):
                d = ins.operands[1] if str(ins.operator) == 'BDC' else None
                n = int(d.MCID) if isinstance(d, Dictionary) and '/MCID' in d else None
                if n not in numbers: ops.append(ins); continue
                found.add(n); self.in_forms.add((form.objgen, n))
                ops.append(([Name.Artifact], Operator('BMC')))
                if '/StructParents' in form: own[int(form.StructParents)][n] = None
            form.write(pikepdf.unparse_content_stream(ops))
            found |= {n for n in numbers if (form.objgen, n) in self.in_forms}
        return found

    def edit_marks(self, page, change):
        '''Rewrite a page's marks. change(number) gives None, "artifact", or a new number for the
        text inside that mark. Returns how many changed.'''
        p, ops, stack, done = self.f.pages[page], [], [], 0
        props = (p.get('/Resources') or {}).get('/Properties') or {}
        end = ([], Operator('EMC'))
        for ins in pikepdf.parse_content_stream(p):
            op = str(ins.operator)
            if op in ('BDC', 'BMC'):
                d = ins.operands[1] if op == 'BDC' else None
                if isinstance(d, Name): d = props.get(str(d))
                n = int(d.MCID) if isinstance(d, Dictionary) and '/MCID' in d else None
                to = change(n) if n is not None else None
                stack.append((to, ins)); done += to is not None
                ops.append(([Name.Artifact], Operator('BMC')) if to == 'artifact' else ins)
                continue
            if op == 'EMC' and stack: stack.pop()
            to = stack[-1][0] if stack else None
            if isinstance(to, int) and op == 'BT':
                ops += [end, ([Name.Caption, Dictionary(MCID=to)], Operator('BDC')), ins]
            elif isinstance(to, int) and op == 'ET':
                ops += [ins, end, (stack[-1][1].operands, stack[-1][1].operator)]
            else: ops.append(ins)
        p.Contents = self.f.make_stream(pikepdf.unparse_content_stream(ops))
        return done

    def sync_index(self):
        '''Point the file's index at the tag that now holds each mark.'''
        own = self.owners()
        for _, x, _ in self.all():
            page = x.get('/Pg')
            for k in kids(x):
                if is_tag(k): continue
                if isinstance(k, int): place, n = page, int(k)
                elif isinstance(k, Dictionary) and '/MCID' in k:
                    place, n = k.get('/Stm', k.get('/Pg', page)), int(k.MCID)
                else: continue
                if place is None or '/StructParents' not in place: continue
                entry = own.get(int(place.StructParents))
                if entry is not None and n < len(entry): entry[n] = x


# ------------------------------------------------------------- one kind of fix at a time
def whole_page(p, i):
    '''A page with no tags, such as a publisher's cover: a paragraph for each block of text, from
    the top down.'''
    if not 0 <= i < len(p.f.pages): sys.exit(f'there is no page {i + 1}')
    page, f, first, nums = p.f.pages[i], p.f, kids(p.root)[0], p.root.ParentTree
    if not p.loose[i + 1] or '/StructParents' in page: sys.exit(f'page {i + 1} already has tags')
    if '/Nums' not in nums: sys.exit('the tag index has several levels: not supported yet')
    ops, n, end = [], 0, ([], Operator('EMC'))
    for ins in pikepdf.parse_content_stream(page):      # each block of text gets a mark
        op = str(ins.operator)
        if op == 'BT':
            ops += [([Name.P, Dictionary(MCID=n)], Operator('BDC')), ins]; n += 1
        elif op == 'ET': ops += [ins, end]
        elif op == 'Do': ops += [([Name.Artifact], Operator('BMC')), ins, end]     # a picture
        else: ops.append(ins)
    page.Contents = f.make_stream(pikepdf.unparse_content_stream(ops))
    with tempfile.TemporaryDirectory() as tmp:
        f.save(os.path.join(tmp, 'x.pdf'))
        with pdfplumber.open(os.path.join(tmp, 'x.pdf')) as q:
            for c in q.pages[i].chars:
                if c.get('mcid') is not None: p.add(i, c)
    mine = sorted((m for m in p.chars if m[0] == i), key=lambda m: p.box.get(m, [0, 0])[1])
    p.text.update({m: ''.join(c['text'] for c in p.chars[m]) for m in mine})
    letters = lambda t: collections.Counter(''.join(t.split()))
    lost = letters(p.loose[i + 1]) - letters(''.join(p.text[m] for m in mine))
    if lost:
        sys.exit(f'page {i + 1}: some of its words ({sum(lost.values())} letters) are part of a '
                 'drawing, so this can\'t tag them. Run Autotag on a fresh copy, or replace the '
                 'PDF (guide/readings.md, step 2)')
    number = max(int(nums.Nums[j]) for j in range(0, len(nums.Nums), 2)) + 1
    entry, tags = Array([None] * n), {}
    for m in mine:
        if not p.text[m].strip(): continue
        tags[m] = entry[m[1]] = f.make_indirect(Dictionary(
            Type=Name.StructElem, S=Name.P, P=first, Pg=page.obj, K=Array([m[1]])))
    page.StructParents = number
    nums.Nums.append(number); nums.Nums.append(f.make_indirect(entry))
    high = float(page.mediabox[3])
    for a in page.get('/Annots', []):                   # a link goes in the nearest paragraph
        if a.get('/Subtype') != Name.Link or not tags: continue
        mid = high - float(a.Rect[1] + a.Rect[3]) / 2
        near = min(tags, key=lambda m: max(p.box[m][1] - mid, mid - p.box[m][3], 0))
        number += 1
        link = f.make_indirect(Dictionary(
            Type=Name.StructElem, S=Name.Link, P=tags[near], Pg=page.obj,
            K=Array([Dictionary(Type=Name.OBJR, Obj=a, Pg=page.obj)])))
        a.StructParent = number
        nums.Nums.append(number); nums.Nums.append(link); tags[near].K.append(link)
    p.root.ParentTreeNextKey = number + 1
    p.set_kids(first, list(tags.values()) + kids(first)); p.loose.pop(i + 1)


def as_read(p, marks, turned):
    '''The marks of a cell in the order they are read: by line, then from left to right. Each is
    placed by its first letter, since one can run over several lines, and a raised or smaller one
    is still on its line.'''
    def start(m):
        c = next(c for c in p.chars[m] if c['text'].strip())
        high = p.size[m[0]][1]
        if turned: return high - c['bottom'], c['x0'], c['x1']          # left, top, bottom
        return c['x0'], c['top'], c['bottom']
    lines = []                                                  # [top, bottom, [(left, mark)]]
    for left, top, bottom, m in sorted(((*start(m), m) for m in marks), key=lambda x: x[1]):
        on = next((x for x in lines if min(bottom, x[1]) - max(top, x[0])
                   > 0.4 * min(bottom - top, x[1] - x[0])), None)
        if on is None: lines.append([top, bottom, [(left, m)]])
        else: on[2].append((left, m))
    return [m for _, _, ms in sorted(lines, key=lambda x: x[0]) for _, m in sorted(ms)]


def cell_places(p, marks, how):
    '''Which cell each mark is in: ({(row, column): [mark]}, marks of the caption, texts that cross
    a line).'''
    turned = how.get('turned', False)
    covered = covered_cells(how)
    cells, caption, crossing = collections.defaultdict(list), [], []
    for m in dict.fromkeys(marks):
        if m not in p.box: continue
        left, top, right, bottom = p.place(m, turned)
        if bottom <= how.get('caption', -1) + 1: caption.append(m); continue
        a = (sum(e <= top + 1 for e in how['rows']) + 1,
             sum(e <= left + 1 for e in how['cols']) + 1)
        b = (sum(e < bottom - 1 for e in how['rows']) + 1,
             sum(e < right - 1 for e in how['cols']) + 1)
        a, b = covered.get(a, a), covered.get(b, b)
        if a != b: crossing.append(p.says(m)[:60])
        else: cells[a].append(m)
    return cells, caption, crossing


def covered_cells(how):
    '''{(row, column): the spanning cell that covers it}.'''
    return {(i, j): (r, c) for r, c, h, w in how.get('spans', [])
            for i in range(r, r + h) for j in range(c, c + w)}


def rebuild(p, q, x, up):
    '''Build a table's rows and cells again from the lines between them. Returns the marks with
    nothing in them, to skip.'''
    how = q['table']; turned = how.get('turned', False); tags = [x]
    if 'to' in q:
        (last, up2), = p.find(q['to']); ks = kids(up)
        if up2.objgen != up.objgen: sys.exit(f'the first and last tags aren\'t side by side: {q}')
        tags = ks[p.index(up, x):p.index(up, last) + 1]
    marks = [m for y in tags for m in p.marks(y)]
    if any(n is None for _, n in marks): sys.exit(f'the table has a link or a form in it: {q}')
    pages = {a for a, _ in marks}
    if len(pages) != 1: sys.exit(f'the table is on {len(pages)} pages; give one at a time: {q}')
    page, = pages
    cells, caption, crossing = cell_places(p, marks, how)
    if crossing: sys.exit(f'page {page + 1}: text that crosses a line between cells: {crossing}')
    spans = {(r, c): (h, w) for r, c, h, w in how.get('spans', [])}
    covered = covered_cells(how)
    rows, cols = len(how['rows']) + 1, len(how['cols']) + 1
    full = lambda k, i: any(s[k] <= i < s[k] + spans.get(s, (1, 1))[k] for s in cells if cells[s])
    empty = ([f'row {i}' for i in range(1, rows + 1) if not full(0, i)]
             + [f'column {i}' for i in range(1, cols + 1) if not full(1, i)]
             + ['the caption'] * ('caption' in how and not caption))
    if empty:
        sys.exit(f'page {page + 1}: nothing in {", ".join(empty)} of the table; some of its text '
                 'may be in a tag outside it (use "to")')
    in_order = lambda ms: [n for _, n in as_read(p, ms, turned)]
    blank = [m for m in dict.fromkeys(marks) if m not in p.box]     # spaces with nothing in them
    table = p.new('Table', up, page); out = []
    if caption: out.append(p.new('Caption', table, page, in_order(caption)))
    heads, side = how.get('header_rows', 1), how.get('header_cols', 1)
    for i in range(1, rows + 1):
        tr = p.new('TR', table, page); row = []
        top = i in heads if isinstance(heads, list) else i <= heads
        for j in range(1, cols + 1):
            if covered.get((i, j), (i, j)) != (i, j): continue
            h, w = spans.get((i, j), (1, 1))
            ms = cells[i, j]
            is_head = top or j <= side or w == cols    # one across the table heads the rest
            cell = p.new('TH' if is_head else 'TD', tr, page,
                         [] if how.get('hanging') else in_order(ms))
            if how.get('hanging') and ms: hanging(p, cell, page, in_order(ms), turned)
            a = Dictionary(O=Name.Table)
            if h > 1: a.RowSpan = h
            if w > 1: a.ColSpan = w
            if is_head: a.Scope = Name.Column if top else Name.Row
            if len(a) > 1: cell.A = a
            row.append(cell)
        p.set_kids(tr, row); out.append(tr)
    p.set_kids(table, out)
    ks = kids(up); i = p.index(up, x); ks[i:i + len(tags)] = [table]; p.set_kids(up, ks)
    print(f'page {page + 1}: a table of {rows} rows and {cols} columns')
    return blank


def hanging(p, cell, page, numbers, turned):
    '''A paragraph for each entry in a cell, where a line out at the left starts a new one.'''
    left, parts = min(p.place((page, n), turned)[0] for n in numbers), []
    for n in numbers:
        if not parts or p.place((page, n), turned)[0] <= left + 3: parts.append([])
        parts[-1].append(n)
    p.set_kids(cell, [p.new('P', cell, page, part) for part in parts])


def not_a_table(p, x, up, q):
    '''Each row of a table that isn't one becomes a paragraph.'''
    rows = [r for k in kids(x) if is_tag(k)
            for r in ([k] if k.S == Name.TR else [y for y in kids(k) if is_tag(y)])]
    for row in rows:
        ks = [y for cell in kids(row) if is_tag(cell) for y in kids(cell)]
        if any(isinstance(y, int) for y in ks):
            sys.exit(f'text directly in a cell: not supported: {q}')
        for y in ks: y.P = row; y.S = Name.Span
        p.set_kids(row, ks); row.S = Name.P; row.P = up
    ks = kids(up); i = p.index(up, x); ks[i:i + 1] = rows; p.set_kids(up, ks)


def set_scope(cell, scope):
    '''Set a header cell's direction, and keep what else its table attributes say (its spans).'''
    had = cell.get('/A')
    parts = list(had) if isinstance(had, Array) else [] if had is None else [had]
    table = next((a for a in parts if isinstance(a, Dictionary) and a.get('/O') == Name.Table),
                 None)
    if table is not None: table.Scope = Name('/' + scope); return
    parts.append(Dictionary(O=Name.Table, Scope=Name('/' + scope)))
    cell.A = parts[0] if len(parts) == 1 else Array(parts)


def own_caption(p, x, up, q):
    '''A tag of its own for a caption that is inside its figure.'''
    marks = p.marks(x)
    if len(marks) != 1: sys.exit(f'the figure has {len(marks)} pieces, not one: {q}')
    (page, n), = marks
    entry = p.owners()[int(p.f.pages[page].StructParents)]; new = len(entry)
    entry.append(None); caption = p.new('Caption', up, page, [new])
    if p.edit_marks(page, lambda m: new if m == n else None) != 1: sys.exit(f'mark not found: {q}')
    p.put_after(caption, x, up)
    p.text[page, new], p.chars[page, new] = p.text.pop((page, n)), p.chars.pop((page, n))


def move_out(p, x, up, moved):
    '''Move a tag from inside a paragraph to just after it, after any already moved.'''
    above = next(u for _, y, u in p.all() if y.objgen == up.objgen)
    p.take(x, up); last, ks = up, kids(above)
    i = p.index(above, last) + 1
    while i < len(ks) and is_tag(ks[i]) and ks[i].objgen in moved: last = ks[i]; i += 1
    p.put_after(x, last, above); moved.add(x.objgen)


def join(p, x, up, q):
    '''Join a tag to the one before it.'''
    at = p.index(up, x)
    if not at or not is_tag(kids(up)[at - 1]): sys.exit(f'there is no tag before it: {q}')
    before = kids(up)[at - 1]; moved = []
    for k in kids(x):
        if is_tag(k): k.P = before
        elif isinstance(k, int) and '/Pg' in x and x.Pg.objgen != before.get('/Pg', x.Pg).objgen:
            k = Dictionary(Type=Name.MCR, Pg=x.Pg, MCID=int(k))         # it is on another page
        moved.append(k)
    p.set_kids(before, kids(before) + moved); p.take(x, up)


def change(p, q, x, up, skip, moved):
    '''Make one fix to one tag.'''
    if 'table' in q:
        for page, n in rebuild(p, q, x, up): skip[page].add(n)
        return
    if q.get('plain'): not_a_table(p, x, up, q); return
    if 'tag' in q: x.S = Name('/' + q['tag'])
    if q.get('no_dots') and p.words(x):
        x.ActualText = pikepdf.String(re.sub(r'[\s.]{4,}', ' ', p.words(x)))
    if 'alt' in q: x.Alt = pikepdf.String(q['alt'])
    if 'scope' in q: set_scope(x, q['scope'])
    if q.get('row_headers'):
        for row in [y for _, y, _ in p.all() if y.S == Name.TR and inside(p, y, x)] or [x]:
            cell = next((k for k in kids(row) if is_tag(k)), None)
            if cell is not None and cell.S == Name.TD: cell.S = Name.TH; set_scope(cell, 'Row')
    if q.get('caption'): own_caption(p, x, up, q)
    if q.get('artifact'):
        marks = p.marks(x)
        if None in {n for _, n in marks}: sys.exit(f'it has a link or a form in it: {q}')
        if x.S == Name.Figure and p.words(x) and not {'starts', 'matches'} & set(q):
            sys.exit(f'a picture with words in it, {p.words(x)[:60]!r}, on page {p.page_of(x)}: '
                     'name them with "starts" to skip it, or give it another tag')
        for page, n in marks: skip[page].add(n)
        p.take(x, up)
    if 'after' in q:
        (spot, above), = p.find(q['after']); p.take(x, up); p.put_after(x, spot, above)
    if q.get('out'): move_out(p, x, up, moved)
    if q.get('join'): join(p, x, up, q)


def inside(p, x, table):
    '''Whether a tag is somewhere in another.'''
    while is_tag(x):
        if x.objgen == table.objgen: return True
        x = x.get('/P')
        if x is None: return False
    return False


# ------------------------------------------------------------- the list of fixes
def check_list(fixes):
    '''What is wrong with the list, before anything is tried: [sentence].'''
    if not isinstance(fixes, dict) or not isinstance(fixes.get('fixes'), list):
        return ['the list is {"title": ..., "lang": ..., "fixes": [...]}']
    wrong = [f'to check: {x}' for x in fixes.get('to_check', [])]
    wrong += [f'unknown: "{k}"' for k in fixes if k not in ('title', 'lang', 'to_check', 'fixes')]
    if 'lang' in fixes and not LANGUAGE.fullmatch(fixes['lang']):
        wrong.append(f'"lang" is a code, such as en-US, not {fixes["lang"]!r}')
    if 'title' in fixes and not fixes['title'].strip(): wrong.append('"title" is empty')
    for k, q in enumerate(fixes['fixes'], 1):
        alone = next((a for a in ALONE if a in q), None)
        known = {alone} | ALONE[alone] if alone else FINDS | DOES
        if set(q) - known: wrong.append(f'fix {k} has no {", ".join(sorted(set(q) - known))}')
        if not alone and not set(q) & DOES: wrong.append(f'fix {k} does nothing: {q}')
        if not str(q.get('alt', 'x')).strip(): wrong.append(f'fix {k}: the description is empty')
        if alone == 'loose' and set(q) != known: wrong.append(f'fix {k} needs {sorted(known)}')
        how = q.get('table')
        if how is not None and not {'cols', 'rows'} <= set(how):
            wrong.append(f'fix {k}: a table needs "cols" and "rows"')
    return wrong


def loose_text(p, q):
    '''Give a tag to text that is marked and in none.'''
    page, tree = q['page'] - 1, p.tree()
    even = lambda s: re.sub(r'\s+', '', s)
    found = [n for (a, n), w in p.text.items()
             if a == page and (a, n) not in tree and even(w) == even(q['loose'])]
    if len(found) != 1: sys.exit(f'{len(found)} loose pieces of text found, not 1: {q}')
    (spot, up), = p.find(q['before'])
    ks = kids(up); ks.insert(p.index(up, spot), p.new(q['tag'], up, page, found))
    p.set_kids(up, ks)


def make(p, fixes):
    '''
    Primary function: make every fix in memory.
    '''
    skip, moved = collections.defaultdict(set), set()
    for q in fixes['fixes']:
        if q.get('orphans'):
            heads, rest = p.orphans({(a, n) for a in skip for n in skip[a]})
            rest = [m for m in rest if p.says(m) not in q.get('also', [])
                    and p.text[m].strip() not in q.get('also', [])]
            if rest:
                sys.exit('text in no tag that doesn\'t look like a running head (add it to "also" '
                         'to skip it, or give it a tag with "loose"): '
                         + '; '.join(f'page {m[0] + 1}: {p.says(m)[:80]!r}' for m in rest))
            also = p.orphans()[1]
            for page, n in [*heads, *also]: skip[page].add(n)
        elif 'whole_page' in q: whole_page(p, q['whole_page'] - 1)
        elif 'loose' in q: loose_text(p, q)
        else:
            for x, up in p.find(q): change(p, q, x, up, skip, moved)
    list_skipped(p, skip)
    p.sync_index()
    for page, numbers in skip.items(): p.skip(page, numbers)
    while True:                                                     # tags with nothing in them
        bare = [(x, up) for _, x, up in p.all() if not p.marks(x)
                and x.S not in (Name.TD, Name.TH) and not str(x.get('/Alt', '')).strip()]
        bare = [(x, up) for x, up in bare if not any(up.objgen == y.objgen for y, _ in bare)]
        if not bare: break
        for x, up in bare: p.take(x, up)
    finish(p, fixes)


def list_skipped(p, skip):
    '''Print the text a screen reader will pass over, for someone to read: the words stay on the
    page, so no later check can tell that one was skipped by mistake. Each different text is listed,
    with its pages. Only page numbers, one to a page and rising with it, are put together.'''
    where, numbers = {}, {}
    for page in sorted(skip):
        for m in sorted((page, n) for n in skip[page] if p.says((page, n))):
            where.setdefault(p.says(m), []).append(page + 1)
    for words, pages in where.items():
        if words.isdigit() and len(pages) == 1:
            numbers.setdefault(int(words) - pages[0], []).append((pages[0], words))
    runs = [found for found in numbers.values() if len(found) > 2]
    print('text that a screen reader will now skip. Is any of it part of the reading?' if where else
          'no text is skipped')
    for found in runs:
        print(f'  page numbers {found[0][1]} to {found[-1][1]}, on pages '
              + ', '.join(str(n) for n, _ in found))
        for _, words in found: del where[words]
    for words, pages in where.items():
        on = ', '.join(f'{n} ({pages.count(n)} times)' if pages.count(n) > 1 else str(n)
                       for n in sorted(set(pages)))
        print(f'  page{"s" * (len(set(pages)) > 1)} {on}: {words!r}')


def finish(p, fixes):
    '''The bookmarks, from the headings; the title, shown in the window; and the language.'''
    f, levels, roles = p.f, [], p.root.get('/RoleMap', {})
    with f.open_outline() as o:
        o.root.clear()
        for _, x, _ in p.all():
            m = re.fullmatch('/H([1-6])', str(roles.get(str(x.S), x.S)))
            if not m or not p.page_of(x): continue
            n, page = int(m[1]), p.page_of(x) - 1
            item = pikepdf.OutlineItem(p.words(x), page, 'FitH',
                                       top=float(f.pages[page].mediabox[3]))
            while levels and levels[-1][0] >= n: levels.pop()
            (levels[-1][1].children if levels else o.root).append(item); levels.append((n, item))
    if 'lang' in fixes: f.Root.Lang = pikepdf.String(fixes['lang'])
    if 'title' in fixes:
        with f.open_metadata(set_pikepdf_as_editor=False) as meta: meta['dc:title'] = fixes['title']
        f.docinfo.Title = pikepdf.String(fixes['title'])
    if '/ViewerPreferences' not in f.Root: f.Root.ViewerPreferences = Dictionary()
    f.Root.ViewerPreferences.DisplayDocTitle = True
    for page in f.pages:
        if '/Annots' in page and '/Tabs' not in page: page.Tabs = Name.S
    f.Root.MarkInfo = Dictionary(Marked=True)


def shared_numbers(p):
    '''Pages where two drawings number their text the same way, so a mark's name isn't enough.'''
    out = []
    for i in range(len(p.f.pages)):
        count = collections.Counter(n for _, found in p.streams(i) for n in found)
        if any(k > 1 and p.text.get((i, n), '').strip() for n, k in count.items()):
            out.append(i + 1)
    return out


def check(old, new):
    '''What is wrong with the finished file, compared with the original: [sentence].'''
    wrong = []
    with pdfplumber.open(old) as a, pdfplumber.open(new) as b:
        for i, (x, y) in enumerate(zip(a.pages, b.pages), 1):
            if [c['text'] for c in x.chars] != [c['text'] for c in y.chars]:
                wrong.append(f'page {i}: the text changed')
    p = Pdf(new); tree = p.tree()
    said = lambda ms: '; '.join(f'page {m[0] + 1}: {p.says(m)[:60]!r}' for m in ms[:5])
    lost = [m for m, t in p.text.items() if t.strip() and m not in tree]
    twice = [m for m, k in tree.items() if k > 1 and p.text.get(m, '').strip()]
    if lost: wrong.append(f'text in no tag: {said(lost)}')
    if twice: wrong.append(f'text in two tags, which is read twice: {said(twice)}')
    if p.loose:
        wrong.append('text that was never marked, so no tag can hold it: '
                     + '; '.join(f'page {n}: {t[:60]!r}' for n, t in sorted(p.loose.items())[:5])
                     + ' (run Autotag again, or use "whole_page" for a page with no tags)')
    with tempfile.TemporaryDirectory() as tmp:
        for name, path in (('a', old), ('b', new)):
            subprocess.run(['pdftoppm', '-r', '80', path, os.path.join(tmp, name)], check=True,
                           stderr=subprocess.DEVNULL)
        a, b = (sorted(glob.glob(os.path.join(tmp, f'{x}-*'))) for x in 'ab')
        bad = [i for i, (x, y) in enumerate(zip(a, b), 1) if not filecmp.cmp(x, y, shallow=False)]
        if bad or len(a) != len(b): wrong.append(f'pages that look different: {bad}')
    return wrong


UNKNOWN = re.compile(r'\(cid:\d+\)')         # pdfplumber's text for a character with no name


def letters_changed(original, copy, guessed=None):
    '''Where the letters under the pages differ from the original's: [(page, lost, gained)]. Spaces,
    hyphens and the order don't count, since Autotag moves them without harm. A minus sign does.

    A PDF may not say which character a mark is, such as a bullet, and Autotag then guesses. That
    isn't a change if nothing is lost and no more characters are gained than the original left
    unnamed. If guessed is a list, those are added to it: (page, gained).'''
    unnamed = lambda page: sum(bool(UNKNOWN.fullmatch(c['text'])) for c in page.chars)
    def counted(page):
        text = unicodedata.normalize('NFKC', ''.join(
            c['text'] for c in page.chars if not UNKNOWN.fullmatch(c['text'])))
        signs = re.findall(r'(?<![^\s(\[=<>,])-(?=\.?\d)', text)
        return collections.Counter([z for z in text if not z.isspace()
                                    and z not in '-\u00ad\u2010'] + signs)
    out = []
    with pdfplumber.open(original) as a, pdfplumber.open(copy) as b:
        if len(a.pages) != len(b.pages):
            sys.exit(f'the original has {len(a.pages)} pages, and this file has {len(b.pages)}')
        for i, (x, y) in enumerate(zip(a.pages, b.pages), 1):
            before, after = counted(x), counted(y)
            lost, gained = (''.join(z.elements()) for z in (before - after, after - before))
            if lost or len(gained) > max(0, unnamed(x) - unnamed(y)): out.append((i, lost, gained))
            elif gained and guessed is not None: guessed.append((i, gained))
            x.close(); y.close()
    return out


def fonts_of(holder, path=(), seen=None):
    '''(where it is, the font) for each font of a page and of the drawings on it.'''
    seen = set() if seen is None else seen
    resources = holder.get('/Resources') or {}
    for k, font in (resources.get('/Font') or {}).items(): yield (*path, k), font
    for k, x in (resources.get('/XObject') or {}).items():
        if x.get('/Subtype') == Name.Form and x.objgen not in seen:
            seen.add(x.objgen); yield from fonts_of(x, (*path, k), seen)


def restore_letters(original, copy, out):
    '''Save a copy whose fonts have the original's tables of letters (ToUnicode).'''
    with pikepdf.open(original) as a, pikepdf.open(copy) as b:
        named = {}
        for page in a.pages:
            for _, font in fonts_of(page.obj): named.setdefault(str(font.get('/BaseFont')), font)
        for x, y in zip(a.pages, b.pages):
            here = dict(fonts_of(x.obj))
            for where, font in fonts_of(y.obj):
                name = str(font.get('/BaseFont')); same = here.get(where)
                if same is None or str(same.get('/BaseFont')) != name: same = named.get(name)
                if same is not None and '/ToUnicode' in same:
                    font.ToUnicode = b.make_stream(same.ToUnicode.read_bytes())
        b.save(out)


def mended(original, pdf, folder):
    '''The file to work on: the PDF, or a copy with its letters put back. Stops if it can't.'''
    guessed = []
    if not letters_changed(original, pdf, guessed):
        if guessed:
            print('the original doesn\'t say which character these are, so Autotag guessed. Check '
                  'them on the page:\n  ' + '\n  '.join(
                      f'page {n}: {len(gained)} read as {" ".join(sorted(set(gained)))}'
                      for n, gained in guessed))
        return pdf
    made = os.path.join(folder, 'letters.pdf')
    restore_letters(original, pdf, made)
    left = letters_changed(original, made)
    if left:
        sys.exit('Nothing written. The words under the page aren\'t the original\'s, though it '
                 'may look right:\n  ' + '\n  '.join(
                     f'page {n}: lost {lost[:40]!r}, gained {gained[:40]!r}'
                     for n, lost, gained in left[:8])
                 + '\nIs this the file as downloaded? If so, run Autotag again on it, or replace '
                   'the PDF (guide/readings.md, step 2)')
    print('Autotag had changed some letters under the page; the original\'s are back')
    return made


def run(pdf, fixes_path, original, out):
    '''Make the fixes and check the result. Nothing is kept if a check fails.'''
    ooxml.check_output(out, [pdf, fixes_path, original])
    if os.path.exists(out): sys.exit(f'{out} exists; refusing to overwrite')
    if not shutil.which('pdftoppm'): sys.exit('fix_tags.py compares the pages with pdftoppm; '
                                              'install poppler')
    try:
        with open(fixes_path, encoding='utf-8') as fh: fixes = json.load(fh)
    except ValueError as err: sys.exit(f'{fixes_path} isn\'t a list this can read: {err}')
    wrong = check_list(fixes)
    if wrong: sys.exit('Nothing written:\n  ' + '\n  '.join(wrong))
    with tempfile.TemporaryDirectory() as tmp:
        pdf = mended(original, pdf, tmp)
        p = Pdf(pdf)
        shared = shared_numbers(p)
        if shared:
            sys.exit('two drawings number their text the same way, so this can\'t tell them apart: '
                     f'page {", ".join(map(str, shared))}. Correct this file in Acrobat')
        make(p, fixes)
        made = os.path.join(tmp, 'made.pdf'); p.f.save(made)
        wrong = check(pdf, made)
        if wrong: sys.exit('Nothing written:\n  ' + '\n  '.join(wrong))
        shutil.move(made, out); pages = len(p.f.pages); p.f.close()
    print(f'{pages} pages look the same. Their letters, numbers and minus signs are the '
          'original\'s, and all of them are in one tag or skipped on purpose')
    print(f'wrote {out}. Next: pdf_audit.py --check, and compare_reading_text.py on the original '
          'and this file, which compares the words in order')


# ------------------------------------------------------------- drafting
def draft_table(p, marks, turned):
    '''The lines between a table's columns and rows, from the white space between its text, and what
    to look at. A header over several columns becomes a span. A guess, to check on the page.'''
    boxes = {m: p.place(m, turned) for m in marks if m in p.box}
    if not boxes: return None, ['no text in it']
    left, right = min(b[0] for b in boxes.values()), max(b[2] for b in boxes.values())
    lines = []                                          # the marks as printed lines, top down
    for m, b in sorted(boxes.items(), key=lambda x: (x[1][1], x[1][0])):
        mid = (b[1] + b[3]) / 2
        if lines and mid < lines[-1][1]: lines[-1][0].append(m); continue
        lines.append([[m], b[3]])
    lines = [ms for ms, _ in lines]
    caption, said = None, lambda ms: ' '.join(p.says(m) for m in ms)
    while len(lines) > 2 and (re.match(r'Table [\dA-Z]', said(lines[0])) if caption is None else
                              len(lines[0]) == 1 and boxes[lines[0][0]][2] - boxes[lines[0][0]][0]
                              > (right - left) / 2):
        caption = round(max(boxes[m][3] for m in lines.pop(0)), 1)
    # a column line is a strip of white that few lines of the table cross
    def crossed(x): return sum(any(boxes[m][0] < x < boxes[m][2] for m in ms) for ms in lines)
    allowed = max(1, len(lines) // 4)
    strips, x = [], left
    while x < right:
        if crossed(x) <= allowed:
            if strips and x - strips[-1][1] <= 1.01: strips[-1][1] = x
            else: strips.append([x, x])
        x += 1
    beside = lambda x: (sum(any(boxes[m][2] <= x for m in ms) and any(boxes[m][0] >= x for m in ms)
                            for ms in lines))
    cols = [round((a + b) / 2, 1) for a, b in strips
            if b - a >= 5 and beside((a + b) / 2) >= max(1, len(lines) // 6)]
    if not cols: return None, ['no columns could be told apart']
    # a row starts where the first column has text, or after a wide gap
    column = lambda m: sum(c <= boxes[m][0] + 1 for c in cols)
    tops = [min(boxes[m][1] for m in ms) for ms in lines]
    ends = [max(boxes[m][3] for m in ms) for ms in lines]
    gaps = sorted(b - a for a, b in zip(ends, tops[1:]))
    usual = gaps[len(gaps) // 2] if gaps else 0
    rows, starts = [], [0]
    for i in range(1, len(lines)):
        if any(column(m) == 0 for m in lines[i]) or tops[i] - ends[i - 1] > max(4, usual * 2 + 2):
            rows.append(round((ends[i - 1] + tops[i]) / 2, 1)); starts.append(i)
    how = {'cols': cols, 'rows': rows, 'header_rows': 1, 'header_cols': 1}
    if turned: how['turned'] = True
    if caption is not None: how['caption'] = caption
    spans = {}
    for r, i in enumerate(starts, 1):
        stop = starts[r] if r < len(starts) else len(lines)
        for ms in lines[i:stop]:
            for m in ms:
                a, b = column(m), sum(c < boxes[m][2] - 1 for c in cols)
                if b > a: spans[r, a + 1] = max(spans.get((r, a + 1), 1), b - a + 1)
    if spans: how['spans'] = [[r, c, 1, w] for (r, c), w in sorted(spans.items())]
    ask = ['how many rows are headers', 'whether each row is one row on the page']
    if spans: ask.append('the cells that cover several columns')
    return how, ask


def show_table(p, marks, how):
    '''What a drafted table would hold, a row at a time.'''
    cells, _, crossing = cell_places(p, marks, how)
    for i in range(1, len(how['rows']) + 2):
        said = lambda ms: ' '.join(p.says(m) for m in as_read(p, ms, how.get('turned', False)))
        print('  | ' + ' | '.join(said(cells.get((i, j), []))[:28]
                                  for j in range(1, len(how['cols']) + 2)) + ' |')
    if crossing: print('  crossing a line:', crossing)


def is_turned(p, page):
    '''Whether most of the text on a page is printed sideways.'''
    letters = [c for m, cs in p.chars.items() if m[0] == page for c in cs if c['text'].strip()]
    return sum(not c['upright'] for c in letters) > len(letters) / 2


def table_trouble(p, x):
    '''What looks wrong with a table's tags, or None.'''
    rows = [[k for k in kids(y) if is_tag(k) and k.S in (Name.TH, Name.TD)]
            for _, y, _ in p.all() if y.S == Name.TR and inside(p, y, x)]
    rows = [r for r in rows if r]
    if len(rows) < 2: return 'it has fewer than two rows'
    def span(c, which):
        parts = c.get('/A'); parts = list(parts) if isinstance(parts, Array) else [parts]
        return next((int(a[which]) for a in parts if isinstance(a, Dictionary) and which in a), 1)
    if not any(c.S == Name.TH for c in rows[0]): return 'its first row has no headers'
    wide = [sum(span(c, '/ColSpan') for c in r) for r in rows]
    for i, r in enumerate(rows):                        # a cell over several rows counts in each
        for c in r:
            for k in range(i + 1, min(len(rows), i + span(c, '/RowSpan'))):
                wide[k] += span(c, '/ColSpan')
    if len(set(wide)) > 1:
        return 'its rows have different numbers of cells'
    return None


def whereabouts(p, x):
    '''Where a figure is on its page, if its tag says: " (top right, a third of the page wide)".'''
    a = x.get('/A'); a = list(a) if isinstance(a, Array) else [a]
    box = next((d.BBox for d in a if isinstance(d, Dictionary) and '/BBox' in d), None)
    page = p.page_of(x)
    if box is None or not page: return ''
    wide, high = p.size[page - 1]
    x0, y0, x1, y1 = (float(v) for v in box)
    third = lambda v, whole, names: names[max(0, min(2, int(3 * v / whole)))]
    down = third(high - (y0 + y1) / 2, high, ('top', 'middle', 'bottom'))
    across = third((x0 + x1) / 2, wide, ('left', 'center', 'right'))
    share = lambda v, whole: f'{max(1, min(100, round(100 * v / whole)))}%'
    return (f' ({down} {across}, {share(x1 - x0, wide)} of the width and '
            f'{share(y1 - y0, high)} of the height)')


def draft(p):
    '''
    Primary function for draft: a list of fixes for the ways Autotag usually goes wrong, and what
    to look at. It changes nothing.
    '''
    if len(p.loose) > len(p.pages) / 2:
        sys.exit('most of its pages have text that no tag holds: run Acrobat\'s Autotag on a fresh '
                 'copy first')
    fixes, ask = [], []
    tags = [(x, up) for _, x, up in p.all()]
    old = p.f.docinfo.get('/Title') if p.f.trailer.get('/Info') is not None else None
    heads = [(x, p.words(x)) for x, _ in tags if HEADING.fullmatch(kind(x)) and p.words(x)]
    even = lambda s: re.sub(r'\W+', '', s).lower()
    old = str(old or '').strip()
    # the title: the last heading of the first three pages that says what one on page 1 or the
    # file's own title does (a publisher's cover repeats it), or the first with a few words
    early = [(x, even(w)[:40]) for x, w in heads if (p.page_of(x) or 9) <= 3]
    again = [x for k, (x, w) in enumerate(early) if w and (
        w == even(old)[:40] or w in [v for y, v in early[:k] if p.page_of(y) == 1])]
    top = min((rank(x) for x, _ in early), default=0)
    long = [x for x, w in heads if (p.page_of(x) or 9) <= 3 and rank(x) == top
            and len(w.split()) > 3]
    called = [x for x, _ in heads if kind(x) == 'Title']
    main = again[-1] if again else (long + called + [None])[0]
    title = p.words(main) if main is not None else old
    # a cover has little on it, and the chapter's title is the first thing after it
    cover = []
    if main is not None and p.page_of(main) == 1 and sum(
            len(cs) for m, cs in p.chars.items() if m[0] == 0) < 2000:
        after = next((x for x, _ in tags if p.page_of(x) == 2 and x.S != Name.Sect
                      and p.words(x)), None)
        cover = [w for x, w in heads if after is not None and x.objgen == after.objgen]
    ask.append(f'the title: {title!r}' + ('. No heading looks like it: find its tag, and make it H1'
                                          if main is None else
                                          '. If page 1 is a publisher\'s cover for a whole book, '
                                          'the chapter\'s own title is H1 instead: '
                                          f'{cover[0][:60]!r}?'
                                          if cover else ''))
    lang = str(p.f.Root.get('/Lang', '')).strip()
    if not LANGUAGE.fullmatch(lang): ask.append('the language: "en-US" is a guess'); lang = 'en-US'
    fixes += draft_headings(p, heads, main, ask)
    count, figures = collections.Counter(), {}
    slides = {p.page_of(x) for x, _ in tags if x.S == Name.Slide}          # a deck, from PowerPoint
    for n in sorted(slides - {p.page_of(x) for x, _ in heads} - {None}):
        ask.append(f'page {n} has no heading: make its main line one ("tag": "H2"), if one fits')
    for x, _ in tags:
        page = p.page_of(x)
        if slides and x.S == Name.Formula and page:
            count['Formula', page] += 1
            if re.search(r'\w', re.sub('equation', '', str(x.get('/Alt', '')))): continue
            fixes.append({'is': 'Formula', 'page': page, 'nth': count['Formula', page], 'alt': ''})
            ask.append(f'page {page}: the equation {p.words(x)[:40]!r} has no reading: write one')
        if x.S == Name.Figure and page:
            count[page] += 1
            pictures = figures.setdefault(page, [])
            now = str(x.get('/Alt', '')).strip()
            if now and classify(now, '') not in ('GENERIC', 'FILENAME'): continue
            find = {'is': 'Figure', 'page': page, 'nth': count[page]}
            words = p.words(x)
            if words:
                pictures.append({**find, 'tag': 'Span'})
                ask.append(f'page {page}: a picture with the words {words[:40]!r} in it. It is '
                           'kept as text; describe it instead if it is a figure')
            elif page <= 2 and not slides:
                pictures.append({**find, 'artifact': True})
                ask.append(f'page {page}: a picture near the start, skipped as a logo: is it one?')
            else:
                pictures.append({**find, 'alt': ''})
                ask.append(f'page {page}: figure {count[page]}{whereabouts(p, x)}'
                           + f', which says only {now!r},' * bool(now) + ' needs a '
                           'description, or "artifact": true if it is an ornament')
        elif x.S == Name.Table and page:
            count['Table', page] += 1
            trouble = table_trouble(p, x)
            turned = is_turned(p, page - 1)
            if turned: trouble = 'it is printed sideways, which Autotag usually scrambles'
            if not trouble: continue
            how, more = draft_table(p, p.marks(x), turned)
            where = f'page {page}, table {count["Table", page]}'
            if any(n is None for _, n in p.marks(x)):
                how, more = None, ['it has a link in it, so it can\'t be built again here']
            if how is None: ask.append(f'{where}: {trouble}; {more[0]}'); continue
            if cell_places(p, p.marks(x), how)[2]:
                ask.append(f'{where}: {trouble}. Its lines couldn\'t be drafted: build it from '
                           f'"fix_tags.py table ... {page}{" --turned" * turned}"'); continue
            fixes.append({'is': 'Table', 'page': page, 'nth': count['Table', page], 'table': how})
            count['Table', page] -= 1
            ask.append(f'{where}: {trouble}. It is drafted again: check {", ".join(more)}, or '
                       'delete the fix if its tags were right')
    sideways = {i + 1 for i in p.size if is_turned(p, i)}
    for n in sorted(sideways - {p.page_of(x) for x, _ in tags if x.S == Name.Table}):
        ask.append(f'page {n} is printed sideways and has no table: is one there? (fix_tags.py '
                   f'table ... {n} --turned)')
    # last to first on each page, so that skipping one doesn't change the numbers still to come
    for page in sorted(figures): fixes += reversed(figures[page])
    heads, rest = p.orphans()
    fixes.append({'orphans': True, 'also': []})
    alike = collections.defaultdict(list)               # running heads, page numbers aside
    for m in sorted(heads):
        if p.says(m): alike[re.sub(r'\b[ivxl]+\b|\d+', '#', p.says(m))].append(m)
    if alike:
        ask.append('running heads and page numbers, which will be skipped. Is any of this part of '
                   'the reading? ' + '; '.join(f'{p.says(ms[0])[:60]!r} (page {ms[0][0] + 1}'
                                               + f' and {len(ms) - 1} more' * (len(ms) > 1) + ')'
                                               for ms in alike.values()))
    for m in rest:
        ask.append(f'page {m[0] + 1}: {p.says(m)[:60]!r} is in no tag. Add it to "also" to skip '
                   'it, or give it a tag with "loose"')
    for n, t in sorted(p.loose.items()):
        ask.append(f'page {n}: text no tag can hold: {t[:50]!r}. If the page has no tags, add '
                   f'{{"whole_page": {n}}} first')
    return {'title': title, 'lang': lang, 'to_check': ask, 'fixes': fixes}


def rank(x):
    '''A heading's level. A title, or an H with no number, is at the top.'''
    return int(kind(x)[1]) if len(kind(x)) == 2 else 1


def is_name(words):
    '''Whether a heading looks like people's names: every word capitalized, with an initial, or an
    "&" or "and" between names, and no word a section would have.'''
    if re.search(r'\b(?:the|of|in|on|to|for|with|a|an|what|how|why|results?|methods?|discussion'
                 r'|references|findings|theory|data|media|research)\b', words, re.I): return False
    parts = re.split(r'\s*(?:,|&|\band\b)\s*', words.strip(' ,*0123456789'))
    name = r"(?:[A-Z][\w'’-]+|[A-Z]\.)(?: (?:[A-Z][\w'’-]+|[A-Z]\.|de|van|von)){1,3}"
    return (all(re.fullmatch(name, x) for x in parts if x)
            and (len(parts) > 1 or re.search(r'\b[A-Z]\.', words) is not None))


def draft_headings(p, heads, main, ask):
    '''Fixes that make the title the one level-1 heading, what is above it and people's names plain
    text, and the rest follow with no level skipped.'''
    out, level, now = [], {}, [kind(x) for x, _ in heads]       # now: each one's tag so far
    after = main is None
    rest = heads if main is None else (
        heads[[x.objgen for x, _ in heads].index(main.objgen) + 1:])
    # a name, an address, or the title's second half, which Autotag makes headings too
    info = p.f.docinfo if p.f.trailer.get('/Info') is not None else {}
    even = lambda s: re.sub(r'\W+', ' ', str(s)).strip().lower()
    known = even(info.get('/Author', '')), even(info.get('/Title', ''))
    first = p.page_of(main) if main is not None else 0
    aside = lambda x, w: (is_name(w) or re.match(r'(?:arXiv|doi|https?):', w, re.I) is not None
                          or len(even(w)) > 5 and (even(w) in known[0] or even(w) in known[1]
                                                   and p.page_of(x) == first))
    end = lambda w: re.fullmatch(r'(?:references|works cited|bibliography|(?:end)?notes?'
                                 r'|about the authors?|acknowledge?ments|funding)', even(w))
    rest = [(x, w) for x, w in rest if not aside(x, w)]
    used = sorted({rank(x) for x, w in rest if not end(w)})
    level = {r: min(i, 6) for i, r in enumerate(used, 2)}
    last = 1
    for at, (x, words) in enumerate(heads):
        k, page = kind(x), p.page_of(x)
        if main is not None and x.objgen == main.objgen: to, after = 'H1', True
        elif not after or aside(x, words): to = 'P'
        else:
            n = 2 if end(words) else min(level[rank(x)], last + 1)
            to = f'H{n}'; last = n
        starts = words[:40]
        if to != k:
            q = {'is': k, 'page': page, 'starts': starts, 'tag': to}
            # which one it is, by the time the fixes above this one are made
            same = [i for i, (y, w) in enumerate(heads)
                    if now[i] == k and p.page_of(y) == page and w.startswith(starts)]
            if len(same) > 1: q['nth'] = same.index(at) + 1
            out.append(q); now[at] = to
        ask.append(f'page {page}: {words[:60]!r} '
                   + ('becomes plain text' if to == 'P' else f'is {to}'))
    return out


def main():
    ap = argparse.ArgumentParser(description='Correct the tags of a tagged PDF, from a list of '
                                             'fixes.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    for name, what in (('list', 'list every tag'), ('draft', 'draft the list of fixes'),
                       ('marks', 'list the text on a page, with its place'),
                       ('table', 'draft the lines of a table'), ('fix', 'make the fixes')):
        s = sub.add_parser(name, help=what); s.add_argument('pdf')
        if name == 'list': s.add_argument('--full', action='store_true',
                                          help='all of each tag\'s words')
        if name in ('marks', 'table'):
            s.add_argument('page', type=int); s.add_argument('--turned', action='store_true',
                                                             help='the page is printed sideways')
        if name == 'table': s.add_argument('--rows', nargs=2, type=float, metavar=('FROM', 'TO'),
                                           help='only text between these heights')
        if name == 'fix':
            s.add_argument('fixes')
            s.add_argument('--original', required=True, help='the file as downloaded, before '
                                                             'Autotag, to compare the words with')
        if name in ('draft', 'fix'): s.add_argument('-o', '--out', required=True)
    a = ap.parse_args()
    if not os.path.isfile(a.pdf): sys.exit(f'not found: {a.pdf}')
    if a.cmd == 'fix':
        if not os.path.isfile(a.original): sys.exit(f'not found: {a.original}')
        return run(a.pdf, a.fixes, a.original, a.out)
    if a.cmd == 'draft' and os.path.exists(a.out):
        sys.exit(f'{a.out} exists; refusing to overwrite')
    p = Pdf(a.pdf)
    if a.cmd == 'draft':
        made = draft(p)
        with open(a.out, 'w', encoding='utf-8') as fh:
            json.dump(made, fh, indent=1, ensure_ascii=False)
        print(f'wrote {a.out}: {len(made["fixes"])} fixes, {len(made["to_check"])} things to check')
        for x in made['to_check']: print(f'  - {x}')
    elif a.cmd in ('marks', 'table'):
        here = [m for m in p.box if m[0] == a.page - 1]
        if a.cmd == 'marks':
            for m in sorted(here, key=lambda m: (round(p.place(m, a.turned)[1]),
                                                 p.place(m, a.turned)[0])):
                print('%5d %5d to %5d %5d  ' % tuple(round(v) for v in p.place(m, a.turned)),
                      repr(p.says(m)[:90]))
            return None
        if a.rows: here = [m for m in here if p.place(m, a.turned)[1] >= a.rows[0]
                           and p.place(m, a.turned)[3] <= a.rows[1]]
        how, ask = draft_table(p, here, a.turned)
        if how is None: sys.exit(f'page {a.page}: {ask[0]}')
        print(json.dumps(how)); show_table(p, here, how); print('check: ' + '; '.join(ask))
    else:
        print('tag names that stand for others:',
              {k: str(v) for k, v in p.root.get('/RoleMap', {}).items()})
        for d, x, _ in p.all():
            short = lambda t: t if a.full or len(t) <= 80 else t[:80].rstrip() + ' ...'
            alt = f'  ALT: {short(str(x.Alt))!r}' if '/Alt' in x else ''
            print(f'{"  " * d}{kind(x)}  p{p.page_of(x)}  {short(p.words(x))!r}{alt}')
    return None


if __name__ == '__main__':
    main()
