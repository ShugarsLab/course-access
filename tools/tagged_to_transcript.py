#!/usr/bin/env python3
'''
tagged_to_transcript.py -- draft a transcript from the tags of a PDF, for a Word version of it.
Experimental.

A reading whose PDF was repaired has its headings, lists, tables and descriptions in its tags. This
reads them out, in their order, as a transcript that build_transcript.py makes into a Word file, for
a student who wants to listen to the reading in Word. Finish the PDF's tags first: whatever is wrong
in them is wrong here too.

Usage:
    python3 tagged_to_transcript.py reading.pdf -o folder [--first-page 102]
    python3 build_transcript.py folder/reading.md -o folder --word-only

It writes a new folder with reading.md and a picture of each figure, cut from its page:
    - {p103} is where each printed page starts;
    - a table's row that is one cell across the table, a category, goes in front of each row under
      it ("Social media: Wikis"), since a listener meets the rows one at a time. One with no row
      under it, a note, goes after the table;
    - a cell over several columns or rows is repeated in each;
    - a word split over the end of a line is joined where the reading has it whole elsewhere, and
      otherwise joined and listed;
    - a figure that splits a paragraph goes after it, with its caption;
    - a figure with no description, a table that isn't even, and any text that isn't in the
      transcript are listed.

It ends with what to check. Italics aren't kept, and notes come where their tags put them. Compare
the finished Word file with compare_reading_text.py. Needs pikepdf, pdfplumber, Pillow and poppler's
pdftoppm.
'''
import argparse, os, re, subprocess, sys, tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fix_tags
from fix_tags import Array, Dictionary, Name, is_tag, kids
from pdf_audit import between, join_split_words, printed, role
from PIL import Image

GROUPS = {'Document', 'Part', 'Art', 'Sect', 'Div', 'NonStruct', 'Aside', 'BlockQuote', 'TOC'}
BLOCKS = {'P', 'L', 'Table', 'Figure', 'Formula', 'Caption', 'Title', 'Note',
          *(f'H{n}' for n in ('', *range(1, 7)))}
DPI = 200


class Reader:
    '''Reads a tagged PDF's tags into a transcript's lines.'''
    def __init__(self, pdf, first):
        self.p, self.first, self.roles = pdf, first, pdf.root.get('/RoleMap')
        self.lines, self.figures, self.ask, self.page = [], [], [], None
        self.used = set()                   # the marks whose words are in the transcript

    def kind(self, x): return role(x, self.roles)[1:]

    def text(self, x, pages=True, parts=None):
        '''A tag's words, or those of some of what it holds, with a mark where a new printed page
        starts. Links keep their address, and a picture inside a sentence is its description.'''
        out, last = '', None
        pieces = list(self.pieces(x, parts=parts))
        keep = {id(c) for c in printed(c for m, _ in pieces if m in self.p.chars
                                       for c in self.p.chars[m])}
        for m, link in pieces:
            if isinstance(m, str): out += f' ({m}) '; last = None; continue
            if not self.p.text.get(m, '').strip(): continue
            self.used.add(m)
            said, before = '', last
            for c in (c for c in self.p.chars[m] if id(c) in keep):
                gap = between(last, c) if last is not None else ''
                if gap and said[-1:] in ('-', '\u2010'): gap = '\ue010' if gap == '\n' else '\ue013'
                if said: said += gap
                else: start = gap
                said += c['text']; last = c
            if before is not None and start == '\n' and out[-1:] in ('-', '\u2010'):
                start = '\ue010'
            if pages and (self.page is None or m[0] > self.page):
                self.page = m[0]
                start += f'\ue011{self.first + m[0]}\ue012'
            said = said.replace('*', '\\*')
            if link and said.strip():
                lead = said[:len(said) - len(said.lstrip())]; tail = said[len(said.rstrip()):]
                said = f'{lead}[{said.strip()}]({link}){tail}'
            out += start + said
        out = re.sub(r' *\ue011(\d+)\ue012 *', r' {p\1}', out)
        # a gap after a hyphen inside a line: one word, but for "micro- or macro-"
        out = re.sub(r'(?<=\w)([-\u2010])\ue013(?!(?:and|or)\b)', r'\1', out)
        out = out.replace('\ue013', ' ')
        return re.sub(r'\s+', ' ', out.replace('\u00ad', '')).strip()

    def pieces(self, x, link=None, page=None, parts=None):
        '''Each mark under a tag with the address of the link it is in, or None. A picture gives its
        description.'''
        if '/Pg' in x: page = self.p.pages.get(x.Pg.objgen, page)
        if self.kind(x) == 'Link':
            for k in kids(x):
                if isinstance(k, Dictionary) and k.get('/Type') == Name.OBJR:
                    act = k.Obj.get('/A') if '/Obj' in k else None
                    if act is not None and '/URI' in act: link = str(act.URI)
        for k in kids(x) if parts is None else parts:
            if is_tag(k) and self.kind(k) in ('Figure', 'Formula') and str(k.get('/Alt', '')):
                yield ' '.join(str(k.Alt).split()), None
            elif is_tag(k): yield from self.pieces(k, link, page)
            elif isinstance(k, int): yield (page, int(k)), link
            elif isinstance(k, Dictionary) and '/MCID' in k:
                yield (self.p.pages.get(k.Pg.objgen, page) if '/Pg' in k else page,
                       int(k.MCID)), link

    def put(self, start, text):
        '''Add a line. A page that starts with it is marked on a line of its own, above.'''
        m = re.match(r'(\{p\d+\}) *', text)
        if m: self.lines.append(m[1]); text = text[m.end():]
        if text.strip(): self.lines.append(start + text)

    def read(self, x):
        k = self.kind(x)
        if k in ('Figure', 'Formula'): self.figure(x, k)
        elif k == 'Table': self.table(x)
        elif k == 'L': self.list(x)
        elif k == 'Title' or re.fullmatch('H[1-6]?', k):
            n = int(k[1]) if len(k) == 2 else 1
            self.put('#' * min(n, 4) + ' ', self.text(x))
        elif k == 'Caption': self.put('caption: ', self.text(x))
        else: self.mixed(x)

    def mixed(self, x):
        '''A paragraph, or a group: its words, with each block inside it on its own. A small picture
        with words on both sides of it stays in the sentence; a figure that splits one goes after
        the paragraph, with its caption.'''
        block = lambda c: is_tag(c) and (self.kind(c) in BLOCKS or self.kind(c) in GROUPS)
        parts, runs = kids(x), []
        words = [not block(c) and any(isinstance(m, str) or self.p.text.get(m, '').strip()
                                      for m, _ in self.pieces(x, parts=[c])) for c in parts]
        after = []
        for i, c in enumerate(parts):
            splits = (block(c) and self.kind(x) not in GROUPS and any(words[:i])
                      and any(words[i + 1:]))
            if splits and self.kind(c) in ('Figure', 'Formula') and self.small(c): splits = None
            if splits and self.kind(c) in ('Figure', 'Caption', 'Table'): after.append(c)
            elif block(c) and splits is not None: runs.append(c)
            elif runs and isinstance(runs[-1], list): runs[-1].append(c)
            else: runs.append([c])
        for r in runs + after:
            if isinstance(r, list): self.put('', self.text(x, parts=r))
            else: self.read(r)

    def box(self, x):
        '''Where a figure is on its page, from its tag: [left, bottom, right, top], or None.'''
        a = x.get('/A')
        return next((list(map(float, k.BBox)) for k in (a if isinstance(a, Array) else [a])
                     if isinstance(k, Dictionary) and '/BBox' in k), None)

    def small(self, x):
        '''Whether a picture is the size of a word or two, such as an emoticon.'''
        b = self.box(x)
        if b is None: return len(str(x.get('/Alt', ''))) <= 60
        return b[2] - b[0] <= 100 and b[3] - b[1] <= 40

    def list(self, x):
        for item in kids(x):
            if not is_tag(item): continue
            if self.kind(item) != 'LI': self.read(item); continue
            parts = {}
            for c in kids(item):
                if is_tag(c): parts.setdefault(self.kind(c), []).append(c)
            label = ' '.join(self.text(c, False) for c in parts.get('Lbl', []))
            # a list or a table inside the item goes after its words, and so does anything else
            apart = lambda c: is_tag(c) and self.kind(c) in ('L', 'Table')
            holds = parts.get('LBody') or [item]
            body = ' '.join(filter(None, (self.text(b, parts=[
                c for c in kids(b) if not apart(c) and not (is_tag(c) and self.kind(c) == 'Lbl')])
                for b in holds)))
            if not body and re.search(r'\w', label): label, body = '', label
            if re.fullmatch(r'\(?\w{1,4}[.)]?', label):
                self.put(label + ('' if label[-1] in '.)' else '.') + ' ', body)
            elif re.search(r'\w', label): self.put(label + ' ', body)     # [12], a reference
            else: self.put('- ', body)
            for c in [c for b in holds for c in kids(b) if apart(c)]: self.read(c)
            if 'LBody' in parts:
                for c in kids(item):
                    if is_tag(c) and self.kind(c) not in ('Lbl', 'LBody'): self.read(c)

    def figure(self, x, k):
        alt = ' '.join(str(x.get('/Alt', '')).split())
        page = self.p.page_of(x) or (self.p.pages[x.Pg.objgen] + 1 if '/Pg' in x else None)
        if k == 'Formula':
            self.put('', alt or self.text(x))
            self.ask.append(f'page {page}: an equation, written as its reading; type it in Word if '
                            'it should be live')
            return
        if not alt: self.ask.append(f'page {page}: a figure with no description')
        name = f'page-{self.first + page - 1}-figure-{len(self.figures) + 1}.png' if page else ''
        box = self.box(x)
        if page: self.figures.append((name, page, box)); self.start_page(page)
        self.put('', f'![{alt or "NEEDS A DESCRIPTION"}]({name})')
        def captions(y):
            for c in kids(y):
                if is_tag(c) and self.kind(c) == 'Caption': self.put('caption: ', self.text(c))
                elif is_tag(c): captions(c)
        captions(x)

    def table(self, x):
        '''A table as lines, every row the same length.'''
        rows, across, cover = [], [], {}
        for _, tr, _ in self.p.all():
            if self.kind(tr) != 'TR' or not fix_tags.inside(self.p, tr, x): continue
            row, r, whole = {}, len(rows), []
            for cell in kids(tr):
                if not is_tag(cell): continue
                text = self.text(cell, False).replace('|', '\\|')
                spans = cell.get('/A')
                spans = list(spans) if isinstance(spans, Array) else [spans]
                size = lambda key: next((int(a[key]) for a in spans
                                         if isinstance(a, Dictionary) and key in a), 1)
                c = next(i for i in range(99) if i not in row and (r, i) not in cover)
                if text: whole.append(size('/ColSpan'))
                for i in range(size('/ColSpan')):
                    row[c + i] = text
                    for j in range(1, size('/RowSpan')): cover[r + j, c + i] = text
            row.update({c: t for (i, c), t in cover.items() if i == r})
            rows.append([row.get(c, '') for c in range(max(row, default=-1) + 1)])
            across.append(whole == [len(rows[-1])])         # one cell over all of it
        page = self.p.page_of(x); self.start_page(page)
        for c in kids(x):
            if is_tag(c) and self.kind(c) == 'Caption': self.put('caption: ', self.text(c))
        across = [a for a, r in zip(across, rows) if any(r)]; rows = [r for r in rows if any(r)]
        wide = max(map(len, rows), default=0)
        if len({len(r) for r in rows}) > 1:
            self.ask.append(f'page {page}: a table whose rows have different numbers of cells')
        group, waiting, out = '', [], []            # waiting: categories with no row under them yet
        for i, r in enumerate(rows):
            if i and wide > 1 and len(r) == wide and across[i]: waiting.append(r[0]); continue
            total = any(re.match(r'(?:sub)?totals?\b|all$', t, re.I) for t in r[:2])
            if waiting and not total:
                if len(waiting) > 1 or len(waiting[-1]) > 60:
                    self.ask.append(f'page {page}: is this the category of the rows under it, or a '
                                    f'note? {" / ".join(waiting)[:90]!r}')
                group, waiting = ': '.join(waiting), []
            if group and not total: r = [f'{group}: {r[0]}' if r[0] else group, *r[1:]]
            out.append('| ' + ' | '.join(r + [''] * (wide - len(r))) + ' |')
        if out: self.lines.append('\n'.join(out))
        self.lines += [t.replace('\\|', '|') for t in waiting]     # the table's notes, under it
        def rest(y):
            for c in kids(y):
                if is_tag(c) and self.kind(c) in ('THead', 'TBody', 'TFoot'): rest(c)
                elif is_tag(c) and self.kind(c) not in ('TR', 'Caption'): self.read(c)
        rest(x)

    def start_page(self, page):
        '''A mark for a printed page that starts at a table or a figure, on a line of its own.'''
        if page and (self.page is None or page - 1 > self.page):
            self.page = page - 1; self.lines.append(f'{{p{self.first + page - 1}}}')

    def left_out(self):
        '''What the tags or the pages hold that isn't in the transcript, for a person to look at.'''
        out, said = [], lambda ms: ' '.join(self.p.says(m) for m in ms)
        in_tags = self.p.tree()
        left = [m for m, t in self.p.text.items()
                if t.strip() and m in in_tags and m not in self.used]
        for _, x, _ in self.p.all():        # a description stands for what is printed in a picture
            if self.kind(x) not in ('Figure', 'Formula'): continue
            mine = set(self.p.marks(x)); words = said(m for m in left if m in mine)
            left = [m for m in left if m not in mine]
            if words and not (self.kind(x) == 'Formula' and '/Alt' in x):
                out.append(f'page {self.p.page_of(x)}: words in a figure, left out, so its '
                           f'description has to give what matters in them: {words[:90]!r}')
        for what, ms in (('left out, though a tag holds it', left),
                         ('in no tag, so it isn\'t here',
                          [m for m, t in self.p.text.items() if t.strip() and m not in in_tags])):
            pages = {}
            for m in ms: pages.setdefault(m[0] + 1, []).append(m)
            out += [f'page {n}: {what}: {said(ms)[:90]!r}' for n, ms in sorted(pages.items())]
        return out + [f'page {n}: not marked as text, so it isn\'t here: {t[:90]!r}'
                      for n, t in sorted(self.p.loose.items())]


def cut(pdf, figures, folder):
    '''Save each figure as a picture, cut from its page, or the whole page where its place isn't
    known. Returns the pages cut whole.'''
    whole = []
    with tempfile.TemporaryDirectory() as tmp:
        for name, page, box in figures:
            base = os.path.join(tmp, f'p{page}')
            if not os.path.exists(base + '.png'):
                subprocess.run(['pdftoppm', '-r', str(DPI), '-f', str(page), '-l', str(page),
                                '-png', '-singlefile', pdf.filename, base], check=True,
                               stderr=subprocess.DEVNULL)
            with Image.open(base + '.png') as im:
                if box:
                    media = [float(v) for v in pdf.pages[page - 1].mediabox]
                    sx, sy = im.width / (media[2] - media[0]), im.height / (media[3] - media[1])
                    spot = (max(0, int((box[0] - media[0]) * sx) - 4),
                            max(0, int((media[3] - box[3]) * sy) - 4),
                            min(im.width, int((box[2] - media[0]) * sx) + 4),
                            min(im.height, int((media[3] - box[1]) * sy) + 4))
                    if spot[2] - spot[0] > 8 and spot[3] - spot[1] > 8: im = im.crop(spot)
                    else: whole.append(page)
                else: whole.append(page)
                im.convert('RGB').save(os.path.join(folder, name))
    return whole


def main():
    ap = argparse.ArgumentParser(description='Draft a transcript from the tags of a PDF.')
    ap.add_argument('pdf'); ap.add_argument('-o', '--out', required=True, help='a new folder')
    ap.add_argument('--first-page', type=int, help='the first page\'s printed number')
    a = ap.parse_args()
    if not os.path.isfile(a.pdf): sys.exit(f'not found: {a.pdf}')
    if os.path.exists(a.out): sys.exit(f'{a.out} exists; choose a new folder')
    p = fix_tags.Pdf(a.pdf)
    r = Reader(p, a.first_page or 1)
    for x in kids(p.root):
        if is_tag(x): r.read(x)
    if not r.lines: sys.exit(f'{a.pdf}: its tags hold no text')
    r.lines, notes = join_split_words(r.lines); r.ask += notes + r.left_out()
    title = p.f.docinfo.get('/Title') if p.f.trailer.get('/Info') is not None else ''
    top = [f'title: {title or ""}', f'lang: {p.f.Root.get("/Lang", "")}']
    if a.first_page: top.append(f'first page: {a.first_page}')
    os.makedirs(a.out)
    name = os.path.splitext(os.path.basename(a.pdf))[0]
    with open(os.path.join(a.out, name + '.md'), 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(top) + '\n\n' + '\n\n'.join(r.lines) + '\n')
    for page in cut(p.f, r.figures, a.out):
        r.ask.append(f'page {page}: the figure\'s place isn\'t in the file, so its picture is the '
                     'whole page; crop it')
    print(f'wrote {a.out}: {len(r.lines)} blocks, {len(r.figures)} figures')
    if r.ask: print('CHECK:\n  ' + '\n  '.join(r.ask))


if __name__ == '__main__':
    main()
