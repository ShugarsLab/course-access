#!/usr/bin/env python3
'''
draft_transcript.py -- draft the transcript of a web article that was saved as a PDF. Experimental.

A saved web page has its article mixed with menus, ads and comments, in pages as long as the screen
was. The article's text has a font and a size of its own, so it can be told from the rest. You say
what each font is, and this copies the text out, in order, for build_transcript.py.

Usage:
    python3 draft_transcript.py fonts reading.pdf               # the fonts, with a sample of each
    python3 draft_transcript.py odd reading.pdf                 # wrong letters under the page
    python3 draft_transcript.py tables reading.pdf              # its tables, ready to paste in
    python3 draft_transcript.py draft reading.pdf rules.json -o body.md

rules.json:
  {"rules": [{"font": "Georgia-Bold", "size": 32, "role": "h1"},
             {"font": "Georgia", "size": 20, "role": "p"},
             {"font": "Franklin", "pages": [3, 4], "y": [1100, 1235], "role": "caption"},
             {"font": "Franklin", "role": "skip"}],
   "letters": [{"font": "Franklin", "from": "N", "to": "fi", "width": 0.5}]}

    rules      the first one that fits a letter wins. It can test "font" (part of its name), "size",
               "pages" ([first, last]), "y" and "x" ([from, to], in points from the top left). The
               "role" is h1 to h4, p, li, quote, caption or skip. "italic" and "bold": true mark the
               text so. "group" keeps text apart that has one role in two places. "start", for li,
               is a pattern that begins a new item
    letters    repairs letters that are stored as another letter under the page, which odd finds:
               "width", a share of the type size, tells a wrong N from a real one

Text that no rule covers is left out of the draft and listed, by page. Give it a rule, "skip"
included, until nothing is listed that belongs to the article. Links, italics and bold are kept, and
a paragraph that runs over a page is joined. Text is copied from the PDF, never retyped. It never
writes over a file.

The draft mixes up a table's columns. Skip the table's text there, and paste in what tables prints:
each table with lines or shading around its cells, as rows for build_transcript.py. A set of columns
with no lines isn't found, so type that one from the page.

A draft isn't finished: read it beside the page. Then add the lines at the top and the pictures
(build_transcript.py says how), and run compare_reading_text.py on the finished copy. Needs
pdfplumber.
'''
import argparse, json, os, re, sys, unicodedata
from collections import Counter, defaultdict

try: import pdfplumber
except ImportError: sys.exit('draft_transcript.py needs pdfplumber: python3 -m pip install -r '
                             'tools/requirements.txt')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml

LIGATURES = 'ﬀﬁﬂﬃﬄﬅﬆ'
# Signs that can stand between two letters. Any other is probably a letter stored wrong ("o>er").
IN_A_WORD = '\'’‘-–—./&@“”"():;,\u00ad\u200b\u2060'
MARKS = {'h1': '# ', 'h2': '## ', 'h3': '### ', 'h4': '#### ', 'li': '- ',
         'quote': 'pull quote: ', 'caption': 'caption: ', 'p': ''}
FIELDS = {'font', 'size', 'pages', 'y', 'x', 'role', 'italic', 'bold', 'group', 'start'}


def fonts(path):
    '''Print each font and size, how many letters it has, and where it first appears.'''
    count, first = Counter(), {}
    with pdfplumber.open(path) as pdf:
        for n, page in enumerate(pdf.pages, 1):
            for c in page.chars:
                k = (c['fontname'].split('+')[-1], round(c['size'], 1)); count[k] += 1
                s = first.setdefault(k, [n, int(c['top']), ''])
                if len(s[2]) < 60: s[2] += c['text']
    for k, v in count.most_common():
        print(f'{v:6} {k[0]} {k[1]}  p{first[k][0]} y{first[k][1]}  {first[k][2]!r}')


def odd_letters(path):
    '''Letters that are really another letter underneath, as [what to print]. In one font a letter
    has one width, so a letter with two widths is two shapes stored as one ("Frst" for "first").
    Signs that stand between two letters are listed too ("o>er" for "offer").'''
    widths, where, out = defaultdict(Counter), defaultdict(list), []
    with pdfplumber.open(path) as pdf:
        for n, page in enumerate(pdf.pages, 1):
            cs = page.chars
            for i, c in enumerate(cs):
                if not c['text'].strip(): continue
                w = round((c['x1'] - c['x0']) / c['size'], 2)
                k = (c['fontname'], c['text'])
                around = ''.join(x['text'] for x in cs[max(0, i - 5):i + 7])
                widths[k][w] += 1; where[(*k, w)].append(around)
                if (not c['text'].isalnum() and c['text'] not in IN_A_WORD
                        and 0 < i < len(cs) - 1
                        and cs[i - 1]['text'].isalpha() and cs[i + 1]['text'].isalpha()):
                    out.append(f'p{n} sign in a word: {around!r}  ({c["fontname"][-24:]})')
    for k, ws in widths.items():
        groups = []
        for w in sorted(ws):
            if groups and w - groups[-1][-1] <= 0.011: groups[-1].append(w)
            else: groups.append([w])
        for g in groups if len(groups) > 1 else []:
            seen = [x for w in g for x in where[(*k, w)]]
            out.append(f'{k[0][-26:]} {k[1]!r} width {g[0]}: {len(seen)} times, {seen[:5]}')
    return out


def tables(path):
    '''Print each table as rows for the transcript. Pages are laid out in boxes too, so a table has
    at least two rows with every cell filled.'''
    found = 0
    even = lambda t: ' '.join(re.sub(r'(?<=\w-)\n(?=\w)', '', t or '').split()).replace('*', '\\*')
    with pdfplumber.open(path) as pdf:
        for n, page in enumerate(pdf.pages, 1):
            for t in page.find_tables():
                rows = [[even(c) for c in row] for row in t.extract()]
                if sum(len(r) > 1 and all(r) for r in rows) < 2: continue
                found += 1; print(f'p{n} y{int(t.bbox[1])}')
                for r in rows:
                    if len([c for c in r if c]) > 1: print('| ' + ' | '.join(r) + ' |')
                    elif any(r): print(f'  one cell across the table: {"".join(r)}')
                print()
    if not found: print('no table with lines around its cells')


# ------------------------------------------------------------- the draft
def check_rules(conf):
    if not isinstance(conf, dict) or not isinstance(conf.get('rules'), list) or not conf['rules']:
        sys.exit('the rules are {"rules": [{"font": ..., "role": ...}, ...]}')
    for i, r in enumerate(conf['rules'], 1):
        if r.get('role') not in (*MARKS, 'skip'):
            sys.exit(f'rule {i}: "role" is {r.get("role")!r}; it can be '
                     f'{", ".join([*MARKS, "skip"])}')
        if set(r) - FIELDS: sys.exit(f'rule {i} has no {", ".join(sorted(set(r) - FIELDS))}')


def fits(rules, c, page):
    '''The place of the first rule a letter fits, or None.'''
    for i, r in enumerate(rules):
        if r.get('font', '') not in c['fontname']: continue
        if 'size' in r and abs(r['size'] - c['size']) >= 0.11: continue
        far = 1e9
        (p0, p1), (y0, y1), (x0, x1) = (r.get('pages', (1, far)), r.get('y', (-far, far)),
                                        r.get('x', (-far, far)))
        if p0 <= page <= p1 and y0 <= c['top'] < y1 and x0 <= c['x0'] < x1: return i
    return None


def link_letters(page, link, size, body):
    '''The ids of the letters in a link, and a warning or None. The box of a link over several lines
    covers other text too, so when some letters in it are underlined or have a color of their own,
    only those count.'''
    middle = lambda c: ((c['x0'] + c['x1']) / 2, (c['top'] + c['bottom']) / 2)
    inside = [c for c in page.chars if link['x0'] - 1 <= middle(c)[0] <= link['x1'] + 1
              and link['top'] - 2 <= middle(c)[1] <= link['bottom'] + 2]
    if link['bottom'] - link['top'] < size * 2.2: return {id(c) for c in inside}, None
    rules = [(l['x0'], l['x1'], l['top']) for l in page.rects + page.lines
             if l['x1'] - l['x0'] > 2 and abs(l['bottom'] - l['top']) < 3]
    under = lambda c: any(a - 1 <= middle(c)[0] <= b + 1
                          and -0.3 * c['size'] < t - c['bottom'] < 0.35 * c['size']
                          for a, b, t in rules)
    own = [c for c in inside if str(c.get('non_stroking_color')) != body or under(c)]
    if not own:
        many = len({round(c['bottom']) for c in inside}) > 1
        said = ''.join(c['text'] for c in inside)[:90]
        return {id(c) for c in inside}, f'which words are the link? {said!r}' if many else None
    ids = {id(c) for c in own}          # an underline breaks around g, j, p and y: close short gaps
    rows = defaultdict(list)
    for c in inside: rows[round(c['bottom'])].append(c)
    for row in rows.values():
        row.sort(key=lambda c: c['x0'])
        at = [i for i, c in enumerate(row) if id(c) in ids]
        for i, j in zip(at, at[1:]):
            if j - i <= 4: ids |= {id(c) for c in row[i:j]}
        if at and at[0] <= 2 and all(c['text'].strip() for c in row[:at[0]]):
            ids |= {id(c) for c in row[:at[0]]}
    return ids, None


def to_markdown(chars):
    '''Letters in order, each with its (link, italic, bold), as text for build_transcript.py.'''
    out, key, buf = [], None, ''
    def flush():
        nonlocal buf
        if not buf: return
        lead, body, tail = re.match(r'(\s*)(.*?)(\s*)$', buf, re.S).groups()
        if body:
            link, italic, bold = key; body = body.replace('*', '\\*')
            if link: body = f'[{body}]({link.replace(" ", "%20")})'
            elif bold: body = f'**{body}**'
            elif italic: body = f'*{body}*'
        out.append(lead + body + tail); buf = ''
    for text, k in chars:
        if k != key and not text.isspace(): flush(); key = k
        buf += text
    flush()
    return re.sub(r' {2,}', ' ', ''.join(out)).strip()


def in_lines(chars, near=0.35):
    '''Letters as lines, from the top down, each from left to right.'''
    out = []
    for c in sorted(chars, key=lambda c: (c['bottom'], c['x0'])):
        if out and abs(out[-1][0]['bottom'] - c['bottom']) < c['size'] * near: out[-1].append(c)
        else: out.append([c])
    return [sorted(l, key=lambda c: c['x0']) for l in out if any(c['text'].strip() for c in l)]


def line_text(line):
    '''A line's words, with a space where letters are apart.'''
    out, last = '', None
    for c in line:
        if last and c['x0'] - last['x1'] > max(1, c['size'] * 0.14): out += ' '
        out += c['text']; last = c
    return ' '.join(out.split())


class Drafter:
    '''Reads a PDF page by page into blocks: headings, paragraphs, items, captions.'''
    def __init__(self, conf):
        self.rules, self.letters = conf['rules'], conf.get('letters', [])
        self.blocks, self.warnings, self.unmatched = [], [], []
        self.gaps = defaultdict(Counter)        # line spacing of each kind, over the whole file

    def repair(self, c):
        '''A letter's text, put right where it is stored as another.'''
        t = c['text']
        for l in self.letters:
            if l['font'] in c['fontname'] and t == l['from'] and (
                    'width' not in l
                    or abs((c['x1'] - c['x0']) / c['size'] - l['width']) < 0.011):
                return l['to']
        return unicodedata.normalize('NFKC', t) if t in LIGATURES else t

    def sort(self, page, n):
        '''{kind: its letters} on a page. What no rule covers goes to unmatched.'''
        which = [(c, fits(self.rules, c, n)) for c in page.chars]
        chosen = [c for c, i in which if i is not None]
        body = Counter(str(c.get('non_stroking_color')) for c in chosen).most_common(1)
        links = {}
        for h in page.hyperlinks if chosen else []:
            if not h.get('uri'): continue
            ids, warning = link_letters(page, h, chosen[0]['size'], body[0][0])
            links.update(dict.fromkeys(ids, h['uri']))
            if warning: self.warnings.append(f'p{n}: {warning}')
        kinds = defaultdict(list)
        for c, i in which:
            if i is None or self.rules[i]['role'] == 'skip': continue
            r = self.rules[i]
            kinds[r['role'], r.get('group')].append(
                dict(c, link=links.get(id(c)), text=self.repair(c), rule=r))
        for line in in_lines([c for c, i in which if i is None]):
            self.unmatched.append((n, int(line[0]['top']), line[0]['fontname'].split('+')[-1],
                                   round(line[0]['size'], 1), line_text(line)))
        return kinds

    def page(self, page, n):
        kinds = self.sort(page, n)
        rows = sorted(((kind, line) for kind, cs in kinds.items() for line in in_lines(cs)),
                      key=lambda r: r[1][0]['top'])
        pitch, right = {}, {}
        for kind in kinds:
            mine = [line for k, line in rows if k == kind]
            tops = [line[0]['top'] for line in mine]
            self.gaps[kind].update(round(b - a) for a, b in zip(tops, tops[1:]) if b - a > 2)
            most = max(self.gaps[kind].values(), default=0)
            pitch[kind] = min((g for g, k in self.gaps[kind].items() if k >= max(1, most * 0.3)),
                              default=99)
            right[kind] = max((c['x1'] for line in mine for c in line), default=0)
        for kind, line in rows: self.line(kind, line, n, pitch[kind], right[kind])

    def line(self, kind, line, n, pitch, right):
        '''Add a line to the block it carries on, or start a new one.'''
        role, pieces, last = kind[0], [], None
        for c in line:
            if (last and c['x0'] - last['x1'] > max(1, c['size'] * 0.14)
                    and not last['text'].isspace() and not c['text'].isspace()):
                pieces.append((' ', pieces[-1][1]))
            pieces.append((c['text'], (c['link'], bool(c['rule'].get('italic')),
                                       bool(c['rule'].get('bold')))))
            last = c
        top, size = line[0]['top'], line[0]['size']
        text = ''.join(t for t, _ in pieces).strip()
        # the last block of this kind, with no heading since (a caption beside the text, or on the
        # page it runs over, doesn't break a paragraph)
        block = next((b for b in reversed(self.blocks)
                      if b['kind'] == kind or b['kind'][0][0] == 'h'), None)
        if block is None or block['kind'] != kind: new = True
        elif block['at'][0] == n:
            new = top - block['at'][1] > (pitch * 1.35 if role in ('p', 'li') else size * 1.9)
        elif role in ('p', 'li'):           # on a new page: did the last line end a paragraph?
            new = (re.search(r'[.?!:”"’)]$', block['text'].strip()) is not None
                   and block['x1'] < block['right'] - size * 5)
        else: new = True
        start = line[0]['rule'].get('start')
        if role == 'li' and start and re.match(start, text): new = True
        if new:
            block = {'kind': kind, 'chars': pieces, 'text': text, 'page': n, 'y': int(top)}
            self.blocks.append(block)
        else:
            # no space after a hyphen or a dash at a line's end, unless it hangs ("two- or three-")
            tight = (re.search(r'\w[-\u00ad\u2014]$', block['text'])
                     and not re.match(r'(?:and|or)\b', text))
            if (block['at'][0] != n
                    and ' '.join(text.split()[:4]) in block['text'][-300:]):
                self.warnings.append(f'p{n}: these words may repeat the page before: {text[:80]!r}')
            if not tight: block['chars'].append((' ', block['chars'][-1][1]))
            block['chars'] += pieces; block['text'] += ('' if tight else ' ') + text
        block.update(x1=line[-1]['x1'], right=right, at=(n, top))


def draft(path, conf):
    '''
    Primary function: (blocks, their lines for the transcript, what no rule covered, warnings).
    What no rule covered is [(page, y, font, size, text)], a line at a time.
    '''
    check_rules(conf)
    d = Drafter(conf)
    with pdfplumber.open(path) as pdf:
        for n, page in enumerate(pdf.pages, 1): d.page(page, n)
    out = []
    for b in d.blocks:
        role = b['kind'][0]
        text = (re.sub(r'\s+', ' ', b['text']).replace('*', '\\*') if role[0] == 'h'
                else to_markdown(b['chars']))
        out.append(MARKS[role] + text.replace('\u00ad', ''))
    return d.blocks, out, d.unmatched, d.warnings


def main():
    ap = argparse.ArgumentParser(description='Draft a transcript of a saved web article by its '
                                             'fonts.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    for name, what in (('fonts', 'list the fonts'), ('odd', 'find letters stored wrong'),
                       ('tables', 'list the tables, as rows'),
                       ('draft', 'write the draft')):
        s = sub.add_parser(name, help=what); s.add_argument('pdf')
        if name == 'draft':
            s.add_argument('rules', help='what each font is (rules.json)')
            s.add_argument('-o', '--out', required=True, help='the transcript to write (.md)')
    a = ap.parse_args()
    if not os.path.isfile(a.pdf): sys.exit(f'not found: {a.pdf}')
    if a.cmd == 'fonts': return fonts(a.pdf)
    if a.cmd == 'tables': return tables(a.pdf)
    if a.cmd == 'odd':
        print('\n'.join(odd_letters(a.pdf)) or 'no letters that look stored wrong'); return None
    ooxml.check_output(a.out, [a.pdf, a.rules])
    if os.path.exists(a.out): sys.exit(f'{a.out} exists; refusing to overwrite')
    try:
        with open(a.rules, encoding='utf-8') as fh: conf = json.load(fh)
    except ValueError as err: sys.exit(f'{a.rules} isn\'t a list this can read: {err}')
    blocks, out, unmatched, warnings = draft(a.pdf, conf)
    if not blocks: sys.exit('no rule fits any text in this file; run fonts to see what is there')
    with open(a.out, 'w', encoding='utf-8') as fh: fh.write('\n\n'.join(out) + '\n')
    for b, o in zip(blocks, out): print(f'p{b["page"]} y{b["y"]:<6}{o[:70]!r} ... {o[-26:]!r}')
    if unmatched:
        print(f'\nLEFT OUT, WITH NO RULE ({len(unmatched)} lines): give each a rule, "skip" '
              'included')
        for n, y, font, size, text in unmatched:
            print(f'  p{n} y{y}  {font} {size}  {text[:80]!r}')
    if warnings: print('\nCHECK:\n  ' + '\n  '.join(warnings))
    print(f'\nwrote {a.out}: {len(blocks)} blocks. Read it beside the page')


if __name__ == '__main__':
    main()
