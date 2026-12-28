#!/usr/bin/env python3
'''
read_scan.py -- read a scanned reading's text off its pages, and list the words to check.
Experimental.

A scan is pictures of pages, so a screen reader finds nothing, or finds hidden text that some other
program guessed at. This reads each page twice, at two sizes, with Tesseract (free). It drafts a
transcript for build_transcript.py, and a page that shows each doubtful word as printed, beside how
it was read. Text recognition is good at paragraphs and poor at what matters most: "<1" becomes "<i"
and "125" can become "175". So check every word on the list against its picture.

Usage:
    python3 read_scan.py reading.pdf -o folder [--first-page 17] [--pages 3-8] [--split]
                                               [--lang eng] [--all-numbers]

It writes a new folder:
    reading.md      the draft, with {p17} where each printed page starts
    check.html      the doubtful words, each with its picture; open it in a browser
    check.json      the same list, for an assistant

A word is doubtful when the two readings differ, when only one of them has it, when Tesseract was
unsure of it, when it mixes letters with numbers or signs, or when text already in the file says
something else. --all-numbers
lists every number too: use it for a reading with measurements or statistics. A word that both
readings got wrong the same way isn't listed, so read the draft beside the pages as well.

--split is for a scan with two book pages on each sheet. --first-page is the printed number of the
first page it reads: with --pages 3-8, that is page 3 of the file. A word split over the end of a
line is joined, and listed if the draft doesn't have it whole elsewhere. A line that repeats at the
top or bottom of the pages, such as a running head, is left out of the draft and listed. Tables,
figures, notes and columns need a person: Tesseract reads the words of a table, not its rows.

Needs Tesseract (tesseract-ocr.github.io), poppler's pdftoppm, Pillow, and pdfplumber to compare
text already in the file.
'''
import argparse, base64, collections, csv, difflib, html, io, json, os, re, shutil, subprocess
import sys, tempfile

from concurrent.futures import ThreadPoolExecutor
from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pdf_audit import join_split_words

DPI, SECOND = 300, 400          # the two sizes each page is read at
UNSURE = 60                     # Tesseract's own confidence, out of 100
EDGE = 0.14                     # how much of the page's height counts as its top or bottom
Word = collections.namedtuple('Word', 'text sure box par line')     # box: left, top, right, bottom


def tesseract(image, lang):
    '''A page's words in order. The boxes are shares of the page.'''
    done = subprocess.run(['tesseract', image, '-', '-l', lang, '--psm', '3', 'tsv'],
                          capture_output=True, text=True, encoding='utf-8',
                          env={**os.environ, 'OMP_THREAD_LIMIT': '1'})      # a page for each core
    if done.returncode: sys.exit(f'Tesseract stopped: {done.stderr.strip()[-300:]}')
    with Image.open(image) as im: wide, high = im.size
    out = []
    for r in csv.DictReader(io.StringIO(done.stdout), delimiter='\t', quoting=csv.QUOTE_NONE):
        text = (r.get('text') or '').strip()
        if r['level'] != '5' or not text: continue
        x, y, w, h = (int(r[k]) for k in ('left', 'top', 'width', 'height'))
        box = x / wide, y / high, (x + w) / wide, (y + h) / high
        par = r['block_num'], r['par_num']
        out.append(Word(text, float(r['conf']), box, par, (*par, r['line_num'])))
    return out


def render(pdf, page, dpi, folder, split):
    '''A page as one picture, or two for a sheet with two book pages: [path].'''
    base = os.path.join(folder, f'{page}-{dpi}')
    subprocess.run(['pdftoppm', '-r', str(dpi), '-gray', '-f', str(page), '-l', str(page), '-png',
                    '-singlefile', pdf, base], check=True, stderr=subprocess.DEVNULL)
    if not split: return [base + '.png']
    out = []
    with Image.open(base + '.png') as im:
        half = im.width // 2
        for k, box in enumerate(((0, 0, half, im.height), (half, 0, im.width, im.height))):
            out.append(f'{base}-{k}.png'); im.crop(box).save(out[-1])
    return out


def hidden_text(path, pages, split):
    '''{place in the reading order: its words} for text already in the file.'''
    try: import pdfplumber
    except ImportError: return {}
    out = {}
    with pdfplumber.open(path) as pdf:
        at = 0
        for n in pages:
            page = pdf.pages[n - 1]
            halves = [(0, 0.5), (0.5, 1)] if split else [(0, 1)]
            for a, b in halves:
                part = page.crop((a * page.width, 0, b * page.width, page.height))
                out[at] = [w['text'] for w in part.extract_words()]; at += 1
    return out


EVEN = str.maketrans('‘’“”—', '\'\'"" ')
bare = lambda w: re.sub(r'^[^\w<>=±−-]+|[^\w%°]+$', '', w.translate(EVEN))


def matched(first, other):
    '''For each word of first (texts), what other has in its place: the same word, other words, or
    '' where it has none.'''
    out = [''] * len(first)
    a, b = [bare(w) or w for w in first], [bare(w) or w for w in other]
    for op, i, j, k, l in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op == 'equal':
            for x in range(i, j): out[x] = first[x]
        elif op == 'replace' and j - i == l - k:
            for x in range(i, j): out[x] = other[k + x - i]
        elif op == 'replace':
            for x in range(i, j): out[x] = ' '.join(other[k:l])
    return out


def doubts(words, second, stored, every_number):
    '''[(place, why, second reading, stored text)] for a page's doubtful words.'''
    texts = [w.text for w in words]
    again = matched(texts, second)
    held = matched(texts, stored) if stored else None
    out = []
    for i, w in enumerate(words):
        why = []
        if again[i] != w.text: why.append('two readings')
        if w.sure < UNSURE: why.append('unsure')
        core = bare(w.text)
        if re.search(r'\d', core) and re.search(r'[^\W\d]|[<>=±^~]', core): why.append('mixed')
        elif re.search(r'[<>=±°µμ]', w.text): why.append('sign')
        if held and held[i] != w.text and held[i]: why.append('the file says otherwise')
        if every_number and re.search(r'\d', core): why.append('number')
        if why: out.append((i, why, again[i], held[i] if held else None))
    return out


def gaps(words, second, stored):
    '''[(place, second reading, stored text)] for words that the draft doesn't have at all: the
    other reading, or the text already in the file, has them just before that place.'''
    found = {}
    for k, other in ((0, second), (1, stored or [])):
        a, b = ([bare(w) or w for w in ws] for ws in ([w.text for w in words], other))
        for op, i, _, x, y in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
            said = ' '.join(other[x:y])
            if op == 'insert' and re.search(r'\w', said): found.setdefault(i, ['', ''])[k] = said
    return [(i, again, held or None) for i, (again, held) in sorted(found.items())]


def around(words, i):
    '''The part of the page from the word before a place to the word after it.'''
    boxes = [w.box for w in words[max(0, i - 1):i + 1]] or [(0, 0, 1, 1)]
    return tuple(f(b[k] for b in boxes) for k, f in enumerate((min, min, max, max)))


def lines_of(words):
    '''The words as lines: [[place, ...]].'''
    out = []
    for i, w in enumerate(words):
        if out and words[out[-1][-1]].line == w.line: out[-1].append(i)
        else: out.append([i])
    return out


def running(pages):
    '''{(page, place)} of the words in lines that repeat at the top or bottom of three pages (or
    both, of two), or that are only a page number there; and what those lines say.'''
    seen, spots = collections.defaultdict(set), collections.defaultdict(list)
    for n, words in enumerate(pages):
        for line in lines_of(words):
            top, bottom = words[line[0]].box[1], words[line[0]].box[3]
            if EDGE < bottom and top < 1 - EDGE: continue
            text = ' '.join(words[i].text for i in line)
            k = re.sub(r'[\W_]+', ' ', re.sub(r'\d+', '#', text)).strip().lower() or '#'
            if re.fullmatch(r'[\divxl]{1,5}', text.lower()): k = '#'
            seen[k].add(n); spots[k].append((n, line, text))
    skip, said = set(), []
    for k, where in spots.items():
        if k != '#' and len(seen[k]) < min(3, max(2, len(pages))): continue
        for n, line, text in where:
            skip |= {(n, i) for i in line}; said.append(text)
    return skip, said


def draft(pages, skip, first):
    '''(the transcript, notes on the words split over a line). It has a paragraph for each of
    Tesseract's, joined over a page where the last one didn't end.'''
    out = []
    for n, words in enumerate(pages):
        mark, pars = f'{{p{first + n}}}', []
        for i, w in enumerate(words):
            if (n, i) in skip: continue
            text = w.text.replace('*', '\\*').replace('|', 'I' if w.text == '|' else '|')
            if pars and pars[-1][0] == w.par:
                split = pars[-1][2] != w.line and re.search(r'[a-z]-$', pars[-1][1])
                pars[-1][1] += ('\ue010' if split and re.match('[a-z]', text) else ' ') + text
                pars[-1][2] = w.line
            else: pars.append([w.par, text, w.line])
        texts = [p[1] for p in pars]
        if texts and out and re.search(r'[\w,;-]$', out[-1]) and re.match('[a-z]', texts[0]):
            out[-1] += ('\ue010' if re.search(r'[a-z]-$', out[-1]) else ' ') + mark + texts.pop(0)
        elif texts: texts[0] = mark + texts[0]
        else: texts = [mark]
        out += texts
    return join_split_words(out)


def crop(image, box):
    '''A word as printed, with a little around it, as a data: address.'''
    with Image.open(image) as im:
        w, h = im.size
        tall = max(box[3] - box[1], 0.01)
        spot = (max(0, int((box[0] - 0.08) * w)), max(0, int((box[1] - tall * 0.6) * h)),
                min(w, int((box[2] + 0.08) * w)), min(h, int((box[3] + tall * 0.6) * h)))
        buf = io.BytesIO(); im.crop(spot).convert('L').save(buf, 'PNG')
    return 'data:image/png;base64,' + base64.b64encode(buf.getvalue()).decode('ascii')


def check_page(name, rows, has_stored):
    '''The list as a web page.'''
    e = html.escape
    out = ['<!DOCTYPE html>', '<html lang="en"><head><meta charset="utf-8">',
           f'<title>Words to check in {e(name)}</title>',
           '<style>body{font-family:system-ui,sans-serif;margin:2em}td,th{border:1px solid #767676;'
           'padding:.4em;text-align:left;vertical-align:top}table{border-collapse:collapse}'
           'img{max-width:36em;height:auto}</style></head><body>',
           f'<h1>Words to check in {e(name)}</h1>',
           '<p>Compare each word with its picture, and correct the draft where it is wrong.</p>',
           '<table><thead><tr><th scope="col">Page</th><th scope="col">As printed</th>'
           '<th scope="col">In the draft</th><th scope="col">Second reading</th>'
           + '<th scope="col">Already in the file</th>' * has_stored
           + '<th scope="col">Why</th></tr></thead><tbody>']
    for r in rows:
        out.append(f'<tr><td>{r["page"]}</td><td><img src="{r["image"]}" alt="The word as printed, '
                   f'page {r["page"]}"></td><th scope="row">{e(r["draft"] or "(nothing)")}</th>'
                   f'<td>{e(r["second"] or "(nothing)")}</td>'
                   + f'<td>{e(r["stored"] or "")}</td>' * has_stored
                   + f'<td>{e(", ".join(r["why"]))}</td></tr>')
    return '\n'.join(out + ['</tbody></table></body></html>'])


def pages_wanted(text, count):
    '''"3-8", "5" or None as page numbers in the file.'''
    if not text: return list(range(1, count + 1))
    m = re.fullmatch(r'(\d+)(?:-(\d+))?', text)
    a, b = (int(m[1]), int(m[2] or m[1])) if m else (0, 0)
    if not 1 <= a <= b <= count: sys.exit(f'--pages is one page or a range, 1 to {count}')
    return list(range(a, b + 1))


def main():
    ap = argparse.ArgumentParser(description='Read a scan\'s text off its pages, and list the '
                                             'words to check.')
    ap.add_argument('pdf'); ap.add_argument('-o', '--out', required=True, help='a new folder')
    ap.add_argument('--first-page', type=int, default=1,
                    help='the printed number of the first page it reads')
    ap.add_argument('--pages', help='the pages of the file to read, such as 3-8')
    ap.add_argument('--split', action='store_true', help='two book pages on each sheet')
    ap.add_argument('--lang', default='eng', help='Tesseract\'s name for the language')
    ap.add_argument('--all-numbers', action='store_true', help='list every number')
    a = ap.parse_args()
    if not os.path.isfile(a.pdf): sys.exit(f'not found: {a.pdf}')
    if os.path.exists(a.out): sys.exit(f'{a.out} exists; choose a new folder')
    for tool, what in (('tesseract', 'Tesseract, tesseract-ocr.github.io'),
                       ('pdftoppm', 'poppler')):
        if not shutil.which(tool): sys.exit(f'{tool} wasn\'t found; install {what}')
    import pikepdf
    with pikepdf.open(a.pdf) as f: wanted = pages_wanted(a.pages, len(f.pages))
    name = os.path.splitext(os.path.basename(a.pdf))[0]
    stored = hidden_text(a.pdf, wanted, a.split)
    pages, rows = [], []
    with tempfile.TemporaryDirectory() as tmp:
        def read(n):
            '''A page of the file: [(its picture, its words, the second reading)].'''
            out = []
            for one, two in zip(*(render(a.pdf, n, d, tmp, a.split) for d in (DPI, SECOND))):
                out.append((one, tesseract(one, a.lang),
                            [w.text for w in tesseract(two, a.lang)]))
                os.remove(two)
            print(f'read page {n}', file=sys.stderr); return out
        with ThreadPoolExecutor(os.cpu_count() or 1) as pool:
            sheets = [x for sheet in pool.map(read, wanted) for x in sheet]
        images = [image for image, _, _ in sheets]
        for at, (_, words, second) in enumerate(sheets):
            pages.append(words)
            for i, why, again, held in doubts(words, second, stored.get(at), a.all_numbers):
                rows.append((at, i, why, again, held))
        skip, left_out = running(pages)
        gone = [(at, i, again, held) for at, (_, words, second) in enumerate(sheets)
                for i, again, held in gaps(words, second, stored.get(at))]
        found = [{'page': a.first_page + at, 'draft': pages[at][i].text, 'second': again,
                  'stored': held, 'why': why,
                  'around': ' '.join(w.text for w in pages[at][max(0, i - 4):i + 5]),
                  'image': crop(images[at], pages[at][i].box)}
                 for at, i, why, again, held in rows if (at, i) not in skip]
        found += [{'page': a.first_page + at, 'draft': '', 'second': again, 'stored': held,
                   'why': ['not in the draft'],
                   'around': ' '.join(w.text for w in pages[at][max(0, i - 4):i]) + ' ... '
                             + ' '.join(w.text for w in pages[at][i:i + 4]),
                   'image': crop(images[at], around(pages[at], i))} for at, i, again, held in gone]
        found.sort(key=lambda r: r['page'])
    os.makedirs(a.out)
    put = lambda file, text: open(os.path.join(a.out, file), 'w', encoding='utf-8').write(text)
    top = f'title: \nlang: \nfirst page: {a.first_page}\n\n'
    text, notes = draft(pages, skip, a.first_page)
    put(name + '.md', top + '\n\n'.join(text) + '\n')
    put('check.html', check_page(name, found, any(stored.values())))
    put('check.json', json.dumps([{k: v for k, v in r.items() if k != 'image'} for r in found],
                                 indent=1, ensure_ascii=False))
    total = sum(map(len, pages))
    print(f'wrote {a.out}: {total} words on {len(pages)} pages, {len(found)} to check '
          '(check.html)')
    if left_out: print('left out as running heads or page numbers: '
                       + '; '.join(dict.fromkeys(left_out)))
    if notes: print('\n'.join(notes))
    wrong = [r for r in found if 'the file says otherwise' in r['why']]
    if wrong: print(f'{len(wrong)} words differ from the text already in the file, such as '
                    + ', '.join(f'p{r["page"]} {r["draft"]!r} for {r["stored"]!r}'
                                for r in wrong[:5]))


if __name__ == '__main__':
    main()
