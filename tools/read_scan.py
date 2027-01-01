#!/usr/bin/env python3
'''
read_scan.py -- read a scanned reading's text off its pages, and list the words to check.
Experimental.

A scan is pictures of pages, so a screen reader finds nothing, or finds hidden text that some other
program guessed at. This reads each page twice, at two sizes, with Tesseract (free), and once more
to look for lines that both readings skipped. It drafts a transcript for build_transcript.py, and a
page that shows each doubtful word as printed, beside how it was read. Text recognition is good at
paragraphs and poor at what matters most: "<1" becomes "<i" and "125" can become "175". So check
every word on the list against its picture.

Usage:
    python3 read_scan.py reading.pdf -o folder [--first-page 17] [--pages 3-8] [--split]
                                               [--lang eng] [--all-numbers]
    python3 read_scan.py reading.pdf --show phrases.txt -o folder [--first-page 17]

The first writes a new folder:
    reading.md      the draft, with {p17} where each printed page starts
    check.html      the doubtful words, each with its picture; open it in a browser
    check.json      the same list, for an assistant

A word is doubtful when the two readings differ, when only one of them has it, when Tesseract was
unsure of it, when it mixes letters with numbers or signs, or when text already in the file says
something else. So is a word whose punctuation can't be right: a comma before a word that starts a
sentence ("face, The"), a period before a small letter, a mark at the wrong end of a word, or a
quotation mark or bracket with no partner. (The first two are for English.) --all-numbers lists
every number too: use it for a reading with measurements or statistics. A word that both readings
got wrong the same way isn't listed, so read the draft beside the pages as well. A line that both
skipped is listed if the third reading has it: type it in from its picture. A tilted page is read
once more at its other angle, since turning a page can change a word.

--show is for what that reading turns up. List each phrase that looks wrong, on a line of its own
after its page in the draft, with a few words around it so that it can be found:

    27: and so on, er when he sees himself

It finds each one on the scan and writes a picture of those lines (page-27-1.png), and a page with
all of them (phrases.html). If the letters, digits or signs there aren't just the same, it says that
the match is only a possible one, and gives the words there. Printed page numbers can skip, so go by
the draft's, and look at the number on the page. Then decide each: the page has it, so the error is
the author's or the publisher's; or it was misread; or the page can't settle it, so ask. Use the
same --pages, --split and --first-page as for the draft. It exits with status 1 if a phrase wasn't
found.

A sideways page is turned upright first, and a tilted one straightened, up to 10 degrees, unless it
reads clearly worse for it. --split is for a scan with two book pages on each sheet: it finds where
they meet, which is often not the middle. --first-page is the printed number of the first page it
reads: with --pages 3-8, that is page 3 of the file. With --split every sheet counts as two pages, a
title page alone on its sheet included, so start after that one. A word split over the end of a line
is joined, and listed if the draft doesn't have it whole elsewhere. A line that repeats at the top
or bottom of the pages, such as a running head, is left out of the draft and listed. So are the
marks that a dark gutter or a book's edge leaves beside the text; one that may be a word or a number
is also on the list to check. Where a shadow or a pen's underline touches the words themselves,
letters are often lost: check those lines against the page. It also names lines that may be in the
wrong order. Tables, figures, notes and columns need a person: Tesseract reads the words of a table,
not its rows.

Needs Tesseract (tesseract-ocr.github.io), poppler's pdftoppm, Pillow, and pdfplumber to compare
text already in the file.
'''
import argparse, base64, collections, csv, difflib, functools, html, io, json, math, os, re
import shutil, subprocess, sys, tempfile

from concurrent.futures import ThreadPoolExecutor
from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pdf_audit import join_split_words

DPI, SECOND = 300, 400          # the two sizes each page is read at
UNSURE = 60                     # Tesseract's own confidence, out of 100
EDGE = 0.14                     # how much of the page's height counts as its top or bottom
TURN_SURE = 2                   # Tesseract's confidence that a page is sideways
SLACK = 0.004                   # how close to the edge of the text, as a share of the width
ALIKE = 0.75                    # how much of a phrase has to match the page, out of 1
# Words that start a sentence, and seldom have a capital after a comma
STARTS = set('A An And As At Both But By For From He Hence How However If In It Its No Of On Or '
             'Our She So Such That The Their Then There These They This Those Though Thus To We '
             'What When Where Which While Who Why With Yet'.split())
# Each of these has a period that doesn't end a sentence
SHORT = set('al approx art ca cf ch chap chs col dept ed eds esp est etc ex fig figs ff ibid '
            'inc jr ltd max min ms mss mr mrs dr no nos op cit p par pl pp pt repr rev sec sect '
            'ser sr st trans tr univ viz vol vols vs'.split())
SIGNS = r'[-–−<>=±≤≥+%°$£€~]'        # with a number, part of it
Word = collections.namedtuple('Word', 'text sure box par line')     # box: left, top, right, bottom


def tesseract(image, lang, how='3'):
    '''A page's words in order. The boxes are shares of the page. how is Tesseract's --psm: 3 finds
    the page's columns and blocks itself, and 6 takes it as one block.'''
    done = subprocess.run(['tesseract', image, '-', '-l', lang, '--psm', how, 'tsv'],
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


def picture_of(pdf, page, dpi, folder, name=''):
    '''A page of the file as a picture: its path.'''
    base = os.path.join(folder, f'{name}{page}-{dpi}')
    subprocess.run(['pdftoppm', '-r', str(dpi), '-gray', '-f', str(page), '-l', str(page), '-png',
                    '-singlefile', pdf, base], check=True, stderr=subprocess.DEVNULL)
    return base + '.png'


def upright(image):
    '''How far to turn a page so that its lines run across, in degrees to the right: 0, 90, 180 or
    270. Tesseract can't tell for a page with few words; then it is None.'''
    done = subprocess.run(['tesseract', image, '-', '--psm', '0'], capture_output=True, text=True,
                          encoding='utf-8', env={**os.environ, 'OMP_THREAD_LIMIT': '1'})
    said = done.stdout + done.stderr
    turn = re.search(r'Rotate: (\d+)', said)
    sure = re.search(r'Orientation confidence: ([\d.]+)', said)
    return int(turn[1]) if turn and sure and float(sure[1]) >= TURN_SURE else None


def turned(image, turn):
    if turn:
        with Image.open(image) as im: im.rotate(-turn, expand=True, fillcolor=255).save(image)
    return image


def is_wide(image):
    with Image.open(image) as im: return im.width > im.height


def gutter(image, lang):
    '''Where a sheet's two book pages meet, as a share of its width: the middle of the widest gap
    between words near the center. Half, if there is no gap.'''
    spans = [(w.box[0], w.box[2]) for w in tesseract(image, lang)
             if w.sure >= UNSURE and re.search(r'\w\w', w.text)]
    if not spans: return 0.5
    places = [k / 400 for k in range(120, 281)]             # from 0.3 to 0.7
    crossed = [sum(a < x < b for a, b in spans) for x in places]
    best, start = (0, 0.5), None
    for k, n in enumerate(crossed + [None]):
        if n == min(crossed): start = k if start is None else start
        elif start is not None:
            best = max(best, (k - start, (places[start] + places[k - 1]) / 2)); start = None
    return best[1]


def cut(image, at):
    '''The two halves of a sheet: [path, path].'''
    out = []
    with Image.open(image) as im:
        x = round(im.width * at)
        for k, box in enumerate(((0, 0, x, im.height), (x, 0, im.width, im.height))):
            out.append(f'{image[:-4]}-{k}.png'); im.crop(box).save(out[-1])
    return out


def tilt(image):
    '''How far to turn a page so that its lines are level, in degrees. The more level they are, the
    more the rows of the picture differ from the ones beside them.'''
    with Image.open(image) as im:
        small = im.convert('L').resize((im.width // 4, im.height // 4))
    def level(degrees):
        rows = small.rotate(degrees, fillcolor=255).resize((1, small.height), Image.BOX)
        rows = rows.tobytes()
        return sum((a - b) ** 2 for a, b in zip(rows, rows[1:]))
    return max((k / 10 for k in range(-100, 101)), key=lambda d: (level(d), -abs(d)))


clear = lambda words: sum(w.sure >= 80 and len(bare(w.text)) > 2 for w in words)


def straight(images, lang):
    '''Straightens pictures of the same page: on a tilted page, Tesseract can skip lines. Returns
    (the first one's words, its words at the other angle, or None for a level page). Sloping lines
    in a chart can look like a tilt, so a page that reads clearly worse for it is left alone.'''
    before, turn = tesseract(images[0], lang), tilt(images[0])
    if abs(turn) < 0.2: return before, None
    for image in images:
        with Image.open(image) as im: page = im.convert('L')
        page.rotate(turn, resample=Image.BICUBIC, fillcolor=255).save(image + '.png')
    after = tesseract(images[0] + '.png', lang)
    worse = clear(after) < 0.95 * clear(before)
    for image in images:
        if worse: os.remove(image + '.png')
        else: os.replace(image + '.png', image)
    with Image.open(images[0]) as im: size = im.size
    if worse: return before, moved(after, -turn, size)
    return after, moved(before, turn, size)


def moved(words, turn, size):
    '''Words with their boxes where they are once the page is turned.'''
    (wide, high), c, s = size, math.cos(math.radians(turn)), math.sin(math.radians(turn))
    out = []
    for w in words:
        x, y = ((v - 0.5) * n for v, n in zip(middle(w), size))
        x, y = (x * c + y * s) / wide + 0.5, (y * c - x * s) / high + 0.5
        a, b = (w.box[2] - w.box[0]) / 2, (w.box[3] - w.box[1]) / 2
        out.append(w._replace(box=(x - a, y - b, x + a, y + b)))
    return out


def way_up(pdf, page, count, folder):
    '''(how far to turn a page of the file, whether that is a guess). For a page with few words,
    such as a title page, the guess is the turn of the nearest page that Tesseract can tell.'''
    near = sorted(range(1, count + 1), key=lambda n: (abs(n - page), n))[:7]
    for n in near:
        image = picture_of(pdf, n, 200, folder, f'way-{page}-'); turn = upright(image)
        os.remove(image)
        if turn is not None: return turn, n != page
    return 0, True


def halves(pdf, page, count, folder, split, lang, sizes):
    '''A page of the file, turned upright, cut in two if it holds two book pages, and straightened:
    ([([its picture at each size], its words, its words at the other angle), ...], how far
    it was turned, whether that is a guess, where it was cut).'''
    turn, guess = way_up(pdf, page, count, folder)
    images = [turned(picture_of(pdf, page, d, folder), turn) for d in sizes]
    at = gutter(images[0], lang) if split else None
    parts = [cut(image, at) for image in images] if split else [[image] for image in images]
    return [(x, *straight(x, lang)) for x in zip(*parts)], turn, guess, at


def hidden_text(path, pages):
    '''{place in the reading order: its words} for text already in the file. pages is [(page of the
    file, how far it was turned, whether that is a guess, where it was cut)]. Text under a page that
    was turned is left alone.'''
    try: import pdfplumber
    except ImportError: return {}
    out, at = {}, 0
    with pdfplumber.open(path) as pdf:
        for n, turn, _, cut_at in pages:
            page = pdf.pages[n - 1]
            for a, b in ((0, cut_at), (cut_at, 1)) if cut_at else ((0, 1),):
                part = page.crop((a * page.width, 0, b * page.width, page.height))
                out[at] = [] if turn else [w['text'] for w in part.extract_words()]
                at += 1
    return out


def gibberish(words, held):
    '''Whether the text already in the file is no use: most of the page's longer words aren't in it.
    Another program may have read the page while it was sideways.'''
    longer = [w.text.lower() for w in words if re.fullmatch(r'[^\W\d_]{4,}', w.text)]
    has = {bare(w).lower() for w in held}
    return len(longer) > 20 and sum(w in has for w in longer) < len(longer) / 2


EVEN = str.maketrans('‘’“”—', '\'\'"" ')
bare = lambda w: re.sub(r'^[^\w<>=±−-]+|[^\w%°]+$', '', w.translate(EVEN))


def key(text):
    '''What has to be the same in two readings of a word: its letters and digits, a sign before a
    number, and a hyphen at the end, which joins it to the next line.'''
    core = bare(text) or text
    sign = re.search(r'([-–−+<>=±≤≥~$£€])[(.]?\d', text)
    if sign: core = re.sub('[–−]', '-', sign[1]) + core.lstrip('-–−+<>=±≤≥~$£€')
    return core + '-' * bool(re.search(r'[a-z]-$', text))


def matched(first, other):
    '''For each word of first (texts), what other has in its place: the same word, other words, or
    '' where it has none.'''
    out = [''] * len(first)
    a, b = [key(w) for w in first], [key(w) for w in other]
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
    '''[(place, second reading, stored text, its places in the second reading)] for words that the
    draft doesn't have at all: the other reading, or the text already in the file, has them just
    before that place.'''
    found, where = {}, {}
    for k, other in ((0, second), (1, stored or [])):
        a, b = ([key(w) for w in ws] for ws in ([w.text for w in words], other))
        for op, i, _, x, y in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
            said = ' '.join(other[x:y])
            sign = (re.fullmatch(SIGNS, said) and i < len(words)
                    and re.match(r'\d', words[i].text))
            if op == 'insert' and (sign or re.search(r'\w', said)):
                found.setdefault(i, ['', ''])[k] = said
                if k == 0: where[i] = range(x, y)
    return [(i, again, held or None, where.get(i, ())) for i, (again, held) in
            sorted(found.items())]


def other_angle(words, other, listed, known):
    '''[(place, the words there, whether the draft has none)] where the page read differently at the
    other angle, and no other reading shows it. listed is the places already on the list, and known
    counts the words that Tesseract was sure of in the scan. A word that the scan has elsewhere is
    left alone if the other angle's isn't one, and wasn't surer.'''
    a, b = [key(w.text) for w in words], [key(w.text) for w in other]
    name = lambda w: bare(w.text).lower()
    has = lambda ws, own=0: all(known[name(w)] > own * (w.sure >= 80) for w in ws)
    text = lambda w: re.search(r'\d', w.text) or w.sure >= 80 and re.search(r'[^\W_]{2}', w.text)
    out = []
    for op, i, j, k, l in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        here, there = words[i:j], other[k:l]
        if op in ('equal', 'delete') or any(x in listed for x in range(i, j)): continue
        if op == 'insert':
            if any(map(text, there)): out.append((i, there, True))
            continue
        if [x.lower() for x in a[i:j]] == [x.lower() for x in b[k:l]]: continue
        # a hyphen at the end of a line counts, whatever the word, and so do words left out
        ends = any(x.endswith('-') for x in a[i:j] + b[k:l])
        more = sum(map(bool, map(text, there))) > len(here)
        surer = min(w.sure for w in there) > max(90, min(w.sure for w in here))
        if ends or more or surer or has(there) or not has(here, 1): out.append((i, there, False))
    return out


def quotes(text):
    '''A word's double quotation marks, by where they are: scans often have the wrong curl.'''
    return (['open'] * bool(re.search(r'(^|[(\[—–-])[\'‘]?["“”„]\w', text)
                            or re.match(r'[(\[]*[“„]', text))
            + ['close'] * bool(re.search(r'[\w.,;:!?)\]…*%][\'’]?["“”]', text)))


def brackets(text):
    '''A word's brackets, in order.'''
    return ['open' if c in '([' else 'close' for c in re.findall(r'[()\[\]]', text)]


def alone(words, places, marks):
    '''The places of marks that open and never close, and of marks that close nothing. The bracket
    after a list's letter or number, "a)", has no partner.'''
    left, extra = [], []
    for i in places:
        for mark in marks(words[i].text):
            if mark == 'open': left.append(i)
            elif left: left.pop()
            elif not re.fullmatch(r'\w{1,3}\)', words[i].text): extra.append(i)
    return left, extra


def odd_marks(pages, skip, english):
    '''{(page, place)} of words whose punctuation can't be right.'''
    out, before = set(), {}
    for n, words in enumerate(pages):
        pars = {}
        for i, w in enumerate(words):
            if (n, i) not in skip: pars.setdefault(w.par, []).append(i)
        open_here = collections.defaultdict(list)
        for places in pars.values():
            for i, j in zip(places, places[1:] + [None]):
                text = words[i].text
                if re.search(r'https?:|www\.|doi', text): continue
                if re.match(r'[.,;:!?][^\W\d]', text): out.add((n, i))
                if re.search(r'[^\W\d][,;!?][^\W\d]', text): out.add((n, i))
                if j is None or not english: continue
                after = words[j].text
                if re.search(r'\w,$', text) and after.rstrip(',') in STARTS: out.add((n, i))
                m = re.search(r'([^\W\d]+)\.$', text)
                if (m and len(m[1]) > 1 and '.' not in text[:-1] and m[1].lower() not in SHORT
                        and re.match(r'(?!https?|www|doi)[a-z]{2,}(?!\w*[:/@.]\w)', after)):
                    out.add((n, i))
            # an apostrophe can look like a single closing mark, so only an opening one is checked
            for k, i in enumerate(places):
                rest = ' '.join(words[x].text for x in places[k:])
                if (re.match(r'[(\["“]*‘(?!(?:til|cause|cuz|cus|em|tis|twas|n)\b)[^\W\d]', rest)
                        and not re.search(r'[\w.,;:!?…][\'’](\W|$)', rest)): out.add((n, i))
            for marks in (quotes, brackets):
                left, extra = alone(words, places, marks)
                # what opened on the page before can close here
                while extra and before.get(marks): extra.pop(0); out.discard(before[marks].pop())
                open_here[marks] += [(n, i) for i in left]
                out |= {(n, i) for i in left + extra}
        before = open_here
    return out


def around(words, i):
    '''The part of the page from the word before a place to the word after it.'''
    return span(words[max(0, i - 1):i + 1])


def span(words):
    '''The part of the page that words take up.'''
    boxes = [w.box for w in words] or [(0, 0, 1, 1)]
    return tuple(f(b[k] for b in boxes) for k, f in enumerate((min, min, max, max)))


def lines_of(words):
    '''The words as lines: [[place, ...]].'''
    out = []
    for i, w in enumerate(words):
        if out and words[out[-1][-1]].line == w.line: out[-1].append(i)
        else: out.append([i])
    return out


def tidy(words):
    '''(the words without the marks that a shadow or a book's edge leaves beside the text, those
    marks as [(the place where each was, the mark)]). A mark is past where the lines nearby end, and
    isn't a word or number that Tesseract was sure of: a note's number or a table's last column can
    stand out past the text too. A sign beside a number stays with it.'''
    lines, drop = lines_of(words), set()
    word = lambda w: w.sure >= 80 and len(re.findall(r'[^\W_]', w.text)) > 2
    solid = [[i for i in line if word(words[i])] for line in lines]
    solid = [(middle(words[s[0]])[1], words[s[0]].box[0], words[s[-1]].box[2]) for s in solid
             if len(s) > 2]
    if len(solid) < 5: return words, []
    for line in lines:
        y = sum(middle(words[i])[1] for i in line) / len(line)
        near = sorted(solid, key=lambda s: abs(s[0] - y))[:9]
        left, right = sorted(s[1] for s in near)[1], sorted(s[2] for s in near)[-2]
        for i in line:
            w = words[i]; number = re.fullmatch(r'\W*\d[\d.,–-]*\W*', w.text)
            if left + SLACK < w.box[2] and w.box[0] < right - SLACK: continue
            sure = 0 if re.search(r'\d?[.,]\d', w.text) else 40 if number else UNSURE
            if not re.search(r'[^\W_]', w.text) or w.sure < sure:
                drop.add(i)
        drop -= {i for i in line if re.fullmatch(SIGNS, words[i].text)
                 and any(j in line and j not in drop and re.search(r'\d', words[j].text)
                         for j in (i - 1, i + 1))}
    kept, marks = [], []
    for i, w in enumerate(words):
        if i in drop: marks.append((len(kept), w))
        else: kept.append(w)
    return kept, marks


middle = lambda w: ((w.box[0] + w.box[2]) / 2, (w.box[1] + w.box[3]) / 2)
inside = lambda w, b: b[0] <= middle(w)[0] <= b[2] and b[1] <= middle(w)[1] <= b[3]


def place(words, w):
    '''Where a word that isn't in the draft would go: by where it is on the page.'''
    x, y = middle(w)
    level = [i for i, k in enumerate(words) if k.box[1] <= y <= k.box[3]]
    after = [i for i in level if middle(words[i])[0] > x]
    if level: return after[0] if after else level[-1] + 1
    return next((i for i, k in enumerate(words) if k.box[1] > y), len(words))


def lost(words, marks, others, known):
    '''[(place, box, the mark in each reading)] for the marks left out that may be text: a number,
    or a word that this scan has elsewhere (known). marks are the first reading's and others the
    second's.'''
    text = lambda w: re.search(r'\d', w.text) or (len(bare(w.text)) > 1
                                                  and bare(w.text).lower() in known)
    out = [[i, w.box, w.text, ''] for i, w in marks if text(w)]
    for _, w in others:
        if not text(w) or any(inside(w, k.box) for k in words): continue
        same = next((s for s in out if inside(w, s[1])), None)
        if same: same[3] = w.text
        else: out.append([place(words, w), w.box, '', w.text])
    return out


def skipped(words, both, third):
    '''[(place, box, the words)] for text that only a third reading has: both others can skip the
    same lines of a clean page. both is all the words of the two, the marks left out included. A
    pen's underline can stretch a word's box over the line below, so the words have to be alike.'''
    def alike(a, b):
        a, b = (re.sub(r'[\W_]', '', x).lower() for x in (a, b))
        return bool(a and b) and (a in b or b in a or difflib.SequenceMatcher(
            None, a, b, autojunk=False).ratio() >= 0.6)
    held = lambda w: any(inside(w, k.box) and alike(w.text, k.text) for k in both)
    out = []
    for line in lines_of(third):
        run = []
        for w in [third[i] for i in line] + [None]:
            if w and not held(w): run.append(w); continue
            sure = [w for w in run if w.sure >= UNSURE and re.search(r'[^\W\d_]{2}', w.text)]
            # specks in a picture can be read as letters and digits, so those have to be surer
            least = 30 if all(re.fullmatch(r'[\W\d_]+', w.text) for w in run) else 80
            short = len(run) == len(line) and any(
                w.sure >= least and re.search(r'\d|[^\W_]{2}', w.text) for w in run)
            if len(sure) > 2 or short:
                out.append((place(words, run[0]), span(run), ' '.join(w.text for w in run)))
            run = []
    return out


def jumps(words, skip):
    '''[(a line's last words, the next line's first words)] where the next line is higher on the
    page: Tesseract may have put one of them in the wrong place.'''
    rows, out = [], []
    for line in lines_of(words):
        some = [words[i] for i in line if i not in skip]
        if sum(bool(re.search(r'[^\W\d_]', w.text)) for w in some) < 2: continue
        rows.append((min(w.box[0] for w in some), min(w.box[1] for w in some),
                     max(w.box[2] for w in some), max(w.box[3] for w in some),
                     [w.text for w in some]))
    for a, b in zip(rows, rows[1:]):
        if b[3] < a[1] and min(a[2], b[2]) > max(a[0], b[0]):
            out.append((' '.join(a[4][-4:]), ' '.join(b[4][:4])))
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
            if re.fullmatch(r'\d{1,3}[.)]', text): continue         # a note's number, not a page's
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


@functools.lru_cache(maxsize=2)
def loaded(image):
    '''A page's picture, opened once for all of its words.'''
    with Image.open(image) as im: return im.convert('L')


def picture(image, box):
    '''A word or a line as printed, with a little around it: a PNG file's bytes.'''
    im = loaded(image); w, h = im.size
    tall = max(box[3] - box[1], 0.01)
    spot = (max(0, int((box[0] - 0.08) * w)), max(0, int((box[1] - tall * 0.6) * h)),
            min(w, int((box[2] + 0.08) * w)), min(h, int((box[3] + tall * 0.6) * h)))
    buf = io.BytesIO(); im.crop(spot).save(buf, 'PNG')
    return buf.getvalue()


def crop(image, box):
    '''The same, as a data: address.'''
    return 'data:image/png;base64,' + base64.b64encode(picture(image, box)).decode('ascii')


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


def phrases(path):
    '''[(printed page, words)] from the file for --show.'''
    out = []
    with open(path, encoding='utf-8') as fh: lines = fh.read().splitlines()
    for k, line in enumerate(lines, 1):
        if not line.strip(): continue
        m = re.match(r'\s*(\d+)\s*:\s*(.*\w.*)', line)
        if not m: sys.exit(f'line {k} of {path} should be a page and its words, "27: the words"')
        out.append((int(m[1]), m[2].strip()))
    return out or sys.exit(f'{path} is empty')


def find(words, phrase):
    '''(the places where a phrase could be, how alike the best is). Only letters and digits count,
    so a word split over two lines is found too.'''
    plain = lambda ws: re.sub(r'[\W_]+', '', ''.join(ws)).lower()
    want, size = plain([phrase]), len(phrase.split())
    match = difflib.SequenceMatcher(None, '', want, autojunk=False)
    tried = []
    for i in range(len(words)):
        for j in range(max(i + 1, i + size - 2), min(len(words), i + size + 3) + 1):
            match.set_seq1(plain(w.text for w in words[i:j]))
            if match.quick_ratio() >= ALIKE: tried.append((match.ratio(), i, j))
    tried.sort(key=lambda x: (-x[0], x[2] - x[1], x[1]))
    if not tried or tried[0][0] < ALIKE: return [], 0
    spots = []
    for score, i, j in tried:
        if score > tried[0][0] - 0.01 and all(j <= a or b <= i for a, b in spots):
            spots.append((i, j))
    return sorted(spots), tried[0][0]


def exact(text):
    '''A phrase's letters, digits and signs before numbers, to tell whether two are the same.'''
    text = re.sub('[–−]', '-', re.sub(r'\s+', '', text)).lower()
    text = re.sub(r'(?<=\d)\.(?=\d)', 'p', text)
    return re.sub(r'[-+<>=±≤≥~$£€](?!\.?\d)|[^\w<>=±≤≥~$£€%°+-]', '', text)


def show(a, wanted, count):
    '''Each phrase of the file for --show, as printed. The file has count pages.'''
    asked, sides = phrases(a.show), 2 if a.split else 1
    last = a.first_page + len(wanted) * sides - 1
    for page, words in asked:
        if not a.first_page <= page <= last:
            sys.exit(f'page {page} ("{words}") isn\'t one of pages {a.first_page} to {last}: check '
                     '--first-page and --pages')
    e, rows, read, missing, shown = html.escape, [], {}, [], collections.Counter()
    os.makedirs(a.out)
    with tempfile.TemporaryDirectory() as tmp:
        for page, words in asked:
            at, side = divmod(page - a.first_page, sides)
            if page not in read:
                (image,), printed, _ = halves(a.pdf, wanted[at], count, tmp, a.split, a.lang,
                                              (SECOND,))[0][side]
                read[page] = image, printed
            image, printed = read[page]
            where = f'page {wanted[at]} of the file' + (', left', ', right')[side] * a.split
            spots, _ = find(printed, words)
            rows.append(f'<h2>Page {page} ({where})</h2><p>In the copy: {e(words)}</p>')
            if not spots:
                missing.append(f'page {page}: {words}')
                rows.append('<p>Not found. Look at the whole page.</p>')
            for i, j in spots:
                there = ' '.join(w.text for w in printed[i:j])
                sure = exact(there) == exact(words)
                boxes = [w.box for w in printed[i:j]]
                shown[page] += 1; name = f'page-{page}-{shown[page]}.png'
                line = min(b[3] - b[1] for b in boxes)
                box = 0.08, min(b[1] for b in boxes) - line, 0.92, max(b[3] for b in boxes) + line
                with open(os.path.join(a.out, name), 'wb') as fh: fh.write(picture(image, box))
                if not sure:
                    rows.append(f'<p><strong>A possible match only.</strong> Read there as: '
                                f'{e(there)}. Check the whole page before you change the copy.</p>')
                rows.append(f'<p><img src="{name}" alt="The lines as printed on {where}"></p>')
                print(f'{name}: {words} ({where})'
                      + f'\n  a possible match only, read there as: {there}' * (not sure))
            if len(spots) > 1: print(f'  found in {len(spots)} places: add a few more words')
    title = f'Phrases to check in {e(os.path.basename(a.pdf))}'
    with open(os.path.join(a.out, 'phrases.html'), 'w', encoding='utf-8') as fh:
        fh.write('<!DOCTYPE html>\n<html lang="en"><head><meta charset="utf-8">'
                 f'<title>{title}</title><style>body{{font-family:system-ui,sans-serif;margin:2em}}'
                 'img{max-width:100%;border:1px solid #767676}</style></head><body>\n'
                 f'<h1>{title}</h1>\n<p>If the page has it, leave it and list it on the review '
                 'sheet. If the page doesn\'t, fix the copy. If you can\'t tell, ask.</p>\n'
                 + '\n'.join(rows) + '\n</body></html>\n')
    if missing: sys.exit('not found, so look at the whole page:\n  ' + '\n  '.join(missing))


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
    ap.add_argument('--show', metavar='PHRASES', help='a file of phrases to find on the scan, each '
                                                      'after its page in the draft: 27: the words')
    ap.add_argument('--first-page', type=int, default=1,
                    help='the printed number of the first page it reads')
    ap.add_argument('--pages', help='the pages of the file to read, such as 3-8')
    ap.add_argument('--split', action='store_true', help='two book pages on each sheet')
    ap.add_argument('--lang', default='eng', help='Tesseract\'s name for the language')
    ap.add_argument('--all-numbers', action='store_true', help='list every number')
    a = ap.parse_args()
    for path in filter(None, (a.pdf, a.show)):
        if not os.path.isfile(path): sys.exit(f'not found: {path}')
    if os.path.exists(a.out): sys.exit(f'{a.out} exists; choose a new folder')
    for tool, what in (('tesseract', 'Tesseract, tesseract-ocr.github.io'),
                       ('pdftoppm', 'poppler')):
        if not shutil.which(tool): sys.exit(f'{tool} wasn\'t found; install {what}')
    import pikepdf
    with pikepdf.open(a.pdf) as f: count = len(f.pages)
    wanted = pages_wanted(a.pages, count)
    if a.show: return show(a, wanted, count)
    name = os.path.splitext(os.path.basename(a.pdf))[0]
    pages, rows, turned_up = [], [], []
    with tempfile.TemporaryDirectory() as tmp:
        def read(n):
            '''A page of the file: [(its picture, its words, the second reading, the marks left out
            of each, what both skipped)], and how it was turned and cut.'''
            out = []
            parts, *how = halves(a.pdf, n, count, tmp, a.split, a.lang, (DPI, SECOND))
            for (one, two), first, other in parts:
                both = first, tesseract(two, a.lang)
                (words, some), (second, more) = map(tidy, both)
                out.append((one, words, second, some, more,
                            skipped(words, sum(both, []), tesseract(one, a.lang, '6')),
                            tidy(other or [])[0]))
                os.remove(two)
            print(f'read page {n}', file=sys.stderr); return out, (n, *how)
        with ThreadPoolExecutor(os.cpu_count() or 1) as pool:
            done = list(pool.map(read, wanted))
        sheets, how = [x for sheet, _ in done for x in sheet], [h for _, h in done]
        stored = hidden_text(a.pdf, how)
        useless = [at for at, (_, words, *_) in enumerate(sheets)
                   if stored.get(at) and gibberish(words, stored[at])]
        for at in useless: stored[at] = []
        images = [sheet[0] for sheet in sheets]
        known = collections.Counter(bare(w.text).lower() for x in sheets for w in x[1]
                                    if w.sure >= 80)
        for at, (_, words, second, *_) in enumerate(sheets):
            pages.append(words); said = [w.text for w in second]
            for i, why, again, held in doubts(words, said, stored.get(at), a.all_numbers):
                rows.append((at, i, why, again, held))
            if sheets[at][6]:
                listed = {i for n, i, *_ in rows if n == at}
                for i, there, none in other_angle(words, sheets[at][6], listed, known):
                    has = ' '.join(w.text for w in there)
                    if none: turned_up.append((at, i, has, span(there)))
                    else: rows.append((at, i, [f'at another angle: {has}'], words[i].text, None))
        skip, left_out = running(pages)
        wide = [] if a.split else [n for (n, *_), i in zip(how, images) if is_wide(i)]
        listed = {(at, i): why for at, i, why, _, _ in rows}
        for at, i in sorted(odd_marks(pages, skip, a.lang.split('+')[0] == 'eng')):
            if (at, i) in listed: listed[at, i].append('punctuation')
            else: rows.append((at, i, ['punctuation'], pages[at][i].text, None))
        gone = [(at, i, again, held, span([second[k] for k in where]) if where else None)
                for at, (_, words, second, *_) in enumerate(sheets)
                for i, again, held, where in gaps(words, [w.text for w in second], stored.get(at))]
        beside = [(at, *x) for at, (_, words, _, some, more, *_) in enumerate(sheets)
                  for x in lost(words, some, more, known)]
        order = [(at, *x) for at, words in enumerate(pages)
                 for x in jumps(words, {i for n, i in skip if n == at})]
        found = [{'page': a.first_page + at, 'at': i, 'draft': pages[at][i].text, 'second': again,
                  'stored': held, 'why': why,
                  'around': ' '.join(w.text for w in pages[at][max(0, i - 4):i + 5]),
                  'image': crop(images[at], pages[at][i].box)}
                 for at, i, why, again, held in rows if (at, i) not in skip]
        found += [{'page': a.first_page + at, 'at': i - 0.5, 'draft': '', 'second': again,
                   'stored': held, 'why': ['not in the draft'],
                   'around': ' '.join(w.text for w in pages[at][max(0, i - 4):i]) + ' ... '
                             + ' '.join(w.text for w in pages[at][i:i + 4]),
                   'image': crop(images[at], box or around(pages[at], i))}
                  for at, i, again, held, box in gone]
        found += [{'page': a.first_page + at, 'at': i - 0.5, 'draft': '', 'second': two,
                   'stored': None, 'why': [f'left out, beside the text: {one or two}'],
                   'around': ' '.join(w.text for w in pages[at][max(0, i - 4):i]) + ' ... '
                             + ' '.join(w.text for w in pages[at][i:i + 4]),
                   'image': crop(images[at], box)} for at, i, box, one, two in beside]
        missed = [(at, *x) for at, sheet in enumerate(sheets) for x in sheet[5]]
        found += [{'page': a.first_page + at, 'at': i - 0.5, 'draft': '', 'second': '',
                   'stored': None, 'why': [f'both readings skipped this; a third has: {said}'],
                   'around': ' '.join(w.text for w in pages[at][max(0, i - 4):i]) + ' ... '
                             + ' '.join(w.text for w in pages[at][i:i + 4]),
                   'image': crop(images[at], box)} for at, i, box, said in missed]
        found += [{'page': a.first_page + at, 'at': i - 0.5, 'draft': '', 'second': '',
                   'stored': None, 'why': [f'not in the draft; at another angle: {has}'],
                   'around': ' '.join(w.text for w in pages[at][max(0, i - 4):i]) + ' ... '
                             + ' '.join(w.text for w in pages[at][i:i + 4]),
                   'image': crop(images[at], box)} for at, i, has, box in turned_up]
        found.sort(key=lambda r: (r['page'], r['at']))
    os.makedirs(a.out)
    put = lambda file, text: open(os.path.join(a.out, file), 'w', encoding='utf-8').write(text)
    top = f'title: \nlang: \nfirst page: {a.first_page}\n\n'
    text, notes = draft(pages, skip, a.first_page)
    put(name + '.md', top + '\n\n'.join(text) + '\n')
    put('check.html', check_page(name, found, any(stored.values())))
    plain = [{k: v for k, v in r.items() if k not in ('image', 'at')} for r in found]
    put('check.json', json.dumps(plain, indent=1, ensure_ascii=False))
    total = sum(map(len, pages))
    print(f'wrote {a.out}: {total} words on {len(pages)} pages, {len(found)} to check '
          '(check.html)')
    if missed or turned_up:
        many = collections.Counter(a.first_page + at for at, *_ in missed + turned_up)
        print('both readings skipped lines, or parts of them, so the draft doesn\'t have them; '
              'they are on the list: ' + ', '.join(f'p{n} ({k})' for n, k in sorted(many.items())))
    for what, some in (('turned upright, and any text already under it was not compared',
                        [n for n, turn, _, _ in how if turn]),
                       ('too few words to tell which way is up, so turned like the nearest page; '
                        'check', [n for n, _, guess, _ in how if guess])):
        if some: print(f'{what}: page of the file ' + ', '.join(map(str, some)))
    if useless:
        print('the text already in the file is gibberish, so it was not compared: '
              + ', '.join(f'p{a.first_page + at}' for at in useless))
    if wide:
        print('wider than tall, so perhaps two book pages on a sheet (then use --split): page of '
              'the file ' + ', '.join(map(str, wide)))
    marks = [(at, w.text) for at, sheet in enumerate(sheets) for _, w in sheet[3]]
    if marks:
        said = collections.defaultdict(list)
        for at, m in marks:
            if re.search(r'[^\W_]', m): said[a.first_page + at].append(m)
        print(f'left out {len(marks)} marks beside the text, such as a shadow makes'
              + (': ' + '; '.join(f'p{n} {" ".join(m)}' for n, m in said.items()) if said else ''))
    if order:
        print('lines that may be in the wrong order, since the second is higher on the page: '
              + '; '.join(f'p{a.first_page + at} "{one}" then "{two}"' for at, one, two in order))
    if left_out: print('left out as running heads or page numbers: '
                       + '; '.join(dict.fromkeys(left_out)))
    if notes: print('\n'.join(notes))
    wrong = [r for r in found if 'the file says otherwise' in r['why']]
    if wrong: print(f'{len(wrong)} words differ from the text already in the file, such as '
                    + ', '.join(f'p{r["page"]} {r["draft"]!r} for {r["stored"]!r}'
                                for r in wrong[:5]))


if __name__ == '__main__':
    main()
