#!/usr/bin/env python3
'''
compare_reading_text.py -- compare the words of a reading with those of an accessible copy of it.
Experimental.

A copy can lose a sentence, or a minus sign, and still look finished. This lists every stretch of
words that is only in the original (left out) or only in the copy (added), in order, for a person to
judge: a menu left out on purpose, or a line lost by accident. It reports; it changes nothing.

Usage:
    python3 compare_reading_text.py original.pdf copy.pdf          # a PDF, or a Word file (.docx)
    python3 compare_reading_text.py original.pdf copy.pdf --links  # and links that are gone or new

What counts as the same: curly and straight quotes, joined letters (ﬁ), a stored space that doesn't
show, kinds of dash and minus sign, a word hyphenated over the end of a line, and a "Page 4" at the
foot of a page (the footer build_transcript.py writes). A sign in front of a number counts: -125
isn't 125. So does a raised number: 10 to the 5 isn't 105.

It compares the words stored in the files. In a scan, those can differ from what the page shows, so
a page that is one picture with words under it is named, to check by eye or with read_scan.py. A
scan with no words can't be compared. For a page with two columns it tries the order in the file,
too, and keeps the comparison that finds less. The order counts, so a passage moved in the copy is
listed twice, as left out and as added. The page in front of each line is the original's, or the
copy's for words that were added.

Exit status: 0 if the words are the same, 1 if any differ. Needs pdfplumber for a PDF.
'''
import argparse, difflib, os, re, sys, unicodedata

RAISED = dict(zip('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻ⁿ', '0123456789+-n'))
QUOTES = str.maketrans('\u2018\u2019\u201b\u201c\u201d', '\'\'\'""')
DASHES = re.compile('[\u2010\u2011\u2012\u2013\u2212]')          # a hyphen, an en dash, a minus
FULL_PAGE = 0.8                 # a picture over this share of the page is the page itself


def even(text):
    '''A page's text with everything that counts as the same in one form.'''
    text = re.sub(f'[{"".join(RAISED)}]+', lambda m: '^' + ''.join(map(RAISED.get, m[0])), text)
    text = unicodedata.normalize('NFKC', text).replace('\u00ad\n', '').replace('\u00ad', '')
    text = DASHES.sub('-', text).translate(QUOTES)
    # a letter before it and a small one after: a word split over the line, or its own hyphen
    text = re.sub(r'(?<=[^\W\d_])-\n(?=[^\W\d_])', '-', text)
    return re.sub(r'\s*\u2014\s*', ' \u2014 ', text)              # a long dash is its own word


def key(word):
    '''A word as compared: a hyphen between two letters doesn't count, so "e-mail" split over two
    lines still matches. One before a number, or between two, does.'''
    return re.sub(r'(?<=[^\W\d_])-(?=[^\W\d_])', '', word)


def shown(chars):
    '''The letters without the spaces that don't show, between two letters that touch. Some
    publishers store one after a joined fi or fl ("profi les").'''
    near = lambda a, b: (abs(a['bottom'] - b['bottom']) < a['size'] / 2
                         and -a['size'] < b['x0'] - a['x1'] < a['size'] * 0.03)
    return [c for a, c, b in zip([None] + chars, chars, chars[1:] + [None])
            if c['text'].strip() or a is None or b is None or not a['text'].strip()
            or not b['text'].strip() or not near(a, b)]


def stored_lines(page):
    '''The lines of text on a PDF page in the order the file holds them, which in an article with
    two columns is usually one column and then the other.'''
    out, last = [''], None
    for c in shown(page.chars):
        if last and (abs(c['bottom'] - last['bottom']) > c['size'] / 2
                     or c['x0'] < last['x0'] - c['size']): out.append('')
        elif last and c['x0'] - last['x1'] > max(1, c['size'] * 0.12): out[-1] += ' '
        out[-1] += c['text']; last = c
    return [x.strip() for x in out if x.strip()]


def page_lines(page):
    '''The lines of text on a PDF page, from the top down, spaces put in where letters are apart.'''
    rows, out = [], []
    for c in sorted(page.chars, key=lambda c: c['bottom']):
        if rows and abs(rows[-1][0]['bottom'] - c['bottom']) < 2.5: rows[-1].append(c)
        else: rows.append([c])
    for row in rows:
        line, last = '', None
        for c in shown(sorted(row, key=lambda c: c['x0'])):
            if last and c['x0'] - last['x1'] > max(1, c['size'] * 0.12): line += ' '
            line += c['text']; last = c
        out.append(line.strip())
    return out


def is_picture(page):
    '''Whether one picture covers the page, as in a scan.'''
    area = float(page.width * page.height)
    across = lambda m: max(0, min(m['x1'], page.width) - max(m['x0'], 0))
    down = lambda m: max(0, min(m['bottom'], page.height) - max(m['top'], 0))
    return any(across(m) * down(m) > FULL_PAGE * area for m in page.images)


def read_pdf(path, lines_of=page_lines):
    '''([(page, its text)], [(page, link)], pages with words under a picture of the page, pages with
    no words).'''
    try: import pdfplumber
    except ImportError: sys.exit('compare_reading_text.py needs pdfplumber: python3 -m pip install '
                                 '-r tools/requirements.txt')
    texts, links, scans, bare = [], [], [], []
    with pdfplumber.open(path) as pdf:
        for n, page in enumerate(pdf.pages, 1):
            lines = lines_of(page)
            if lines and re.fullmatch(r'Page \d+', lines[-1]): lines.pop()     # its own footer
            text = '\n'.join(lines)
            texts.append((n, text))
            links += [(n, h['uri']) for h in page.hyperlinks if h.get('uri')]
            if not text.strip(): bare.append(n)
            elif is_picture(page): scans.append(n)
    return texts, links, scans, bare


def read_word(path):
    '''The same for a Word file, whose text has no pages: every paragraph, tables and footnotes
    included, each note where its mark is.'''
    from docx import Document
    from docx.oxml.ns import qn
    from lxml import etree
    doc = Document(path)
    notes = {}
    for rel in doc.part.rels.values():
        if rel.reltype.endswith('/footnotes'):
            for note in etree.fromstring(rel.target_part.blob).iter(qn('w:footnote')):
                notes[note.get(qn('w:id'))] = ''.join(t.text or '' for t in note.iter(qn('w:t')))
    out, links = [], []
    for p in doc.element.body.iter(qn('w:p')):
        line, after = '', []
        for x in p.iter(qn('w:t'), qn('w:br'), qn('w:tab'), qn('w:footnoteReference')):
            if x.tag == qn('w:footnoteReference'): after.append(notes.get(x.get(qn('w:id')), ''))
            elif x.tag == qn('w:t'):
                v = x.getparent().find(qn('w:rPr') + '/' + qn('w:vertAlign'))
                raised = v is not None and v.get(qn('w:val')) == 'superscript'
                line += '^' * raised + (x.text or '')
            else: line += ' '
        out += [line, *after]
    for h in doc.element.body.iter(qn('w:hyperlink')):
        rel = doc.part.rels.get(h.get(qn('r:id')))
        if rel is not None and rel.is_external: links.append((None, rel.target_ref))
    return [(None, '\n'.join(out))], links, [], []


def read(path):
    return (read_word if path.lower().endswith('.docx') else read_pdf)(path)


def words(texts):
    '''[(word, page)] for a file's pages. A word split over two pages is put back together.'''
    marked = '\n'.join(f'\ue000{n or 0}\ue001\n{t}' for n, t in texts)
    marked = re.sub(r'(?<=[^\W\d_])-\n(\ue000\d+\ue001)\n(?=[^\W\d_])', r'-\1', even(marked))
    out, page = [], 0
    for word in marked.split():
        m = re.search('\ue000(\\d+)\ue001', word)
        if m:
            word = word.replace(m[0], '')
            if word: out.append((word, page or None))
            page = int(m[1]); continue
        out.append((word, page or None))
    return out


def differences(a, b):
    '''
    Primary function: the stretches that differ between two lists from words(), in order, as
    [(kind, page, text)]; the kind is "left out" or "added".
    '''
    out = []
    match = difflib.SequenceMatcher(None, [key(w) for w, _ in a], [key(w) for w, _ in b],
                                    autojunk=False)
    for op, i, j, k, l in match.get_opcodes():
        if op == 'equal': continue
        if j > i: out.append(('left out', a[i][1], ' '.join(w for w, _ in a[i:j])))
        if l > k: out.append(('added', b[k][1], ' '.join(w for w, _ in b[k:l])))
    return out


def best_order(lists, paths):
    '''The two word lists and their differences, in whichever order of reading the PDFs finds the
    fewest. Reading across the page mixes up two columns, and the order in the file can put a note
    or a heading anywhere. Both hold every word, so one that is lost is still found.'''
    size = lambda found: sum(len(t.split()) for _, _, t in found)
    best = lists, differences(*lists)
    if size(best[1]) < 0.02 * len(lists[0]): return best
    other = [words(read_pdf(path, stored_lines)[0]) if path.lower().endswith('.pdf') else None
             for path in paths]
    for a, b in ((other[0], lists[1]), (lists[0], other[1]), (other[0], other[1])):
        if a is None or b is None: continue
        found = differences(a, b)
        if size(found) < size(best[1]): best = [a, b], found
    return best


def link_changes(a, b):
    '''Links in one file and not in the other: [(kind, page, address)], each address once.'''
    clean = lambda u: u.rstrip('/').replace('http://', 'https://')
    one, two = ({clean(u): n for n, u in reversed(links)} for links in (a, b))
    return ([('link left out', one[u], u) for u in one if u not in two]
            + [('link added', two[u], u) for u in two if u not in one])


def main():
    ap = argparse.ArgumentParser(description='Compare the words of a reading with those of an '
                                             'accessible copy of it.')
    ap.add_argument('original', help='the reading as downloaded (.pdf or .docx)')
    ap.add_argument('copy', help='the accessible copy (.pdf or .docx)')
    ap.add_argument('--links', action='store_true', help='compare where the links go, too')
    args = ap.parse_args()
    files = []
    for path in (args.original, args.copy):
        if not os.path.isfile(path): sys.exit(f'compare_reading_text.py: not found: {path}')
        files.append(read(path))
    counts = [words(f[0]) for f in files]
    for path, found, (_, _, scans, bare) in zip((args.original, args.copy), counts, files):
        if not found: sys.exit(f'{path} has no text to compare: a scan, or pictures of pages')
        pages = lambda ns: ', '.join(f'p{n}' for n in ns)
        if bare: print(f'note: {path}: no text on {pages(bare)}, so nothing there was compared')
        if scans: print(f'note: {path}: {pages(scans)} is a picture with words under it; the words '
                        'may not match what the page shows (read_scan.py checks)')
    counts, found = best_order(counts, (args.original, args.copy))
    if args.links: found += link_changes(files[0][1], files[1][1])
    for kind, page, text in found: print(f'{kind + ":":10}{f"p{page} " if page else ""}{text}')
    size = lambda kind: sum(len(t.split()) for k, _, t in found if k == kind)
    print(f'{len(counts[0])} words in the original, {len(counts[1])} in the copy: '
          f'{size("left out")} left out, {size("added")} added'
          + (f'; {sum(k.startswith("link") for k, _, _ in found)} links differ' * args.links))
    sys.exit(1 if found else 0)


if __name__ == '__main__':
    main()
