#!/usr/bin/env python3
'''
pdf_audit.py -- inventory a PDF's tag structure (a tagged-PDF audit).

A screen reader reads a PDF through its tags. This script lists them: whether the PDF
is tagged, its language, its title and whether a viewer shows the title rather
than the file name, how many of each tag it has, how many figures and formulas
have alt text, and the start of the alt text on each page. --headings lists the
headings in order; --formulas lists each equation's reading in full; --check flags what is
mechanically wrong. Use it on a PDF exported from PowerPoint, a knitted R Markdown PDF, or a
publisher's PDF of a reading. It reports; it changes nothing.

    python3 pdf_audit.py paper.pdf [other.pdf ...]      # language, title, tag counts, figures and formulas with alt text
    python3 pdf_audit.py --headings paper.pdf           # heading tags with their text, in order (needs pdfplumber)
    python3 pdf_audit.py --formulas lecture.pdf         # each Formula tag's reading in full: /Alt, ActualText, MathML
    python3 pdf_audit.py --check lecture.pdf [--expect-formulas 15]   # problems only; exit status 1 if any

--check flags: not tagged, or a structure tree with no tags or only empty containers; text on a
page, or in a drawing the page embeds, outside every tag; no language; no title, or a title the
viewer doesn't show; a figure or formula with no alt text, or a placeholder for one (a file name,
"Image", "Line Line": alt_audit.py's rules; a formula PowerPoint read as just "equation,", which a
one-symbol equation gets); alt text ending in a shape type PowerPoint added (" (Grouped Object)":
pdf_alt.py strip removes these); a heading level skipped (H1 then H3); no text on any page (a scan
or pictures of pages); and, with --expect-formulas, a formula count that doesn't match (the deck's
equation count). It also notes, without counting them as problems, pages with a picture and no text,
and links to one place sitting side by side, which a screen reader may announce twice (PowerPoint
makes one for a bullet and another for its text), and text in an embedded drawing where the file
doesn't say whether a tag holds it (LibreOffice's PDFs, or a drawing used on several pages and
tagged on one). It ends by saying what it doesn't check: contrast, clipped text and reading order.
The judgment calls stay with a person: whether a reading is right, whether an undescribed figure is
an artifact.

Custom tags are counted as the standard tag the PDF's RoleMap maps them to. The summary also gives
the PDF version and any PDF/UA claim in its metadata.

Walks the WHOLE structure tree (every child at every level). An early version stopped after the
first child of each node and reported a fully tagged paper as nearly empty -- if a count looks
implausibly low, suspect the walker before the file.
'''
from collections import Counter, defaultdict
import os, re, sys
try:
    import pikepdf
except ImportError:
    sys.exit('pdf_audit.py needs pikepdf: python3 -m pip install -r tools/requirements.txt')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))


def walk(node, pages, visit, pg=None, seen=None):
    '''Visit every tag in the structure tree, depth first, tracking the page each is on.
    `seen` stops a loop if the tree refers back to a tag it has already visited.'''
    seen = set() if seen is None else seen
    if isinstance(node, pikepdf.Array):
        for child in node:
            walk(child, pages, visit, pg, seen)
        return
    if not isinstance(node, pikepdf.Dictionary):
        return
    if node.is_indirect:
        if node.objgen in seen:
            return
        seen.add(node.objgen)
    p = node.get('/Pg')
    if p is not None:
        pg = pages.get(p.objgen, pg)
    if node.get('/S') is not None:
        visit(node, pg)
    kids = node.get('/K')
    if kids is not None:
        walk(kids, pages, visit, pg, seen)


def role(node, rolemap):
    '''A tag's standard type, following the RoleMap (a custom /Equation mapped to /Formula).'''
    s, seen = str(node.get('/S')), set()
    while rolemap is not None and s in rolemap and s not in seen:
        seen.add(s); s = str(rolemap[s])
    return s


def inventory(pdf):
    '''(tagged, counts by standard type, [(page, type, node)] for figures and formulas, [(page,
    level)] for headings in order). The nodes stay valid only while pdf is open.'''
    pages = {p.objgen: i + 1 for i, p in enumerate(pdf.pages)}
    st = pdf.Root.get('/StructTreeRoot')
    rolemap = st.get('/RoleMap') if st is not None else None
    counts = Counter(); items = []; heads = []
    def visit(node, pg):
        s = role(node, rolemap); counts[s] += 1
        if s in ('/Figure', '/Formula'): items.append((pg, s, node))
        m = re.fullmatch(r'/H(\d)', s)
        if m: heads.append((pg, int(m.group(1))))
    if st is not None:
        walk(st.get('/K'), pages, visit)
    return st is not None, counts, items, heads


def pdfua(pdf):
    '''The PDF/UA part claimed in the XMP metadata, or None.'''
    try:
        # Read only: by default pikepdf rewrites the document info as the block closes, which
        # loses a title held only there before the summary reads it.
        with pdf.open_metadata(set_pikepdf_as_editor=False, update_docinfo=False) as meta:
            return meta.get('pdfuaid:part')
    except Exception:
        return None


def audit(path):
    '''Print the summary for one PDF.'''
    pdf = pikepdf.open(path)
    tagged, counts, items, _ = inventory(pdf)
    figures = [(pg, s, str(n.get('/Alt')) if n.get('/Alt') is not None else None) for pg, s, n in items]
    print(f'===== {path}')
    ua = pdfua(pdf)
    print(f'  Lang: {pdf.Root.get("/Lang")!s}   tagged: {tagged}   pages: {len(pdf.pages)}   '
          f'PDF {pdf.pdf_version}' + (f', claims PDF/UA-{ua}' if ua else ', no PDF/UA claim'))
    # The title a viewer can show, and whether it is set to show it instead of the file name.
    title = pdf.docinfo.get('/Title') if pdf.trailer.get('/Info') is not None else None
    vp = pdf.Root.get('/ViewerPreferences')
    shown = bool(vp.get('/DisplayDocTitle')) if vp is not None else False
    print(f'  Title: {str(title) if title else "(none)"}   shown as the window title: {shown}')
    print('  tags: ' + ', '.join(f'{k[1:]} {v}' for k, v in counts.most_common()))
    per_page = defaultdict(list)
    for pg, s, alt in figures:
        per_page[pg].append(alt)
    for kind in ('/Figure', '/Formula'):
        these = [f for f in figures if f[1] == kind]
        print(f'  {kind[1:].lower()}s: {len(these)}, with alt text: {sum(1 for f in these if f[2])}')
    for pg in sorted(per_page, key=lambda x: (x is None, x)):
        alts = per_page[pg]
        print(f'    p{pg}: {len(alts)} figure(s) or formula(s); ' + '; '.join((a[:60] + '...') if a else '(no alt)' for a in alts))


def formulas(path):
    '''Print each Formula tag's reading in full: its /Alt, its ActualText, and whether MathML is
    attached (an associated file, as PDF 2.0 allows).'''
    pdf = pikepdf.open(path)
    tagged, counts, items, _ = inventory(pdf)
    print(f'===== {path}')
    fs = [(pg, n) for pg, s, n in items if s == '/Formula']
    print(f'  formulas: {len(fs)}')
    for k, (pg, n) in enumerate(fs, 1):
        alt, act = n.get('/Alt'), n.get('/ActualText')
        mathml = any('mathml' in str(f.get('/Subtype', '')).lower() or str(f.get('/F', '')).endswith('.mml')
                     for f in (n.get('/AF') or []) if isinstance(f, pikepdf.Dictionary))
        print(f'  {k:3}. p{pg}: {str(alt) if alt is not None else "(no alt text)"}')
        if act is not None: print(f'       ActualText: {act}')
        if mathml: print('       MathML attached')


def page_text(path):
    '''[(page, has text, has a picture)] for each page, or None if pdfplumber isn't
    installed or can't read the file.'''
    try: import pdfplumber
    except ImportError: return None
    try:
        with pdfplumber.open(path) as pl:
            return [(i, any(c['text'].strip() for c in p.chars), bool(p.images))
                    for i, p in enumerate(pl.pages, 1)]
    except Exception: return None         # a damaged file, such as a drawing placed inside itself


def twin_links(pdf):
    '''[(page, how many)] for links to the same place whose areas sit side by side on one line.'''
    out = []
    for n, page in enumerate(pdf.pages, 1):
        areas = []
        for a in page.get('/Annots') or []:
            if a.get('/Subtype') != '/Link' or a.get('/Rect') is None: continue
            act = a.get('/A')
            to = (act.get('/URI') or act.get('/D')) if act is not None else a.get('/Dest')
            if to is None: continue
            if isinstance(to, pikepdf.Array):          # a page (by its object) and a place on it
                to = [x.objgen if getattr(x, 'is_indirect', False) else str(x) for x in to]
            to = str(to)
            x0, y0, x1, y1 = [float(v) for v in a['/Rect']]
            areas.append((to, min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)))
        pairs = 0
        for i, (to, ax0, ay0, ax1, ay1) in enumerate(areas):
            for t, bx0, by0, bx1, by1 in areas[i + 1:]:
                high = min(ay1 - ay0, by1 - by0)
                same_line = min(ay1, by1) - max(ay0, by0) > 0.5 * high
                gap = max(ax0, bx0) - min(ax1, bx1)
                if t == to and same_line and gap <= 2 * high: pairs += 1
        if pairs: out.append((n, pairs))
    return out


def tagged_content(pdf):
    '''(held, whole, on). held: the ids (MCIDs) of the marked content that some tag holds, by where
    they are: a page number, or the object number of the drawing (form XObject) a tag names as their
    place. whole: the drawings a tag holds as one object. on: {drawing, or
    (drawing, id): the pages its tags are for}, since one drawing can be placed on several.'''
    pages = {p.objgen: i for i, p in enumerate(pdf.pages, 1)}
    held, whole, on, seen = defaultdict(set), set(), defaultdict(set), set()
    def go(node, page):
        if isinstance(node, pikepdf.Array):
            for child in node: go(child, page)
        elif isinstance(node, pikepdf.Dictionary):
            if node.is_indirect:
                if node.objgen in seen: return
                seen.add(node.objgen)
            if node.get('/Pg') is not None: page = pages.get(node.Pg.objgen, page)
            if node.get('/MCID') is not None:
                place = node.get('/Stm')
                held[place.objgen if place is not None else page].add(int(node.MCID))
                if place is not None: on[place.objgen, int(node.MCID)].add(page)
            elif node.get('/Type') == '/OBJR':
                if node.get('/Obj') is not None:
                    whole.add(node.Obj.objgen); on[node.Obj.objgen].add(page)
            elif node.get('/K') is not None: go(node.K, page)
        elif isinstance(node, int): held[page].add(node)
    root = pdf.Root.get('/StructTreeRoot')
    if root is not None: go(root.get('/K'), None)
    return held, whole, on


def loose_text(pdf):
    '''(loose, unsure). loose: the pages with text that no tag holds and that isn't marked as
    decoration (an artifact). Text can sit in marked content and still belong to no tag.

    Text inside a drawing the page embeds (a form XObject) is accounted for in three ways: the
    drawing is placed inside tagged or decorative content, a tag holds the whole drawing, or tags
    name the content inside it. unsure lists the pages where a drawing's content has an id that a
    tag on the page also has, but no tag says that the id is in the drawing. LibreOffice writes
    its files this way, so the text may be tagged or not. It also lists a page that shows a drawing
    whose tags are all for other pages.'''
    held, whole, on = tagged_content(pdf)
    here = lambda what, page: 'yes' if on[what] & {page, None} else 'unsure'
    def look(stream, resources, page, form, above):
        '''What the text in one stream shows: a set holding "loose", "unsure", both or neither.'''
        resources = resources if resources is not None else {}
        named, drawings = resources.get('/Properties') or {}, resources.get('/XObject') or {}
        found = set()
        inside = []        # for each marked content we are in, whether it accounts for its text
        for operands, op in pikepdf.parse_content_stream(stream):
            op = str(op)
            if op in ('BDC', 'BMC'):
                fine = 'yes' if str(operands[0]) == '/Artifact' else ''
                if op == 'BDC' and not fine:
                    props = operands[1]
                    if isinstance(props, pikepdf.Name): props = named.get(str(props)) or {}
                    mcid = props.get('/MCID')
                    if mcid is not None:
                        if int(mcid) in held[form or page]:
                            fine = here((form, int(mcid)), page) if form else 'yes'
                        elif form and not held[form] and int(mcid) in held[page]: fine = 'unsure'
                inside.append(fine)
            elif op == 'EMC':
                if inside: inside.pop()
            elif 'yes' in inside: continue
            elif op == 'Do':
                x = drawings.get(str(operands[0])) if operands else None
                if x is None or x.get('/Subtype') != '/Form': continue
                if x.objgen in above: continue
                if x.objgen in whole and here(x.objgen, page) == 'yes': continue
                own = x.get('/Resources')
                result = look(x, own if own is not None else resources, page, x.objgen,
                              above | {x.objgen})
                doubt = 'unsure' in inside or x.objgen in whole
                found |= {'unsure'} if result and doubt else result
            elif op in ('Tj', 'TJ', "'", '"'):
                shown = operands[-1] if operands else ''
                pieces = shown if isinstance(shown, pikepdf.Array) else [shown]
                if any(isinstance(p, pikepdf.String) and str(p).strip() for p in pieces):
                    found.add('unsure' if 'unsure' in inside else 'loose')
            if 'loose' in found: break
        return found
    loose, unsure = [], []
    for n, page in enumerate(pdf.pages, 1):
        found = look(page, page.get('/Resources'), n, None, frozenset())
        if 'loose' in found: loose.append(n)
        elif found: unsure.append(n)
    return loose, unsure


# Tags that only group other tags: a tree of nothing else holds no content.
CONTAINERS = {'/Document', '/Part', '/Art', '/Sect', '/Div', '/NonStruct'}

NOT_CHECKED = ('not checked here: contrast, clipped text and reading order (page through the PDF for '
               'those)')


def check(path, expect_formulas=None):
    '''Print only what is mechanically wrong. Returns the number of problems.'''
    from alt_audit import classify            # the same rules as for a deck's alt text
    from pdf_alt import SUFFIX_RE
    pdf = pikepdf.open(path)
    tagged, counts, items, heads = inventory(pdf)
    probs, (loose, unsure) = [], loose_text(pdf)
    if not tagged:
        probs.append('not tagged: no structure tree (a screen reader gets no headings, figures or reading order)')
    elif not any(n for tag, n in counts.items() if tag not in CONTAINERS):
        probs.append('tagged, but no tag holds any content (a screen reader gets no '
                     'headings, figures or reading order): export the PDF again with the '
                     'accessibility option')
    elif loose:
        probs.append('text outside every tag, which a screen reader skips: '
                     + ', '.join(f'p{n}' for n in loose))
    if not str(pdf.Root.get('/Lang', '')).strip():
        probs.append('no document language (/Lang): a screen reader may use the wrong voice')
    title = pdf.docinfo.get('/Title') if pdf.trailer.get('/Info') is not None else None
    vp = pdf.Root.get('/ViewerPreferences')
    if not (title and str(title).strip()):
        probs.append('no document title')
    elif not (vp is not None and bool(vp.get('/DisplayDocTitle'))):
        probs.append('the title is not shown: a viewer shows the file name (set DisplayDocTitle)')
    for pg, s, n in items:
        alt = n.get('/Alt'); text = str(alt) if alt is not None else ''
        kind = s[1:].lower()
        verdict = classify(text.strip(' ,.;:'), '')   # "equation,": PowerPoint's reading failed
        if s == '/Formula' and text.strip(' ,.;:').lower() == 'equation':
            probs.append(f'p{pg}: a formula PowerPoint wrote no reading for ("equation,"): usually a one-symbol '
                         'equation; type the symbol as plain text (equations.md, E15)')
        elif verdict == 'MISSING':
            probs.append(f'p{pg}: a {kind} with no alt text')
        elif verdict in ('FILENAME', 'GENERIC'):
            probs.append(f'p{pg}: a {kind} whose alt text is a placeholder ({verdict.lower()}): "{text[:50]}"')
        if SUFFIX_RE.search(text):
            probs.append(f'p{pg}: alt text ends in a shape type PowerPoint added: "...{text[-40:]}" (pdf_alt.py strip)')
    notes = []
    if tagged and unsure:
        notes.append('text in an embedded drawing, where the file doesn\'t say whether a tag '
                     'holds it: ' + ', '.join(f'p{n}' for n in unsure)
                     + ' (usual in a PDF made by LibreOffice, or for a drawing used on several '
                     'pages)')
    pages = page_text(path)
    if pages is None:
        notes.append('whether the pages have text was not checked (it needs pdfplumber, '
                     'and a file that pdfplumber can read)')
    elif not any(text for _, text, _ in pages):
        probs.append('no text on any page: a scan or pictures of pages, so there is nothing for a '
                     'screen reader to read (find the original, or run text recognition first)')
    else:
        bare = [str(n) for n, text, picture in pages if picture and not text]
        if bare: notes.append(f'pages with a picture and no text: {", ".join(bare)} (a scan, or a slide '
                              'that is one picture; everything on it has to be in its description)')
    twins = twin_links(pdf)
    if twins:
        notes.append('links to the same place side by side, which may be announced twice: '
                     + ', '.join(f'p{n} ({k})' for n, k in twins))
    prev = None
    for pg, lvl in heads:
        if prev is not None and lvl > prev + 1:
            probs.append(f'p{pg}: heading level skipped, H{prev} then H{lvl}')
        prev = lvl
    nf = sum(1 for _, s, _ in items if s == '/Formula')
    if expect_formulas is not None and nf != expect_formulas:
        probs.append(f'{nf} formula tags, {expect_formulas} expected: an equation was lost or exported as a picture')
    print(f'===== {path}')
    if probs:
        for x in probs: print('  - ' + x)
    else:
        print('  nothing flagged' + (f' ({nf} formulas, as expected)' if expect_formulas is not None else ''))
    for x in notes: print('  note: ' + x)
    print('  ' + NOT_CHECKED)
    return len(probs)


WORD_GAP = 0.15                         # a gap this wide, as a share of the type size, is a space


def spaced(chars):
    '''The text of a run of pdfplumber characters. Many PDFs, publishers' above all, store no spaces
    and only move the next word along, so a gap between two letters, or a new line, counts as one.
    A line that ends in a hyphen runs on into the next.'''
    out, last = '', None
    for ch in chars:
        if last is not None and out[-1:].strip() and ch['text'].strip() and ch.get('upright', True):
            size = max(ch['size'], last['size'])
            middle = lambda c: (c['top'] + c['bottom']) / 2
            new_line = (ch['page_number'] != last['page_number']
                        or abs(middle(ch) - middle(last)) > size / 2)
            if (out[-1] not in '-\u2010') if new_line else ch['x0'] - last['x1'] > WORD_GAP * size:
                out += ' '
        out += ch['text']; last = ch
    return out.strip()


def headings(path):
    '''Print each heading tag with its text. Tags hold only references (marked-content
    ids) to text on the page, so pdfplumber reads the page's text by id and the two
    are matched up.'''
    import pdfplumber
    pdf = pikepdf.open(path); pl = pdfplumber.open(path)
    pages = {p.objgen: i for i, p in enumerate(pdf.pages)}
    cache = {}
    def mcid_chars(pi):
        if pi not in cache:
            d = defaultdict(list)
            for ch in pl.pages[pi].chars:
                if ch.get('mcid') is not None:
                    d[ch['mcid']].append(ch)
            cache[pi] = d
        return cache[pi]
    def mcids(node, pg):
        out = []
        if isinstance(node, pikepdf.Array):
            for c in node:
                out += mcids(c, pg)
            return out
        if isinstance(node, pikepdf.Dictionary):
            p = node.get('/Pg'); pg = pages.get(p.objgen, pg) if p is not None else pg
            if '/MCID' in node and '/S' not in node:
                return [(pg, int(node.MCID))]
            if node.get('/K') is not None:
                out += mcids(node.K, pg)
            return out
        try:
            return [(pg, int(node))]
        except (TypeError, ValueError):
            return []
    wanted = {'/Title', '/H', '/H1', '/H2', '/H3', '/H4', '/H5', '/H6'}
    pages1 = {k: v + 1 for k, v in pages.items()}
    def visit(node, pg):
        s = str(node.get('/S'))
        if s in wanted:
            refs = mcids(node.get('/K'), pages.get(node.Pg.objgen) if node.get('/Pg') is not None else None)
            text = spaced([ch for a, b in refs if a is not None for ch in mcid_chars(a)[b]])
            first = refs[0][0] + 1 if refs and refs[0][0] is not None else '?'
            print(f'  {s[1:]:6} p{first:<3} {text[:90]}')
    print(f'===== {path}')
    if pdf.Root.get('/StructTreeRoot') is None:
        print('  not tagged: no headings to list'); return
    walk(pdf.Root.StructTreeRoot.get('/K'), pages1, visit)


if __name__ == '__main__':
    import argparse
    ap = argparse.ArgumentParser(description="Inventory a PDF's tags: language, tag counts, figures "
                                             'with the start of their alt text, and (with --headings) the headings in order.')
    ap.add_argument('pdfs', nargs='+', metavar='pdf', help='one or more PDF files')
    ap.add_argument('--headings', action='store_true', help='list the heading tags with their text, in order')
    ap.add_argument('--formulas', action='store_true', help="list each formula's reading in full")
    ap.add_argument('--check', action='store_true', help='flag only what is mechanically wrong; exit status 1 if anything is')
    ap.add_argument('--expect-formulas', type=int, metavar='N', help='with --check: the number of equations the deck has')
    args = ap.parse_args()
    bad = 0
    for p in args.pdfs:
        if args.check: bad += check(p, args.expect_formulas)
        elif args.formulas: formulas(p)
        elif args.headings: headings(p)
        else: audit(p)
    sys.exit(1 if bad else 0)
