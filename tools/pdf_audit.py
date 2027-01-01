#!/usr/bin/env python3
'''
pdf_audit.py -- inventory a PDF's tag structure (a tagged-PDF audit).

A screen reader reads a PDF through its tags. This script lists them: whether the PDF is tagged, its
language, its title and whether a viewer shows the title rather than the file name, how many of each
tag it has, how many figures and formulas have alt text, and the start of the alt text on each page.
--headings lists the headings in order; --formulas lists each equation's reading in full; --check
flags what is mechanically wrong; --route sorts readings by how to make each one accessible. Use it
on a PDF exported from PowerPoint, a knitted R Markdown PDF, or a publisher's PDF of a reading. It
reports; it changes nothing.

    python3 pdf_audit.py paper.pdf [other.pdf ...]      # language, title, tag counts, figures and formulas with alt text
    python3 pdf_audit.py --headings paper.pdf           # heading tags with their text, in order (needs pdfplumber)
    python3 pdf_audit.py --formulas lecture.pdf         # each Formula tag's reading in full: /Alt, ActualText, MathML
    python3 pdf_audit.py --check lecture.pdf [--expect-formulas 15]   # problems only; exit status 1 if any
    python3 pdf_audit.py --route readings/*.pdf         # a proposed route for each reading (guide/readings.md)

--check flags: not tagged, or a structure tree with no tags or only empty containers; text on a
page, or in a drawing the page embeds, outside every tag; no language; no title, or a title the
viewer doesn't show; a language that isn't a code ("English", not "en"); a figure or formula with no
alt text, or a placeholder for one (a file name, "Image", "Line Line": alt_audit.py's rules; a
formula PowerPoint read as just "equation,", which a one-symbol equation gets); alt text ending in a
shape type PowerPoint added (" (Grouped Object)": pdf_alt.py strip removes these); a heading level
skipped (H1 then H3); no text on any page (a scan or pictures of pages); and, with
--expect-formulas, a formula count that doesn't match (the deck's equation count). It also notes,
without counting them as problems, what often goes wrong in a reading's tags: a long document with
few headings; a table whose rows have different numbers of cells, or with no header cells, or none
in its first row or column; a caption ("Table 3") on a page with no such tag; text printed sideways;
hidden hyphens; and a scan whose text a program recognized. And it notes pages with a picture and no text, and links
to one place sitting side by side, which a screen reader may announce twice (PowerPoint makes one
for a bullet and another for its text), and text in an embedded drawing where the file doesn't say
whether a tag holds it (LibreOffice's PDFs, or a drawing used on several pages and tagged on one).
It ends by saying what it doesn't check: contrast, clipped text and reading order.

--route looks at how a file was made (a web page saved as a PDF, a scan, a publisher's tags or none)
and says which of the two routes in guide/readings.md fits, and what to run first. A proposal: look
at the file too.

The judgment calls stay with a person: whether a reading is right, whether an undescribed figure is
an artifact.

Custom tags are counted as the standard tag the PDF's RoleMap maps them to. The summary also gives
the PDF version and any PDF/UA claim in its metadata.

Walks the WHOLE structure tree (every child at every level). An early version stopped after the
first child of each node and reported a fully tagged paper as nearly empty -- if a count looks
implausibly low, suspect the walker before the file.
'''
from collections import Counter, defaultdict, namedtuple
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


Page = namedtuple('Page', 'number text picture sideways scanned captions hidden')
CAPTION = re.compile(r'(Table|Figure|Fig\.)\s*(\d+(?:\.\d+)?)[.:|]?\s*[A-Z"\u201c\u2018]')


def page_text(path):
    '''What each page holds: whether it has text and a picture, whether most of its text is printed
    sideways, whether it looks scanned (a picture fills it, or its letters are drawn from the scan,
    as Acrobat can do, in fonts called Fd and a number), the captions on it, as ("Table", "3"), and
    how many hidden hyphens (soft hyphens) it has. None if pdfplumber isn't installed or can't read the file.'''
    try: import pdfplumber
    except ImportError: return None
    out = []
    try:
        with pdfplumber.open(path) as pl:
            for i, p in enumerate(pl.pages, 1):
                letters = [c for c in p.chars if c['text'].strip()]
                turned = sum(not c.get('upright', True) for c in letters)
                area = max(((m['x1'] - m['x0']) * (m['bottom'] - m['top']) for m in p.images),
                           default=0)
                drawn = {re.sub(r'.*\+', '', c['fontname']) for c in letters}
                found = [CAPTION.match(line) for line in (p.extract_text() or '').splitlines()]
                out.append(Page(i, bool(letters), bool(p.images), turned > len(letters) / 2,
                                area > 0.8 * p.width * p.height or bool(drawn)
                                and all(re.fullmatch(r'Fd\d+', x) for x in drawn),
                                [(m[1].replace('Fig.', 'Figure'), m[2]) for m in found if m],
                                sum('\u00ad' in c['text'] for c in letters)))
                p.close()
    except Exception: return None         # a damaged file, such as a drawing placed inside itself
    return out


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
LANGUAGE = re.compile('[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*')         # a code, such as en-US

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
    lang = str(pdf.Root.get('/Lang', '')).strip()
    if not lang:
        probs.append('no document language (/Lang): a screen reader may use the wrong voice')
    elif not LANGUAGE.fullmatch(lang):
        probs.append(f'the document language is "{lang}", which isn\'t a code such as en-US, so a '
                     'screen reader may use the wrong voice')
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
    elif not any(p.text for p in pages):
        probs.append('no text on any page: a scan or pictures of pages, so there is nothing for a '
                     'screen reader to read (find the original, or run text recognition first)')
    else:
        bare = [str(p.number) for p in pages if p.picture and not p.text]
        if bare: notes.append(f'pages with a picture and no text: {", ".join(bare)} (a scan, or a slide '
                              'that is one picture; everything on it has to be in its description)')
    if any(tag not in CONTAINERS for tag in counts):
        notes += to_look_at(pdf, counts, items, heads, pages)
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


def tables(pdf):
    '''[(page, the number of columns in each row, whether the first row or column has a header cell,
    whether any cell is one)] for each table tag. A cell over several columns or rows counts in
    each.'''
    pages = {p.objgen: i + 1 for i, p in enumerate(pdf.pages)}
    root = pdf.Root.get('/StructTreeRoot')
    if root is None: return []
    rolemap, out = root.get('/RoleMap'), []
    def span(cell, key):
        a = cell.get('/A')
        for x in a if isinstance(a, pikepdf.Array) else [a]:
            if isinstance(x, pikepdf.Dictionary) and key in x: return max(1, int(x[key]))
        return 1
    def rows_of(node):
        for k in tags_in(node):
            s = role(k, rolemap)
            if s == '/TR': yield [c for c in tags_in(k) if role(c, rolemap) in ('/TH', '/TD')]
            elif s != '/Table': yield from rows_of(k)
    def visit(node, page):
        if role(node, rolemap) != '/Table': return
        width, first, some = Counter(), False, False
        rows = [r for r in rows_of(node) if r]
        for i, row in enumerate(rows):
            for j, cell in enumerate(row):
                for down in range(min(span(cell, '/RowSpan'), len(rows) - i)):
                    width[i + down] += span(cell, '/ColSpan')
                if role(cell, rolemap) == '/TH': some, first = True, first or i == 0 or j == 0
        out.append((page or first_page(node, pages), [width[i] for i in range(len(rows))],
                    first, some))
    walk(root.get('/K'), pages, visit)
    return out


def tags_in(node):
    '''The tags directly inside one.'''
    k = node.get('/K')
    k = list(k) if isinstance(k, pikepdf.Array) else [k]
    return [x for x in k if isinstance(x, pikepdf.Dictionary) and '/S' in x]


def first_page(node, pages):
    '''The page of the first tag in one that says.'''
    found = []
    walk(node, pages, lambda x, page: found.append(page) if page else None)
    return found[0] if found else None


def to_look_at(pdf, counts, items, heads, pages):
    '''What often goes wrong in the tags of a long document, for a person to look at.'''
    out, on = [], lambda ns: ', '.join(f'p{n}' for n in ns)
    n = len(pdf.pages)
    slides = made_from_slides(pdf)
    if n >= 8 and len(heads) < n / 8 and not slides:
        few = f'only {len(heads)}' if heads else 'no'
        out.append(f'{n} pages and {few} heading{"s" * (len(heads) != 1)}, so there may be '
                   'sections that a listener can\'t jump to')
    found = tables(pdf)
    for page, width, first, some in found:
        if len(set(width)) > 1:
            out.append(f'p{page}: a table whose rows have different numbers of cells '
                       f'({", ".join(map(str, width[:12]))})')
        if not some: out.append(f'p{page}: a table with no header cells')
        elif not first:
            out.append(f'p{page}: a table with header cells, but none in its first row or column')
    if not pages: return out
    have = {'Table': {t[0] for t in found}, 'Figure': {page for page, s, _ in items}}
    for p in pages:
        for kind, number in dict.fromkeys(p.captions):
            if p.number not in have[kind]:
                out.append(f'p{p.number}: a caption, "{kind} {number}", and no {kind.lower()} tag '
                           'on the page')
    turned = [p.number for p in pages if p.sideways]
    if turned:
        out.append(f'text printed sideways: {on(turned)}. Compare its order in the tags with the '
                   'page, a table\'s above all')
    hidden = [p for p in pages if p.hidden]
    if hidden:
        out.append(f'hidden (soft) hyphens in the stored text: {sum(p.hidden for p in hidden)}, on '
                   f'{on([p.number for p in hidden])}. In one reading, some programs stopped '
                   'reading a paragraph at the first one')
    if is_scan(pages) and not slides:
        out.append('this looks like a scan, whose text a program recognized, perhaps with '
                   'mistakes (read_scan.py finds likely ones)')
    return out


def is_scan(pages): return sum(p.scanned and p.text for p in pages) > 0.8 * len(pages)


MADE_BY_SLIDES = re.compile('PowerPoint|Keynote|Impress|Google Slides', re.I)
WEB = re.compile('Safari|Mozilla|Chrom|Firefox|Edg|Skia', re.I)


def made_with(pdf):
    '''The programs that the file says made it.'''
    info = pdf.docinfo if pdf.trailer.get('/Info') is not None else {}
    return ' '.join(str(info.get(k, '')) for k in ('/Creator', '/Producer'))


def from_powerpoint(pdf):
    '''The pages with the tag PowerPoint writes for each slide. PowerPoint for Mac doesn't name
    itself in the file.'''
    root, found = pdf.Root.get('/StructTreeRoot'), set()
    pages = {p.objgen: i + 1 for i, p in enumerate(pdf.pages)}
    if root is not None:
        walk(root.get('/K'), pages, lambda x, n: found.add(n or first_page(x, pages))
             if x.get('/S') == '/Slide' else None)
    return found - {None}


def made_from_slides(pdf):
    return MADE_BY_SLIDES.search(made_with(pdf)) is not None or bool(from_powerpoint(pdf))


def route(path):
    '''Print a proposed way to make one reading accessible, and what to expect (readings.md).'''
    pdf = pikepdf.open(path)
    tagged, counts, items, heads = inventory(pdf)
    pages, n = page_text(path), len(pdf.pages)
    content = sum(v for k, v in counts.items() if k not in CONTAINERS)
    boxes = [[float(v) for v in p.mediabox] for p in pdf.pages]
    shapes = [((b[3] - b[1]) / max(1, b[2] - b[0])) for b in boxes]
    print(f'===== {path}: {n} page{"s" * (n != 1)}')
    say = lambda what, why: print(f'  {what}\n    {why}')
    tagged_slides = from_powerpoint(pdf)
    if tagged_slides:
        bare = [f'p{k}' for k in range(1, n + 1) if k not in tagged_slides]
        say('slides from PowerPoint: ask for the deck first',
            'if there is none, repair the PDF: guide/slide-pdf.md' if not bare else
            f'no slide tag on {", ".join(bare)}: keep the other tags, and tag '
            f'{"that page" if len(bare) == 1 else "those pages"} by hand (guide/slide-pdf.md)')
        return
    if made_from_slides(pdf):
        say('slides from another program: ask for the deck first',
            'its tags are usually no help; guide/slide-pdf.md says what is left to do')
        return
    if pages is None:
        print('  not sorted: it needs pdfplumber, and a file that pdfplumber can read')
    elif not any(p.text for p in pages):
        say('scan, with no text: replace', 'read_scan.py reads the pages, for you to correct')
    elif is_scan(pages):
        say('scan, with text from an earlier recognition: replace',
            'read_scan.py reads the pages again and lists where the two differ')
    elif max(shapes) > 3 or WEB.search(made_with(pdf)) and min(shapes) > 1:
        say('web page saved as a PDF: replace',
            'look for the page itself first, which may do; if not, draft_transcript.py')
    elif content >= 3 * n and len(loose_text(pdf)[0]) <= n / 4:
        say('tagged by its publisher: repair', 'keep the tags; --check, then fix_tags.py')
    elif content >= 3 * n:                          # tagged, as Autotag leaves a file, or in part
        say('tagged, with some text in no tag: repair',
            'keep the tags, and don\'t run Autotag again: --check, then fix_tags.py' + (
                '. If these are slides, ask for the deck first (guide/slide-pdf.md)'
                if max(shapes) < 0.85 else ''))
    elif max(shapes) < 0.85:                        # every page wider than it is tall
        say('wide pages with no tags to use: are these slides?',
            'if so, ask for the deck. If there is none, run Acrobat\'s Autotag, then correct '
            'its tags (guide/slide-pdf.md)')
    else:
        say('no tags' if not content else f'too few tags to use ({content})',
            'repair: Acrobat\'s Autotag, then fix_tags.py draft. An assistant asks the '
            'instructor to run Autotag, and waits, instead of rebuilding the file')
    if not pages: return
    turned = [f'p{p.number}' for p in pages if p.sideways]
    if turned: print(f'    sideways text, which is often tagged wrong: {", ".join(turned)}')
    labels = {c for p in pages for c in p.captions}
    if labels:
        count = Counter(kind for kind, _ in labels)
        print('    captions: ' + ', '.join(f'{v} {k.lower()}{"s" * (v != 1)}'
                                           for k, v in sorted(count.items())))


WORD_GAP = 0.15                         # a gap this wide, as a share of the type size, is a space
TOUCHING = 0.03                         # and with one this narrow, two letters touch


def along(ch):
    '''Where a character is as it is read: (start, end, middle of its line). Sideways text runs up
    or down the page.'''
    turn = ch.get('matrix', (1, 0))[1] if not ch.get('upright', True) else 0
    if not turn: return ch['x0'], ch['x1'], (ch['top'] + ch['bottom']) / 2
    middle = (ch['x0'] + ch['x1']) / 2
    return (-ch['bottom'], -ch['top'], middle) if turn > 0 else (ch['top'], ch['bottom'], -middle)


def between(last, ch):
    '''What separates two characters: a new line, a space (from the gap alone), or nothing.'''
    size, a, b = max(ch['size'], last['size']), along(last), along(ch)
    if ch['page_number'] != last['page_number'] or abs(b[2] - a[2]) > size / 2: return '\n'
    return ' ' if b[0] - a[1] > WORD_GAP * size else ''


def printed(chars):
    '''The characters without the spaces that don't show: one that the next letter is printed over,
    which some publishers store after a hyphen or before a period, and one between two letters that
    touch, which others store after a joined fi or fl ("profi les").'''
    chars, out = list(chars), []
    for before, c, after in zip([None] + chars, chars, chars[1:] + [None]):
        if not c['text'].strip() and after is not None and after['text'].strip() \
                and between(c, after) != '\n':
            start = along(after)[0]
            if start <= 0.75 * along(c)[0] + 0.25 * along(c)[1]: continue
            if before is not None and before['text'].strip() and between(before, after) != '\n' \
                    and start - along(before)[1] < TOUCHING * before['size']: continue
        out.append(c)
    return out


def spaced(chars):
    '''The text of a run of pdfplumber characters. Many PDFs, publishers' above all, store no spaces
    and only move the next word along, so a gap between two letters, or a new line, counts as one.
    A line that ends in a hyphen runs on into the next.'''
    out, last = '', None
    for ch in printed(chars):
        if last is not None and out[-1:].strip() and ch['text'].strip():
            gap = between(last, ch)
            if gap and not (gap == '\n' and out[-1] in '-\u2010'): out += ' '
        out += ch['text']; last = ch
    return out.strip()


# a word split by a hyphen at the end of a line (marked \ue010), perhaps the last one on a page
SPLIT = re.compile(r'([\w-]*[^\W\d_])[-\u2010]\ue010 ?(\{p\w+\})?([^\W\d_][\w-]*)')


def join_split_words(lines):
    '''(the lines, notes on what to check), with the words split over the end of a line put back
    together. The hyphen stays where the reading has the word with one elsewhere, in a compound
    ("face-to-face"), before a capital, and before "and" or "or" ("micro- or macro-").'''
    known = set(re.findall(r'[\w-]+', ' '.join(lines).lower())); joined_up, hung = [], []
    def fix(m):
        joined, kept, page = m[1] + m[3], f'{m[1]}-{m[3]}', m[2] or ''
        if joined.lower() in known: return page + joined
        if m[3].lower() in ('and', 'or'):
            hung.append(f'{m[1]}- {m[3]}'); return f'{m[1]}- {page}{m[3]}'
        if (kept.lower() in known or '-' in joined
                or m[1][-1].islower() and m[3][0].isupper()
                and not re.search('[a-z][A-Z]', m[1])): return page + kept      # not a #HashTag
        joined_up.append(kept); return page + joined
    out = [re.sub('([-\u2010])\ue010', r'\1', SPLIT.sub(fix, x)) for x in lines]
    notes = []
    if joined_up:
        notes.append('words joined where a line ended at a hyphen (one or two may need it back): '
                     + ', '.join(dict.fromkeys(joined_up)))
    if hung:
        notes.append('a hyphen kept before "and" or "or", unless it is one word: '
                     + ', '.join(dict.fromkeys(hung)))
    return out, notes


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
    ap.add_argument('--route', action='store_true',
                    help='propose how to make each reading accessible')
    ap.add_argument('--expect-formulas', type=int, metavar='N', help='with --check: the number of equations the deck has')
    args = ap.parse_args()
    bad = 0
    for p in args.pdfs:
        if args.check: bad += check(p, args.expect_formulas)
        elif args.route: route(p)
        elif args.formulas: formulas(p)
        elif args.headings: headings(p)
        else: audit(p)
    sys.exit(1 if bad else 0)
