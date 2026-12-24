#!/usr/bin/env python3
'''
pdf_alt.py -- fix alt text in a tagged PDF: strip PowerPoint's shape-type suffixes, or write
approved alt text into a reading's figures.

This script has two main functions:
    strip   remove the shape type PowerPoint's export adds to alt text (" (Grouped Object)") (strip())
    write   put approved alt text on the one figure on each page named, for a reading (write())

Usage:
    python3 pdf_alt.py strip slides.pdf [-o out.pdf]
    python3 pdf_alt.py write reading.pdf alt.json [-o out.pdf]

alt.json maps a page number (from 1) to approved alt text: {"9": "Nine small line charts ..."}.

Both commands change the PDF's alt text without retagging it or changing page content. write also 
sets the document language if it is missing. The output goes to -o, or beside the input as 
<name>_alt.pdf; an existing file is never overwritten. Each run checks its own work: the alt text 
read back, the tag inventory and page count unchanged, every page rendering pixel-identically 
(needs poppler's pdftoppm) and the same extracted text (needs pdfplumber); a check that can't 
run says so, and a failed one ends with exit status 1. pikepdf checks the file's structure too;
qpdf --check, a separate program, is an optional second look.
'''
import argparse, json, os, re, shutil, subprocess, sys, tempfile, filecmp
from collections import Counter
try:
    import pikepdf
except ImportError:
    sys.exit('pdf_alt.py needs pikepdf: python3 -m pip install -r tools/requirements.txt')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pdf_audit import walk

# Shape types PowerPoint appends to alt text on export (seen October to December 2026), and
# others from its shape gallery, in case they turn up.
SHAPE_TYPES = ('Grouped Object', 'Shape', 'Rectangle', 'Rounded Rectangle', 'Oval',
               'Straight Connector', 'Straight Arrow Connector', 'Elbow Connector',
               'Curved Connector', 'Freeform',
               'Text Box', 'Picture', 'Line', 'Arc', 'Triangle', 'Isosceles Triangle',
               'Right Triangle', 'Right Arrow', 'Left Arrow', 'Up Arrow', 'Down Arrow',
               'Left-Right Arrow', 'Chevron', 'Pentagon', 'Hexagon', 'Diamond', 'Star', 'Cloud',
               'Brace', 'Left Brace', 'Right Brace', 'Bracket', 'Left Bracket', 'Right Bracket',
               'Chart', 'Table', 'Graphic', 'Equation')
SUFFIX_RE = re.compile(r'\s*\((?:' + '|'.join(re.escape(t) for t in SHAPE_TYPES) + r')\)\s*$')


def tags(pdf):
    '''Every tag with its page number, and a count of tags by type.'''
    pages = {p.objgen: i + 1 for i, p in enumerate(pdf.pages)}
    found, counts = [], Counter()
    def visit(node, pg):
        counts[str(node.get('/S'))] += 1
        found.append((node, pg))
    walk(pdf.Root.StructTreeRoot.get('/K'), pages, visit)
    return found, counts


def strip(pdf):
    '''
    Primary function for strip. PowerPoint for Mac's PDF export appends the shape's type to some alt
    text, on every export: " (Grouped Object)" on a group's description, and " (Rectangle)",
    " (Oval)", " (Straight Connector)" and others on a described shape, which a screen reader reads
    aloud. The suffix is removed from each tag's /Alt and /ActualText where it ends the text; only
    the types in SHAPE_TYPES, so a description ending in a parenthesis of its own ("(Python)") is
    left alone. Returns [(page, tag, before, after)], pages from 1.
    '''
    changes = []
    for node, pg in tags(pdf)[0]:
        for key in ('/Alt', '/ActualText'):
            v = node.get(key)
            if v is None: continue
            old = str(v)
            new = old
            while SUFFIX_RE.search(new):            # " (Grouped Object) (Grouped Object)" after re-exports
                new = SUFFIX_RE.sub('', new)
            if new != old:
                node[key] = pikepdf.String(new)
                changes.append((pg, str(node.get('/S')), old, new))
    return changes


def write(pdf, alts):
    '''
    Primary function for write: alts ({page: text}, pages from 1) onto the one Figure tag on each
    page given, and the document's language set to 'en' if it has none. A page with no Figure tag,
    or with several, is refused rather than guessed at. Used for a reading's PDF (the readings
    chapter, step 4). Returns [(page, tag, before, after)].
    '''
    figs = {}
    for node, pg in tags(pdf)[0]:
        if node.get('/S') == pikepdf.Name('/Figure'):
            figs.setdefault(pg, []).append(node)
    bad = {p: len(figs.get(p, [])) for p in alts if len(figs.get(p, [])) != 1}
    if bad:
        sys.exit(f'pages without exactly one Figure tag (page: count): {bad}')
    changes = []
    for p, text in alts.items():
        node = figs[p][0]
        changes.append((p, '/Figure', str(node.get('/Alt', '')), text))
        node.Alt = pikepdf.String(text)
    if '/Lang' not in pdf.Root:
        pdf.Root.Lang = pikepdf.String('en')
    return changes


def check(src, dst, changes):
    '''The output against the input: alt text read back, tags, page count, pages, text. Prints each
    check (or that it was skipped, and why) and returns whether every check that ran passed.'''
    a, b = pikepdf.open(src), pikepdf.open(dst)
    ta, ca = tags(a); tb, cb = tags(b)
    after = {}
    for node, pg in tb:
        for key in ('/Alt', '/ActualText'):
            if node.get(key) is not None: after.setdefault(pg, set()).add(str(node.get(key)))
    results = {
        'alt text read back': all(new in after.get(pg, set()) for pg, _, _, new in changes),
        'tag inventory unchanged': ca == cb,
        'same number of pages': len(a.pages) == len(b.pages),
    }
    if shutil.which('pdftoppm'):
        with tempfile.TemporaryDirectory() as t:
            for tag, f in (('a', src), ('b', dst)):
                subprocess.run(['pdftoppm', '-r', '30', '-png', f, f'{t}/{tag}'], check=True)
            pngs = sorted(x for x in os.listdir(t) if x.startswith('a'))
            results['pages render identically'] = all(
                os.path.exists(f'{t}/b{x[1:]}') and filecmp.cmp(f'{t}/{x}', f'{t}/b{x[1:]}', shallow=False) for x in pngs)
    else:
        print('page render check skipped: pdftoppm (poppler) is not installed')
    def syntax(path):
        '''How many problems pikepdf (which reads PDFs with qpdf's own code) finds in the file.'''
        with pikepdf.open(path) as f:
            return len(f.check_pdf_syntax() if hasattr(f, 'check_pdf_syntax') else f.check())
    results['file structure sound'] = syntax(dst) <= syntax(src)
    try:
        import pdfplumber
        pa, pb = pdfplumber.open(src), pdfplumber.open(dst)
        results['text identical'] = (len(pa.pages) == len(pb.pages)
                                     and all(x.extract_text() == y.extract_text() for x, y in zip(pa.pages, pb.pages)))
    except ImportError:
        print('text check skipped: pdfplumber is not installed')
    for name, ok in results.items():
        print(f'{"ok  " if ok else "FAIL"} {name}' + (f' ({len(changes)} changed)' if name == 'alt text read back' else ''))
    return all(results.values())


def main():
    ap = argparse.ArgumentParser(description='Strip shape-type suffixes from a PDF\'s alt text, or write alt text into it.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    s = sub.add_parser('strip', help='remove " (Grouped Object)" and other shape types from alt text')
    s.add_argument('pdf'); s.add_argument('-o', '--out')
    w = sub.add_parser('write', help='write approved alt text to one figure per page')
    w.add_argument('pdf'); w.add_argument('alt_json'); w.add_argument('-o', '--out')
    args = ap.parse_args()
    out = args.out or os.path.splitext(args.pdf)[0] + '_alt.pdf'
    if os.path.exists(out):
        sys.exit(f'{out} exists; refusing to overwrite')
    pdf = pikepdf.open(args.pdf)
    if '/StructTreeRoot' not in pdf.Root:
        sys.exit(f'{args.pdf} is not tagged: no structure tree')
    if args.cmd == 'strip':
        changes = strip(pdf)
    else:
        with open(args.alt_json, encoding='utf-8') as fh: alts = json.load(fh)
        changes = write(pdf, {int(k): v for k, v in alts.items()})
    if not changes:
        print('nothing to change; no file written'); return
    for pg, tag, old, new in changes:
        print(f'  page {pg} {tag}: "...{old[-50:]}" -> "...{new[-40:]}"')
    pdf.save(out)
    print(f'wrote {out}')
    ok = check(args.pdf, out, changes)
    if not ok:
        sys.exit('a check failed: compare the output with the input before using it')


if __name__ == '__main__':
    main()
