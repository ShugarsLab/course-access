#!/usr/bin/env python3
'''
equations.py -- count a deck's equations, and check their readings in the exported PDF.

Most checkers never see PowerPoint's equations: each sits inside an "alternate content" wrapper
(live math, with a picture as the fallback) that common libraries, python-pptx's shape list
included, skip without an error. So a checker can report every object handled while ignoring
every equation (rule E19). This reads the slide XML directly. It reports; it changes nothing.

This script has two main functions:
    count     each deck's equations by kind, and the number of Formula tags its PDF should have
              (with --list, each equation: slide, kind, text, and a drafted reading); a lone
              symbol inside a sentence stored as an equation is flagged, to retype as plain text
              (rule E15)
    compare   each slide's equations beside the readings PowerPoint wrote in the exported PDF (--pdf)

Usage:
    python3 equations.py lecture.pptx [other.pptx ...]
    python3 equations.py --list lecture.pptx
    python3 equations.py lecture.pptx --pdf lecture.pdf

The expected count goes to pdf_audit.py --check --expect-formulas N. The drafted reading is
mathspeech.py's, for comparison; nested equations, and ones
with a letter that could be a function or a product, are marked "check" (doubtful()).
'''
import argparse, os, re, sys, zipfile
from collections import Counter
from lxml import etree
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import mathspeech
import ooxml

# XML namespaces, for find() with prefixes ('p:cNvPr'). PresentationML (p): shapes, groups, names
# and descriptions, hidden slides. DrawingML (a): text. Office Math (m): the equations themselves.
# Markup compatibility (mc): the wrapper holding live math and its fallback picture. Relationships
# (r): which file holds each slide. M writes a math tag in full (M + 'oMath').
NS = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
      'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
M = '{%s}' % NS['m']

# Constructs whose scope a flat reading can't carry: at or above NESTED of them, a draft is "check".
STRUCTURAL = {'f', 'rad', 'sSup', 'sSub', 'sSubSup', 'nary', 'd', 'func', 'limLow', 'limUpp', 'm'}
NESTED = 2


_decorative = ooxml.is_decorative        # the shape or group marked decorative (its cNvPr's flag)


def _descr(group):
    '''A group's description (alt text), or ''.'''
    c = group.find('p:nvGrpSpPr/p:cNvPr', NS)
    return (c.get('descr') or '').strip() if c is not None else ''


def text_of(om):
    '''The equation's characters in order, for telling equations apart.'''
    return re.sub(r'\s+', ' ', ''.join(t.text or '' for t in om.iter(M + 't'))).strip()


def kind_of(om):
    '''Classify an equation as display, inline, inside a described group, or decorative.
      display     an equation on its own (its own text box, or one line of one)
      inline      a symbol or short equation inside a sentence ("If mu-bar is more than 2SD ...")
      in a group  inside a group that has a description (a labeled diagram)
      decorative  marked decorative, or inside a group that is (a repeat from the slide before)
    PowerPoint's PDF export gives every equation that isn't decorative a Formula tag, with a reading
    it writes itself, so their number is the count to expect.'''
    holds = ('{%s}sp' % NS['p'], '{%s}graphicFrame' % NS['p'])          # a text box, or a table
    sp = next((a for a in om.iterancestors() if a.tag in holds), None)
    groups = [a for a in om.iterancestors() if a.tag == '{%s}grpSp' % NS['p']]
    if (sp is not None and _decorative(sp)) or any(_decorative(g) for g in groups):
        return 'decorative'
    if any(_descr(g) for g in groups):
        return 'in a group'
    if sp is not None:
        # inline: the equation's own paragraph has words beside it
        para = next((a for a in om.iterancestors() if a.tag == '{%s}p' % NS['a']), None)
        if para is not None and ''.join(t.text or '' for t in para.iter('{%s}t' % NS['a'])).strip():
            return 'inline'
    return 'display'


# Office Math elements that hold plain characters and their formatting, and nothing else: an
# equation made only of these, with one character, is a lone symbol (lone_symbol()).
PLAIN = {'oMath', 'r', 't', 'rPr', 'sty', 'scr', 'nor', 'lit', 'ctrlPr', 'argPr'}


def lone_symbol(om):
    '''Whether an equation is one character on its own (mu, sigma, a plus-minus sign), with no
    accent, script, fraction or other structure: mu-bar is not one. Inside a sentence it belongs in
    the text as a character: PowerPoint's PDF announces a one-character equation as an equation in
    mid-sentence (E15).'''
    if len(text_of(om)) != 1: return False
    return all(e.tag.split('}')[-1] in PLAIN for e in om.iter()
               if isinstance(e.tag, str) and e.tag.startswith(M))


def slide_equations(raw):
    '''[(kind, om)] for one slide's XML, in document order; the pictures PowerPoint keeps as a
    fallback for other programs are skipped.'''
    root = etree.fromstring(raw)
    out = []
    for om in root.iter(M + 'oMath'):
        if any(a.tag == '{%s}Fallback' % NS['mc'] for a in om.iterancestors()):
            continue
        out.append((kind_of(om), om))
    return out


def slides(path):
    '''[(slide number, page in the PDF or None if hidden, xml bytes)] in presentation order.'''
    z = zipfile.ZipFile(path)
    pres = etree.fromstring(z.read('ppt/presentation.xml'))
    rels = etree.fromstring(z.read('ppt/_rels/presentation.xml.rels'))
    target = {r.get('Id'): r.get('Target') for r in rels}
    out, page = [], 0
    for n, sid in enumerate(pres.iterfind('p:sldIdLst/p:sldId', NS), 1):
        name = 'ppt/' + target[sid.get('{%s}id' % NS['r'])].lstrip('/').replace('ppt/', '')
        raw = z.read(name)
        hidden = ooxml.is_hidden(etree.fromstring(raw))
        if not hidden: page += 1
        out.append((n, None if hidden else page, raw))
    return out


def nested(om):
    '''Whether an equation has NESTED or more fractions, roots, scripts, sums or brackets. A flat
    reading can lose where one of them ends, so its draft is a starting point, marked "check".'''
    return sum(1 for e in om.iter() if isinstance(e.tag, str) and e.tag.split('}')[-1] in STRUCTURAL) >= NESTED


def doubtful(om):
    '''Whether an equation's draft reading needs a check: it is nested, a letter before brackets
    could be a function or a product (mathspeech.unclear()), or a sign in it has no words
    (mathspeech.unread()).'''
    return nested(om) or bool(mathspeech.unclear([om]) or mathspeech.unread(draft(om)))


def draft(om):
    '''mathspeech.py's reading of an equation, for comparison with PowerPoint's.'''
    try:
        return mathspeech.speak([om])
    except Exception as e:                  # a construct mathspeech doesn't know: say so, don't stop
        return f'(no draft: {type(e).__name__})'


def count(path, listing=False):
    '''
    Primary function for counting: print one deck's equations by kind (and each equation, with
    listing), and the slides with a lone symbol in a sentence stored as an equation (E15). Hidden
    slides are left out, as the export leaves them out. Returns the expected number of Formula tags.
    '''
    c = Counter(); rows = []; hidden = 0; lone = []
    for n, page, raw in slides(path):
        if page is None:
            hidden += 1; continue
        if b'oMath' not in raw: continue
        for kind, om in slide_equations(raw):
            c[kind] += 1
            rows.append((n, kind, om))
            if kind == 'inline' and lone_symbol(om): lone.append(n)
    expect = sum(v for k, v in c.items() if k != 'decorative')
    print(f'===== {path}')
    print(f'  equations: {sum(c.values())} (' + ', '.join(f'{k} {c[k]}' for k in ('display', 'inline', 'in a group', 'decorative') if c[k])
          + ')' + (f'; {hidden} hidden slide(s) left out' if hidden else ''))
    print(f'  Formula tags to expect in the PDF: {expect}   (pdf_audit.py --check --expect-formulas {expect})')
    if lone:
        where = ', '.join(str(n) for n in sorted(set(lone)))
        print(f'  lone symbols stored as equations, in a sentence: {len(lone)}, '
              f'on slide(s) {where}; retype each as plain text in the same color, as the plain '
              'Greek letter, not the italic one an equation holds (E15, E16)')
    if listing:
        for n, kind, om in rows:
            flag = ('E15' if kind == 'inline' and lone_symbol(om)
                    else 'check' if doubtful(om) else '')
            print(f'  slide {n:<3} {kind:<10} {flag:<5} {text_of(om)[:50]}')
            if kind != 'decorative': print(f'      draft: {draft(om)}')
    return expect


def compare(path, pdf_path):
    '''
    Primary function for comparing: each slide's non-decorative equations beside the Formula tags on
    its PDF page, paired in order, with slides whose counts differ marked. A bad reading ("c open
    paren age", a minus sign read inside a word) is then fixed in the equation itself, and the PDF
    exported again.
    '''
    import pikepdf
    from pdf_audit import inventory
    pdf = pikepdf.open(pdf_path)
    _, _, items, _ = inventory(pdf)
    by_page = {}
    for pg, s, node in items:
        if s == '/Formula':
            alt = node.get('/Alt')
            by_page.setdefault(pg, []).append(str(alt) if alt is not None else '(no reading)')
    print(f'===== {path}  against  {pdf_path}')
    off = 0
    for n, page, raw in slides(path):
        if page is None or b'oMath' not in raw and page not in by_page: continue
        eqs = [om for kind, om in slide_equations(raw) if kind != 'decorative'] if b'oMath' in raw else []
        got = by_page.get(page, [])
        if not eqs and not got: continue
        mark = '' if len(eqs) == len(got) else f'   COUNT DIFFERS: {len(eqs)} in the deck, {len(got)} in the PDF'
        if mark: off += 1
        print(f'  slide {n} (page {page}){mark}')
        for k in range(max(len(eqs), len(got))):
            om = eqs[k] if k < len(eqs) else None
            print(f'    {k + 1}. {text_of(om)[:60] if om is not None else "(none in the deck)"}' +
                  ('   [check]' if om is not None and doubtful(om) else ''))
            print(f'       PDF:   {got[k] if k < len(got) else "(none in the PDF)"}')
            if om is not None: print(f'       draft: {draft(om)}')
    print(f'  slides whose counts differ: {off}')


def main():
    ap = argparse.ArgumentParser(description="Count a deck's equations and the Formula tags its PDF should have; "
                                             "list them with drafted readings; or compare with the PDF's readings.")
    ap.add_argument('decks', nargs='+', metavar='deck.pptx')
    ap.add_argument('--list', action='store_true', help='each equation with its slide, kind and a drafted reading')
    ap.add_argument('--pdf', metavar='lecture.pdf', help="the deck's exported PDF: its readings beside the drafts (one deck)")
    args = ap.parse_args()
    if args.pdf:
        if len(args.decks) != 1: sys.exit('--pdf takes one deck')
        compare(args.decks[0], args.pdf)
        return
    for d in args.decks:
        count(d, args.list)


if __name__ == '__main__':
    main()
