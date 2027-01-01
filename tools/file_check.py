#!/usr/bin/env python3
'''
file_check.py -- look for what makes PowerPoint repair a deck, or stops it from saving one.

A script that edits a deck's XML can leave something PowerPoint can't use. Other programs draw the
slide all the same, so a render looks right and the other checks pass. PowerPoint then offers to
repair the file, and takes content out, or it opens the file and fails to save it. This looks for
the mistakes we have met or expect:

    two fills          an object, table cell or piece of text with two fills; it can have one
    order              an element's parts out of order or doubled; PowerPoint reads one order
    equation           a letter and a sign in one piece of an equation, such as "−(𝑎+𝑏". PowerPoint
                       opened a deck with one and then couldn't save it, until they were apart.
                       live_equation.py keeps them apart
    ids                two objects on a slide with one id
    animation          a build that points to an object that isn't on the slide
    missing part       a picture, layout or notes page the deck names and doesn't hold, or a part
                       with no content type

It reports; it changes nothing. A clean result isn't proof: before a deck is handed back, someone
has to open it in PowerPoint and save it.

Usage:
    python3 file_check.py lecture.pptx
    python3 file_check.py lecture.pptx --original untouched.pptx     # only what is new since it
'''
import argparse, collections, os, posixpath, re, sys, zipfile
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml
from make_title import BODY_ORDER, PPR_ORDER, RPR_ORDER, SPPR_ORDER
from ooxml import A, MC, P, local

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
FILLS = ('noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill')

# The parts of an element, in the order the file format sets.
ORDER = {A + 'rPr': RPR_ORDER, A + 'defRPr': RPR_ORDER, A + 'endParaRPr': RPR_ORDER,
         A + 'pPr': PPR_ORDER, A + 'bodyPr': BODY_ORDER, P + 'spPr': SPPR_ORDER,
         A + 'tcPr': ['lnL', 'lnR', 'lnT', 'lnB', 'lnTlToBr', 'lnBlToTr', 'cell3D', *FILLS,
                      'headers', 'extLst'],
         A + 'ln': [*FILLS, 'prstDash', 'custDash', 'round', 'bevel', 'miter', 'headEnd', 'tailEnd',
                    'extLst'],
         A + 'tc': ['txBody', 'tcPr', 'extLst'],
         P + 'sp': ['nvSpPr', 'spPr', 'style', 'txBody', 'extLst'],
         P + 'pic': ['nvPicPr', 'blipFill', 'spPr', 'style', 'extLst'],
         P + 'cNvPr': ['hlinkClick', 'hlinkHover', 'extLst']}


def slanted(c):
    '''Whether a character is a letter in the mathematical alphabets PowerPoint uses.'''
    return '\U0001D400' <= c <= '\U0001D7FF' or c == 'ℎ'


def named(el):
    '''The object an element belongs to, for the report: its id and name.'''
    while el is not None and local(el) not in ('sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp'):
        el = el.getparent()
    c = ooxml.cnvpr(el) if el is not None else None
    return f'id {c.get("id")} {(c.get("name") or "")[:30]!r}' if c is not None else 'the slide'


def slide_problems(root):
    '''What is wrong in one slide's XML: [(kind, what)].'''
    found = []
    for el in root.iter():
        parts = [local(c) for c in el if isinstance(c.tag, str)]
        fills = [t for t in parts if t in FILLS]
        if len(fills) > 1 and local(el) != 'fillStyleLst':
            cell = next((a for a in el.iterancestors(A + 'tc')), None)
            where = ''
            if cell is not None:
                row = cell.getparent()
                where = (f', table row {row.getparent().findall(A + "tr").index(row) + 1}, '
                         f'column {row.findall(A + "tc").index(cell) + 1}')
            found.append(('two fills', f'{named(el)}{where}: {" and ".join(fills)}'))
        elif el.tag in ORDER:
            known = [ORDER[el.tag].index(t) for t in parts if t in ORDER[el.tag]]
            if known != sorted(known) or len(set(known)) != len(known):
                found.append(('order', f'{named(el)}: {local(el)} holds {", ".join(parts)}'))
    for piece in root.iter(M + 't'):
        text = piece.text or ''
        if any(map(slanted, text)) and not all(map(slanted, text)):
            found.append(('equation', f'{named(piece)}: {text[:40]!r} has a letter and a sign in '
                                      'one piece'))
    ids = collections.Counter()
    for c in root.iter():                       # a pen drawing's is of its own kind
        if local(c) != 'cNvPr': continue        # an equation's fallback repeats its id
        if not any(a.tag == MC + 'Fallback' for a in c.iterancestors()): ids[c.get('id')] += 1
    found += [('ids', f'id {i} is on {n} objects') for i, n in ids.items() if n > 1]
    gone = {t.get('spid') for t in root.iter(P + 'spTgt')} - set(ids)
    found += [('animation', f'a build points to id {i}, which isn\'t on the slide')
              for i in sorted(gone)]
    return found


def package_problems(z):
    '''Parts the deck names and doesn't hold, ids that lead nowhere, parts with no content type.'''
    found, names = [], set(z.namelist())
    twice = [n for n, k in collections.Counter(z.namelist()).items() if k > 1]
    found += [('missing part', f'{n} is in the file twice') for n in twice]
    types = etree.fromstring(z.read('[Content_Types].xml'))
    known = {e.get('Extension', '').lower() for e in types} | {e.get('PartName') for e in types}
    for n in sorted(names):
        if n.endswith('/') or n == '[Content_Types].xml': continue
        if '/' + n not in known and n.rsplit('.', 1)[-1].lower() not in known:
            found.append(('missing part', f'{n} has no content type'))
        if not n.endswith('.rels'): continue
        folder, _, rest = n.rpartition('_rels/')
        source, ids = folder + rest[:-5], set()
        for rel in etree.fromstring(z.read(n)):
            ids.add(rel.get('Id'))
            target = rel.get('Target') or ''
            if rel.get('TargetMode') == 'External' or target.startswith('#'): continue
            path = target.lstrip('/') if target.startswith('/') else \
                posixpath.normpath(posixpath.join(folder, target))
            if path not in names and target != 'NULL':
                found.append(('missing part', f'{source or "the deck"} names {path}, '
                                              'which isn\'t in the file'))
        if source.endswith('.xml') and source in names:
            for el in etree.fromstring(z.read(source)).iter():
                for key, value in el.attrib.items():
                    if key.startswith(R) and value and value not in ids:
                        found.append(('missing part', f'{source}: {local(el)} uses {value}, '
                                                      'which leads nowhere'))
    return found


def by_slide(path):
    '''problems(), each with PowerPoint's own id for its slide, which stays when a slide moves.'''
    with zipfile.ZipFile(path) as z:
        found = [(0, kind, what, None) for kind, what in package_problems(z)]
        pres = etree.fromstring(z.read('ppt/presentation.xml'))
        rels = {r.get('Id'): r.get('Target')
                for r in etree.fromstring(z.read('ppt/_rels/presentation.xml.rels'))}
        for n, s in enumerate(pres.iter(P + 'sldId'), 1):
            target = rels.get(s.get(R + 'id'), '')
            part = target.lstrip('/') if target.startswith('/') else 'ppt/' + target
            if part not in z.namelist(): continue               # listed above
            found += [(n, *x, s.get('id')) for x in slide_problems(etree.fromstring(z.read(part)))]
    return found


def problems(path):
    '''Primary function: [(slide counted from 1, or 0 for the whole deck, kind, what)].'''
    return [x[:3] for x in by_slide(path)]


def main():
    ap = argparse.ArgumentParser(description='Look for what makes PowerPoint repair a deck, or '
                                             'stops it from saving one.')
    ap.add_argument('deck')
    ap.add_argument('--original', help='the untouched deck: leave out what that slide has there')
    a = ap.parse_args()
    for path in (a.deck, a.original):
        if path and not os.path.isfile(path): sys.exit(f'file_check.py: not found: {path}')
    try:
        found = by_slide(a.deck)
        before = collections.Counter(x[1:] for x in by_slide(a.original)) if a.original else {}
    except OSError as err:
        sys.exit(f'file_check.py: the file can\'t be read now: {err}')
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError) as err:
        sys.exit(f'file_check.py: not a deck PowerPoint can open: {err}')
    print(f'===== {os.path.basename(a.deck)}')
    new = []
    for x in found:                 # on the same slide, and no more often than before
        if before.get(x[1:]): before[x[1:]] -= 1
        else: new.append(x)
    found = new
    for n, kind, what, _ in found:
        print(f'  slide {n:>3}  {kind}: {what}' if n else f'  the file  {kind}: {what}')
    print(f'  {len(found)} thing(s) PowerPoint may repair, or that may stop it from saving'
          if found else '  nothing found that PowerPoint should have to repair')
    print('  Not proof: open the deck in PowerPoint and save it before relying on it')


if __name__ == '__main__':
    main()
