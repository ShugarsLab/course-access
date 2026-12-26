#!/usr/bin/env python3
'''
make_title.py -- turn a heading typed in a text box into the slide's title, keeping its look.

Marking a text box as a title (adding <p:ph type="title"/>) is not enough. Everything the text box
doesn't set itself then comes from the title styles of the layout and master (size, font, line
spacing, line breaking, autofit, the placeholder's fill) instead of the presentation's default text
style, so the heading changes size and font. For each property the slide doesn't set, the script
works out the value the text box had and the value the title would inherit, and writes the old
value onto the shape wherever they differ.

Usage:
    python3 make_title.py deck.pptx --dry-run           # the shape it would use, on each slide
    python3 make_title.py deck.pptx [-o out.pptx]
    python3 make_title.py deck.pptx --slide 43 [--ids 5] [-o out.pptx]

Without --slide, every slide with no title placeholder is a candidate; hidden slides too, since a
posted PowerPoint carries them, and they are marked. On each, the heading is a guess: the top-level
text shape with the largest font, the topmost on a tie, which can be a caption or a slide's first
sentence. So list the guesses first (--dry-run) and check each; --ids picks the shape instead, by
the shape id `alt_audit.py` and the other tools print. A slide whose likeliest heading is marked
decorative is skipped and listed, since a decorative title is no heading. It writes a new file
(-o, or <deck>_titled.pptx), never over an existing one, and nothing when it makes no title. Then
run `title_first.py`: the new title keeps its place in the reading order.

Inheritance as used here (see chains() below): a text box takes paragraph and run defaults from the
presentation's defaultTextStyle; a title placeholder from its layout's title placeholder, the
master's title placeholder, and the master's titleStyle. A shape's own lstStyle applies in both
cases. Not checked: a fill from the theme's style (fillRef) is listed for a check, not written.
'''
import argparse, copy, os, sys
from lxml import etree
from pptx import Presentation
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml
from ooxml import A, P, local

# Paragraph and run properties compared, each with the value assumed when no style sets it.
PPR_ATTRS = {'algn': 'l', 'marL': '0', 'indent': '0', 'rtl': '0', 'eaLnBrk': '1',
             'latinLnBrk': '0', 'hangingPunct': '1', 'fontAlgn': 'auto'}
PPR_KIDS = ['lnSpc', 'spcBef', 'spcAft']               # when absent: single, no space
RPR_ATTRS = {'sz': '1800', 'b': '0', 'i': '0', 'u': 'none', 'kern': '0', 'cap': 'none',
             'spc': '0', 'baseline': '0'}
FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']
BULLETS = ['buNone', 'buAutoNum', 'buChar', 'buBlip']
FONTS = ['latin', 'ea', 'cs']
# Each element's children in schema order, so insert() puts a new one in the right place.
PPR_ORDER = ['lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts',
             'buFontTx', 'buFont'] + BULLETS + ['tabLst', 'defRPr', 'extLst']
RPR_ORDER = ['ln'] + FILLS + ['effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx',
             'uFill'] + FONTS + ['sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']
SPPR_ORDER = ['xfrm', 'custGeom', 'prstGeom'] + FILLS + ['ln', 'effectLst', 'effectDag',
             'scene3d', 'sp3d', 'extLst']
BODY_ORDER = ['prstTxWarp', 'noAutofit', 'normAutofit', 'spAutoFit', 'scene3d', 'sp3d', 'flatTx',
              'extLst']
BODY_ATTRS = {'wrap': 'square', 'lIns': '91440', 'tIns': '45720', 'rIns': '91440',
              'bIns': '45720', 'anchor': 't', 'anchorCtr': '0', 'vert': 'horz', 'rtlCol': '0'}
AUTOFITS = ['noAutofit', 'normAutofit', 'spAutoFit']


def insert(parent, child, order):
    '''Put child into parent before the first existing child that comes after it in order.'''
    name = local(child)
    later = order[order.index(name) + 1:] if name in order else []
    for i, c in enumerate(parent):
        if local(c) in later:
            parent.insert(i, child); return child
    parent.append(child); return child


def lvl_el(style, lvl):
    '''A list style's entry for a level (lvl1pPr ...), or None.'''
    return None if style is None else style.find(A + f'lvl{lvl + 1}pPr')


# ---------------------------------------------------------------- the two inheritance chains
def title_sources(slide):
    '''The layout's and master's title placeholders (sp elements) a new title inherits from.'''
    out = []
    for part in (slide.slide_layout, slide.slide_layout.slide_master):
        for sp in part.shapes._spTree.iter(P + 'sp'):
            ph = sp.find('.//' + P + 'ph')
            if ph is not None and ph.get('type') in ('title', 'ctrTitle'):
                out.append(sp); break
    return out


def chains(slide, lvl):
    '''(text box chain, title chain): the lvlNpPr elements each takes defaults from, nearest
    first.'''
    prs_el = slide.part.package.presentation_part.presentation._element
    old = [lvl_el(prs_el.find(P + 'defaultTextStyle'), lvl)]
    new = [lvl_el(sp.find(P + 'txBody/' + A + 'lstStyle'), lvl) for sp in title_sources(slide)]
    master = slide.slide_layout.slide_master._element
    new.append(lvl_el(master.find(P + 'txStyles/' + P + 'titleStyle'), lvl))
    return [e for e in old if e is not None], [e for e in new if e is not None]


def first(chain, find):
    '''The first value find() returns along a chain, or None.'''
    for e in chain:
        v = find(e)
        if v is not None: return v
    return None


def para_attr(chain, name):
    '''A paragraph attribute's first value along a chain, or None.'''
    return first(chain, lambda e: e.get(name))


def para_kid(chain, name):
    '''A paragraph-properties child (lnSpc, spcBef ...) first found along a chain, or None.'''
    return first(chain, lambda e: e.find(A + name))


def run_attr(chain, name):
    '''A run attribute's first value along a chain (in each entry's defRPr), or None.'''
    return first(chain, lambda e: e.find(A + 'defRPr').get(name)
                 if e.find(A + 'defRPr') is not None else None)


def run_kid(chain, names):
    '''The first of names (the fills, or one font) found in a defRPr along a chain, or None.'''
    def f(e):
        d = e.find(A + 'defRPr')
        if d is None: return None
        for n in names:
            k = d.find(A + n)
            if k is not None: return k
        return None
    return first(chain, f)


def bullet(e):
    '''The bullet element (buNone, buChar, ...) a paragraph-properties element sets, or None.'''
    return next((e.find(A + b) for b in BULLETS if e.find(A + b) is not None), None)


def same(a, b):
    '''Whether two elements are the same XML; two Nones count as the same.'''
    if a is None or b is None: return a is None and b is None
    return etree.tostring(a, method='c14n') == etree.tostring(b, method='c14n')


# ---------------------------------------------------------------- pinning
def pin_paragraph(p, own_lst, old, new, notes):
    '''Write onto paragraph p (and its runs) each value the text box had and the title wouldn't.'''
    ppr = p.find(A + 'pPr')
    if ppr is None:
        ppr = etree.Element(A + 'pPr'); p.insert(0, ppr)
    lvl = int(ppr.get('lvl', '0'))
    # the text box's own settings: the paragraph's (its defRPr for the runs), then its list style
    own = [ppr] + [e for e in [lvl_el(own_lst, lvl)] if e is not None]
    for name, dflt in PPR_ATTRS.items():
        if ppr.get(name) is not None or para_attr(own, name) is not None: continue
        o, n = para_attr(old, name) or dflt, para_attr(new, name) or dflt
        if o != n:
            ppr.set(name, o); notes.add(f'{name}={o}')
    for name in PPR_KIDS:
        if ppr.find(A + name) is not None or para_kid(own, name) is not None: continue
        o, n = para_kid(old, name), para_kid(new, name)
        if same(o, n): continue
        if o is None:                         # single spacing, or none before and after
            o = etree.Element(A + name)
            if name == 'lnSpc': etree.SubElement(o, A + 'spcPct', val='100000')
            else: etree.SubElement(o, A + 'spcPts', val='0')
        insert(ppr, copy.deepcopy(o), PPR_ORDER); notes.add(name)
    if bullet(ppr) is None and first(own, bullet) is None:
        o, n = first(old, bullet), first(new, bullet)
        if not same(o, n):
            o = copy.deepcopy(o) if o is not None else etree.Element(A + 'buNone')
            insert(ppr, o, PPR_ORDER)
            notes.add('bullet')
    for rpr in list(runs(p)):
        pin_run(rpr, own, old, new, notes)


def runs(p):
    '''Every run-property element of a paragraph: runs, breaks, fields and the end-of-paragraph
    properties, creating rPr where a run has none.'''
    for el in p:
        if local(el) in ('r', 'br', 'fld'):
            rpr = el.find(A + 'rPr')
            if rpr is None:
                rpr = etree.Element(A + 'rPr'); el.insert(0, rpr)
            yield rpr
        elif local(el) == 'endParaRPr':
            yield el


def pin_run(rpr, own, old, new, notes):
    '''Write onto a run's properties each value the text box had and the title wouldn't: size,
    bold and the other attributes, the color, and each font.'''
    for name, dflt in RPR_ATTRS.items():
        if rpr.get(name) is not None or run_attr(own, name) is not None: continue
        o, n = run_attr(old, name) or dflt, run_attr(new, name) or dflt
        if o != n:
            rpr.set(name, o); notes.add(f'{name}={o}')
    for group in (FILLS, *[[f] for f in FONTS]):
        if any(rpr.find(A + g) is not None for g in group) or run_kid(own, group) is not None:
            continue
        o, n = run_kid(old, group), run_kid(new, group)
        if same(o, n): continue
        if o is None:
            if group == FILLS:                 # the theme's text color
                o = etree.Element(A + 'solidFill'); etree.SubElement(o, A + 'schemeClr', val='tx1')
            else:                              # the theme's body font
                o = etree.Element(A + group[0],
                                  typeface='+mn-' + ('lt' if group[0] == 'latin' else group[0]))
        insert(rpr, copy.deepcopy(o), RPR_ORDER); notes.add('color' if group == FILLS else group[0])


def pin_shape(sp, slide, notes, warnings):
    '''Write onto the shape the fill, outline and text-body settings it had, where the title
    placeholders set their own. A fill from the theme's style is left, with a warning.'''
    src = title_sources(slide)
    sppr = sp.find(P + 'spPr')
    style_fill = sp.find(P + 'style/' + A + 'fillRef')
    if not any(sppr.find(A + f) is not None for f in FILLS):
        if any(s.find(P + 'spPr/' + A + f) is not None and f != 'noFill'
               for s in src for f in FILLS):
            if style_fill is not None and style_fill.get('idx') not in (None, '0'):
                warnings.append('its fill comes from the theme style; check it after the change')
            else:
                insert(sppr, etree.Element(A + 'noFill'), SPPR_ORDER); notes.add('no fill')
    if sppr.find(A + 'ln') is None and any(s.find(P + 'spPr/' + A + 'ln') is not None for s in src):
        ln = etree.SubElement(etree.Element('x'), A + 'ln'); etree.SubElement(ln, A + 'noFill')
        if sp.find(P + 'style/' + A + 'lnRef') is None:
            insert(sppr, ln, SPPR_ORDER); notes.add('no outline')
    body = sp.find(P + 'txBody/' + A + 'bodyPr')
    for name, dflt in BODY_ATTRS.items():
        if body.get(name) is not None: continue
        bodies = [s.find(P + 'txBody/' + A + 'bodyPr') for s in src]
        n = first([b for b in bodies if b is not None], lambda e: e.get(name))
        if n is not None and n != dflt:
            body.set(name, dflt); notes.add(f'{name}={dflt}')
    if not any(body.find(A + a) is not None for a in AUTOFITS):
        insert(body, etree.Element(A + 'noAutofit'), BODY_ORDER); notes.add('noAutofit')


# ---------------------------------------------------------------- choosing and converting
def has_title(slide):
    '''Whether a slide has a title placeholder (title or ctrTitle).'''
    phs = [sp.find('.//' + P + 'ph') for sp in slide.shapes._spTree.iter(P + 'sp')]
    return any(p is not None and p.get('type') in ('title', 'ctrTitle') for p in phs)


def eligible(sp):
    '''Whether a shape can become the title: a top-level text shape, not already a placeholder, with
    some text.'''
    return (local(sp) == 'sp' and sp.getparent().tag == P + 'spTree'
            and sp.find('.//' + P + 'ph') is None
            and bool(''.join(t.text or '' for t in sp.iter(A + 't')).strip()))


def heading(slide):
    '''The slide's likely heading: the top-level text shape (not a placeholder) with the largest
    font, a run's own size or else its paragraph's, the topmost on a tie. None if none.'''
    prs_el = slide.part.package.presentation_part.presentation._element
    dflt = run_attr([lvl_el(prs_el.find(P + 'defaultTextStyle'), 0)], 'sz') or '1800'
    best = None
    for sp in slide.shapes._spTree.findall(P + 'sp'):
        if not eligible(sp): continue
        text = ''.join(t.text or '' for t in sp.iter(A + 't')).strip()
        sizes = []
        for p in sp.iter(A + 'p'):
            d = p.find(A + 'pPr/' + A + 'defRPr')
            para = d.get('sz') if d is not None and d.get('sz') else dflt
            sizes += [int(r.find(A + 'rPr').get('sz', para)) if r.find(A + 'rPr') is not None
                      else int(para) for r in p.iter(A + 'r')]
        sz = max(sizes or [int(dflt)])
        off = sp.find(P + 'spPr/' + A + 'xfrm/' + A + 'off')
        key = (sz, -int(off.get('y')) if off is not None else 0)
        if best is None or key > best[0]: best = (key, sp, text)
    return (best[1], best[2]) if best else (None, None)


def convert(slide, sp):
    '''Make sp the slide's title placeholder, keeping its look. Returns (notes, warnings).'''
    notes, warnings = set(), []
    # Work out the old values before the shape becomes a placeholder
    pin_shape(sp, slide, notes, warnings)
    own_lst = sp.find(P + 'txBody/' + A + 'lstStyle')
    for p in sp.iter(A + 'p'):
        lvl = int(p.find(A + 'pPr').get('lvl', '0')) if p.find(A + 'pPr') is not None else 0
        old, new = chains(slide, lvl)
        pin_paragraph(p, own_lst, old, new, notes)
    cnv = sp.find(P + 'nvSpPr/' + P + 'cNvSpPr')
    if cnv.get('txBox') is not None: del cnv.attrib['txBox']
    nvpr = sp.find(P + 'nvSpPr/' + P + 'nvPr')
    nvpr.insert(0, etree.Element(P + 'ph', type='title'))
    layout = slide.slide_layout._element
    if not any(s.getroottree().getroot() is layout for s in title_sources(slide)):
        warnings.append('its layout has no title placeholder, so the master\'s title styles apply '
                        '(pinned here)')
    return sorted(notes), warnings


def main():
    ap = argparse.ArgumentParser(description='Turn a heading typed in a text box into the slide\'s '
                                             'title, keeping its look.')
    ap.add_argument('deck')
    ap.add_argument('-o', '--out', help='the file to write (default <deck>_titled.pptx)')
    ap.add_argument('--slide', type=int, help='only this slide (counted from 1)')
    ap.add_argument('--ids', help='with --slide: the id of the shape to use')
    ap.add_argument('--dry-run', action='store_true',
                    help='list the shape each slide would use; write nothing')
    a = ap.parse_args()
    if a.ids and a.slide is None: sys.exit('--ids needs --slide')
    out = a.out or os.path.splitext(a.deck)[0] + '_titled.pptx'
    if not a.dry_run and os.path.exists(out): sys.exit(f'{out} exists; refusing to overwrite')
    prs = Presentation(a.deck)
    if a.slide is not None: ooxml.get_slide(prs, a.slide)     # stops if there is no such slide
    done = 0
    for n, slide in enumerate(prs.slides, 1):
        if a.slide is not None and n != a.slide: continue
        label = f'slide {n}' + (' (hidden)' if ooxml.is_hidden(slide) else '')
        if has_title(slide):
            if a.slide is not None: print(f'{label}: already has a title; nothing to do')
            continue
        if a.ids:
            sp = next((s for s in slide._element.iter(P + 'sp')
                       if s.find(P + 'nvSpPr/' + P + 'cNvPr').get('id') == a.ids.strip()), None)
            if sp is None or not eligible(sp) or ooxml.is_decorative(sp):
                why = ('no shape with that id' if sp is None else
                       'it is a placeholder already' if sp.find('.//' + P + 'ph') is not None else
                       'it is inside a group' if sp.getparent().tag != P + 'spTree' else
                       'it has no text' if not eligible(sp) else
                       'it is marked decorative; make it readable first (decorate.py unmark)')
                sys.exit(f'{label}: shape {a.ids} can\'t become the title: {why}; nothing written')
            text = ''.join(t.text or '' for t in sp.iter(A + 't'))
        else:
            sp, text = heading(slide)
        if sp is None:
            print(f'{label}: no text shape to use; skipped'); continue
        if ooxml.is_decorative(sp):
            cnv = sp.find(P + 'nvSpPr/' + P + 'cNvPr')
            print(f'{label}: its likeliest heading (id {cnv.get("id")}) is marked decorative; '
                  'skipped. If it is the title, make it readable first (decorate.py unmark); if '
                  'not, name the heading with --ids')
            continue
        if a.dry_run:
            cnv = sp.find(P + 'nvSpPr/' + P + 'cNvPr')
            print(f'{label}: would use {cnv.get("name")!r} (id {cnv.get("id")}): '
                  f'{" ".join(text.split())[:60]!r}')
            done += 1; continue
        notes, warnings = convert(slide, sp)
        cnv = sp.find(P + 'nvSpPr/' + P + 'cNvPr')
        short = ' '.join(text.split())[:60]
        print(f'{label}: title from {cnv.get("name")!r} (id {cnv.get("id")}): {short!r}')
        print(f'  kept by writing: {", ".join(notes) or "nothing needed"}')
        for w in warnings: print(f'  check: {w}')
        done += 1
    if a.dry_run or not done:
        print(f'{"dry run: " if a.dry_run else ""}{done} title(s) to make; nothing written'); return
    prs.save(out)
    print(f'wrote {out}: {done} title(s) made. Next: title_first.py, to put them first in '
          'the reading order.')


if __name__ == '__main__':
    main()
