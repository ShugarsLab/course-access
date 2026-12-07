#!/usr/bin/env python3
'''
contrast.py -- check the contrast between a deck's text and its background (WCAG 1.4.3).

Text is checked against 4.5:1, at every size. WCAG asks for 4.5:1, or 3:1 for large text (18 point,
or 14 point bold), but PowerPoint's Check Accessibility and learning-management checkers such as
Ally flag some large text between the two, so the repository's default is 4.5:1 for all text;
--wcag-large applies WCAG's 3:1 to large text instead, and a failure that passes it is marked.
Checking by eye means finding every colored box first; this reads the deck instead, and works out
each run of text's color and what is drawn behind it, as PowerPoint layers them (see check()
below). Each failing pair of colors is listed once, with the slides it is on. Text over a picture,
a photo fill or a gradient is listed as "not checked", for checking by eye, and so is text whose
color can't be worked out, counted by slide. It reports; it changes nothing.

Usage:
    python3 contrast.py deck.pptx [other.pptx ...]     # each failure: slides, ratio, colors, size, text
    python3 contrast.py --all deck.pptx                # every pair of colors, passing ones too
    python3 contrast.py --wcag-large deck.pptx         # 3:1 for large text, as WCAG allows

Font sizes are scaled to a standard 13.33-inch-wide slide for the large-text test (a deck made at
Keynote's size draws 36-point text at the size a standard slide draws 18-point). Not checked:
graphics (WCAG 1.4.11's 3:1 for lines and markers).
'''
import argparse, colorsys, io, sys
from lxml import etree
from pptx import Presentation

# XML namespace for DrawingML: colors, fills, text runs and their properties, positions and sizes,
# tables, and the theme.
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
# XML namespace for PresentationML: the slide's shape tree, placeholders, backgrounds, and the
# master's text styles and color map.
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
# XML namespace for relationships: how a picture fill points at its image file.
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
# Note: tags are written as A + 'solidFill', which lxml reads as {namespace}solidFill.

# The ways a shape can be filled, as PowerPoint writes them.
FILLS = ('solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'noFill')
STANDARD_WIDTH_PT = 960          # a 13.33-inch slide, in points
MAP = {'tx1': 'dk1', 'bg1': 'lt1', 'tx2': 'dk2', 'bg2': 'lt2'}


_themes = {}


def theme_colors(slide):
    '''The slide's color scheme: its master's theme colors, with bg1/tx1/bg2/tx2 (and any other names) mapped
    by the master's clrMap, as the layout or slide overrides it.'''
    layout = slide.slide_layout
    master = layout.slide_master
    if id(master.part) not in _themes:
        out = {}
        for rel in master.part.rels.values():
            if rel.reltype.endswith('/theme'):
                th = etree.fromstring(rel.target_part.blob)
                for c in th.find('.//' + A + 'clrScheme'):
                    v = c[0]
                    out[c.tag.split('}')[1]] = v.get('val') if v.tag == A + 'srgbClr' else v.get('lastClr', '000000')
                break
        _themes[id(master.part)] = out
    base = _themes[id(master.part)]
    cmap = dict(MAP)
    m = master._element.find(P + 'clrMap')
    if m is not None: cmap.update(m.attrib)
    for part in (layout, slide):
        o = part._element.find(P + 'clrMapOvr/' + A + 'overrideClrMapping')
        if o is not None: cmap.update(o.attrib)
    out = dict(base)
    for alias, name in cmap.items():
        if name in base: out[alias] = base[name]
    return out


def rgb(h): return [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
def hexc(c): return '%02X%02X%02X' % tuple(round(min(max(v, 0), 1) * 255) for v in c)


def apply_mods(c, el):
    '''lumMod, lumOff (in HSL lightness), tint (toward white), shade (toward black).'''
    h, l, s = colorsys.rgb_to_hls(*c)
    for m in el:
        t = m.tag.split('}')[1]; v = int(m.get('val', '100000')) / 100000
        if t == 'lumMod': l *= v
        elif t == 'lumOff': l += v
        elif t in ('tint', 'shade'):
            c = list(colorsys.hls_to_rgb(h, min(max(l, 0), 1), s))
            c = [x + (1 - x) * (1 - v) for x in c] if t == 'tint' else [x * v for x in c]
            h, l, s = colorsys.rgb_to_hls(*c)
    return list(colorsys.hls_to_rgb(h, min(max(l, 0), 1), s))


def color_of(el, scheme, placeholder_color=None):
    '''A color element's RGB (srgbClr, schemeClr, sysClr, prstClr white or black), or None.'''
    if el is None: return None
    t = el.tag.split('}')[1]
    if t == 'srgbClr': return apply_mods(rgb(el.get('val')), el)
    if t == 'schemeClr':
        name = el.get('val')
        if name == 'phClr': return placeholder_color
        return apply_mods(rgb(scheme[name]), el) if name in scheme else None
    if t == 'sysClr': return apply_mods(rgb(el.get('lastClr', '000000')), el)
    if t == 'prstClr': return {'white': [1, 1, 1], 'black': [0, 0, 0]}.get(el.get('val'))
    return None


def lum(c):
    '''WCAG's relative luminance of an RGB color (each channel 0 to 1).'''
    f = lambda x: x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4
    r, g, b = map(f, c)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def ratio(a, b):
    '''WCAG's contrast ratio of two colors, from 1:1 to 21:1.'''
    la, lb = sorted([lum(a), lum(b)], reverse=True)
    return (la + 0.05) / (lb + 0.05)


_picture_fills = {}


def picture_fill(blip_fill, part):
    '''A picture (texture) fill's average color, if the picture is close to one color; else None.'''
    blip = blip_fill.find(A + 'blip') if blip_fill is not None else None
    rid = blip.get(R + 'embed') if blip is not None else None
    if part is None or not rid: return None
    key = (id(part), rid)
    if key not in _picture_fills:
        _picture_fills[key] = None
        try:
            from PIL import Image, ImageStat
            im = Image.open(io.BytesIO(part.related_part(rid).blob)).convert('RGB')
            im.thumbnail((64, 64))
            st = ImageStat.Stat(im)
            gray = ImageStat.Stat(im.convert('L'))
            if gray.stddev[0] <= 20:          # a texture, not a photo
                _picture_fills[key] = [v / 255 for v in st.mean]
        except Exception:
            pass
    return _picture_fills[key]


def fill_of(sppr, scheme, group_fill=None, part=None):
    '''('solid', rgb) | ('alpha', (rgb, a)) | ('texture', rgb) | ('none', None) | ('other', kind) | (None, None) if unsaid.'''
    if sppr is None: return None, None
    for k in FILLS:
        f = sppr.find(A + k)
        if f is None: continue
        if k == 'solidFill':
            c = color_of(f[0] if len(f) else None, scheme)
            al = f[0].find(A + 'alpha') if len(f) else None
            if c is not None and al is not None and int(al.get('val', '100000')) < 100000:
                return 'alpha', (c, int(al.get('val')) / 100000)      # see-through: blended with what's under
            return 'solid', c
        if k == 'noFill': return 'none', None
        if k == 'grpFill': return group_fill if group_fill else ('none', None)
        if k == 'blipFill':
            c = picture_fill(f, part)
            m = f.find('.//' + A + 'alphaModFix')
            if c is not None and m is not None and int(m.get('amt', '100000')) < 100000:
                return 'alpha', (c, int(m.get('amt')) / 100000)      # a see-through texture
            if c is not None: return 'texture', c
            return 'other', 'picture'
        return 'other', k
    return None, None


def style_fill(sp, scheme):
    '''A fill from the theme, for a shape with none of its own (p:style's fillRef), as ('solid', rgb).'''
    ref = sp.find(P + 'style/' + A + 'fillRef')
    if ref is not None and ref.get('idx') not in (None, '0') and len(ref):
        return 'solid', color_of(ref[0], scheme)
    return None, None


def blend(top, under):
    '''A see-through color (rgb, opacity) laid over another color.'''
    c, a = top
    return [a * x + (1 - a) * y for x, y in zip(c, under)]


def slide_background(slide, scheme):
    '''The slide's background: its own, its layout's or its master's (bgPr fill, or bgRef).'''
    for part in (slide, slide.slide_layout, slide.slide_layout.slide_master):
        bg = part._element.find('.//' + P + 'bg')
        if bg is None: continue
        pr = bg.find(P + 'bgPr')
        if pr is not None:
            kind, c = fill_of(pr, scheme, part=part.part)
            if kind in ('solid', 'texture') and c: return c, None
            if kind == 'other': return None, f'a {c} background'
        ref = bg.find(P + 'bgRef')
        if ref is not None and len(ref):
            c = color_of(ref[0], scheme)
            if c: return c, None
    return [1, 1, 1], None


def placeholder_sources(sp, slide):
    '''The layout's and master's placeholders that a slide placeholder takes its position and styles from.'''
    ph = sp.find('.//' + P + 'ph')
    if ph is None or slide is None: return []
    typ, idx, out = ph.get('type', 'body'), ph.get('idx'), []
    cands = lambda tree: [(c, c.find('.//' + P + 'ph')) for c in tree.iter(P + 'sp') if c.find('.//' + P + 'ph') is not None]
    lay = cands(slide.slide_layout._element)
    hit = [c for c, cph in lay if idx and cph.get('idx') == idx] or [c for c, cph in lay if cph.get('type', 'body') == typ]
    out += hit[:1]
    # the master has only title, body, date, footer and slide-number placeholders: a subtitle or content
    # placeholder takes the body's
    kind = lambda t: {'ctrTitle': 'title', 'subTitle': 'body', 'obj': 'body'}.get(t, t)
    out += [c for c, cph in cands(slide.slide_layout.slide_master._element)
            if kind(cph.get('type', 'body')) == kind(typ)][:1]
    return out


def box(el, slide=None):
    '''The element's box on the slide (EMU), through any groups' child coordinates; a placeholder with no
    position of its own takes its layout's or master's. None if none.'''
    xf = None
    for path in (P + 'spPr/' + A + 'xfrm', P + 'xfrm', P + 'grpSpPr/' + A + 'xfrm'):
        xf = el.find(path)
        if xf is not None: break
    off = xf.find(A + 'off') if xf is not None else None
    ext = xf.find(A + 'ext') if xf is not None else None
    if off is None or ext is None or off.get('x') is None or ext.get('cx') is None:
        for src in placeholder_sources(el, slide):
            b = box(src)
            if b is not None: return b
        return None
    x, y, w, h = int(off.get('x')), int(off.get('y')), int(ext.get('cx')), int(ext.get('cy'))
    anc = el.getparent()
    while anc is not None:
        if anc.tag == P + 'grpSp':
            g = anc.find(P + 'grpSpPr/' + A + 'xfrm')
            if g is not None and None not in (g.find(A + 'off'), g.find(A + 'ext'), g.find(A + 'chOff'), g.find(A + 'chExt')):
                go, ge, co, ce = g.find(A + 'off'), g.find(A + 'ext'), g.find(A + 'chOff'), g.find(A + 'chExt')
                sx = int(ge.get('cx')) / int(ce.get('cx')) if int(ce.get('cx')) else 1
                sy = int(ge.get('cy')) / int(ce.get('cy')) if int(ce.get('cy')) else 1
                x = int(go.get('x')) + (x - int(co.get('x'))) * sx; w *= sx
                y = int(go.get('y')) + (y - int(co.get('y'))) * sy; h *= sy
        anc = anc.getparent()
    return x, y, w, h


def drawn(spTree, scheme, part=None, skip_placeholders=False):
    '''Every drawn element in drawing order, with the fill of the group it sits in (for grpFill) and the part
    its pictures belong to. A layout's or master's placeholders are not drawn on the slide, so they are skipped.'''
    out = []
    def go(node, gfill):
        for ch in node:
            tag = ch.tag.split('}')[1]
            if tag == 'AlternateContent':
                choice = ch.find('{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice')
                if choice is not None: go(choice, gfill)
            elif tag == 'grpSp':
                f = fill_of(ch.find(P + 'grpSpPr'), scheme, gfill, part)
                go(ch, f if f[0] is not None else gfill)
            elif tag in ('sp', 'pic', 'graphicFrame', 'cxnSp'):
                if skip_placeholders and ch.find('.//' + P + 'ph') is not None: continue
                out.append((ch, gfill, part))
    go(spTree, None)
    return out


def run_color(r, para, body, sp, scheme, inherited, fallback=None):
    '''A run's text color, looked for as PowerPoint does: the run, its paragraph, the text box's list
    style, the placeholder's on the layout and master and the master's text styles (inherited), a
    table style's text color (fallback), and otherwise the theme's text color, tx1.'''
    rp = r.find(A + 'rPr')
    for src in (rp, para.find(A + 'pPr/' + A + 'defRPr')):
        if src is not None and src.find(A + 'solidFill') is not None:
            return color_of(src.find(A + 'solidFill')[0], scheme)
    lvl = int(para.find(A + 'pPr').get('lvl', '0')) if para.find(A + 'pPr') is not None else 0
    lst = body.find(A + 'lstStyle') if body is not None else None
    for st in ([lst] if lst is not None else []) + inherited:
        d = st.find(A + f'lvl{lvl + 1}pPr/' + A + 'defRPr') if st is not None else None
        if d is not None and d.find(A + 'solidFill') is not None:
            return color_of(d.find(A + 'solidFill')[0], scheme)
    if fallback is not None: return fallback          # a table style's text color
    return color_of(etree.fromstring(f'<a:schemeClr xmlns:a="{A[1:-1]}" val="tx1"/>'), scheme)


def size_bold(r, para, inherited, body, default_bold=None):
    '''A run's font size in points and whether it is bold, looked for in the same places as its color
    (18 points if none is set; default_bold from a table style).'''
    rp = r.find(A + 'rPr')
    sz = rp.get('sz') if rp is not None else None
    b = rp.get('b') if rp is not None else None
    d = para.find(A + 'pPr/' + A + 'defRPr')
    if sz is None and d is not None: sz = d.get('sz')
    if b is None and d is not None: b = d.get('b')
    lvl = int(para.find(A + 'pPr').get('lvl', '0')) if para.find(A + 'pPr') is not None else 0
    lst = body.find(A + 'lstStyle') if body is not None else None
    for st in ([lst] if lst is not None else []) + inherited:
        dd = st.find(A + f'lvl{lvl + 1}pPr/' + A + 'defRPr') if st is not None else None
        if dd is not None:
            if sz is None: sz = dd.get('sz')
            if b is None: b = dd.get('b')
    if b is None and default_bold: b = '1'
    lat = rp.find(A + 'latin') if rp is not None else None
    bold = b in ('1', 'true') or (lat is not None and 'bold' in (lat.get('typeface') or '').lower())
    return (int(sz) / 100 if sz else 18.0), bold


def styles_for(sp, slide):
    '''The inherited list styles for a shape: its placeholder's on the layout and master, then the
    master's text styles.'''
    master = slide.slide_layout.slide_master
    ts = master._element.find('.//' + P + 'txStyles')
    ph = sp.find('.//' + P + 'ph')
    out = []
    if ph is not None:
        for cand in placeholder_sources(sp, slide):
            l = cand.find(P + 'txBody/' + A + 'lstStyle')
            if l is not None: out.append(l)
        key = 'titleStyle' if ph.get('type', 'body') in ('title', 'ctrTitle') else 'bodyStyle'
    else:
        key = 'otherStyle'
    if ts is not None and ts.find(P + key) is not None: out.append(ts.find(P + key))
    return out


def table_styles(prs):
    '''The deck's table styles by id (ppt/tableStyles.xml), and the default style's id.'''
    for rel in prs.part.rels.values():
        if rel.reltype.endswith('/tableStyles'):
            lst = etree.fromstring(rel.target_part.blob)
            return {st.get('styleId'): st for st in lst.iter(A + 'tblStyle')}, lst.get('def')
    return {}, None


def cell_style(tbl, row, col, styles, scheme):
    '''What a table's style gives a cell: (fill, text color, bold), each None if the style says nothing.
    Later parts win: the whole table, banded rows and columns, first and last column, first and last row.'''
    pr = tbl.find(A + 'tblPr')
    on = lambda k: pr is not None and pr.get(k) in ('1', 'true')
    sid = pr.findtext(A + 'tableStyleId') if pr is not None else None
    st = styles[0].get(sid or styles[1])
    if st is None: return None, None, None
    nrows = len(tbl.findall(A + 'tr')); ncols = len(tbl.findall(A + 'tblGrid/' + A + 'gridCol'))
    parts = ['wholeTbl']
    r0 = row - (1 if on('firstRow') else 0); c0 = col - (1 if on('firstCol') else 0)
    if on('bandRow') and r0 >= 0: parts.append('band1H' if r0 % 2 == 0 else 'band2H')
    if on('bandCol') and c0 >= 0: parts.append('band1V' if c0 % 2 == 0 else 'band2V')
    if on('lastCol') and col == ncols - 1: parts.append('lastCol')
    if on('firstCol') and col == 0: parts.append('firstCol')
    if on('lastRow') and row == nrows - 1: parts.append('lastRow')
    if on('firstRow') and row == 0: parts.append('firstRow')
    fill = text = bold = None
    for name in parts:
        part = st.find(A + name)
        if part is None: continue
        f = part.find(A + 'tcStyle/' + A + 'fill')
        if f is not None:
            k, c = fill_of(f, scheme)
            if k == 'solid': fill = c
            elif k == 'none': fill = None
        tx = part.find(A + 'tcTxStyle')
        if tx is not None:
            clr = [ch for ch in tx if ch.tag.split('}')[1] in ('srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr')]
            ref = tx.find(A + 'fontRef')
            c = color_of(clr[0], scheme) if clr else (color_of(ref[0], scheme) if ref is not None and len(ref) else None)
            if c is not None: text = c
            if tx.get('b'): bold = tx.get('b') == 'on'
    return fill, text, bold


def inside_outline(el, b, x, y):
    '''For a freeform (custGeom), whether the point is inside its drawn outline (even-odd rule over its
    paths, curves sampled); other shapes count their whole box. A freeform drawn with arcs, or with a
    point given by a guide's name rather than a number ("g1"), counts its box.'''
    geom = el.find(P + 'spPr/' + A + 'custGeom')
    if geom is None: return True
    xf = el.find(P + 'spPr/' + A + 'xfrm')
    flip_h = xf is not None and xf.get('flipH') == '1'
    flip_v = xf is not None and xf.get('flipV') == '1'
    polys = []
    for path in geom.iter(A + 'path'):
        if path.get('fill') == 'none': continue
        pw = int(path.get('w', '0')) or b[2] or 1
        ph = int(path.get('h', '0')) or b[3] or 1
        def pt(e):
            px, py = int(float(e.get('x'))) / pw, int(float(e.get('y'))) / ph   # ValueError for a guide name
            if flip_h: px = 1 - px
            if flip_v: py = 1 - py
            return b[0] + px * b[2], b[1] + py * b[3]
        cur, poly = None, []
        for cmd in path:
            t = cmd.tag.split('}')[1]
            try:
                pts = [pt(e) for e in cmd.iter(A + 'pt')]
            except ValueError:                 # a point named by a guide ("g1"): use the box
                return True
            if t == 'moveTo':
                if len(poly) > 2: polys.append(poly)
                poly = pts[:1]; cur = pts[0] if pts else cur
            elif t == 'lnTo':
                poly += pts; cur = pts[-1]
            elif t in ('cubicBezTo', 'quadBezTo') and cur is not None:
                ctrl = [cur] + pts
                for i in range(1, 9):
                    u = i / 8; q = ctrl[:]
                    while len(q) > 1:
                        q = [((1 - u) * a0 + u * a1, (1 - u) * b0 + u * b1) for (a0, b0), (a1, b1) in zip(q, q[1:])]
                    poly.append(q[0])
                cur = pts[-1]
            elif t == 'arcTo':
                return True
            elif t == 'close':
                if len(poly) > 2: polys.append(poly)
                poly = [cur] if cur else []
        if len(poly) > 2: polys.append(poly)
    if not polys: return True
    hits = 0
    for poly in polys:
        for (x0, y0), (x1, y1) in zip(poly, poly[1:] + poly[:1]):
            if (y0 > y) != (y1 > y) and x < x0 + (y - y0) * (x1 - x0) / (y1 - y0):
                hits += 1
    return hits % 2 == 1


def covered(b, ub):
    '''How much of box b the box ub covers (0 to 1).'''
    w = min(b[0] + b[2], ub[0] + ub[2]) - max(b[0], ub[0])
    h = min(b[1] + b[3], ub[1] + ub[3]) - max(b[1], ub[1])
    return max(w, 0) * max(h, 0) / (b[2] * b[3]) if b[2] and b[3] else 1


def underlay(slide, scheme):
    '''What the master and layout draw under the slide's own shapes (unless the slide or layout hides them).'''
    layout = slide.slide_layout
    shows = lambda el: el.get('showMasterSp') not in ('0', 'false')
    out = []
    if shows(slide._element) and shows(layout._element):
        m = layout.slide_master
        out += drawn(m.shapes._spTree, scheme, m.part, skip_placeholders=True)
    if shows(slide._element):
        out += drawn(layout.shapes._spTree, scheme, layout.part, skip_placeholders=True)
    return out


def check(path, show_all=False, wcag_large=False):
    '''
    Primary function: check every run of text in one deck, print what fails, and return how many
    pairs of colors fail. Reports only; does not change the file. Every run needs 4.5:1; with
    wcag_large, large text needs 3:1, as WCAG allows.

    What is behind the text is found as PowerPoint draws it:
      * the text box's own fill, or a table cell's (its own, or what the table's style gives it:
        whole table, banded rows and columns, first and last row and column);
      * a fill taken from the group it sits in (grpFill);
      * otherwise the nearest filled shape underneath it: earlier in the drawing order, on the
        slide or on its layout and master, covering the middle and at least half of the text box
        (for a freeform, inside its outline, not just its box);
      * or else the slide's background (its own, or its layout's or master's).
    A see-through fill is blended with what is under it. A picture fill close to one color (a paper
    or linen texture) counts as its average color, and the report says so. Theme colors go through
    the slide's own master's theme and color map, with their modifiers. A run with no color of its
    own takes one as PowerPoint does (run_color()). The background is the shape under the middle of
    the text, so text that runs partly over another color is judged by its middle.

    Slides count from 1. With show_all, passing pairs are printed too.
    '''
    prs = Presentation(path)
    scale = STANDARD_WIDTH_PT / (prs.slide_width / 12700)
    styles = table_styles(prs)
    found = {}                # one entry per color pair (or unchecked fill), with the slides it is on
    unresolved = {}           # slide -> runs whose text color couldn't be worked out
    print(f'===== {path}' + (f'   (font sizes scaled by {scale:.2f} to a 13.33-inch slide)' if abs(scale - 1) > 0.01 else ''))
    for n, slide in enumerate(prs.slides, 1):
        scheme = theme_colors(slide)
        sbg, sbg_note = slide_background(slide, scheme)
        items = underlay(slide, scheme) + drawn(slide.shapes._spTree, scheme, slide.part)
        for k, (el, gfill, epart) in enumerate(items):
            # Each piece of text in this element, with the fill directly behind it: the element's
            # own text, or each table cell's.
            bodies = []
            own = fill_of(el.find(P + 'spPr'), scheme, gfill, epart)
            if own[0] is None: own = style_fill(el, scheme)
            if el.find(P + 'txBody') is not None:
                bodies.append((el.find(P + 'txBody'), own, None))
            for tbl in el.iter(A + 'tbl'):
                for ri, tr in enumerate(tbl.findall(A + 'tr')):
                    for ci, tc in enumerate(tr.findall(A + 'tc')):
                        tcpr = tc.find(A + 'tcPr')
                        f = fill_of(tcpr, scheme, part=epart) if tcpr is not None else (None, None)
                        sfill, stext, sbold = cell_style(tbl, ri, ci, styles, scheme)
                        if f[0] is None and sfill is not None: f = ('solid', sfill)
                        bodies.append((tc.find(A + 'txBody'), f, (stext, sbold)))
            if not bodies: continue
            inherited = styles_for(el, slide) if el.tag == P + 'sp' else []
            b = box(el, slide)
            # Find what is behind each piece of text, then measure each run against it.
            for body, (kind, fc), cell in bodies:
                if body is None: continue
                bg, note, tex = None, None, kind == 'texture'
                if kind in ('solid', 'texture'): bg = fc
                elif kind == 'other': note = f'a {fc} fill'
                else:                    # see-through (or partly): what is drawn underneath, or the slide
                    if b is not None:
                        cx, cy = b[0] + b[2] / 2, b[1] + b[3] / 2
                        for under, ug, upart in reversed(items[:k]):
                            ub = box(under, slide)
                            if ub is None or not (ub[0] <= cx <= ub[0] + ub[2] and ub[1] <= cy <= ub[1] + ub[3]): continue
                            if covered(b, ub) < 0.5: continue      # a small shape (an icon) the text only runs over
                            if not inside_outline(under, ub, cx, cy): continue   # a freeform's box is not its outline
                            if under.tag == P + 'pic': note = 'a picture'; break
                            uk, uc = fill_of(under.find(P + 'spPr'), scheme, ug, upart)
                            if uk is None: uk, uc = style_fill(under, scheme)
                            if uk in ('solid', 'texture') and uc: bg, tex = uc, uk == 'texture'; break
                            if uk == 'alpha': bg = blend(uc, sbg or [1, 1, 1]); break
                            if uk == 'other': note = f'a {uc} fill'; break
                    if bg is None and note is None:
                        bg, note = sbg, sbg_note
                    if kind == 'alpha' and bg is not None:
                        bg = blend(fc, bg)
                for para in body.iter(A + 'p'):
                    for r in para.iter(A + 'r'):
                        text = ''.join(t.text or '' for t in r.iter(A + 't'))
                        if not text.strip(): continue
                        fg = run_color(r, para, body, el, scheme, inherited, cell[0] if cell else None)
                        if fg is None:            # counted, so "no failures" isn't read as "all checked"
                            unresolved[n] = unresolved.get(n, 0) + 1; continue
                        sz, bold = size_bold(r, para, inherited, body, cell[1] if cell else None)
                        eff = sz * scale
                        large = eff >= 18 or (bold and eff >= 14)
                        need = 3.0 if large and wcag_large else 4.5
                        if note:
                            key = ('note', note)
                            msg = f'not checked, text over {note}'
                        else:
                            cr = ratio(fg, bg)
                            if cr >= need and not show_all: continue
                            key = (hexc(fg), hexc(bg), need)
                            msg = (f'{"FAIL" if cr < need else "ok"} {cr:.2f}:1, text {hexc(fg)} on {hexc(bg)}, '
                                   f'{round(eff, 1):g} pt{" bold" if bold else ""} (needs {need:g}:1)'
                                   + (' [large text: passes WCAG\'s 3:1]'
                                      if large and 3.0 <= cr < need else '')
                                   + (' [average of a texture fill]' if tex else ''))
                        e = found.setdefault(key, {'msg': msg, 'slides': [], 'text': text.strip()[:40]})
                        if n not in e['slides']: e['slides'].append(n)
    fails = 0
    for key, e in sorted(found.items(), key=lambda kv: kv[1]['slides'][0]):
        fails += e['msg'].startswith('FAIL')
        sl = e['slides']
        print(f'  slide{"s" if len(sl) > 1 else ""} {slide_ranges(sl)}: {e["msg"]}: {e["text"]!r}')
    print(f'  {fails} failing color pair{"s" if fails != 1 else ""}' if fails else '  no contrast failures found')
    if unresolved:
        print(f'  not checked: {sum(unresolved.values())} run(s) of text whose color couldn\'t be worked out, on '
              f'slide{"s" if len(unresolved) > 1 else ""} {slide_ranges(sorted(unresolved))}; check by eye')
    return fails


def slide_ranges(nums):
    '''[8, 9, 10, 11, 73] -> '8-11, 73'.'''
    out, start = [], None
    for i, v in enumerate(nums):
        if start is None: start = v
        if i + 1 == len(nums) or nums[i + 1] != v + 1:
            out.append(f'{start}' if start == v else f'{start}-{v}')
            start = None
    return ', '.join(out)


def main():
    ap = argparse.ArgumentParser(description="Check a deck's text contrast against what is behind it (WCAG 1.4.3).")
    ap.add_argument('decks', nargs='+', metavar='deck.pptx')
    ap.add_argument('--all', action='store_true', help='list passing color pairs too')
    ap.add_argument('--wcag-large', action='store_true',
                    help="3:1 for large text (18 pt, or 14 pt bold), as WCAG allows; "
                         "the default is 4.5:1 for all text")
    a = ap.parse_args()
    bad = sum(check(d, a.all, a.wcag_large) for d in a.decks)
    sys.exit(1 if bad else 0)


if __name__ == '__main__':
    main()
