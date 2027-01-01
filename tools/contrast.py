#!/usr/bin/env python3
'''
contrast.py -- check the contrast between a deck's text and its background (WCAG 1.4.3).

Text is checked against 4.5:1, at every size. WCAG asks for 4.5:1, or 3:1 for large text (18 point,
or 14 point bold), but PowerPoint's Check Accessibility and learning-management checkers such as
Ally flag some large text between the two, so the repository's default is 4.5:1 for all text;
--wcag-large applies WCAG's 3:1 to large text instead, and a failure that passes it is marked.
Checking by eye means finding every colored box first; this reads the deck instead, and works out
each run of text's color and what is drawn behind it, as PowerPoint layers them (see check()
below). Each failing pair of colors is listed once, with the slides it is on. Where different kinds
of text share a pair (a title, and a footer the layout draws on every slide), each kind gets a line
of its own, so one can't hide another; text a layout or master draws is marked as such, and hidden
slides are checked and marked. Text over a picture is judged by the picture's own pixels behind
it: it passes if nearly all of them pass, fails if a quarter or more fall short, and otherwise is
listed as "not checked", with the range, for checking by eye. So is text over a rotated picture, a
photo fill or a gradient, and text on a fill or in a color that can't be worked out, counted by
slide. It reports; it changes nothing.

Usage:
    python3 contrast.py deck.pptx [other.pptx ...]     # each failure: slides, ratio, colors, size, text
    python3 contrast.py --all deck.pptx                # every pair of colors, passing ones too
    python3 contrast.py --wcag-large deck.pptx         # 3:1 for large text, as WCAG allows

Font sizes are scaled to a standard 13.33-inch-wide slide for the large-text test (a deck made at
Keynote's size draws 36-point text at the size a standard slide draws 18-point). Not checked:
graphics (WCAG 1.4.11's 3:1 for lines and markers).
'''
import argparse, colorsys, functools, io, math, os, sys
from lxml import etree
from pptx import Presentation
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml

# XML namespace for DrawingML: colors, fills, text runs and their properties, positions and sizes,
# tables, and the theme.
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
# XML namespace for PresentationML: the slide's shape tree, placeholders, backgrounds, and the
# master's text styles and color map.
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
# XML namespace for Office math: an equation's runs (m:r) and text (m:t), each run with a DrawingML
# rPr for its color and size.
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
# XML namespace for relationships: how a picture fill points at its image file.
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
# Note: tags are written as A + 'solidFill', which lxml reads as {namespace}solidFill.

# The ways a shape can be filled, as PowerPoint writes them.
FILLS = ('solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'noFill')
STANDARD_WIDTH_PT = 960          # a 13.33-inch slide, in points
# Text over a picture passes if at most PICTURE_PASS of the picture behind it falls short, and fails
# if at least PICTURE_FAIL does; in between, it is not checked.
PICTURE_PASS = 0.05
PICTURE_FAIL = 0.25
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


def to_linear(x):
    '''One sRGB channel (0 to 1) as linear light.'''
    return x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4


def from_linear(x):
    '''One channel of linear light (0 to 1) as sRGB.'''
    return x * 12.92 if x <= 0.0031308 else 1.055 * x ** (1 / 2.4) - 0.055


def apply_mods(c, el):
    '''lumMod, lumOff (in HSL lightness), tint (toward white), shade (toward black). Tint and
    shade are applied in linear light, as PowerPoint does: black with a 75% tint is 898989.'''
    h, l, s = colorsys.rgb_to_hls(*c)
    for m in el:
        t = m.tag.split('}')[1]; v = int(m.get('val', '100000')) / 100000
        if t == 'lumMod': l *= v
        elif t == 'lumOff': l += v
        elif t in ('tint', 'shade'):
            c = list(colorsys.hls_to_rgb(h, min(max(l, 0), 1), s))
            c = [from_linear(to_linear(x) * v + (1 - v if t == 'tint' else 0)) for x in c]
            h, l, s = colorsys.rgb_to_hls(*c)
    return list(colorsys.hls_to_rgb(h, min(max(l, 0), 1), s))


def color_of(el, scheme, placeholder_color=None):
    '''A color element's RGB (srgbClr, schemeClr, sysClr, prstClr white or black), or None, also
    for a color element with no value (<a:srgbClr/>).'''
    if el is None: return None
    t = el.tag.split('}')[1]
    if t == 'srgbClr': return apply_mods(rgb(el.get('val')), el) if el.get('val') else None
    if t == 'schemeClr':
        name = el.get('val')
        if name == 'phClr': return placeholder_color
        return apply_mods(rgb(scheme[name]), el) if scheme.get(name) else None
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


_picture_images = {}


def picture_pixels(pic, pbox, part, tbox):
    '''The colors of a picture behind a text box, as (r, g, b, alpha) from 0 to 1, read from the
    image itself with its crop (srcRect) and any flip allowed for, at most 64 by 64 of them; alpha
    is the pixel's own opacity (1 for an image with none). None for a
    picture that is rotated, tiled or inset, in a format Pillow can't open (EMF, WMF), or that
    doesn't overlap the text box. Effects PowerPoint applies when it draws the picture come after
    (picture_effects()).'''
    xf = pic.find(P + 'spPr/' + A + 'xfrm')
    if xf is not None and xf.get('rot', '0') != '0': return None
    flip_h = xf is not None and xf.get('flipH') in ('1', 'true')
    flip_v = xf is not None and xf.get('flipV') in ('1', 'true')
    bf = pic.find(P + 'blipFill')
    fr = bf.find(A + 'stretch/' + A + 'fillRect') if bf is not None else None
    if bf is None or bf.find(A + 'tile') is not None or (fr is not None and len(fr.attrib)):
        return None
    blip = bf.find(A + 'blip')
    rid = blip.get(R + 'embed') if blip is not None else None
    if part is None or not rid: return None
    key = (id(part), rid)
    if key not in _picture_images:
        try:
            from PIL import Image
            blob = part.related_part(rid).blob
            _picture_images[key] = part, Image.open(io.BytesIO(blob)).convert('RGBA')
        except Exception:
            _picture_images[key] = part, None
    im = _picture_images[key][1]        # the part is kept too, so no other part can take its id
    if im is None: return None
    px, py, pw, ph = pbox
    tx, ty, tw, th = tbox
    x0, x1, y0, y1 = max(px, tx), min(px + pw, tx + tw), max(py, ty), min(py + ph, ty + th)
    if x1 <= x0 or y1 <= y0 or pw <= 0 or ph <= 0: return None
    # where the overlap falls in the picture as drawn (0 to 1), mirrored for a flip
    a, b = (x0 - px) / pw, (x1 - px) / pw
    c, d = (y0 - py) / ph, (y1 - py) / ph
    if flip_h: a, b = 1 - b, 1 - a
    if flip_v: c, d = 1 - d, 1 - c
    src = bf.find(A + 'srcRect')
    cl, ct, cr, cb = (int(src.get(k, '0')) / 100000 if src is not None else 0 for k in 'ltrb')
    w, h = im.size
    fx = lambda f: min(max((cl + f * (1 - cl - cr)) * w, 0), w)
    fy = lambda f: min(max((ct + f * (1 - ct - cb)) * h, 0), h)
    left, top = int(fx(a)), int(fy(c))
    region = im.crop((left, top, max(left + 1, round(fx(b))), max(top + 1, round(fy(d)))))
    region.thumbnail((64, 64))
    raw = region.tobytes()
    return [tuple(v / 255 for v in raw[i:i + 4]) for i in range(0, len(raw), 4)]


def picture_opacity(pic):
    '''How opaque PowerPoint draws a picture (alphaModFix), from 0 to 1; 1 unless it is set.'''
    m = pic.find(P + 'blipFill/' + A + 'blip/' + A + 'alphaModFix')
    return min(int(m.get('amt', '100000')) / 100000, 1.0) if m is not None else 1.0


def shows_through(pic, pixels):
    '''Whether a picture lets what is under it show: it is faded, or some of its pixels are.'''
    return picture_opacity(pic) < 1 or any(c[3] < 1 for c in pixels)


def picture_effects(pic, pixels, under):
    '''The pixels, as RGB, as PowerPoint draws the picture, so far as its effects can be followed:
    brightness and contrast (a:lum, or Office 2010's brightnessContrast), then the picture's
    transparency (picture_opacity()) and each pixel's own, blended over the color under the picture
    (under: the nearest fill, or the slide's background). If that color isn't known (under is None):
    None, unless only a few pixels let it show (PICTURE_PASS, such as the rim of a cutout), which
    are then laid over black and over white, to count whichever reads worse.'''
    blip = pic.find(P + 'blipFill/' + A + 'blip')
    amt, faded = picture_opacity(pic), shows_through(pic, pixels)
    if under is None and faded:
        if amt < 1 or sum(c[3] < 1 for c in pixels) / len(pixels) > PICTURE_PASS: return None
    rgb = [c[:3] for c in pixels]
    if blip is None: return rgb
    bright = contrast = 0.0
    for e in blip.iter():
        if isinstance(e.tag, str) and e.tag.split('}')[1] in ('lum', 'brightnessContrast'):
            bright += int(e.get('bright', '0')) / 100000
            contrast += int(e.get('contrast', '0')) / 100000
    if bright or contrast:
        adj = lambda v: min(max((v - 0.5) * (1 + contrast) + 0.5 + bright, 0), 1)
        rgb = [tuple(adj(v) for v in c) for c in rgb]
    if faded:
        unders = [under] if under is not None else [[0, 0, 0], [1, 1, 1]]
        rgb = [blend((c, amt * p[3]), u) for c, p in zip(rgb, pixels)
               for u in (unders if amt * p[3] < 1 else unders[:1])]
    return rgb


FOLLOWED = {'extLst', 'alphaModFix', 'lum', 'grayscl', 'imgProps', 'imgLayer', 'imgEffect', 'ext',
            'brightnessContrast', 'saturation', 'blip'}


def has_effects(pic):
    '''Whether PowerPoint changes a picture when it draws it in a way picture_effects() doesn't
    follow: an artistic effect, recoloring, a duotone. (Saturation and grayscale change little of a
    color's lightness.)'''
    blip = pic.find(P + 'blipFill/' + A + 'blip')
    if blip is None: return False
    return any(isinstance(e.tag, str) and e.tag.split('}')[1] not in FOLLOWED for e in blip.iter())


def over_picture(fg, pixels, need, near=None):
    '''What text in color fg reads against the picture pixels behind its box, and near, those behind
    the words alone (text_area(), an estimate); if the two disagree, the result is mixed, to look
    at. ('pass', ratio) if at most
    PICTURE_PASS of them fall short of need (ratio: the worst once those are set aside); ('fail',
    ratio, share) if at least PICTURE_FAIL do (ratio: the tenth percentile, against the picture's
    worst parts); otherwise ('mixed', low, high), the fifth to ninety-fifth percentiles.'''
    rs = sorted(ratio(fg, c) for c in pixels)
    share = sum(r < need for r in rs) / len(rs)
    at = lambda q: rs[min(int(len(rs) * q), len(rs) - 1)]
    if share <= PICTURE_PASS: found = 'pass', at(PICTURE_PASS)
    elif share >= PICTURE_FAIL: found = 'fail', at(0.10), share
    else: return 'mixed', at(0.05), at(0.95)
    words = over_picture(fg, near, need) if near else found
    if words[0] == found[0]: return found
    both = [at(0.05), at(0.95), words[1], words[2] if words[0] == 'mixed' else words[1]]
    return 'mixed', min(both), max(both)


def fill_of(sppr, scheme, group_fill=None, part=None):
    '''('solid', rgb) | ('alpha', (rgb, a)) | ('texture', rgb) | ('none', None) | ('other', kind) |
    ('unknown', None) for a fill whose color can't be worked out (an empty <a:solidFill/>) |
    (None, None) if unsaid.'''
    if sppr is None: return None, None
    for k in FILLS:
        f = sppr.find(A + k)
        if f is None: continue
        if k == 'solidFill':
            c = color_of(f[0] if len(f) else None, scheme)
            if c is None: return 'unknown', None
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
        c = color_of(ref[0], scheme)
        return ('solid', c) if c is not None else ('unknown', None)
    return None, None


def shape_fill(el, scheme, gfill, part, slide):
    '''The fill a shape draws with: its own; for a placeholder on the slide with none of its own,
    its layout's placeholder's, then its master's (as PowerPoint inherits it); then its theme
    style's (style_fill()). In the same forms as fill_of().'''
    f = fill_of(el.find(P + 'spPr'), scheme, gfill, part)
    on_slide = slide is not None and part is slide.part
    if f[0] is None and on_slide and el.find('.//' + P + 'ph') is not None:
        layout, master = slide.slide_layout, slide.slide_layout.slide_master
        parts = {id(layout._element): layout.part, id(master._element): master.part}
        for src in placeholder_sources(el, slide):
            src_part = parts.get(id(src.getroottree().getroot()))
            f = fill_of(src.find(P + 'spPr'), scheme, part=src_part)
            if f[0] is not None: return f
    if f[0] is None: f = style_fill(el, scheme)
    return f


def where_drawn(part, slide):
    '''Where an element is drawn from: 'slide', or 'layout' or 'master' and its file
    ('layout slideLayout7.xml').'''
    if part is None or part is slide.part: return 'slide'
    name = str(part.partname).split('/')[-1]
    return ('layout ' if part is slide.slide_layout.part else 'master ') + name


ROLES = {'title': 'title', 'ctrTitle': 'title', 'subTitle': 'subtitle', 'body': 'body text',
         'obj': 'body text', 'ftr': 'footer', 'sldNum': 'slide number', 'dt': 'date'}


def role_of(el, cell):
    '''What a piece of text is, for the report: a placeholder's kind (title, footer ...), a table
    cell, or text.'''
    if cell is not None: return 'table cell'
    ph = el.find('.//' + P + 'ph')
    return ROLES.get(ph.get('type', 'body'), 'placeholder') if ph is not None else 'text'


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
            if kind == 'unknown': return None, "a background whose color couldn't be worked out"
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
    # a title slide's centered title (ctrTitle) takes a layout's or master's title, a subtitle or
    # content placeholder the body's, when there is no placeholder of its own type
    kind = lambda t: {'ctrTitle': 'title', 'subTitle': 'body', 'obj': 'body'}.get(t, t)
    lay = cands(slide.slide_layout._element)
    hit = ([c for c, cph in lay if idx and cph.get('idx') == idx]
           or [c for c, cph in lay if cph.get('type', 'body') == typ]
           or [c for c, cph in lay if kind(cph.get('type', 'body')) == kind(typ)])
    out += hit[:1]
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


def run_fill(r, para, body, inherited):
    '''The fill that gives a run its text color, looked for as PowerPoint does: the run, its
    paragraph, the text box's list style, then the placeholder's on the layout and master and the
    master's text styles (inherited). None if none of them says.'''
    rp = r.find(A + 'rPr')
    for src in (rp, para.find(A + 'pPr/' + A + 'defRPr')):
        if src is not None and src.find(A + 'solidFill') is not None:
            return src.find(A + 'solidFill')
    lvl = int(para.find(A + 'pPr').get('lvl', '0')) if para.find(A + 'pPr') is not None else 0
    lst = body.find(A + 'lstStyle') if body is not None else None
    for st in ([lst] if lst is not None else []) + inherited:
        d = st.find(A + f'lvl{lvl + 1}pPr/' + A + 'defRPr') if st is not None else None
        if d is not None and d.find(A + 'solidFill') is not None:
            return d.find(A + 'solidFill')
    return None


def see_through(fill):
    '''Whether a text color is see-through, partly or fully: its contrast isn't its color's.'''
    alpha = fill.find('.//' + A + 'alpha') if fill is not None else None
    return alpha is not None and int(alpha.get('val', '100000')) < 100000


def run_color(r, para, body, sp, scheme, inherited, fallback=None):
    '''A run's text color: its fill's (run_fill()), else a table style's text color (fallback), else
    the theme's text color, tx1. None, for a color that can't be worked out, if the fill holds no
    color.'''
    fill = run_fill(r, para, body, inherited)
    if fill is not None: return color_of(fill[0], scheme) if len(fill) else None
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


def alignment(para, inherited, body):
    '''A paragraph's alignment ('l', 'ctr', 'r', ...), looked for in the same places as its size.'''
    ppr = para.find(A + 'pPr')
    if ppr is not None and ppr.get('algn'): return ppr.get('algn')
    lvl = int(ppr.get('lvl', '0')) if ppr is not None else 0
    lst = body.find(A + 'lstStyle')
    for st in ([lst] if lst is not None else []) + inherited:
        d = st.find(A + f'lvl{lvl + 1}pPr') if st is not None else None
        if d is not None and d.get('algn'): return d.get('algn')
    return 'l'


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


# Words fit on a shape if at least this share of them is over it: less than 1, because text_width()
# errs wide, so words that just fit a circle seem to run past it.
WORDS_FIT = 0.8

# Widths of characters as shares of the font size, close to Arial's: the narrow ones, then the
# somewhat narrow, the wide, and the capitals. Any other character counts as OTHER_WIDTH.
WIDTHS = [(set(" ijl.,:;!|'\u2019"), 0.28), (set('frtI()[]{}/\\-"'), 0.36), (set('mwMW@%'), 0.9),
          (set('ABCDEFGHKLNOPQRSTUVXYZ&'), 0.72)]
OTHER_WIDTH = 0.56


def text_width(text):
    '''About how wide a line of text is, as a multiple of its font size, with a tenth added for bold
    and wider fonts. A character outside the Latin, Greek and Cyrillic alphabets counts as a full
    square.'''
    each = lambda c: next((w for chars, w in WIDTHS if c in chars), OTHER_WIDTH)
    return 1.1 * sum(1 if ord(c) >= 0x1100 and not 0x2000 <= ord(c) < 0x2E80 else each(c)
                     for c in text)


def text_box(b, body, el, inherited):
    '''Roughly where a text box's words are drawn, when its box is wider than they are: b narrowed to
    the longest line, on the side its paragraphs are aligned to. The width is an estimate, a little
    generous (text_width()), so it errs toward the whole box.'''
    widest, aligned = 0, set()
    for para in body.iter(A + 'p'):
        width = 0
        for r in para.iter(A + 'r', A + 'fld', M + 'r'):
            text = ''.join(t.text or '' for t in r.iter(A + 't', M + 't'))
            width += 12700 * size_bold(r, para, inherited, body)[0] * text_width(text)
        if width: aligned.add(alignment(para, inherited, body))
        widest = max(widest, width)
    if not widest or widest >= b[2] or len(aligned) != 1: return b
    side = aligned.pop()
    x = b[0] + (b[2] - widest) / 2 if side == 'ctr' else b[0] + b[2] - widest if side == 'r' else b[0]
    return [x, b[1], widest, b[3]]


def text_area(words, b, body, el, inherited):
    '''Roughly where the lines of text themselves are, in their box b: words (text_box()) without
    the box's margins, and as high as the lines. None if the text runs sideways, or fills the box.'''
    pr = body.find(A + 'bodyPr')
    get = lambda k, usual: int(pr.get(k, usual)) if pr is not None else usual
    if pr is not None and pr.get('vert', 'horz') != 'horz': return None
    left, right = get('lIns', 91440), get('rIns', 91440)
    top, bottom = get('tIns', 45720), get('bIns', 45720)
    x, wide, high = b[0] + left, max(b[2] - left - right, 1), 0
    for para in body.iter(A + 'p'):
        width, size = 0, 0
        for r in para.iter(A + 'r', A + 'fld', M + 'r'):
            text = ''.join(t.text or '' for t in r.iter(A + 't', M + 't'))
            pt = 12700 * size_bold(r, para, inherited, body)[0]
            width, size = width + pt * text_width(text), max(size, pt)
        high += 1.2 * size * (math.ceil(width / wide) + len(para.findall(A + 'br')))
    if words[2] < wide:
        aside = words[0] - b[0], b[0] + b[2] - words[0] - words[2]      # how far from each side
        x = (b[0] + left if aside[0] <= aside[1] * 0.01 else
             b[0] + b[2] - right - words[2] if aside[1] <= aside[0] * 0.01 else words[0])
        wide = words[2]
    y, room, anchor = b[1], b[3] - top - bottom, pr.get('anchor') if pr is not None else None
    if anchor is None and ooxml.is_placeholder(el) or high >= room:
        high = b[3]                             # a placeholder's layout may set it lower
    else: y += top + {'ctr': 0.5, 'b': 1}.get(anchor, 0) * (room - high)
    return None if wide >= b[2] - left - right and high == b[3] else [x, y, wide, high]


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
      * the text box's own fill (for a placeholder with none, its layout's placeholder's, then its
        master's: shape_fill()), or a table cell's (its own, or what the table's style gives it:
        whole table, banded rows and columns, first and last row and column);
      * a fill taken from the group it sits in (grpFill);
      * otherwise the nearest filled shape underneath it: earlier in the drawing order, on the
        slide or on its layout and master, covering the middle of its words and at least half of
        the text box, or nearly all of its words where the box is wider than they are (text_box())
        (for a freeform, inside its outline, not just its box);
      * or else the slide's background (its own, or its layout's or master's).
    A see-through fill is blended with what is under it, whether it is the text box's own or a
    shape's underneath (the search goes on below such a shape, to a fill, a picture or the slide,
    and lays each see-through fill over what it finds); over a picture, what is behind the text
    lies between the fill laid over black and over white, so text that passes against both passes
    (marked "at worst"). Text over a picture is measured against the picture's pixels behind the
    text box, and behind the words alone, as near as can be told (picture_pixels(), text_area(),
    over_picture()), with its brightness, contrast and transparency
    applied (picture_effects()) and a see-through fill blended over them; effects that can't be
    followed (artistic effects, recoloring) aren't, and the report says so where there are some.
    Where a picture is faded or has see-through parts, the search goes on below it, and it is laid
    over the fill found there, or the slide; over another picture, a gradient, or a color that can't
    be worked out, the text is listed as not checked.
    A picture fill close to one color (a paper or linen texture) counts as its average color, and
    the report says so. An equation's text is checked like any other run. Theme colors go through
    the slide's own master's theme and color map, with their modifiers. A run with no color of its
    own takes one as PowerPoint does (run_color()). See-through text is fainter than its color, so
    it fails if the color does, and is listed as not checked otherwise. The background is the shape
    under the middle of the text, so text that runs partly over another color is judged by its
    middle.

    Slides count from 1. With show_all, passing pairs are printed too.
    '''
    prs = Presentation(path)
    scale = STANDARD_WIDTH_PT / (prs.slide_width / 12700)
    styles = table_styles(prs)
    found = {}                # one entry per color pair (or unchecked fill), with the slides it is on
                              # and each kind of text with that pair (where it's drawn, role, size)
    hidden = set()
    unresolved = {}           # slide -> runs whose text color couldn't be worked out
    clear = {}                # slide -> the start of the first run whose text is see-through
    print(f'===== {path}' + (f'   (font sizes scaled by {scale:.2f} to a 13.33-inch slide)' if abs(scale - 1) > 0.01 else ''))
    for n, slide in enumerate(prs.slides, 1):
        if slide._element.get('show') in ('0', 'false'): hidden.add(n)
        ooxml.take_off_unseen(slide)            # turned off, so neither read nor behind anything
        scheme = theme_colors(slide)
        sbg, sbg_note = slide_background(slide, scheme)
        items = underlay(slide, scheme) + drawn(slide.shapes._spTree, scheme, slide.part)
        for k, (el, gfill, epart) in enumerate(items):
            # Each piece of text in this element, with the fill directly behind it: the element's
            # own text, or each table cell's.
            bodies = []
            own = shape_fill(el, scheme, gfill, epart, slide)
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
                pic, pixels = None, None    # a picture behind the text, and its colors there
                near = None                 # and just behind the words, as near as can be told
                layers = []                 # see-through shapes under the text, top first
                floor, lower = sbg, []      # under a see-through picture: a color, and any
                                            # see-through shapes between it and the picture
                if kind in ('solid', 'texture'): bg = fc
                elif kind == 'other': note = f'a {fc} fill'
                elif kind == 'unknown': note = "a fill whose color couldn't be worked out"
                else:                    # see-through (or partly): what is drawn underneath, or the slide
                    if b is not None:
                        # the words, which may fill only one side of a wide box
                        words = text_box(b, body, el, inherited)
                        cx, cy = words[0] + words[2] / 2, b[1] + b[3] / 2
                        for under, ug, upart in reversed(items[:k]):
                            ub = box(under, slide)
                            if ub is None or not (ub[0] <= cx <= ub[0] + ub[2] and ub[1] <= cy <= ub[1] + ub[3]): continue
                            if covered(b, ub) < 0.5:               # a small shape (an icon) the text only runs over,
                                if covered(words, ub) < WORDS_FIT: continue   # unless the words fit
                            if not inside_outline(under, ub, cx, cy): continue   # a freeform's box is not its outline
                            if under.tag == P + 'pic':
                                if pic is not None: floor = None; break    # a picture under another
                                note, pic = 'a picture', (under, ub, upart)
                                pixels = picture_pixels(under, ub, upart, b)
                                area = text_area(words, b, body, el, inherited)
                                near = area and picture_pixels(under, ub, upart, area)
                                if pixels and shows_through(under, pixels): continue
                                break
                            uk, uc = shape_fill(under, scheme, ug, upart, slide)
                            if pic is not None:             # what shows through the picture
                                if uk == 'alpha': lower.append(uc); continue
                                if uk in ('solid', 'texture') and uc: floor = uc; break
                                if uk in ('other', 'unknown'): floor = None; break
                                continue
                            if uk in ('solid', 'texture') and uc: bg, tex = uc, uk == 'texture'; break
                            if uk == 'alpha': layers.append(uc); continue   # look under it too
                            if uk == 'other': note = f'a {uc} fill'; break
                            if uk == 'unknown':
                                note = "a fill whose color couldn't be worked out"; break
                    if bg is None and note is None:
                        bg, note = sbg, sbg_note
                # the see-through fills over what was found, from the bottom up: the shapes
                # underneath, then the text box's own
                fills = layers[::-1] + ([fc] if kind == 'alpha' else [])
                over = lambda c: functools.reduce(lambda acc, f: blend(f, acc), fills, c)
                if fills and bg is not None:
                    bg = over(bg)
                # see-through fills over a picture: what's behind the text lies between the fills
                # laid over black and over white, so text that passes against both passes
                span = None
                if fills and note == 'a picture':
                    span = (over([0, 0, 0]), over([1, 1, 1]))
                if pixels:
                    if floor is not None:
                        floor = functools.reduce(lambda acc, f: blend(f, acc), lower[::-1], floor)
                    pixels, near = (picture_effects(pic[0], c, floor) if c else None
                                    for c in (pixels, near))
                    if fills:
                        pixels, near = ([over(c) for c in x or []] for x in (pixels, near))
                for para in body.iter(A + 'p'):
                    for r in para.iter(A + 'r', A + 'fld', M + 'r'):     # text, fields, equations
                        text = ''.join(t.text or '' for t in r.iter(A + 't', M + 't'))
                        if not text.strip(): continue
                        fg = run_color(r, para, body, el, scheme, inherited, cell[0] if cell else None)
                        if fg is None:            # counted, so "no failures" isn't read as "all checked"
                            unresolved[n] = unresolved.get(n, 0) + 1; continue
                        sz, bold = size_bold(r, para, inherited, body, cell[1] if cell else None)
                        eff = sz * scale
                        large = eff >= 18 or (bold and eff >= 14)
                        need = 3.0 if large and wcag_large else 4.5
                        # this run's own reading of what is behind it; the box's stays as it is
                        run_note, run_bg = note, bg
                        worst = None
                        if span is not None:
                            lo, hi = sorted(lum(c) for c in span)
                            if not lo <= lum(fg) <= hi:
                                worst = min(span, key=lambda c: ratio(fg, c))
                                if ratio(fg, worst) < need: worst = None   # the picture decides
                        large_note = ''
                        over = None                     # text over a picture, judged by its pixels
                        if run_note == 'a picture' and worst is None and pixels:
                            over = over_picture(fg, pixels, need, near)
                            if over[0] == 'mixed':
                                over, lo, hi = None, over[1], over[2]
                                run_note = f'a picture ({lo:.1f}:1 to {hi:.1f}:1 behind the text)'
                                if has_effects(pic[0]):
                                    run_note = (run_note[:-1] + ', estimated: the picture has '
                                                'an effect this can\'t follow)')
                        if run_note and worst is None and over is None:
                            key = ('note', run_note)
                            head, need_s, tex_note = f'not checked, text over {run_note}', '', ''
                        else:
                            if worst is not None: run_bg = worst
                            cr = ratio(fg, run_bg) if over is None else over[1]
                            if cr >= need and see_through(run_fill(r, para, body, inherited)):
                                clear.setdefault(n, text.strip()); continue   # fainter than this
                            if cr >= need and not show_all: continue
                            verdict = 'FAIL' if cr < need else 'ok'
                            if over is None:
                                key = (hexc(fg), hexc(run_bg), need)
                                head = f'{verdict} {cr:.2f}:1, text {hexc(fg)} on {hexc(run_bg)}'
                            else:
                                key = (hexc(fg), 'picture', need, round(cr, 1))
                                head = f'{verdict} {cr:.2f}:1, text {hexc(fg)} over a picture'
                            need_s = f' (needs {need:g}:1)'
                            if large and 3.0 <= cr < need:
                                large_note = ' [large text: passes WCAG\'s 3:1]'
                            tex_note = ' [average of a texture fill]' if tex else ''
                            if worst is not None:
                                tex_note = ' [at worst: a see-through fill over a picture]'
                            effects = ''
                            if over is not None and has_effects(pic[0]):
                                effects = (' (estimated: PowerPoint adds an effect to the picture '
                                           'that this can\'t follow)')
                            if over is not None and over[0] == 'fail':
                                short = f'{over[2]:.0%}'
                                tex_note = f' [{short} of the picture behind the text falls short]'
                            elif over is not None:
                                share = f'{1 - PICTURE_PASS:.0%}'
                                tex_note = f' [{share} or more of the picture behind it passes]'
                            if effects: tex_note = tex_note[:-1] + effects + ']'
                        e = found.setdefault(key, {'head': head, 'need': need_s, 'tex': tex_note,
                                                   'slides': [], 'kinds': {}})
                        if n not in e['slides']: e['slides'].append(n)
                        # kinds of text with this pair: where it's drawn, what it is, and whether
                        # it counts as large; for text that isn't measured, its color instead, so
                        # text that reads well can't stand for text that doesn't
                        kind_key = (where_drawn(epart, slide), role_of(el, cell),
                                    f', color {hexc(fg)}' if key[0] == 'note' else large_note)
                        # a run can be one letter (a heading in small caps): show its line instead
                        words = text.strip()
                        if len(words) < 3:
                            words = ''.join(t.text or '' for t in para.iter(A + 't', M + 't'))
                        g = e['kinds'].setdefault(kind_key, {'sizes': set(), 'slides': [],
                                                             'text': words.strip()[:40]})
                        g['sizes'].add((round(eff, 1), bold))
                        if n not in g['slides']: g['slides'].append(n)
    fails = 0
    on = lambda sl: f'slide{"s" if len(sl) > 1 else ""} {slide_ranges(sl, hidden)}'
    for key, e in sorted(found.items(), key=lambda kv: kv[1]['slides'][0]):
        fails += e['head'].startswith('FAIL')
        kinds = sorted(e['kinds'].items(), key=lambda kv: kv[1]['slides'][0])
        measured = key[0] != 'note'
        if len(kinds) == 1:
            (where, role, large_note), g = kinds[0]
            size = f', {size_range(g["sizes"])}' if measured else ''
            if not measured: large_note = ''                    # one color: nothing to tell apart
            drawn_from = ''
            if where != 'slide': drawn_from = f' [text on the {where}, shown on these slides]'
            notes = f'{e["need"]}{large_note}{e["tex"]}{drawn_from}'
            print(f'  {on(e["slides"])}: {e["head"]}{size}{notes}: {g["text"]!r}')
            continue
        # different kinds of text with the same pair: one line each, so one can't hide another
        print(f'  {on(e["slides"])}: {e["head"]}{e["need"]}{e["tex"]}, '
              f'in {len(kinds)} kinds of text:')
        for (where, role, large_note), g in kinds:
            what = f'{role}, {size_range(g["sizes"])}{large_note}' if measured else role + large_note
            shown = f'{what}: {on(g["slides"])}'
            if where != 'slide': shown = f'{what}, on the {where}, shown on {on(g["slides"])}'
            print(f'      {shown}: {g["text"]!r}')
    print(f'  {fails} failing color pair{"s" if fails != 1 else ""}' if fails else '  no contrast failures found')
    if unresolved:
        print(f'  not checked: {sum(unresolved.values())} run(s) of text whose color couldn\'t be worked out, on '
              f'{on(sorted(unresolved))}; check by eye')
    if clear:
        print(f'  not checked: see-through text on {on(sorted(clear))} (such as '
              f'{clear[min(clear)][:40]!r}); check by eye, or make the text solid')
    return fails


def size_range(sizes):
    '''Font sizes as the report gives them: '17.5 pt bold', or a range, '17.5 to 30 pt' ('bold' when
    every size is).'''
    pts = sorted({pt for pt, _ in sizes})
    bold = ' bold' if all(b for _, b in sizes) else ''
    return (f'{pts[0]:g} pt' if len(pts) == 1 else f'{pts[0]:g} to {pts[-1]:g} pt') + bold


def slide_ranges(nums, hidden=()):
    '''[8, 9, 10, 11, 73] -> '8-11, 73', followed by the hidden ones among them:
    '8-11, 73 (hidden: 9)'.'''
    out, start = [], None
    for i, v in enumerate(nums):
        if start is None: start = v
        if i + 1 == len(nums) or nums[i + 1] != v + 1:
            out.append(f'{start}' if start == v else f'{start}-{v}')
            start = None
    hid = [v for v in nums if v in hidden]
    return ', '.join(out) + (f' (hidden: {slide_ranges(hid)})' if hid else '')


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
