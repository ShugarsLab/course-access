#!/usr/bin/env python3
'''
ooxml.py -- information about a .pptx file that is needed for many deck scripts.

Several scripts need the same facts about a deck: whether a shape is decorative, whether a slide is
hidden, where a shape sits on the slide, whether it hides what is drawn under it. This script
gathers that information into one place. It is a module for the other scripts; it has no command line.
The functions take lxml elements from a slide's XML (python-pptx's `shape._element`, `slide._element`)
unless they say otherwise:

    local(el)                 an element's tag without its namespace ('sp', 'grpSp')
    unwrap(el)                the shape inside an mc:AlternateContent (an equation's live branch)
    cnvpr(el)                 a shape's cNvPr: its id, name and description
    is_decorative(el)         the decorative flag, on a shape or on a cNvPr
    is_hidden(slide)          a hidden slide (left out of the exported PDF)
    is_placeholder(el)        a placeholder (title, body, ...) rather than a free shape
    get_slide(prs, n)         slide n of a python-pptx Presentation, counted from 1, or a clear error
    title_shape(slide)        a slide's title, also one its layout has no place for
    title_text(slide)         that title's words, an equation in it included, or ''
    walk(shapes)              every python-pptx shape, inside groups too
    unseen(slide)             the objects turned off in the Selection Pane
    take_off_unseen(slide)    remove those from an open slide, for a script that only reads it
    own_box(el)               a shape's box from its own transform, in its parent's coordinates
    to_slide(el, box)         that box placed on the slide, through the groups around the shape
    is_opaque(el)             whether a shape hides what is drawn under it

Two functions for any script that writes a file beside the decks it reads:

    same_file(a, b)           whether two paths name one file
    check_output(out, ins)    stop before writing out over one of the files read
'''
import os, sys

# XML namespaces. PresentationML (p): the slide's shape tree, shape names and ids (cNvPr), groups,
# placeholders, hidden slides. DrawingML (a): positions and sizes (xfrm), fills, text. Markup
# compatibility (mc): the wrapper holding an equation and its fallback picture. adec: the
# decorative flag. P, A and MC write a tag in full (P + 'cNvPr'); NS is for find() with prefixes.
NS = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
      'adec': 'http://schemas.microsoft.com/office/drawing/2017/decorative'}
P = '{%s}' % NS['p']
A = '{%s}' % NS['a']
MC = '{%s}' % NS['mc']
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'      # an equation's parts
DECORATIVE = '{%s}decorative' % NS['adec']

# XML booleans: an attribute may say true as "1" or "true", and false as "0" or "false".
TRUE = ('1', 'true')
FALSE = ('0', 'false')

# A fill at or above this opacity hides what is under it; below it, it is a wash.
OPAQUE = 0.90

# The ways a shape can be filled, as PowerPoint writes them (noFill and grpFill handled apart).
FILLS = ('solidFill', 'gradFill', 'blipFill', 'pattFill')


def local(el):
    '''An element's tag without its namespace ('sp', 'pic', 'grpSp').'''
    return el.tag.split('}')[-1] if isinstance(el.tag, str) else ''


def unwrap(el):
    '''The shape inside an mc:AlternateContent (the live branch, mc:Choice, else the fallback);
    any other element unchanged. None for an empty wrapper. A drawing made with a pen (contentPart)
    is its fallback, the picture of it.'''
    if local(el) != 'AlternateContent':
        return el
    for branch in (el.find(MC + 'Choice'), el.find(MC + 'Fallback')):
        if branch is not None and len(branch) and local(branch[0]) != 'contentPart':
            return branch[0]
    return None


def is_ink(el):
    '''Whether a picture stands for a drawing or handwriting made with PowerPoint's pen.'''
    up = el.getparent() if local(el) == 'pic' else None
    if up is None or local(up) != 'Fallback': return False
    live = up.getparent().find(MC + 'Choice')
    return live is not None and len(live) > 0 and local(live[0]) == 'contentPart'


def cnvpr(el):
    '''A shape's cNvPr (its id, name and description), or None. Takes a shape, group, picture,
    table frame or connector, or an mc:AlternateContent around one; a cNvPr is returned as is. For
    a pen drawing's picture, it is the drawing's own, which PowerPoint uses.'''
    if el is None:
        return None
    if local(el) == 'cNvPr':
        return el
    el = unwrap(el)
    if el is None:
        return None
    if is_ink(el):
        return next((c for c in el.getparent().getparent().find(MC + 'Choice').iter()
                     if local(c) == 'cNvPr'), el.find('.//' + P + 'cNvPr'))
    c = el.find('./*/' + P + 'cNvPr')          # the shape's own nv*Pr, not a piece inside a group
    return c if c is not None else el.find('.//' + P + 'cNvPr')


def is_decorative(el):
    '''Whether PowerPoint's decorative flag is set on a shape (or on a cNvPr given directly).
    The flag is an extension on the cNvPr: <a:extLst><a:ext><adec:decorative val="1"/>; "0" means
    explicitly not. A flag anywhere else (directly on the cNvPr) is ignored by PowerPoint, so it
    doesn't count here either: the shape then reads as undescribed.'''
    c = cnvpr(el)
    return c is not None and any(d.get('val') in TRUE
                                 for d in c.iterfind('./a:extLst/a:ext/adec:decorative', NS))


def is_hidden(slide):
    '''Whether a slide is hidden (show="0"). Takes a python-pptx slide or its p:sld element.'''
    el = getattr(slide, '_element', slide)
    return el.get('show') in FALSE


def is_placeholder(el):
    '''Whether a shape is a placeholder (a title, body or other slot from the layout).'''
    el = unwrap(el)
    return el is not None and el.find('./*/' + P + 'nvPr/' + P + 'ph') is not None


def get_slide(prs, n):
    '''Slide n of a python-pptx Presentation, counting from 1 as PowerPoint does. Anything else
    (0, a negative number, past the end) stops the script with a message, rather than letting
    Python count from the end and act on the wrong slide.'''
    count = len(prs.slides)
    if not isinstance(n, int) or isinstance(n, bool) or not 1 <= n <= count:
        raise SystemExit(f'no slide {n}: slides are numbered 1 to {count}')
    return prs.slides[n - 1]


def title_shape(slide):
    '''A python-pptx slide's title shape, or None. python-pptx finds a title by its place on the
    layout, so it misses one the layout has no place for (a Keynote export writes these), which
    PowerPoint still treats as the title. It also misses one that holds an equation, which
    PowerPoint keeps in a wrapper (unwrap()). One inside a group doesn't count, nor does an empty
    one.'''
    if slide.shapes.title is not None:
        return slide.shapes.title
    for sh in slide.shapes:
        ph = sh._element.find('./*/' + P + 'nvPr/' + P + 'ph')
        if ph is not None and ph.get('type') in ('title', 'ctrTitle') and sh.has_text_frame \
                and sh.text_frame.text.strip():
            return sh
    for wrapper in slide.shapes._spTree.findall(MC + 'AlternateContent'):
        el = unwrap(wrapper)
        ph = el.find('./*/' + P + 'nvPr/' + P + 'ph') if el is not None else None
        if ph is not None and ph.get('type') in ('title', 'ctrTitle') and local(el) == 'sp' \
                and any((t.text or '').strip() for t in el.iter() if local(t) == 't'):
            from pptx.shapes.shapetree import SlideShapeFactory
            return SlideShapeFactory(el, slide.shapes)
    return None


def title_text(slide, read=None):
    '''The words of a slide's title (title_shape()), or '' if it has none. An equation in it gives
    its characters, or what read makes of it: a function from an m:oMath to words.'''
    title = title_shape(slide)
    if title is None: return ''
    if title._element.find('.//' + M + 'oMath') is None: return title.text_frame.text
    read = read or (lambda om: ''.join(t.text or '' for t in om.iter(M + 't')))
    def said(el):
        if el.tag == M + 'oMath': return read(el)
        if el.tag == A + 't': return el.text or ''
        if el.tag == A + 'br': return ' '
        return ''.join(said(c) for c in el if isinstance(c.tag, str) and c.tag != MC + 'Fallback')
    return '\n'.join(said(p) for p in title._element.iter(A + 'p'))


def walk(shapes):
    '''Every python-pptx shape, descending into groups.'''
    for sh in shapes:
        yield sh
        if local(sh._element) == 'grpSp':
            yield from walk(sh.shapes)


def unseen(slide):
    '''The objects turned off in the Selection Pane (the eye beside each), which PowerPoint neither
    shows nor puts in the PDF, as elements of the slide's XML: an equation's wrapper, not the shape
    in it.'''
    tree, out = slide.shapes._spTree, []
    for c in tree.iter(P + 'cNvPr'):
        el = c.getparent().getparent()
        if c.get('hidden') not in TRUE or el is tree: continue
        if local(el.getparent()) in ('Choice', 'Fallback'): el = el.getparent().getparent()
        if not any(el is x for x in out): out.append(el)
    return out


def take_off_unseen(slide):
    '''Remove the unseen() objects from an open slide, for a script that reads the deck and doesn't
    save it. Returns their names.'''
    names = []
    for el in unseen(slide):
        names.append(cnvpr(el).get('name') or 'an object with no name')
        if el.getparent() is not None: el.getparent().remove(el)
    return names


def own_box(el):
    '''(x0, y0, x1, y1) in EMU from the shape's own transform, in the coordinates of whatever holds
    it (the slide, or a group's child coordinates; to_slide() places it on the slide). None for a
    shape with no transform of its own, such as a placeholder that takes its layout's position.'''
    el = unwrap(el)
    if el is None:
        return None
    for path in (P + 'spPr/' + A + 'xfrm', P + 'grpSpPr/' + A + 'xfrm', P + 'xfrm', './/' + A + 'xfrm'):
        xf = el.find(path)
        if xf is None:
            continue
        off, ext = xf.find(A + 'off'), xf.find(A + 'ext')
        if off is not None and ext is not None:
            x, y = int(off.get('x')), int(off.get('y'))
            return x, y, x + int(ext.get('cx')), y + int(ext.get('cy'))
    return None


def to_slide(el, box):
    '''A box in el's own coordinates, placed on the slide through the groups it sits in (each group
    maps its child extents, chOff/chExt, onto its own position, off/ext).'''
    x0, y0, x1, y1 = box
    anc = el.getparent()
    while anc is not None:
        if local(anc) == 'grpSp':
            g = anc.find(P + 'grpSpPr/' + A + 'xfrm')
            parts = [g.find(A + k) for k in ('off', 'ext', 'chOff', 'chExt')] if g is not None else [None]
            if None not in parts:
                off, ext, choff, chext = parts
                sx = int(ext.get('cx')) / int(chext.get('cx')) if int(chext.get('cx')) else 1
                sy = int(ext.get('cy')) / int(chext.get('cy')) if int(chext.get('cy')) else 1
                fx = lambda v: int(off.get('x')) + (v - int(choff.get('x'))) * sx
                fy = lambda v: int(off.get('y')) + (v - int(choff.get('y'))) * sy
                x0, x1, y0, y1 = fx(x0), fx(x1), fy(y0), fy(y1)
        anc = anc.getparent()
    return x0, y0, x1, y1


def _opacity(fill):
    '''A fill's opacity from 0 to 1: its color's alpha, or a picture fill's alphaModFix.'''
    a = fill.find('.//' + A + 'alpha')
    if a is not None:
        return int(a.get('val')) / 100000
    m = fill.find('.//' + A + 'alphaModFix')
    return int(m.get('amt', '100000')) / 100000 if m is not None else 1.0


def is_opaque(el):
    '''
    Whether a shape hides what is drawn under it:
      * a picture, unless made see-through (alphaModFix below OPAQUE);
      * a table or chart (a graphic frame);
      * a shape or group with a fill of its own at or above OPAQUE, or the fill of the group it
        sits in (grpFill), or, with no fill said, a theme fill (p:style's fillRef 1 to 3).
    A text box (noFill, or no fill and no theme fill) and an outline (a fill only on its line,
    a:ln, which is not a direct child of spPr) don't. A group is opaque only through its own fill;
    which of its pieces hide something is for the caller to ask piece by piece.
    '''
    el = unwrap(el)
    if el is None:
        return False
    tag = local(el)
    if tag == 'graphicFrame':
        return True
    if tag == 'pic':
        fill = el.find(P + 'blipFill')
        return fill is None or _opacity(fill) >= OPAQUE
    if tag not in ('sp', 'grpSp'):
        return False
    pr = el.find(P + ('grpSpPr' if tag == 'grpSp' else 'spPr'))
    for child in (pr if pr is not None else []):
        t = local(child)
        if t == 'noFill':
            return False
        if t == 'grpFill':
            grp = el.getparent()
            while grp is not None and local(grp) != 'grpSp':
                grp = grp.getparent()
            return grp is not None and is_opaque(grp)
        if t in FILLS:
            return _opacity(child) >= OPAQUE
    ref = el.find(P + 'style/' + A + 'fillRef')
    return ref is not None and ref.get('idx', '0') != '0'


def same_file(a, b):
    '''Whether two paths name one file: the same real path (a link or alias counts), or, for files
    that exist, the same file on disk (a hard link counts).'''
    if os.path.realpath(a) == os.path.realpath(b):
        return True
    return os.path.exists(a) and os.path.exists(b) and os.path.samefile(a, b)


def check_output(out, inputs):
    '''Stop the script, before anything is written, if out names one of the files it reads.'''
    for path in inputs:
        if same_file(out, path):
            sys.exit(f'{out} is {path}, which this script reads; choose another name for the '
                     'output')
