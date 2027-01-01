'''headings.py -- the document's headings:
    section headings from repeated agenda slides (agenda_items, agenda_plan)
    the title slide's lines (is_title_slide, front_matter)
    each slide's numbered heading (slide_heading)'''
import difflib, re
import ooxml
from . import context as ctx
from .common import clean_text, clean_title, is_decorative, local, ph_info, q, stats_inc, unwrap
from .text import _lvl_ppr, _ph_match, para_level

def agenda_items(slide, emphasis=False):
    '''An agenda slide's items: (level, text), or (level, text, bold) with emphasis.'''
    items = []
    for sh in slide.shapes:
        if not sh.has_text_frame or sh == ooxml.title_shape(slide): continue
        for para in sh.text_frame.paragraphs:
            t = ''.join(r.text for r in para.runs).strip()
            if t: items.append((para.level, t, is_bold(para._p, sh._element, slide)) if emphasis else (para.level, t))
    return items

def _bold_rpr(rpr):
    '''True or False if this run property says bold or not (b, or the typeface's name), None if
    it says neither.'''
    if rpr is None: return None
    if rpr.get('b') is not None: return rpr.get('b') in ('1', 'true')
    lat = rpr.find(q('a', 'latin'))
    if lat is not None and lat.get('typeface'): return 'bold' in lat.get('typeface').lower()
    return None

def inherited_bold(ap, sp, slide):
    '''Whether a run that says nothing about bold is bold by inheritance: the list style of its
    box, then the layout's and master's placeholder, then the master's text styles (Keynote sets
    the agenda's current item this way: the others in "Barlow Regular", it in the default bold).'''
    if sp is None or slide is None: return False
    lvl = para_level(ap)
    tb = sp.find(q('p', 'txBody'))
    chain = [_lvl_ppr(tb.find(q('a', 'lstStyle')) if tb is not None else None, lvl)]
    layout = slide.slide_layout; master = layout.slide_master
    styles = master._element.find('.//' + q('p', 'txStyles'))
    ph = sp.find('.//' + q('p', 'ph'))
    if ph is None:
        chain.append(_lvl_ppr(styles.find(q('p', 'otherStyle')) if styles is not None else None, lvl))
    else:
        typ, idx = ph.get('type', 'body'), ph.get('idx')
        lay_ph = _ph_match(layout._element, typ, idx, True)
        if lay_ph is None: lay_ph = _ph_match(layout._element, typ, idx, False)
        for base in (lay_ph, _ph_match(master._element, 'body' if typ in ('obj', 'body') else typ, None, False)):
            btb = base.find(q('p', 'txBody')) if base is not None else None
            chain.append(_lvl_ppr(btb.find(q('a', 'lstStyle')) if btb is not None else None, lvl))
        chain.append(_lvl_ppr(styles.find(q('p', 'bodyStyle')) if styles is not None else None, lvl))
    for ppr in chain:
        v = _bold_rpr(ppr.find(q('a', 'defRPr')) if ppr is not None else None)
        if v is not None: return v
    return False

def is_bold(ap, sp=None, slide=None):
    '''Whether a paragraph is set in bold, on any run: b="1", or a bold typeface (Keynote's way),
    on the run, the paragraph's default, or (with sp, the paragraph's shape) by inheritance.'''
    para_default = _bold_rpr(ap.find(q('a', 'pPr') + '/' + q('a', 'defRPr')))
    for r_ in ap.findall(q('a', 'r')):
        v = _bold_rpr(r_.find(q('a', 'rPr')))
        if v is None: v = para_default
        if v is None and sp is not None and (''.join(t.text or '' for t in r_.iter(q('a', 't')))).strip():
            v = inherited_bold(ap, sp, slide)
        if v: return True
    return bool(para_default) and not ap.findall(q('a', 'r'))   # runs that all say otherwise win

def norm_title(t): return re.sub(r'[^a-z0-9]+', ' ', t.lower()).strip()

def same_words(t):
    '''A title as compared to tell whether two are the same: only spaces, and a mark at the end that
    changes nothing (a colon, a period, an ellipsis), don't count. Case, signs, numbers and Greek
    letters do: "p < 0.05" and "p > 0.05" are two titles.'''
    return re.sub(r'\s*(?:[:.\u2026]+)$', '', ' '.join(t.split()))

def close_titles(a, b):
    a, b = norm_title(a), norm_title(b)
    return bool(a and b) and (a in b or b in a or difflib.SequenceMatcher(None, a, b).ratio() >= 0.8)

def agenda_plan(slides, agendas):
    '''Classify agenda slides and infer section headings from their items. Return a mapping from
    slide index to (kind, section_name), plus an optional 'early' entry: (slide index, name, other
    names) for a section listed before the first section-opening agenda. The kinds are:
        'first'     the opening agenda
        'section'   opens the section named
        'intro'     followed straight away by another agenda (it introduces a part with sections
                    of its own)
        'closing'   no slides after it

    How a section is found: a later agenda sets the item it opens in bold. An item bold on every
    such agenda (the part they all belong to) doesn't count. Of the items newly bold since the
    agenda before, the shallowest names the section; when an item and its sub-items are all bold,
    that's the item. With nothing in bold, sections are taken in order from the deepest items of
    the first such agenda. A section listed before the first one opened, and not itself a slide's
    title, goes above the first slide after the opening agenda whose title isn't an agenda item.'''
    plan = {}
    if len(agendas) < 2: return plan
    items = {i: agenda_items(slides[i], emphasis=True) for i in agendas}
    for i in agendas:
        later = [j for j in range(i + 1, len(slides)) if j not in agendas]
        kind = ('first' if i == agendas[0] else 'closing' if not later
                else 'intro' if i + 1 in agendas else 'section')
        plan[i] = [kind, None]
    sec = [i for i in agendas if plan[i][0] == 'section']
    if not sec: return {i: tuple(v) for i, v in plan.items()}
    bold = {i: {k for k, it in enumerate(items[i]) if it[2]} for i in sec}
    const = set.intersection(*bold.values()) if len(sec) > 1 else set()
    first = items[sec[0]]
    deepest = max((l for l, _, _ in first), default=0)          # an agenda slide with no list: no fallback names
    fallback = [t for l, t, _ in first if l == deepest]
    prev, name, first_k = set(), None, None
    for n_sec, i in enumerate(sec):
        b = bold[i] - const
        new = b - prev
        if new:                              # the shallowest item newly in bold
            # a bare part label ("Part 2:") names no section: the item under it does
            named = {k for k in new if not re.fullmatch(r'(?i)\s*part\s+\S+?[:.]?\s*', items[i][k][1])} or new
            k = min(named, key=lambda k: (items[i][k][0], k)); name = items[i][k][1]
            if n_sec == 0: first_k = k
        elif not b:                          # nothing in bold: the next section in order
            name = fallback[n_sec] if n_sec < len(fallback) else None
        plan[i][1] = name; prev = b          # the same items in bold: the same section again
    out = {i: tuple(v) for i, v in plan.items()}
    if first_k is not None:                  # sections listed before the first one opened
        lvl = first[first_k][0]
        sibs = []
        for k in range(first_k - 1, -1, -1):
            if first[k][0] < lvl: break
            if first[k][0] == lvl: sibs.insert(0, first[k][1])
        between = [j for j in range(agendas[0] + 1, sec[0]) if j not in agendas]
        titles = {j: ooxml.title_text(slides[j]) for j in between}
        named = {v[1] for v in out.values()}
        sibs = [t for t in sibs if t not in named and not any(close_titles(t, tt) for tt in titles.values())]
        if sibs:
            listed = [t for a in (agendas[0], sec[0]) for _, t, _ in items[a]]
            at = next((j for j in between if not any(close_titles(titles[j], t) for t in listed)), None)
            out['early'] = (at, sibs[0], sibs[1:])
    return out

def is_title_slide(s):
    '''A title slide: its layout is Title or Title Slide, or it has a centered title or subtitle
    placeholder ("Title Only" and "Title and Content" are ordinary slides).'''
    if s.slide_layout.name.lower().strip() in ('title', 'title slide'): return True
    return any(ph.get('type') in ('ctrTitle', 'subTitle') for ph in s._element.iter(q('p', 'ph')))

def join_lines(lines):
    '''A text box's lines as one line: joined with commas, but a line ending in a colon runs on
    into the next ("Stat 101:" and "Data, Models, and Society").'''
    out = ''
    for l in lines:
        if not out: out = l
        elif out.rstrip().endswith(':'): out = out.rstrip() + ' ' + l
        else: out += ', ' + l
    return out

def plain_boxes(s):
    '''The title slide's text boxes up to the first with an equation in it. That one and any after it
    are written like another slide's, in order, since only plain text goes in the front matter.'''
    out, shapes = [], {sh._element: sh for sh in s.shapes}
    for child in s.shapes._spTree:          # one with a live equation isn't in s.shapes
        el = unwrap(child)
        if el is None or local(el) not in ('sp', 'grpSp'): continue
        title = local(el) == 'sp' and (ph_info(el) or ('', ''))[0] in ('title', 'ctrTitle')
        math = el.find('.//' + q('m', 'oMath')) is not None
        if math and not title and not is_decorative(el): break
        if el in shapes and shapes[el].has_text_frame: out.append(shapes[el])
    return out

def title_slide_lines(s, skip=None):
    '''[[line, ...] per text shape] on the title slide, in reading order, decorative skipped.'''
    out = []
    for sh in plain_boxes(s):
        if not sh.has_text_frame or is_decorative(sh._element) or sh._element is skip: continue
        lines = [' '.join(p.text.split()) for p in sh.text_frame.paragraphs]
        lines = [l for l in lines if l]
        if lines: out.append(lines)
    return out

def front_matter(s, title, skip=None, keep_all=False):
    '''Course name, instructor and pronouns from the title slide, under the document title, one
    line per text box. A line the title already says is left out, unless keep_all (under the
    title slide's own heading, which lists everything on the slide).'''
    nt = norm_title(title)
    for lines in title_slide_lines(s, skip):
        keep = [clean_text(l, colons=False if keep_all else None) for l in lines if norm_title(l) and (keep_all or norm_title(l) not in nt)]
        if keep:
            ctx.notes.doc.add_paragraph(join_lines(keep)); stats_inc('title page lines')

# ------------------------------------------------------------------ slide headings
def slide_heading(first, last, title):
    '''A slide's heading: "Slide 37: <title as on the slide>" (SLIDE_HEADING_FMT), or for a build,
    "Slides 37 to 40: <title>" (BUILD_HEADING_FMT). Every slide gets one when SLIDE_HEADINGS is
    on. BUILD_RANGES and BUILD_JOIN decide which slides share one (SlideWriter.join_build).'''
    t = clean_title(title)
    fmt = ctx.S.BUILD_HEADING_FMT if last != first else ctx.S.SLIDE_HEADING_FMT
    h = fmt.format(n=first, first=first, last=last, title=t)
    if not t: h = re.sub(r'[\s:.,;-]+$', '', h)          # "Slide 12" for a slide with no title
    return h
