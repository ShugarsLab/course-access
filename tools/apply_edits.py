#!/usr/bin/env python3
'''
apply_edits.py -- make a list of edits to a deck in one pass, or none of them.

An assistant remediating a deck makes the same few kinds of edits on every slide: descriptions,
decorative flags, groups, titles, reading order, colors. This makes them from a list, with the
functions the other scripts use, so an assistant doesn't write its own script each time and the list
says what was done. It decides nothing: which picture is decorative, or what a figure is for, is
settled before the list is written.

Usage:
    python3 apply_edits.py lecture.pptx edits.json --dry-run       # what it would do
    python3 apply_edits.py lecture.pptx edits.json -o lecture_review.pptx

It writes a new file (-o, or <deck>_edited.pptx), never over an existing one. If any edit can't be
made, it says why for each and writes nothing, so a deck is never left half edited. Then it compares
the two decks, and lists any text that a picture or filled shape now covers or no longer covers,
and any text that changed without an edit that says so.

edits.json:
  {"title": "Week 8: Survey design", "language": "en-US",
   "slides": {"3": [{"do": "describe", "id": 99, "text": "A bar chart of ..."},
                    {"do": "decorative", "ids": [12, 13]},
                    {"do": "group", "ids": [5, 6, 9], "as": "scale", "name": "Rating scale",
                     "text": "A five-point scale ..."},
                    {"do": "text", "id": 7, "find": "Fundementals", "put": "Fundamentals",
                     "approved": "OK 1, slide 3"},
                    {"do": "color", "part": "text", "from": "9EA900", "to": "687000"},
                    {"do": "order", "ids": [2, 7, "scale", 99]}]}}

Slide numbers count from 1, hidden slides included, as PowerPoint shows them. Ids are the ones
`alt_audit.py` and the other tools print. The edits to a slide are made in the order given.

    describe     id, text              set a description; the shape stops being decorative
    decorative   ids                   mark decorative; a description stays in the file
    readable     ids                   take the decorative flag off
    group        ids, text or "decorative": true, name, as
                                       group pieces that have no build; later edits can use the
                                       name given in "as" where they would use an id
    ungroup      id                    dissolve a group ("drop_description": true if it has one)
    title        id                    make a text box the slide's title, keeping its look; it
                                       stops being decorative
    name         id, name              the name in the Selection Pane, such as "[a] Histogram"
    text         id, find, put, approved
                                       change words in place. "find" must be in the shape once.
                                       Words that stay keep their formatting; a change that
                                       runs across a change of formatting or a link is refused.
                                       "approved" names the reply where the instructor agreed,
                                       such as "OK 2, slide 7", or gives it in their own words:
                                       'reply 2, slide 7: "make it 45"'. A reply that hasn't
                                       come is refused. It can't tell whether the reply is real
    color        part (text or fill), from, to, ids
                                       change one color, as contrast.py prints it, to another; on
                                       the whole slide without "ids"
    box          id, left, top, width, height
                                       move or resize an object, in points; any of the four
    order        ids                   the reading order: every object read on the slide, in order.
                                       A decorative background stays behind what is drawn over it,
                                       and a decorative cover stays over what it hides.
                                       It must be the last edit

What it doesn't do: equations, tables made from pictures, builds, or speaker notes
(`review_notes.py` writes those). Text in a chart or diagram isn't changed, nor are
colors in a table.
'''
import argparse, copy, json, os, re, sys
from lxml import etree
from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import contrast, decorate, group, make_title, ooxml, order
from ooxml import A, P, local

EMU = 12700             # one point

# Each edit: the fields it needs, and the ones it may have.
FIELDS = {'describe': ({'id', 'text'}, set()),
          'decorative': ({'ids'}, set()),
          'readable': ({'ids'}, set()),
          'group': ({'ids'}, {'text', 'decorative', 'name', 'as'}),
          'ungroup': ({'id'}, {'drop_description'}),
          'title': ({'id'}, set()),
          'name': ({'id', 'name'}, set()),
          'text': ({'id', 'find', 'put', 'approved'}, set()),
          'color': ({'part', 'from', 'to'}, {'ids'}),
          'box': ({'id'}, {'left', 'top', 'width', 'height'}),
          'order': ({'ids'}, set())}


# An "approved" that names a yes and where it is: "OK 2, slide 7", or the instructor's own words
# after "reply": 'reply 2, slide 7: "make it 45"'. A yes that is still to come isn't one.
A_YES = re.compile(r'\W*(?:ok(?:ay)?|yes|reply)\b.*(?:\d|\bchat\b)', re.I | re.S)
NOT_YET = re.compile(r'\b(?:pending|waiting|await\w*|not yet|no reply|unanswered|assumed'
                     r'|default)\b', re.I)


class CantEdit(Exception):
    '''An edit that can't be made, with the reason.'''


def look_of(t):
    '''The formatting and link of the run a piece of text is in, to compare two.'''
    props = t.getparent().find(A + 'rPr')
    if props is None: return ''
    props = copy.deepcopy(props)
    for name in ('lang', 'altLang', 'dirty', 'err', 'smtClean'): props.attrib.pop(name, None)
    props.tail = None
    return etree.tostring(props, method='c14n') if len(props) or props.attrib else ''


class SlideEditor:
    '''Makes the edits to one slide, in memory. ids are given as numbers, or as the name an earlier
    group edit gave itself with "as".'''
    def __init__(self, slide):
        self.slide, self.names, self.new_text, self.warnings = slide, {}, set(), []

    def real(self, i):
        return str(self.names.get(i, i))

    def props(self, i):
        '''Every cNvPr with an id: one, or two for an equation or a pen drawing (its fallback has it
        too; the drawing's own comes last). The slide itself has an id too, and isn't an object to
        edit.'''
        tree = self.slide.shapes._spTree
        found = [c for c in sorted(tree.iter(), key=lambda c: c.tag != P + 'cNvPr')
                 if local(c) == 'cNvPr' and c.get('id') == self.real(i)
                 and c.getparent().getparent() is not tree]
        if not found: raise CantEdit(f'no object with id {i}')
        return found

    def shape(self, i):
        '''The element with an id, inside groups too.'''
        return self.props(i)[0].getparent().getparent()

    def describe(self, id, text):
        if not text.strip(): raise CantEdit('the description is empty; use "decorative" to skip it')
        el = self.shape(id)
        if any(local(a) == 'grpSp' and (ooxml.cnvpr(a).get('descr') or ooxml.is_decorative(a))
               for a in el.iterancestors()):
            raise CantEdit(f'{id} is in a group whose description or flag covers it')
        for c in self.props(id):
            decorate._set_flag(c, False)
            c.set('descr', text)

    def decorative(self, ids):
        for i in ids:
            el = self.shape(i)
            if order._kind(el) == 'title': raise CantEdit(f'{i} is the slide\'s title')
            for c in self.props(i): decorate._set_flag(c, True)

    def readable(self, ids):
        for i in ids:
            for c in self.props(i): decorate._set_flag(c, False)

    def group(self, ids, text=None, decorative=False, name='Group', **rest):
        if bool(text) == bool(decorative):
            raise CantEdit('a group needs "text", its description, or "decorative": true, not both')
        for i in ids: self.shape(i)
        made = group.group_in(self.slide, [self.real(i) for i in ids], alt=text, name=name,
                              decorative=decorative)
        if rest.get('as'): self.names[rest['as']] = made[0]

    def ungroup(self, id, drop_description=False):
        if local(self.shape(id)) != 'grpSp': raise CantEdit(f'{id} is not a group')
        group.ungroup_in(self.slide, self.real(id), drop_description=drop_description)

    def title(self, id):
        if make_title.has_title(self.slide): raise CantEdit('the slide already has a title')
        el = self.shape(id)
        if not make_title.eligible(el):
            raise CantEdit(f'{id} can\'t be the title: use a text box directly on the slide')
        for c in self.props(id): decorate._set_flag(c, False)
        self.warnings += make_title.convert(self.slide, el)[1]

    def name(self, id, name):
        for c in self.props(id): c.set('name', name)

    def text(self, id, find, put, approved):
        said = approved.split('"')[0]           # not the instructor's own words, in quotes
        if not A_YES.match(approved) or NOT_YET.search(said):
            raise CantEdit(f'"approved" is {approved!r}; it names the reply where the instructor '
                           'agreed, such as "OK 2, slide 7", or "reply 2, slide 7:" and their '
                           'words')
        if not find: raise CantEdit('"find" is empty')
        found = []
        for ap in self.shape(id).iter(A + 'p'):
            runs = [t for t in ap.iter(A + 't')]
            whole = ''.join(t.text or '' for t in runs)
            found += [(runs, at) for at in range(len(whole)) if whole.startswith(find, at)]
        if len(found) != 1: raise CantEdit(f'{find!r} is in {id} {len(found)} times, not once')
        runs, at = found[0]
        # only what differs changes, so the words that stay keep their own runs
        same = len(os.path.commonprefix([find, put]))
        rest = len(os.path.commonprefix([find[same:][::-1], put[same:][::-1]]))
        start, end, put = at + same, at + len(find) - rest, put[same:len(put) - rest]
        if start == end and not put: raise CantEdit('"put" is the same as "find"')
        touched, k = [], 0                      # (run, where in it the change starts and ends)
        for t in runs:
            size = len(t.text or '')
            a, b = max(start - k, 0), min(end - k, size)
            if a < b or start == end and 0 < start - k <= size or start == end == k == 0 and size:
                touched.append((t, a, max(a, b)))
            k += size
        if len({look_of(t) for t, _, _ in touched}) > 1:
            raise CantEdit(f'changing {find!r} would run across a change of formatting or a link; '
                           'make one edit for each part, or change it in PowerPoint')
        if any(local(t.getparent()) == 'fld' for t, _, _ in touched):
            raise CantEdit('that is a field, such as a slide number, which PowerPoint fills in')
        for i, (t, a, b) in enumerate(touched):
            t.text = t.text[:a] + ('' if i else put) + t.text[b:]
        self.new_text.add(self.real(id))

    def color(self, part, to, ids=None, **rest):
        old, new = (str(c).lstrip('#').upper() for c in (rest['from'], to))
        if any(len(c) != 6 or set(c) - set('0123456789ABCDEF') for c in (old, new)):
            raise CantEdit('colors are six digits, as contrast.py prints them: "9EA900"')
        if part not in ('text', 'fill'): raise CantEdit('"part" is "text" or "fill"')
        scheme = contrast.theme_colors(self.slide)
        within = None if ids is None else [self.shape(i) for i in ids]
        n = 0
        for el in self.slide.shapes._spTree.iter(P + 'sp'):
            if within is not None and not any(el is w or w in el.iterancestors() for w in within):
                continue
            n += (self._text_color if part == 'text' else self._fill)(el, scheme, old, new)
        if not n: raise CantEdit(f'no {part} is {old} there')

    def _text_color(self, el, scheme, old, new):
        body, n = el.find(P + 'txBody'), 0
        if body is None: return 0
        inherited = contrast.styles_for(el, self.slide)
        for para in body.iter(A + 'p'):
            for r in list(para.iter(A + 'r', A + 'fld', ooxml.M + 'r')):       # equations too
                c = contrast.run_color(r, para, body, el, scheme, inherited)
                if not (r.findtext(A + 't') or r.findtext(ooxml.M + 't') or '').strip(): continue
                if c is None or contrast.hexc(c) != old: continue
                pr = r.find(A + 'rPr')
                if pr is None:
                    pr = r.makeelement(A + 'rPr', {})
                    r.insert(1 if r.find(ooxml.M + 'rPr') is not None else 0, pr)
                self._solid(pr, new, make_title.RPR_ORDER)
                n += 1
        return n

    def _fill(self, el, scheme, old, new):
        pr = el.find(P + 'spPr')
        kind, value = contrast.shape_fill(el, scheme, None, self.slide.part, self.slide)
        alpha = None
        if kind == 'alpha': value, alpha = value
        if kind not in ('solid', 'alpha') or value is None or contrast.hexc(value) != old: return 0
        self._solid(pr, new, make_title.SPPR_ORDER, alpha)
        return 1

    @staticmethod
    def _solid(parent, new, schema, alpha=None):
        '''Give an element one solid color in place of its fill, as see-through as before.'''
        for tag in make_title.FILLS:
            for child in parent.findall(A + tag): parent.remove(child)
        fill = parent.makeelement(A + 'solidFill', {})
        c = fill.makeelement(A + 'srgbClr', {'val': new}); fill.append(c)
        if alpha is not None:
            c.append(c.makeelement(A + 'alpha', {'val': str(round(alpha * 100000))}))
        make_title.insert(parent, fill, schema)

    def box(self, id, **sides):
        if not sides: raise CantEdit('"box" needs left, top, width or height')
        el = self.shape(id)
        if any(local(a) == 'grpSp' for a in el.iterancestors()):
            raise CantEdit(f'{id} is inside a group; move the group, or resize it by hand')
        path = {'grpSp': P + 'grpSpPr/' + A + 'xfrm',
                'graphicFrame': P + 'xfrm'}.get(local(el), P + 'spPr/' + A + 'xfrm')
        xf = el.find(path)
        if xf is None:
            raise CantEdit(f'{id} takes its place from the layout; move it in PowerPoint')
        for side, value in sides.items():
            tag, at = {'left': ('off', 'x'), 'top': ('off', 'y'),
                       'width': ('ext', 'cx'), 'height': ('ext', 'cy')}[side]
            if tag == 'ext' and value <= 0: raise CantEdit(f'"{side}" has to be more than 0')
            xf.find(A + tag).set(at, str(round(value * EMU)))

    def order(self, ids):
        '''Put the objects read on the slide in this order, in the places they now fill. A
        decorative object that something was drawn over stays behind it, and one that hides
        something stays over it.'''
        tree, wanted = self.slide.shapes._spTree, [self.real(i) for i in ids]
        was = order.objects(self.slide)
        read = [el for el in was if not ooxml.is_decorative(el)]
        known = {ooxml.cnvpr(el).get('id'): el for el in read}
        if len(set(wanted)) != len(wanted): raise CantEdit('an id is listed twice')
        unknown = [i for i in wanted if i not in known]
        missing = [f'{k} ({order._kind(el)})' for k, el in known.items() if k not in wanted]
        if unknown:
            raise CantEdit('not read directly on the slide (decorative, in a group, or not there): '
                           + ', '.join(unknown))
        if missing:
            raise CantEdit(f'left out: {", ".join(missing)}; list every object that is read')
        slots = []
        for el in read:                         # hold each place with a marker, then fill it
            marker = tree.makeelement('place', {})
            tree.replace(el, marker); slots.append(marker)
        before = {id(el): k for k, el in enumerate(was)}
        for marker, i in zip(slots, wanted): tree.replace(marker, known[i])
        for back in [el for el in was if ooxml.is_decorative(el)]:
            now = order.objects(self.slide)
            over = [el for el in now[:now.index(back)] if not ooxml.is_decorative(el)
                    and before[id(el)] > before[id(back)] and self._overlap(el, back)]
            if over: over[0].addprevious(back)
        covers = [el for el in was if ooxml.is_decorative(el) and self._hides(el)]
        for cover in covers:
            now = order.objects(self.slide)
            under = [el for el in now[now.index(cover) + 1:] if not ooxml.is_decorative(el)
                     and before[id(el)] < before[id(cover)] and self._overlap(el, cover)]
            if under: under[-1].addnext(cover)
        now = {id(el): k for k, el in enumerate(order.objects(self.slide))}
        for deco in covers:
            for el in read:
                if (before[id(el)] < before[id(deco)]) != (now[id(el)] < now[id(deco)]) \
                        and self._overlap(el, deco):
                    raise CantEdit(f'{ooxml.cnvpr(deco).get("id")} is over one object and under '
                                   'another, and this order can\'t keep both; set it in PowerPoint')

    def _hides(self, el):
        '''Whether an object can hide what is under it: a picture or a filled shape, or a group with
        one in it. An arrow or an outline can't.'''
        scheme, part = contrast.theme_colors(self.slide), self.slide.part
        return any(order._kind(x) == 'picture'
                   or contrast.shape_fill(x, scheme, above, p, self.slide)[0] not in (None, 'none')
                   for x, above, p in contrast.drawn(self.slide.shapes._spTree, scheme, part)
                   if x is el or el in x.iterancestors())

    def _overlap(self, a, b):
        a, b = (contrast.box(ooxml.unwrap(el), self.slide) for el in (a, b))
        if a is None or b is None: return True          # its place isn't known: keep the order
        return (a[0] < b[0] + b[2] and b[0] < a[0] + a[2]
                and a[1] < b[1] + b[3] and b[1] < a[1] + a[3])


def bad_values(e):
    '''The fields of an edit that hold the wrong kind of thing: [(field, what it should be)].'''
    an_id = lambda x: isinstance(x, (int, str)) and not isinstance(x, bool) and str(x).strip()
    out = []
    for name, x in e.items():
        if name == 'ids' and not (isinstance(x, list) and x and all(map(an_id, x))):
            out.append((name, f'{x!r}, not a list of ids, such as [6, 7]'))
        elif name == 'id' and not an_id(x): out.append((name, f'{x!r}, not an id'))
        elif name in ('decorative', 'drop_description') and not isinstance(x, bool):
            out.append((name, f'{x!r}, not true or false'))
        elif name in ('left', 'top', 'width', 'height') and (
                isinstance(x, bool) or not isinstance(x, (int, float))):
            out.append((name, f'{x!r}, not a number'))
        elif name in ('text', 'find', 'put', 'approved', 'name', 'as', 'part', 'from', 'to') \
                and not isinstance(x, str):
            out.append((name, f'{x!r}, not words in quotes'))
    return out


def check_list(edits, count):
    '''What is wrong with the list itself, before any edit is tried: [(where, problem)].'''
    wrong = []
    if not isinstance(edits, dict) or not isinstance(edits.get('slides', {}), dict):
        return [('the list', 'it is {"slides": {"3": [edit, ...]}}; see the top of this script')]
    for key in edits:
        if key not in ('title', 'language', 'slides'):
            wrong.append(('the list', f'unknown: "{key}"'))
    for n, todo in edits.get('slides', {}).items():
        if not n.isdigit() or not 1 <= int(n) <= count:
            wrong.append((f'slide {n}', f'the slides are 1 to {count}')); continue
        if not isinstance(todo, list) or not all(isinstance(e, dict) for e in todo):
            wrong.append((f'slide {n}', 'its edits go in a list: [{"do": ...}, ...]')); continue
        for k, e in enumerate(todo, 1):
            where, do = f'slide {n}, edit {k}', e.get('do')
            if do not in FIELDS:
                wrong.append((where, f'"do" is {do!r}; it can be {", ".join(FIELDS)}')); continue
            need, may = FIELDS[do]
            have = set(e) - {'do'}
            if need - have: wrong.append((where, f'{do} needs {", ".join(sorted(need - have))}'))
            if have - need - may:
                wrong.append((where, f'{do} has no {", ".join(sorted(have - need - may))}'))
            wrong += [(where, f'"{name}" is {what}') for name, what in bad_values(e)]
            if do == 'order' and k != len(todo):
                wrong.append((where, 'order must be the last edit'))
    return wrong


def apply(prs, edits):
    '''
    Primary function: make every edit in memory. Returns ([(slide, what was done)], [(where, why
    not)], {slide: ids whose text changed}). With anything in the second list, don't save.
    '''
    wrong = check_list(edits, len(prs.slides))
    if wrong: return [], wrong, {}
    done, retyped = [], {}
    for key in ('title', 'language'):
        if key in edits:
            setattr(prs.core_properties, key, edits[key])
            done.append((0, f'{key}: {edits[key]}'))
    for n, todo in sorted(edits.get('slides', {}).items(), key=lambda x: int(x[0])):
        editor = SlideEditor(ooxml.get_slide(prs, int(n)))
        for k, e in enumerate(todo, 1):
            fields = {key: v for key, v in e.items() if key != 'do'}
            try:
                getattr(editor, e['do'])(**fields)
            except (CantEdit, SystemExit) as err:       # group.py stops with SystemExit
                wrong.append((f'slide {n}, edit {k} ({e["do"]})', str(err)))
                break                                   # later edits may depend on this one
            done.append((int(n), say(e)))
        done += [(int(n), f'check: {w}') for w in editor.warnings]
        wrong += [(f'slide {n}', 'its title would be decorative, so it wouldn\'t be read')
                  for el in order.objects(editor.slide)
                  if order._kind(el) == 'title' and ooxml.is_decorative(el)]
        retyped[int(n)] = editor.new_text
    return done, wrong, retyped


def say(e):
    '''One edit in a few words, for the report.'''
    ids = ', '.join(map(str, e['ids'])) if 'ids' in e else e.get('id')
    more = {'describe': lambda: f'{e["text"][:70]!r}',
            'group': lambda: 'decorative' if e.get('decorative') else f'{e.get("text", "")[:70]!r}',
            'text': lambda: f'{e["find"]!r} -> {e["put"]!r} (approved: {e["approved"]})',
            'color': lambda: f'{e["part"]} {e["from"]} -> {e["to"]}',
            'name': lambda: e['name'],
            'box': lambda: ', '.join(f'{k} {v}' for k, v in e.items() if k not in ('do', 'id'))}
    parts = (e['do'], ids, more.get(e['do'], lambda: None)())
    return ' '.join(str(x) for x in parts if x is not None)


def words(slide):
    '''{shape id: its text} for every shape with text, inside groups too.'''
    out = {}
    for sp in slide.shapes._spTree.iter(P + 'sp', P + 'graphicFrame'):
        text = '\n'.join(''.join(t.text or '' for t in p.iter(A + 't')) for p in sp.iter(A + 'p'))
        if text.strip(): out[ooxml.cnvpr(sp).get('id')] = text
    return out


def compare(before, after, retyped):
    '''What to look at afterward: text now covered, and text changed with no text edit behind it.'''
    look = [f'slide {n}: {what} now covers about {share:.0%} of {text[:40]!r}'
            for n, text, what, share in order.covered(before, after)]
    look += [f'slide {n}: {what} covered {text[:40]!r}, and doesn\'t now'
             for n, text, what, share in order.covered(after, before)]
    for n, (a, b) in enumerate(zip(Presentation(before).slides, Presentation(after).slides), 1):
        a, b = words(a), words(b)
        look += [f'slide {n}: the text of {i} changed, and no "text" edit says so'
                 for i in sorted(set(a) | set(b)) if a.get(i) != b.get(i)
                 and i not in retyped.get(n, ())]
    return look


def main():
    ap = argparse.ArgumentParser(description='Make a list of edits to a deck in one pass.')
    ap.add_argument('deck')
    ap.add_argument('edits', help='the list (edits.json)')
    ap.add_argument('-o', '--out', help='the file to write (default <deck>_edited.pptx)')
    ap.add_argument('--dry-run', action='store_true', help='say what it would do; write nothing')
    a = ap.parse_args()
    out = a.out or os.path.splitext(a.deck)[0] + '_edited.pptx'
    ooxml.check_output(out, [a.deck, a.edits])
    if not a.dry_run and os.path.exists(out): sys.exit(f'{out} exists; refusing to overwrite')
    try:
        with open(a.edits, encoding='utf-8') as fh: edits = json.load(fh)
    except ValueError as err:
        sys.exit(f'{a.edits} isn\'t a list this can read: {err}')
    prs = Presentation(a.deck)
    done, wrong, retyped = apply(prs, edits)
    for n, what in done: print(f'slide {n:>3}  {what}' if n else f'deck       {what}')
    if wrong:
        print(f'\n{len(wrong)} edit(s) can\'t be made; nothing written:')
        for where, why in wrong: print(f'  {where}: {why}')
        sys.exit(1)
    if a.dry_run or not done:
        print(f'\n{len(done)} edit(s) to make; nothing written'); return
    prs.save(out)
    print(f'\nwrote {out}: {len(done)} edit(s)')
    look = compare(a.deck, out, retyped)
    if look: print('Look at these slides:\n  ' + '\n  '.join(look))
    print('Next: check_deck.py, and a render beside the untouched deck.')


if __name__ == '__main__':
    main()
