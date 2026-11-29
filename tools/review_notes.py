#!/usr/bin/env python3
'''
review_notes.py -- write, read and clear the review blocks in a deck's speaker notes.

The review loop (ai-assistant/review-loop.md): an assistant writes its findings into each slide's
notes, the instructor replies beside them, and the assistant reads the replies and carries them out.
This writes the blocks in that format and reads them back; deciding what the items say, and
carrying out the replies, are the assistant's.

This script has three main functions:
    write   a block on every slide, from a list of items (items.json)
    read    each item and what was decided, from the instructor's replies
    clear   remove the blocks, the requests and the [a] labels, as before shipping

Usage:
    python3 review_notes.py write deck.pptx items.json [-o out.pptx]
    python3 review_notes.py read deck.pptx [--json]
    python3 review_notes.py clear deck.pptx [-o out.pptx]

write and clear write a new file (-o, or <deck>_notes.pptx / <deck>_cleared.pptx), never over an
existing one, so the deck with the notes is kept as the record of the review.

write takes items.json:
  {"assistant": "CLAUDE", "date": "2026-11-05", "mode": "single-stage review",
   "first": "Next steps ... (written on slide 1, above its items)",
   "slides": {"3": {"open": [{"tag": "COLOR", "text": "the colored cells in [b] ...",
                               "default": "add higher or lower to those cells in the Word companion"}],
                    "done": [{"tag": "ALTTEXT", "text": "[a] The paper's Figure 1 ..."}]}}}
Slide numbers count from 1. Each main function's rules are in its docstring below.
'''
import argparse, copy, json, os, re, sys
from lxml import etree
from pptx import Presentation

HEADER_RE = re.compile(r'^=== A11Y NOTES \((.+?)\) ===\s*$')
REPLY_LINE = '--- your replies below this line (any OPEN or DONE items) ---'
REPLY_NONE = '--- your replies below this line ---'
INSTRUCTOR = '***'
LABEL_RE = re.compile(r'^\[[a-z]\d*\]\s*')
# XML namespaces. PresentationML (P): shape names (cNvPr) and the notes master's entry in
# presentation.xml. Relationships (R): how presentation.xml points at the notes master's part.
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
# DrawingML (A): the notes' paragraphs (a:p).
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'


# ---------------------------------------------------------------- notes text
def split_notes(text):
    '''(review block or '', the instructor's text). The block runs from its header to a *** line
    or the end; text before the header, or after ***, is the instructor's.'''
    lines = text.split('\n')
    h = next((i for i, l in enumerate(lines) if HEADER_RE.match(l.strip())), None)
    if h is None:
        return '', text.strip()
    end = next((i for i in range(h + 1, len(lines)) if lines[i].strip() == INSTRUCTOR), len(lines))
    mine = '\n'.join(lines[:h] + lines[end + 1:]).strip()
    return '\n'.join(lines[h:end]).strip(), mine


def render(n, spec, cfg):
    '''The block for slide n.'''
    who = cfg.get('assistant', 'ASSISTANT').upper()
    header = f'=== A11Y NOTES ({who.lower()}) ==='
    op, dn = spec.get('open', []), spec.get('done', [])
    first = cfg.get('first') if n == 1 else None
    if not op and not dn and not first:
        return f'{header}\nNO ACTION NEEDED\n\n{REPLY_NONE}'
    status = f'{cfg.get("mode", "review")} · {cfg.get("date", "")} · OPEN items need a reply; DONE items are already made, SKIP undoes one'
    parts = [header + '\n' + status]
    if first: parts.append(first.strip())
    k = 0; lines = []
    for it in op:
        k += 1
        lines.append(f'{k}. {it["tag"].upper()}: {it["text"]}' +
                     (f'\n   If no reply, {who} will {it["default"]}' if it.get('default') else ''))
    done = []
    for it in dn:
        k += 1
        done.append(f'{k}. {it["tag"].upper()}: {it["text"]}')
    parts.append('OPEN\n' + '\n\n'.join(lines) if op else 'OPEN: NO ACTION NEEDED')
    parts.append(REPLY_LINE + '\n' + f'OK / SKIP 2 / SKIP 2: reason / {who}: instruction' if op else REPLY_LINE)
    parts.append('---')
    parts.append('DONE\n' + '\n'.join(done) if done else 'DONE: NO ACTION TAKEN')
    return '\n\n'.join(parts)


ITEM_RE = re.compile(r'^(\d+)\.\s+([A-Z]+)[:,]\s*(.*)$')     # "2. ALTTEXT: ...", "1. ALTTEXT, your note: ..."
DEFAULT_RE = re.compile(r'^\s*If no reply, (\S+) will (.*)$')


def parse_block(block, who):
    '''Items [{n, section, tag, text, default}], reply lines, and the syntax line skipped.'''
    items, replies = [], []
    section, in_reply, cur = None, False, None
    for raw in block.split('\n')[1:]:
        line = raw.rstrip()
        s = line.strip()
        if s.startswith('--- your replies below this line'):
            in_reply = True; continue
        if in_reply:
            if s == '---':
                in_reply = False; continue
            if s and not s.startswith('OK / SKIP'):
                replies.append(s)
            continue
        if s in ('OPEN', 'OPEN: NO ACTION NEEDED'): section = 'OPEN'; continue
        if s in ('DONE', 'DONE: NO ACTION TAKEN'): section = 'DONE'; continue
        m = ITEM_RE.match(s)
        if m and section:
            cur = {'n': int(m.group(1)), 'section': section, 'tag': m.group(2), 'text': m.group(3), 'default': None}
            items.append(cur); continue
        d = DEFAULT_RE.match(line)
        if d and cur is not None:
            cur['default'] = d.group(2); continue
        if cur is not None and s:
            cur['text'] += ' ' + s
    for it in items:            # the earlier format: "... If no reply: Claude does this; ..." in the item's text
        m = re.search(r'\s*If no reply[,:]\s*(.*)$', it['text'])
        if it['default'] is None and m:
            it['default'] = m.group(1); it['text'] = it['text'][:m.start()]
    return items, replies


def decide(items, replies, who):
    '''Each item with its decision, and the reply lines that couldn't be read. A reply naming an
    item the slide doesn't have ("SKIP 3" with two items) is listed as unread, not dropped; an item
    given both OK and SKIP is decided as "conflicting replies: ask", and the two replies listed.'''
    numbers = {it['n'] for it in items}
    ok, skip, reasons, instr, slide_instr, unread = set(), set(), {}, {}, [], []
    said = {}                                  # item -> the reply lines that named it
    for r in replies:
        m = re.match(r'^(OK|SKIP)\b\s*([\d,\s]*)(?::\s*(.*))?$', r, re.I)
        w = re.match(rf'^{re.escape(who)}\s*(\d+)?\s*:\s*(.+)$', r, re.I)
        if m:
            named = {int(x) for x in re.findall(r'\d+', m.group(2))}
            if named - numbers:
                unread.append(f'{r}  (no item {", ".join(map(str, sorted(named - numbers)))} on this slide)')
                continue
            ns = named or numbers
            (ok if m.group(1).upper() == 'OK' else skip).update(ns)
            for x in ns: said.setdefault(x, []).append(r)
            if m.group(3):
                for x in ns: reasons[x] = m.group(3)
        elif w:
            if w.group(1) and int(w.group(1)) not in numbers:
                unread.append(f'{r}  (no item {w.group(1)} on this slide)')
            elif w.group(1): instr[int(w.group(1))] = w.group(2)
            else: slide_instr.append(w.group(2))
        else:
            unread.append(r)
    out = []
    for it in items:
        n = it['n']
        if n in ok and n in skip and n not in instr:
            d = 'conflicting replies: ask'
            unread.append(f'item {n} has both OK and SKIP: ' + ' | '.join(said[n]))
        elif n in instr: d = f'instruction: {instr[n]}'
        elif n in skip: d = ('declined' if it['section'] == 'OPEN' else 'undo') + (f' ({reasons[n]})' if n in reasons else '')
        elif n in ok: d = 'approved' + (f': {it["default"]}' if it['section'] == 'OPEN' and it['default'] else '')
        elif it['section'] == 'OPEN': d = f'no reply, the default: {it["default"]}' if it['default'] else 'no reply, and no default: ask'
        else: d = 'kept'
        out.append(dict(it, decision=d))
    return out, slide_instr, unread


def requests(mine, who):
    '''The instructor's requests to the assistant outside the blocks ("CLAUDE: read ... first").'''
    return [m.group(1).strip() for l in mine.split('\n') for m in [re.match(rf'^\s*{re.escape(who)}\s*:\s*(.+)$', l, re.I)] if m]


# ---------------------------------------------------------------- the deck
def instructor_paragraphs(tf):
    '''The notes' paragraphs outside the review block (the instructor's own), as copies of their
    XML, so their formatting (bold, links, colors) is kept; empty paragraphs at either end left
    out. Paragraph i of the text frame is line i of its text, so this matches split_notes().'''
    paras = list(tf.paragraphs)
    lines = [p.text for p in paras]
    h = next((i for i, l in enumerate(lines) if HEADER_RE.match(l.strip())), None)
    if h is None:
        keep = paras
    else:
        end = next((i for i in range(h + 1, len(lines)) if lines[i].strip() == INSTRUCTOR), len(lines))
        keep = paras[:h] + paras[end + 1:]
    while keep and not keep[0].text.strip():
        keep.pop(0)
    while keep and not keep[-1].text.strip():
        keep.pop()
    return keep


def set_notes(tf, text, paragraphs):
    '''Notes made of text (the block, written plainly) followed by the instructor's paragraphs,
    copied as they were.'''
    tf.text = text
    body = tf._txBody
    if not text:                           # no block: the instructor's paragraphs alone
        for p in body.findall('{%s}p' % A):
            body.remove(p)
    for p in paragraphs:
        body.append(copy.deepcopy(p._p))
    if not len(body.findall('{%s}p' % A)):
        tf.text = ''                       # a text frame needs one paragraph


def fix_notes_master(prs):
    '''python-pptx can leave a deck's notes master unlisted in presentation.xml when it creates
    the first notes slide, and PowerPoint then offers to repair the file: list it.'''
    pres = prs.part._element
    if pres.find('{%s}notesMasterIdLst' % P) is None:
        rids = [r.rId for r in prs.part.rels.values() if r.reltype.endswith('/notesMaster')]
        if rids:
            lst = etree.Element('{%s}notesMasterIdLst' % P)
            etree.SubElement(lst, '{%s}notesMasterId' % P).set('{%s}id' % R, rids[0])
            pres.find('{%s}sldMasterIdLst' % P).addnext(lst)


def out_path(deck, out, suffix):
    '''Where write or clear saves: out if given, else <deck><suffix>.pptx; never an existing file.'''
    out = out or os.path.splitext(deck)[0] + suffix + '.pptx'
    if os.path.exists(out):
        sys.exit(f'{out} exists; refusing to overwrite')
    return out


def write(deck, items_path, out):
    '''
    Primary function for write: a review block on every slide, from items.json, saved to a new file.
    Items for a slide the deck doesn't have stop it before anything is written.
    Every slide gets a block, one with nothing to review too ("NO ACTION NEEDED"), so there is
    always a place to reply. Items are numbered across both sections, OPEN first; the one reply area
    sits right after the OPEN items. A block already there is replaced. Anything else in the notes
    is the instructor's: it is kept, below a *** line, with its formatting, and never changed.
    Replies in a block being replaced aren't carried over (the input deck keeps them); the slides
    are named.
    '''
    cfg = json.load(open(items_path, encoding='utf-8'))
    prs = Presentation(deck)
    try:
        slides = {int(k): v for k, v in cfg.get('slides', {}).items()}
    except ValueError:
        sys.exit(f'{items_path}: slide numbers must be whole numbers: {sorted(cfg["slides"])}')
    outside = sorted(k for k in slides if not 1 <= k <= len(prs.slides))
    if outside:
        sys.exit(f'{items_path}: items for slide(s) {outside}, but the deck has slides 1 to {len(prs.slides)}; '
                 'nothing written')
    replied = []
    for n, s in enumerate(prs.slides, 1):
        had = s.has_notes_slide
        tf = s.notes_slide.notes_text_frame
        old_block, _ = split_notes(tf.text if had else '')
        if old_block and parse_block(old_block, '')[1]:
            replied.append(n)
        mine = instructor_paragraphs(tf) if had else []
        block = render(n, slides.get(n, {}), cfg)
        set_notes(tf, block + (f'\n\n{INSTRUCTOR}' if mine else ''), mine)
    fix_notes_master(prs)
    prs.save(out)
    n_open = sum(len(v.get('open', [])) for v in slides.values())
    print(f'wrote {out}: {len(prs.slides)} slides, {n_open} OPEN items on {sum(1 for v in slides.values() if v.get("open"))} slides')
    if replied:
        print(f'note: the blocks replaced on slide(s) {replied} had replies, not carried over; '
              f'read them in {os.path.basename(deck)} (review_notes.py read)')


def read(deck, as_json=False):
    '''
    Primary function for read: print, for each item, the decision. Reports only; does not change
    the file. An OPEN item with no reply takes its default; OK approves (one item, or every item on
    the slide with no number); SKIP declines an OPEN item or undoes a DONE one ("SKIP 2: reason"
    records why); "CLAUDE: instruction" (the assistant's name) asks for something else, for the
    slide or, as "CLAUDE 2: ...", for one item. A reply line it can't read is listed, not guessed
    at. Requests the instructor wrote outside the blocks ("CLAUDE: read the IV box first") are
    listed too. With as_json, the same as data.
    '''
    prs = Presentation(deck); report = []
    for n, s in enumerate(prs.slides, 1):
        text = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ''
        block, mine = split_notes(text)
        who = HEADER_RE.match(block.split('\n')[0]).group(1).upper() if block else 'CLAUDE'
        items, replies = parse_block(block, who) if block else ([], [])
        decided, slide_instr, unread = decide(items, replies, who)
        reqs = requests(mine, who)
        if decided or slide_instr or unread or reqs:
            report.append({'slide': n, 'items': decided, 'instructions': slide_instr, 'unread': unread, 'requests': reqs})
    if as_json:
        print(json.dumps(report, indent=1, ensure_ascii=False)); return
    for r in report:
        print(f'slide {r["slide"]}')
        for it in r['items']:
            print(f'  {it["n"]}. {it["section"]} {it["tag"]}: {it["decision"]}')
        for x in r['instructions']: print(f'  instruction for the slide: {x}')
        for x in r['unread']: print(f'  reply not understood: {x!r}')
        for x in r['requests']: print(f'  request in the instructor\'s notes: {x}')
    if not report: print('no review blocks or requests')


def clear(deck, out):
    '''
    Primary function for clear: remove every review block, the requests, and the [a] labels written
    into object names, as before shipping (screen readers read speaker notes), saved to a new file.
    The instructor's own notes stay, with their formatting.
    '''
    prs = Presentation(deck); blocks = reqs = labels = 0
    for s in prs.slides:
        if s.has_notes_slide:
            tf = s.notes_slide.notes_text_frame
            block, _ = split_notes(tf.text)
            who = HEADER_RE.match(block.split('\n')[0]).group(1) if block else 'CLAUDE'
            mine = instructor_paragraphs(tf)
            kept = [p for p in mine if not re.match(rf'^\s*{re.escape(who)}\s*:', p.text, re.I)]
            reqs += len(mine) - len(kept)
            if block or len(kept) != len(mine):
                set_notes(tf, '', kept)          # the instructor's paragraphs, formatting kept
                blocks += bool(block)
        for el in s._element.iter('{%s}cNvPr' % P):
            name = el.get('name') or ''
            if LABEL_RE.match(name):
                el.set('name', LABEL_RE.sub('', name)); labels += 1
    prs.save(out)
    print(f'wrote {out}: {blocks} review blocks, {reqs} requests, {labels} [a] labels removed')


def main():
    ap = argparse.ArgumentParser(description='Write, read and clear the review blocks in a deck\'s speaker notes.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    w = sub.add_parser('write', help='a review block on every slide, from items.json')
    w.add_argument('deck'); w.add_argument('items'); w.add_argument('-o', '--out')
    r = sub.add_parser('read', help='each item and what was decided')
    r.add_argument('deck'); r.add_argument('--json', action='store_true')
    c = sub.add_parser('clear', help='remove the blocks, requests and [a] labels, as before shipping')
    c.add_argument('deck'); c.add_argument('-o', '--out')
    a = ap.parse_args()
    if a.cmd == 'write': write(a.deck, a.items, out_path(a.deck, a.out, '_notes'))
    elif a.cmd == 'read': read(a.deck, a.json)
    else: clear(a.deck, out_path(a.deck, a.out, '_cleared'))


if __name__ == '__main__':
    main()
