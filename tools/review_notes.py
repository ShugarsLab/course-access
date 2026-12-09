#!/usr/bin/env python3
'''
review_notes.py -- write, read and clear the review blocks in a deck's speaker notes.

The review loop (ai-assistant/review-loop.md): an assistant writes its findings into each slide's
notes, the instructor replies beside them, and the assistant reads the replies and carries them out.
This script writes and reads the review blocks. The assistant prepares the items and carries out 
the instructor's replies.

This script has three main functions:
    write   a block on every slide, from a list of items (items.json)
    read    each item and what was decided, from the instructor's replies
    clear   remove the blocks, the requests and the [a] labels, as before shipping

Usage:
    python3 review_notes.py write deck.pptx items.json [-o out.pptx]
    python3 review_notes.py read deck.pptx [--json]
    python3 review_notes.py clear deck.pptx [-o out.pptx] [--handled]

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
    reply = f'OK / SKIP # / SKIP #: reason / {who}: your request'
    parts.append(REPLY_LINE + '\n' + reply if op else REPLY_LINE)
    parts.append('---')
    parts.append('DONE\n' + '\n'.join(done) if done else 'DONE: NO ACTION TAKEN')
    return '\n\n'.join(parts)


# The reply line as write() puts it under the reply marker, and as earlier versions did; only an
# exact copy is skipped when reading, so a line filled in where it stands is read as a reply.
SYNTAX_RE = re.compile(r'^OK / SKIP # / SKIP #: reason / [A-Z]+: your request$'
                       r'|^OK / SKIP 2 / SKIP 2: reason / [A-Z]+: instruction$')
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
            if s and not SYNTAX_RE.match(s):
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
    return items, replies


BARE_RE = re.compile(r'^(OK|SKIP)\s*((?:[#\d\s,]|\band\b)*)\.?$', re.I)
PLACEHOLDER_RE = re.compile(r'^your request\W*$', re.I)


NUMBERS = r'#?\s*\d+(?:\s*(?:,|and|&)\s*#?\s*\d+)*'      # 2; #2; 1, 2; 1 and 2


def targets(reply, who):
    '''The item numbers a reply with words names, all of them: after OK, SKIP or the assistant's
    name anywhere in it ("SKIP 1 and 2: keep them", "OK 1, SKIP 2: keep it", "CLAUDE 2: ..."), after
    "#", "item" or "for" ("items 1 and 3", "for 2"), and at its start ("2: ..."). Numbers inside the
    text itself ("change 190.1 to 190") don't count.'''
    pats = [rf'\b(?:OK|SKIP|{re.escape(who)})\b\s*,?\s*(?:items?\s+)?({NUMBERS})',
            rf'#\s*({NUMBERS})', rf'^({NUMBERS})\s*[:)]',
            rf'\b(?:items?|for|number|no\.)\s+({NUMBERS})']
    return {int(n) for p in pats for m in re.findall(p, reply, re.I) for n in re.findall(r'\d+', m)}


def decide(items, replies, who, requests_=()):
    '''Each item with its decision; the replies for the whole slide, to read; and the reply lines
    that couldn't be placed. The script decides only bare replies: OK and SKIP, with item numbers or
    none (every item), "SKIP #2" too, and several on one line ("OK 1, SKIP 2"). Any reply with words
    or other signs ("SKIP 1 please add a description", "SKIP 2: not needed", "CLAUDE 1: shorten
    it", "OK / SKIP 2" left from the reply line) is passed on, whole, as a reply to read for the
    items it names, and their default is withheld: the assistant reads it and acts on it, or asks.
    A reply with words that names no item is for the slide's only item, or, with several, for the
    whole slide, whose items are then all held. So is a reply naming an item the slide doesn't have,
    a number left as "#", and a request the instructor wrote outside the block (requests_). The
    reply line's request placeholder copied as it is ("CLAUDE: your request") is listed, not read
    as a request. An item given both OK and SKIP is decided as "conflicting replies: ask".'''
    numbers = {it['n'] for it in items}
    ok, skip, to_read, slide_replies, unread = set(), set(), {}, [], []
    said = {}                                  # item -> the bare reply lines that named it
    hold = False                               # a reply on the slide whose target isn't clear
    for r, outside in [(r, False) for r in replies] + [(q, True) for q in requests_]:
        body = re.sub(rf'^{re.escape(who)}\s*#?\s*\d*\s*[:,]\s*', '', r, flags=re.I)
        if PLACEHOLDER_RE.match(body):
            unread.append(f'{r}  (the placeholder, not a request)'); continue
        # several bare replies on one line, each starting with OK or SKIP: "OK 1, SKIP 2"
        parts = re.split(r'[,;]\s*(?=(?:OK|SKIP)\b)', r, flags=re.I)
        parts = [x.strip() for x in parts if x.strip()]
        if outside: parts = [r]
        bare = [BARE_RE.match(x) for x in parts]
        if all(bare) and not outside:
            for x, m in zip(parts, bare):
                if '#' in m.group(2) and not re.search(r'\d', m.group(2)):
                    unread.append(f'{x}  (# with no item number)'); hold = True; continue
                named = {int(n) for n in re.findall(r'\d+', m.group(2))}
                if named - numbers:
                    missing = ', '.join(map(str, sorted(named - numbers)))
                    unread.append(f'{x}  (no item {missing} on this slide)'); hold = True; continue
                for n in named or numbers:
                    (ok if m.group(1).upper() == 'OK' else skip).add(n)
                    said.setdefault(n, []).append(x)
            continue
        named = targets(r, who)
        # an OK or SKIP with no number is for every item ("OK / SKIP 2" left from the reply line)
        unnumbered = re.search(r'\b(?:OK|SKIP)\b(?!\s*,?\s*(?:items?\s+)?#?\s*\d)', r, re.I)
        if unnumbered and len(numbers) > 1: named = set()
        if named - numbers:
            missing = ', '.join(map(str, sorted(named - numbers)))
            unread.append(f'{r}  (no item {missing} on this slide)'); hold = True; continue
        if not named and len(numbers) == 1: named = set(numbers)
        if not named:
            slide_replies.append(r); hold = True; continue
        for n in named: to_read.setdefault(n, []).append(r)
    out = []
    for it in items:
        n = it['n']
        if n in to_read:
            d = 'reply to read: ' + ' | '.join(to_read[n]) + ' (default withheld)'
        elif hold:
            d = 'held: a reply on this slide to read'
            if it['section'] == 'OPEN': d += ' (default withheld)'
        elif n in ok and n in skip:
            d = 'conflicting replies: ask'
            unread.append(f'item {n} has both OK and SKIP: ' + ' | '.join(said[n]))
        elif n in skip: d = 'declined' if it['section'] == 'OPEN' else 'undo'
        elif n in ok: d = 'approved' + (f': {it["default"]}' if it['section'] == 'OPEN' and it['default'] else '')
        elif it['section'] == 'OPEN': d = f'no reply, the default: {it["default"]}' if it['default'] else 'no reply, and no default: ask'
        else: d = 'kept'
        out.append(dict(it, decision=d))
    return out, slide_replies, unread


def pending(decided, slide_replies, unread):
    '''Whether a slide still has replies for the assistant: one to read, a held item, a reply that
    couldn't be placed, or conflicting replies.'''
    return bool(slide_replies or unread or any(
        it['decision'].startswith(('reply to read', 'held', 'conflicting')) for it in decided))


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
    with open(items_path, encoding='utf-8') as fh: cfg = json.load(fh)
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
    the slide with no number); SKIP declines an OPEN item or undoes a DONE one ("SKIP #2" is
    read as "SKIP 2"). A reply with words is passed on to read, with the item's default
    withheld, and a reply whose target isn't clear holds the slide (see decide()). Requests the
    instructor wrote outside the blocks ("CLAUDE: read the IV box first") are listed, and hold the
    items they name too. It ends by naming the slides with replies still to read. With as_json, the
    same as data, each slide with "pending".
    '''
    prs = Presentation(deck); report = []
    for n, s in enumerate(prs.slides, 1):
        text = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ''
        block, mine = split_notes(text)
        who = HEADER_RE.match(block.split('\n')[0]).group(1).upper() if block else 'CLAUDE'
        items, replies = parse_block(block, who) if block else ([], [])
        reqs = requests(mine, who)
        decided, slide_replies, unread = decide(items, replies, who, reqs)
        if decided or slide_replies or unread or reqs:
            report.append({'slide': n, 'items': decided, 'replies': slide_replies, 'unread': unread,
                           'requests': reqs, 'pending': pending(decided, slide_replies, unread)})
    if as_json:
        print(json.dumps(report, indent=1, ensure_ascii=False)); return
    for r in report:
        print(f'slide {r["slide"]}')
        for it in r['items']:
            print(f'  {it["n"]}. {it["section"]} {it["tag"]}: {it["decision"]}')
        for x in r['replies']: print(f'  reply for the slide, to read: {x}')
        for x in r['unread']: print(f'  reply not placed: {x!r}')
        for x in r['requests']: print(f'  request in the instructor\'s notes: {x}')
    if not report: print('no review blocks or requests')
    waiting = [r['slide'] for r in report if r['pending']]
    if waiting:
        print(f'replies to read on slide(s) {", ".join(map(str, waiting))}: read them in the notes '
              'and carry them out, or ask, before applying any default there')


def clear(deck, out, handled=False):
    '''
    Primary function for clear: remove every review block, the requests, and the [a] labels written
    into object names, as before shipping (screen readers read speaker notes), saved to a new file.
    The instructor's own notes stay, with their formatting. It refuses, writing nothing, while a
    slide still has a reply to read (read() names them), so a reply isn't lost before it is carried
    out; once the assistant has carried them out or asked about them, handled clears anyway.
    '''
    prs = Presentation(deck); blocks = reqs = labels = 0
    waiting = []
    for n, s in enumerate(prs.slides, 1):
        text = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ''
        block, mine = split_notes(text)
        who = HEADER_RE.match(block.split('\n')[0]).group(1).upper() if block else 'CLAUDE'
        items, replies = parse_block(block, who) if block else ([], [])
        if pending(*decide(items, replies, who, requests(mine, who))): waiting.append(n)
    if waiting and not handled:
        sys.exit(f'replies still to read on slide(s) {", ".join(map(str, waiting))} '
                 '(review_notes.py read); carry them out or ask, then clear with --handled; '
                 'nothing written')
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
    c.add_argument('--handled', action='store_true',
                   help='clear although slides have replies to read: they have been carried out')
    a = ap.parse_args()
    if a.cmd == 'write': write(a.deck, a.items, out_path(a.deck, a.out, '_notes'))
    elif a.cmd == 'read': read(a.deck, a.json)
    else: clear(a.deck, out_path(a.deck, a.out, '_cleared'), a.handled)


if __name__ == '__main__':
    main()
