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
    clear   remove the blocks and the [a] labels, as before shipping; list requests left

Usage:
    python3 review_notes.py write deck.pptx items.json [-o out.pptx] [--sent sent.pptx] [--handled]
    python3 review_notes.py read deck.pptx [--sent sent.pptx] [--json]
    python3 review_notes.py clear deck.pptx [-o out.pptx] [--sent sent.pptx] [--handled]

--sent names the copy that went to the instructor. read, clear and write then compare the blocks
that come back with the blocks sent, slide by slide (slides are matched by their ID, so a slide
moved since keeps its items): a line edited inside an item, or text typed at the end of one, is a
reply; a block that is missing, an item that is gone, a slide added or deleted are listed to ask
about. Without --sent, a slide with no block, in a deck whose other slides have one, is listed too.

write and clear write a new file (-o, or <deck>_notes.pptx / <deck>_cleared.pptx), never over an
existing one, so the deck with the notes is kept as the record of the review.

write takes items.json:
  {"assistant": "CLAUDE", "date": "2026-11-05", "mode": "single-stage review",
   "first": "Next steps ... (written on slide 1, above its items)",
   "slides": {"3": {"open": [{"tag": "COLOR", "text": "the colored cells in [b] ...",
                               "default": "add higher or lower to those cells in the companion"},
                              {"tag": "CONTENT", "text": "the bullet says 50, the table 51",
                               "proposed": "change 50 to 51", "default": "keep 50"}],
                    "done": [{"tag": "ALTTEXT", "text": "[a] The paper's Figure 1 ..."}]}}}
Slide numbers count from 1. Every OPEN item needs a "default", the action taken if there is no
reply; write refuses an items.json without one. An item whose default isn't the change it
recommends (a correction, whose default keeps the original; a sentence for the Word companion only,
whose default adds nothing) also gives "proposed", the action OK approves; without it, OK approves
the default, so write refuses an item whose text says "If OK ... will" and gives none. Each main
function's rules are in its docstring below.
'''
import argparse, copy, json, os, re, sys
from lxml import etree
from pptx import Presentation

HEADER_RE = re.compile(r'^=== A11Y NOTES \((.+?)\) ===\s*$')
# The reply marker: the instructor types on the blank line under it, up to the --- line.
REPLY_LINE = '--- reply below: OK / SKIP # / #: your comment or request ---'
REPLY_NONE = '--- reply below with any request for this slide ---'
# The start of every reply marker, this version's and earlier ones'.
MARKERS = ('--- reply below', '--- your replies below this line')
LEGEND = 'OPEN: your decision; no reply means the default. DONE: already made; SKIP # undoes it.'
LEGEND_DONE = 'NO ACTION NEEDED. DONE: already made; SKIP # undoes it.'
# On slide 1 when it has no OPEN item of its own: the next steps under it are something to do.
LEGEND_FIRST = 'DONE: already made; SKIP # undoes it.'
# Names a reply or request may address the assistant by, besides the block's own: the instructor
# may know the assistant by another name (a block signed CHATGPT, a reply typed to Codex).
NAMES = ('ASSISTANT', 'CLAUDE', 'CHATGPT', 'CODEX', 'GEMINI', 'COPILOT')
INSTRUCTOR = '***'
LABEL_RE = re.compile(r'^\[[a-z]{1,2}\d*\]\s*')
# XML namespaces. PresentationML (P): shape names (cNvPr) and the notes master's entry in
# presentation.xml. Relationships (R): how presentation.xml points at the notes master's part.
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
# DrawingML (A): the notes' paragraphs (a:p).
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'


# ---------------------------------------------------------------- notes text
def names_re(who):
    '''A regular expression for the block's own name or any of NAMES.'''
    names = sorted({n for n in (who.upper(), *NAMES) if n}, key=len, reverse=True)
    return '(?:' + '|'.join(re.escape(n) for n in names) + ')'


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


# A *** line that was changed: other asterisks alone on a line, or text run onto it.
CHANGED_LINE_RE = re.compile(r'^\*[\s*]*$|^\*\*')
BOUNDARY = ('the *** line above the instructor\'s own notes is gone or changed, so their notes '
            'can\'t be told from replies: put it back, on a line of its own')


def boundary_lost(text, sent=None):
    '''Whether the *** line that keeps the instructor's notes out of the review block is gone or
    changed ("**", "****", "***Remind them"), so the block would run on over those notes. With
    sent, the slide's notes in the copy sent, a line deleted whole is noticed too: the copy sent
    had one, and there is text below the items that wasn't in the block sent, or the first line of
    the instructor's notes is now in the block, or the notes have fewer *** lines than were sent
    (theirs can have some too, and which one is gone can't be told once they are edited).'''
    lines = [l.strip() for l in re.split(r'[\n\x0b]', split_notes(text)[0])]
    sent_block, sent_mine = split_notes(sent or '')
    first = next((norm(l) for l in sent_mine.split('\n') if l.strip()), None)
    dividers = lambda t: sum(l.strip() == INSTRUCTOR for l in (t or '').split('\n'))
    if lines[0] and dividers(sent) > max(dividers(text), 1): return True
    if first and lines[0]:              # their notes had a *** of their own, and ours is gone
        mine = {norm(l) for l in split_notes(text)[1].split('\n')}
        if first in {norm(l) for l in lines} and first not in mine \
                and first not in {norm(l) for l in sent_block.split('\n')}: return True
    if not lines[0] or any(l.strip() == INSTRUCTOR for l in text.split('\n')): return False
    block, mine = split_notes(sent or '')
    if block and not mine: return False                  # the copy sent had no notes to keep apart
    end = max((i for i, l in enumerate(lines) if l == '---'), default=0)
    below = [l for l in lines[end + 1:] if l]            # below the reply area, where *** would be
    if any(CHANGED_LINE_RE.match(l) for l in below): return True
    known = {norm(l) for l in block.split('\n')}
    return bool(block) and any(norm(l) not in known for l in below)


def render(n, spec, cfg):
    '''The block for slide n: a header; the date and a line saying what OPEN and DONE mean; the
    OPEN items; the reply marker with a blank line under it, then ---; the DONE items. Each item is
    one line, its default the next, so read() can tell a line the instructor typed among them.'''
    who = cfg.get('assistant', 'ASSISTANT').upper()
    header = f'=== A11Y NOTES ({who.lower()}) ==='
    op, dn = spec.get('open', []), spec.get('done', [])
    first = cfg.get('first') if n == 1 else None
    if not op and not dn and not first:
        return f'{header}\nNO ACTION NEEDED\n\n{REPLY_NONE}\n\n---'
    mode, date = cfg.get('mode', 'review'), cfg.get('date', '')
    label = 'review' if mode in ('review', 'single-stage review') else mode
    legend = LEGEND if op else LEGEND_FIRST if first else LEGEND_DONE
    top = [header, f'{label} · {date}' if date else label, legend]
    parts = ['\n'.join(top)]
    if first: parts.append(first.strip())
    one_line = lambda t: re.sub(r'\s*\n\s*', ' ', t.strip())
    k = 0; lines = []
    for it in op:
        k += 1
        default = one_line(it.get('default') or '')
        proposed = one_line(it.get('proposed') or '')
        lines.append(f'{k}. {it["tag"].upper()}: {one_line(it["text"])}' +
                     (f'\n   If OK, {who} will {proposed}' if proposed else '') +
                     (f'\n   If no reply, {who} will {default}' if default else ''))
    done = []
    for it in dn:
        k += 1
        done.append(f'{k}. {it["tag"].upper()}: {one_line(it["text"])}')
    if op: parts.append('OPEN\n' + '\n\n'.join(lines))
    parts.append(REPLY_LINE)
    parts.append('---')
    parts.append('DONE\n' + '\n'.join(done) if done else 'DONE: NO ACTION TAKEN')
    return '\n\n'.join(parts)


# The reply line earlier versions put under the reply marker (this one has it in the marker); only
# an exact copy is skipped when reading, so a line filled in where it stands is read as a reply.
SYNTAX_RE = re.compile(r'^OK / SKIP # / SKIP #: reason / [A-Z]+: your request$'
                       r'|^OK / SKIP 2 / SKIP 2: reason / [A-Z]+: instruction$'
                       r'|^OK / SKIP # / #: your comment or request$')
ITEM_RE = re.compile(r'^(\d+)\.\s+([A-Z]+)[:,]\s*(.*)$')     # "2. ALTTEXT: ...", "1. ALTTEXT, your note: ..."
DEFAULT_RE = re.compile(r'^\s*If no reply, (\S+) will (.*)$')
PROPOSED_RE = re.compile(r'^\s*If OK, (\S+) will (.*)$')


def parse_block(block, who):
    '''Items [{n, section, tag, text, proposed, default}] and the instructor's reply lines. Replies
    are the lines under the reply marker, up to the --- line; anything typed on the marker line
    after its closing ---, or inside it; any other line among the items, a reply to the item above
    (among()), since render() writes each item on one line and its other lines below it; and any
    line typed below the reply area's closing ---, which is a reply for the whole slide, even on a
    slide with no items. An exact copy of an earlier version's reply line is skipped. Blocks in earlier
    versions' format are read too.'''
    items, replies = [], []
    section, in_reply, cur, below = None, False, None, False
    for raw in block.split('\n')[1:]:
        line = raw.rstrip()
        s = line.strip()
        if s.startswith(MARKERS):
            in_reply = True
            if s.startswith(MARKERS[0]):         # text typed after the marker's closing ---
                end = s.find('---', 3)
                rest = s[end + 3:].strip() if end >= 0 else ''
                line = s[:end + 3] if end >= 0 else s
                if line not in (REPLY_LINE, REPLY_NONE):        # an answer typed inside it
                    replies.append(f'(typed into the reply line) {line}')
                if rest: replies.append(rest)
            continue
        if in_reply:
            if s == '---':                       # below it, a line is for the whole slide
                in_reply, below, cur = False, True, None; continue
            if s and not SYNTAX_RE.match(s):
                replies.append(s)
            continue
        if s in ('OPEN', 'OPEN: NO ACTION NEEDED'): section = 'OPEN'; cur = None; continue
        if s in ('DONE', 'DONE: NO ACTION TAKEN'): section = 'DONE'; cur = None; continue
        m = ITEM_RE.match(s)
        if m and section and m.group(2) not in ('OK', 'SKIP'):       # "1. OK, 2. SKIP" is a reply
            cur = {'n': int(m.group(1)), 'section': section, 'tag': m.group(2), 'text': m.group(3),
                   'proposed': None, 'default': None}
            items.append(cur); continue
        o = PROPOSED_RE.match(line)
        if o and cur is not None and cur['proposed'] is None and cur['default'] is None:
            cur['proposed'] = o.group(2); continue
        d = DEFAULT_RE.match(line)
        if d and cur is not None and cur['default'] is None:
            cur['default'] = d.group(2); continue
        if s and (section or below):            # typed among the items by the instructor
            replies.append(among(s, cur['n'], who) if cur else s)
    return items, replies


# The lines render() may write above the items, longest first, so each is matched whole.
LEGENDS = sorted((LEGEND, LEGEND_DONE, LEGEND_FIRST, 'NO ACTION NEEDED'), key=len, reverse=True)


def typed_above(block, sent_block='', next_steps=False):
    '''What the instructor typed above the items, or above the reply marker on a slide with nothing
    open: replies for the whole slide, which parse_block() doesn't see. With sent_block, the same
    block in the copy sent, that is every line there that wasn't sent. Without it, it is any line
    or part of a line that render() doesn't write; next_steps says the block is the first slide's,
    whose next steps can't be told from a reply, so there only text typed on the line above them,
    or higher, counts. A block in an earlier version's format, with none of LEGENDS, gives
    nothing.'''
    def top(text):
        lines = []
        for l in re.split(r'[\n\x0b]', text)[1:]:
            if re.match(r'(?:OPEN|DONE)$|OPEN: NO ACTION NEEDED$', l.strip()) \
                    or l.strip().startswith(MARKERS):
                break
            if l.strip(): lines.append(l.strip())
        return lines
    lines = top(block)
    if sent_block:
        was = {norm(l) for l in top(sent_block)}
        return [l for l in lines if norm(l) not in was]
    at, legend = next(((i, g) for i, l in enumerate(lines) for g in LEGENDS if l.startswith(g)),
                      (None, None))
    if at is None: return []
    # above the line that says what to do there is one more, the kind of review and its date,
    # except on a slide with nothing to review
    typed = lines[:at] if legend == 'NO ACTION NEEDED' else lines[1:at]
    typed.append(lines[at][len(legend):].strip())
    if legend != LEGEND_FIRST and not next_steps: typed += lines[at + 1:]
    return [t for t in typed if t]


class Placed(str):
    '''A reply already placed on one item (its number in item), so decide() doesn't look for item
    numbers in its words ("leave the pause for 2 seconds" under item 1 is about item 1).'''
    def __new__(cls, text, item):
        obj = super().__new__(cls, text); obj.item = item; return obj


def among(line, n, who):
    '''A line the instructor typed under item n, as a reply naming it: OK or SKIP alone becomes
    "OK n" or "SKIP n"; a line that starts by naming an item ("SKIP 2", "2. OK", "2: keep it", "#2",
    "CLAUDE 2: ...") stays as it is; anything else becomes "n: line", placed on item n.'''
    line = number_first(line)
    m = BARE_RE.match(line)
    if m and not re.search(r'\d', m.group(2)): return f'{m.group(1)} {n}'
    if re.match(rf'^(?:(?:OK|SKIP|{names_re(who)})\b\s*,?\s*(?:items?\s+)?#?\s*\d|#\s*\d'
                rf'|\d+\s*[:)]|\d+\s*\.?\s*(?:OK|SKIP)\b|items?\s+\d)', line, re.I):
        return line
    return Placed(f'{n}: {line}', n)


# A bare reply: OK or SKIP, alone or with a finished list of item numbers ("OK 1, 2, and #3").
BARE_RE = re.compile(r'^(OK|SKIP)\s*((?:,?\s*#?\s*\d+(?:(?:\s*,\s*and\b|\s*,|\s*\band\b|\s)\s*'
                     r'#?\s*\d+)*)?)\s*\.?$', re.I)
# The same with the number first, as the notes number their items: "1. OK", "2: SKIP", "3 OK".
NUMBER_FIRST_RE = re.compile(r'^#?\s*(\d+)\s*[.:)]?\s*(OK|SKIP)\.?$', re.I)
# The same signs, finished or not ("OK and", "OK 1, #", "OK 1,"): one that isn't a bare reply was
# left unfinished, and is never acted on.
STARTED_RE = re.compile(r'^(?:OK|SKIP)\s*(?:[#\d\s,&]|\band\b)*\.?$', re.I)
# An item's text that says what OK will do ("If OK, I'll add ..."), which belongs in "proposed".
OK_IN_TEXT_RE = re.compile(r'\bif OK\b.*(?:\bwill\b|[\'\u2019]ll\b)', re.I)
PLACEHOLDER_RE = re.compile(r'^(?:#\s*:?\s*)?(?:your (?:comment or )?request'
                            r'|any request for this slide)\W*$', re.I)


def number_first(line):
    '''A line of bare replies that each start with their number ("1. OK, 2: SKIP") as "OK 1, SKIP
    2"; any other line unchanged. "1, 2 OK" stays as typed, since it doesn't say whether 1 is meant
    too, and so does an unfinished "1. OK,".'''
    found = [NUMBER_FIRST_RE.match(x.strip()) for x in re.split(r'[,;]', line)]
    if not all(found): return line
    return ', '.join(f'{m.group(2).upper()} {m.group(1)}' for m in found)


NUMBERS = r'#?\s*\d+(?:\s*(?:,|and|&)\s*#?\s*\d+)*'      # 2; #2; 1, 2; 1 and 2


def targets(reply, who):
    '''The item numbers a reply with words names, all of them: after OK, SKIP or the assistant's
    name anywhere in it ("SKIP 1 and 2: keep them", "OK 1, SKIP 2: keep it", "CLAUDE 2: ..."), after
    "#", "item" or "for" ("items 1 and 3", "for 2"), at its start ("2: ..."), and before an OK or
    SKIP ("1. OK, 2. keep it"). Numbers inside the text itself ("change 190.1 to 190") don't
    count.'''
    pats = [rf'\b(?:OK|SKIP|{names_re(who)})\b\s*,?\s*(?:items?\s+)?({NUMBERS})',
            rf'#\s*({NUMBERS})', rf'^({NUMBERS})\s*[:)]',
            r'(?:^|[,;]\s*)(\d+)\s*[.:)]?\s*(?:OK|SKIP)\b',
            rf'\b(?:items?|for|number|no\.)\s+({NUMBERS})']
    return {int(n) for p in pats for m in re.findall(p, reply, re.I) for n in re.findall(r'\d+', m)}


def decide(items, replies, who, requests_=()):
    '''Each item with its decision; the replies for the whole slide, to read; and the reply lines
    that couldn't be placed. The script decides only bare replies: OK and SKIP, with item numbers or
    none (every item), "SKIP #2" and "2. SKIP" too, and several on one line ("OK 1, SKIP 2"). Any
    reply with words or other signs ("SKIP 1 please add a description", "SKIP 2: not needed",
    "CLAUDE 1: shorten it", "OK / SKIP 2" left from the reply line) is passed on, whole, as a reply
    to read for the items it names, and their default is withheld: the assistant reads it and acts
    on it, or asks. A reply with words that names no item is for the slide's only item, or, with
    several, for the whole slide, whose items are then all held. So is a reply naming an item the
    slide doesn't have, an unfinished one ("OK and", "OK 1, #"), and a request the instructor wrote
    outside the block (requests_). The reply line's request placeholder copied as it is ("CLAUDE:
    your request") is listed, not read as a request. The assistant may be named by the block's name
    or any of NAMES ("CODEX 1: ..." in a block signed CHATGPT). An item given both OK and SKIP is
    decided as "conflicting replies: ask".'''
    numbers = {it['n'] for it in items}
    ok, skip, to_read, slide_replies, unread = set(), set(), {}, [], []
    said = {}                                  # item -> the bare reply lines that named it
    hold = False                               # a reply on the slide whose target isn't clear
    for r, outside in [(r, False) for r in replies] + [(q, True) for q in requests_]:
        if not outside and not isinstance(r, Placed): r = number_first(r)
        body = re.sub(rf'^{names_re(who)}\s*#?\s*\d*\s*[:,]\s*', '', r, flags=re.I)
        if PLACEHOLDER_RE.match(body):
            unread.append(f'{r}  (the placeholder, not a request)'); continue
        # several bare replies on one line, each starting with OK or SKIP: "OK 1, SKIP 2"
        parts = re.split(r'[,;]\s*(?=(?:OK|SKIP)\b)', r, flags=re.I)
        parts = [x.strip() for x in parts if x.strip()]
        if outside: parts = [r]
        bare = [BARE_RE.match(x) for x in parts]
        if not outside and not all(bare) and all(STARTED_RE.match(x) for x in parts):
            why = ('unfinished: it may name another item' if re.search(r'\d', r)
                   else '# with no item number' if '#' in r else 'unfinished: which items?')
            unread.append(f'{r}  ({why})'); hold = True; continue
        if all(bare) and not outside:
            for x, m in zip(parts, bare):
                named = {int(n) for n in re.findall(r'\d+', m.group(2))}
                if named - numbers:
                    missing = ', '.join(map(str, sorted(named - numbers)))
                    unread.append(f'{x}  (no item {missing} on this slide)'); hold = True; continue
                for n in named or numbers:
                    (ok if m.group(1).upper() == 'OK' else skip).add(n)
                    said.setdefault(n, []).append(x)
            continue
        named = {r.item} if isinstance(r, Placed) else targets(r, who)
        # an OK or SKIP with no number is for every item ("OK / SKIP 2" left from the reply line)
        unnumbered = re.search(r'\b(?:OK|SKIP)\b(?!\s*,?\s*(?:items?\s+)?#?\s*\d)', r, re.I)
        if unnumbered and len(numbers) > 1 and not isinstance(r, Placed): named = set()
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
        elif n in ok:
            act = it.get('proposed') or it['default']      # the proposal, else the default
            d = 'approved' + (f': {act}' if it['section'] == 'OPEN' and act else '')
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
    '''The instructor's requests to the assistant outside the blocks ("CLAUDE: read ... first"),
    under the block's name or any of NAMES.'''
    pat = rf'^\s*{names_re(who)}\s*:\s*(.+)$'
    return [m.group(1).strip() for l in mine.split('\n') for m in [re.match(pat, l, re.I)] if m]


def norm(s):
    '''A line as compared with the line sent: spaces and line breaks (PowerPoint's vertical tab)
    collapsed, so a save that only rewraps the notes changes nothing.'''
    return re.sub(r'\s+', ' ', (s or '').replace('\x0b', ' ')).strip()


def compare(sent_items, items, who):
    '''(replies, unread) from comparing a slide's items with the items sent. Text typed at the end
    of an item's line (its text, the "If OK" line or the "If no reply" line) is a reply to that
    item. Only a bare OK or SKIP, alone or with this item's number, is decided as usual; anything
    else (words, "OK #", a digit or a sign added to a number) is passed on whole, the line as it now
    reads, as a reply to read. A line edited in the middle is passed on the same way, and an item
    gone from the notes is listed to ask about. Each item keeps the text sent, so a reply typed onto
    a line never becomes part of the action that OK approves or the default.'''
    by_n = {it['n']: it for it in items}
    replies, unread = [], []
    for s in sent_items:
        r = by_n.get(s['n'])
        if r is None:
            unread.append(f'item {s["n"]} ({s["tag"]}) is gone from the notes: ask'); continue
        for field, what in (('text', 'its text'), ('proposed', 'its "If OK" line'),
                            ('default', 'its "If no reply" line')):
            a, b = norm(s.get(field)), norm(r.get(field))
            if a == b: continue
            now = r.get(field) or ''
            r[field] = s.get(field)                      # decide from the line as sent
            extra = b[len(a):].strip() if a and b.startswith(a) else None
            lead = r'[.,;:\-\u2013\u2014\s]*'
            bare = extra and re.fullmatch(lead + rf'(OK|SKIP)(?:\s*#?\s*{s["n"]})?\.?', extra, re.I)
            if bare:
                replies.append(f'{bare.group(1).upper()} {s["n"]}'); continue
            how = 'had text typed at its end' if extra else 'was edited in the notes'
            replies.append(Placed(f'{s["n"]}: {what} {how} and now reads: "{now}"', s['n']))
    return replies, unread


def notes_text(slide):
    '''A slide's notes as text, or '' (no notes page, or one without a text box for notes).'''
    if not slide.has_notes_slide: return ''
    tf = slide.notes_slide.notes_text_frame
    return tf.text if tf is not None else ''


def slide_state(slide, sent=None, expect_block=False, first=False):
    '''(decided, slide replies, unread, requests) for one slide, as read() reports them. sent is
    the same slide in the copy sent (compare() with its block); expect_block, without sent, lists a
    slide with no block; first says it is the deck's first slide, whose block can hold next steps
    (typed_above()).'''
    block, mine = split_notes(notes_text(slide))
    who = HEADER_RE.match(block.split('\n')[0]).group(1).upper() if block else 'CLAUDE'
    items, replies = parse_block(block, who) if block else ([], [])
    extra = []
    sent_block = split_notes(notes_text(sent))[0] if sent is not None else ''
    if block: replies = typed_above(block, sent_block, first) + replies
    if sent is not None:
        if sent_block and not block:
            extra.append('the review block sent on this slide is missing: ask, or write it again')
        elif sent_block:
            r2, u2 = compare(parse_block(sent_block, who)[0], items, who)
            replies = replies + r2; extra += u2
    elif expect_block and not block:
        extra.append('no review block on this slide, though the deck\'s other slides have one: '
                     'ask, or write it again')
    if boundary_lost(notes_text(slide), notes_text(sent) if sent is not None else None):
        extra.append(BOUNDARY)
    reqs = requests(mine, who)
    decided, slide_replies, unread = decide(items, replies, who, reqs)
    return decided, slide_replies, unread + extra, reqs


def deck_states(prs, sent_path=None):
    '''One entry per slide of prs: (number, number in the copy sent or None, slide_state()), and
    the slides of the copy sent that are gone. Slides are matched by their ID.'''
    sent = {}
    if sent_path:
        sp = Presentation(sent_path)
        sent = {s.slide_id: (k, s) for k, s in enumerate(sp.slides, 1)}
    any_block = any(split_notes(notes_text(s))[0] for s in prs.slides)
    out, seen = [], set()
    for n, s in enumerate(prs.slides, 1):
        was, ss = sent.get(s.slide_id, (None, None))
        if sent_path and ss is None:
            st = slide_state(s, first=n == 1)
            added = 'a slide not in the copy sent (added since): review it, or ask'
            st = (st[0], st[1], st[2] + [added], st[3])
        else:
            st = slide_state(s, ss, expect_block=any_block and not sent_path, first=n == 1)
            seen.add(s.slide_id)
        out.append((n, was, st))
    gone = sorted(k for sid, (k, _) in sent.items() if sid not in seen)
    return out, gone


def refuse_lost_boundary(states):
    '''Stop, writing nothing, if a slide's *** line is gone or changed (boundary_lost()): removing
    or replacing its block would take the instructor's own notes with it. --handled doesn't help.'''
    lost = [n for n, _, st in states if BOUNDARY in st[2]]
    if lost:
        sys.exit(f'slide(s) {", ".join(map(str, lost))}: {BOUNDARY}; nothing written')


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


def write(deck, items_path, out, handled=False, sent=None):
    '''
    Primary function for write: a review block on every slide, from items.json, saved to a new file.
    Items for a slide the deck doesn't have stop it before anything is written.
    Every slide gets a block, one with nothing to review too ("NO ACTION NEEDED"), so there is
    always a place to reply. Items are numbered across both sections, OPEN first; the one reply area
    sits right after the OPEN items. A block already there is replaced. Anything else in the notes
    is the instructor's: it is kept, below a *** line, with its formatting, and never changed.
    Replies in a block being replaced aren't carried over (the input deck keeps them); the slides
    are named. While a block being replaced still has a reply to read (as read() finds it, with
    sent compared too), it refuses, writing nothing, unless handled: carry the replies out first.
    It refuses, handled or not, while a *** line is gone or changed (boundary_lost()).
    It refuses, writing nothing, if an OPEN item has no default (the action taken if there is no
    reply), naming each one, so no item reaches the instructor with nothing to fall back on; a
    default written into the item's text instead is pointed out. It refuses too if an item's text
    says what OK will do but "proposed" doesn't, since read() would take OK as the default.
    '''
    with open(items_path, encoding='utf-8') as fh: cfg = json.load(fh)
    prs = Presentation(deck)
    try:
        slides = {int(k): v for k, v in cfg.get('slides', {}).items()}
    except ValueError:
        sys.exit(f'{items_path}: slide numbers must be whole numbers: {sorted(cfg["slides"])}')
    missing = []
    for k, v in sorted(slides.items()):
        for j, it in enumerate(v.get('open', []), 1):
            if not str(it.get('default') or '').strip():
                moved = re.search(r'if no reply\b.*\bwill\b', str(it.get('text', '')), re.I)
                missing.append(f'slide {k}, OPEN item {j} ({it.get("tag", "?")})'
                               + (': its text says "If no reply ... will"; move that into "default"'
                                  if moved else ''))
    unsaid = [f'slide {k}, OPEN item {j} ({it.get("tag", "?")})' for k, v in sorted(slides.items())
              for j, it in enumerate(v.get('open', []), 1)
              if not str(it.get('proposed') or '').strip()
              and OK_IN_TEXT_RE.search(str(it.get('text', '')))]
    if unsaid:
        sys.exit(f'{items_path}: the text says "If OK ... will", but there is no "proposed", so an '
                 'OK would be read as approving the default; move it into "proposed" for '
                 + '; '.join(unsaid) + '. Nothing written')
    if missing:
        sys.exit(f'{items_path}: every OPEN item needs a "default", the action taken if there '
                 'is no reply; missing for ' + '; '.join(missing) + '. Nothing written')
    outside = sorted(k for k in slides if not 1 <= k <= len(prs.slides))
    if outside:
        sys.exit(f'{items_path}: items for slide(s) {outside}, but the deck has slides 1 to {len(prs.slides)}; '
                 'nothing written')
    states, gone = deck_states(prs, sent)
    refuse_lost_boundary(states)
    waiting = [n for n, _, st in states if split_notes(notes_text(prs.slides[n - 1]))[0]
               and pending(*st[:3])]
    if waiting and not handled:
        sys.exit(f'the blocks on slide(s) {", ".join(map(str, waiting))} have replies still to '
                 'read (review_notes.py read): carry them out, then write with --handled; '
                 'nothing written')
    replied = []
    for n, s in enumerate(prs.slides, 1):
        had = s.has_notes_slide
        tf = s.notes_slide.notes_text_frame
        old_block, _ = split_notes(tf.text if had else '')
        if old_block and (parse_block(old_block, '')[1] or typed_above(old_block, '', n == 1)):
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


def read(deck, as_json=False, sent=None):
    '''
    Primary function for read: print, for each item, the decision. Reports only; does not change the
    file. An OPEN item with no reply takes its default; OK approves (one item, or every item on the
    slide with no number): the item's "If OK" action, or its default if it has none; SKIP declines
    an OPEN item or undoes a DONE one ("SKIP #2" and "2. SKIP" are read as "SKIP 2"). A reply with
    words is passed on to read, with the item's default withheld, and a reply whose target isn't
    clear holds the slide (see decide()). Requests the instructor wrote outside the blocks ("CLAUDE:
    read the IV box first") are listed, and hold the items they name too. With sent, the copy that
    went to the instructor, the blocks are compared with the blocks sent (compare(), deck_states()).
    It ends by naming the slides with replies still to read. With as_json, the same as data, each
    slide with "pending".
    '''
    prs = Presentation(deck); report = []
    states, gone = deck_states(prs, sent)
    for n, was, (decided, slide_replies, unread, reqs) in states:
        if decided or slide_replies or unread or reqs:
            entry = {'slide': n, 'items': decided, 'replies': slide_replies, 'unread': unread,
                     'requests': reqs, 'pending': pending(decided, slide_replies, unread)}
            if was is not None and was != n: entry['slide_in_copy_sent'] = was
            report.append(entry)
    if as_json:
        print(json.dumps({'slides': report, 'deleted_from_copy_sent': gone} if sent else report,
                         indent=1, ensure_ascii=False)); return
    for r in report:
        was = r.get('slide_in_copy_sent')
        moved = f' (slide {was} in the copy sent)' if was else ''
        print(f'slide {r["slide"]}{moved}')
        for it in r['items']:
            print(f'  {it["n"]}. {it["section"]} {it["tag"]}: {it["decision"]}')
        for x in r['replies']: print(f'  reply for the slide, to read: {x}')
        for x in r['unread']: print(f'  to ask about: {x}')
        for x in r['requests']: print(f'  request in the instructor\'s notes: {x}')
    if not report: print('no review blocks or requests')
    if gone:
        print(f'slide(s) {", ".join(map(str, gone))} of the copy sent are gone from this deck: ask')
    elif not sent and report:
        print('(compare with the copy sent, --sent, to catch a line edited inside an item)')
    waiting = [r['slide'] for r in report if r['pending']]
    if waiting:
        print(f'replies to read on slide(s) {", ".join(map(str, waiting))}: read them in the '
              'notes and carry them out, or ask. A reply for the slide holds its items: work out '
              'which item it concerns; items it clearly doesn\'t concern take their defaults; if '
              'unclear, ask')


def clear(deck, out, handled=False, sent=None):
    '''
    Primary function for clear: remove every review block and the [a] labels written into object
    names, as before shipping (screen readers read speaker notes), saved to a new file. The
    instructor's own notes (below the *** line, or the whole notes with no block) are never changed,
    so requests written there stay; the slides that still have one are listed, for the instructor
    to delete if the PowerPoint file itself is posted. A note that only looks like a request (a
    "CHATGPT:" line in a lecture about AI) is kept with the rest. It refuses, writing nothing, while
    a slide still has a reply to read (read() names them), so a reply isn't lost before it is
    carried out; once the assistant has carried them out or asked about them, handled clears anyway.
    With sent, the copy that went to the instructor, edits inside items and missing blocks count
    as replies to read too (deck_states()). It refuses even with handled while a *** line is gone
    or changed (boundary_lost()), since the instructor's notes would go with the block.
    '''
    prs = Presentation(deck); blocks = labels = 0
    states, gone = deck_states(prs, sent)
    refuse_lost_boundary(states)
    waiting = [n for n, _, st in states if pending(*st[:3])]
    if (waiting or gone) and not handled:
        on = lambda ns: ', '.join(map(str, ns))
        what = [f'replies still to read on slide(s) {on(waiting)}'] if waiting else []
        if gone: what.append(f'slide(s) {on(gone)} of the copy sent are gone')
        sys.exit(f'{"; ".join(what)} (review_notes.py read); carry them out or ask, then clear '
                 'with --handled; '
                 'nothing written')
    left = []                                  # slides with a request still in the notes
    for n, s in enumerate(prs.slides, 1):
        if s.has_notes_slide and s.notes_slide.notes_text_frame is not None:
            tf = s.notes_slide.notes_text_frame
            block, mine = split_notes(tf.text)
            who = HEADER_RE.match(block.split('\n')[0]).group(1) if block else 'CLAUDE'
            if requests(mine, who): left.append(n)
            if block:
                set_notes(tf, '', instructor_paragraphs(tf))   # formatting kept
                blocks += 1
        for el in s._element.iter('{%s}cNvPr' % P):
            name = el.get('name') or ''
            if LABEL_RE.match(name):
                el.set('name', LABEL_RE.sub('', name)); labels += 1
    prs.save(out)
    print(f'wrote {out}: {blocks} review blocks, {labels} [a] labels removed')
    if waiting and not sent:
        print(f'text typed in the blocks on slide(s) {", ".join(map(str, waiting))} went with '
              'them; without --sent, a *** line deleted whole isn\'t noticed, so check that the '
              'instructor\'s own notes are still there')
    if left:
        print(f'requests left in the instructor\'s notes on slide(s) {", ".join(map(str, left))}: '
              'the instructor deletes them if the PowerPoint file itself is posted')


def main():
    ap = argparse.ArgumentParser(description='Write, read and clear the review blocks in a deck\'s speaker notes.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    w = sub.add_parser('write', help='a review block on every slide, from items.json')
    w.add_argument('deck'); w.add_argument('items'); w.add_argument('-o', '--out')
    r = sub.add_parser('read', help='each item and what was decided')
    r.add_argument('deck'); r.add_argument('--json', action='store_true')
    c = sub.add_parser('clear', help='remove the blocks and [a] labels, as before shipping')
    c.add_argument('deck'); c.add_argument('-o', '--out')
    for x in (w, r, c):
        x.add_argument('--sent', metavar='SENT.pptx',
                       help='the copy sent to the instructor, to compare with')
    for x in (w, c):
        x.add_argument('--handled', action='store_true',
                       help='go ahead although slides have replies to read: they are carried out')
    a = ap.parse_args()
    if a.cmd == 'write':
        write(a.deck, a.items, out_path(a.deck, a.out, '_notes'), a.handled, a.sent)
    elif a.cmd == 'read': read(a.deck, a.json, a.sent)
    else: clear(a.deck, out_path(a.deck, a.out, '_cleared'), a.handled, a.sent)


if __name__ == '__main__':
    main()
