#!/usr/bin/env python3
'''
review_sheet.py -- write a review sheet for a reading, and read the instructor's replies.
Experimental.

A deck's review asks what should change. A reading's asks: can I trust this copy? The text is
someone else's, so nothing here offers to change it. The sheet, a Word file, says what was done, how
sure we are of the text, what was added or changed, what looks like an error in the original and was
left as printed, and, last, the structure (guide/readings.md, step 5).

Usage:
    python3 review_sheet.py write items.json -o reading_review-sheet.docx
    python3 review_sheet.py read reading_review-sheet.docx --sent copy_sent.docx [--json]

items.json:
  {"title": "Reyes (2020)", "original": "Reyes_2020.pdf", "copy": "Reyes_2020_accessible.pdf",
   "first": "Items 2 and 3 are worth a look, since students will read them.",
   "done": ["The article was saved from a website. Its text and photo were copied into a new Word
             document, and a clean PDF was made from that."],
   "text": ["Every word is in the copy, compared by script.",
            {"text": "Page 4: the scan is faint. Is this number 125?", "picture": "p4.png",
             "ask": true}],
   "changed": [{"describes": "the photo", "text": "Rows of people at computers.",
                "picture": "cafe.jpg"},
               "Added the full citation under the title. The original gives only the author."],
   "errors": ["\\"Febuary\\" on page 2."],
   "structure": ["The headline is the one heading, since the article has no others."]}

Each entry is words, or words with more: "picture" shows a picture under it (its path from
items.json), "ask" marks one that needs an answer before students get the reading, and "describes"
names the picture that the words describe. "first" is optional: it follows the opening lines, which
already say whether anything needs an answer and how to reply, so don't repeat them. The entries
under "changed" and "errors" are numbered, and so is any entry under "text" that has more than
words.

An entry under "changed" starts with what was done, in the past tense (Added, Placed, Moved,
Changed, Restored, Left out), and then says what the original has. "The full citation, under the
title" could be either. If the original's own descriptions were kept, say how many under
"structure".

Things of one kind can be a group, under "changed": a line that says what was done, and its items.

  {"text": "Added a spoken reading to each of the 42 equations, since the saved PDF has none. The
            two on their own lines are below", "items": ["The mean: ...", "The variance: ..."]}

The line has no number, since there is nothing in it to decide. The sheet adds which items it
covers: "(items 7 and 8)". Pictures' descriptions always get one. If they aren't in a group, the
sheet writes "Added alt text to 6 figures". Each then begins "Alt text for", so name the picture to
follow that: "the photo", not "Photo". Use a group only when each item has something to check. When
nothing does, one entry is enough: "Added header rows to 4 tables."

read lists each item with the reply that names its number ("5: ...", "Please correct 5"), or a
range ("1 to 6: ..."). With no reply, an
item stays as it is, unless it needs an answer: then the reading isn't ready to post. A reply that
names no item is listed too. Not everyone types in the space for replies, so it also reads a line
typed under an item, a change typed into one, a Word comment, and anything typed with Track Changes
on. For that it needs --sent, the copy that went out; if you didn't keep it, write makes it again
from the same list. Every reply is in words, for you to read and carry out. write never writes over
a file, since a sheet may hold replies.
'''
import argparse, json, os, re, sys
from datetime import datetime, timezone

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from lxml import etree

TEXT, CHANGED, ERRORS = 'Is the text complete?', 'Added or changed', ('Possible errors, left as '
                                                                      'printed')
REPLY, STRUCTURE = 'Your replies', 'Structure'
HOW = ('Type below: an item\u2019s number and what you want changed. With no reply, everything '
       'stays as it is')
ASKS = ' (needs an answer)'
WIDTH, HEIGHT = 3.0, 2.0                        # inches, the largest a picture is shown
DID = re.compile(r'(?:\w+ed|Left|Rebuilt|Split|Put|Set)\b')
COVERS = re.compile(r'\(items? \d+(?: (?:and|to) \d+)?\)')      # ends the line above a group
LIST = r'(\d{1,2}(?:\s*(?:,|and|&)\s*\d{1,2})*)'
RANGE = r'(\d{1,2}(?:\s*(?:,|and|&|to)\s*\d{1,2})*)'
NUMBERS = re.compile(r'(?:item\s+' + LIST + r'|(?:items\s+|#)?' + RANGE +
                     r')\s*(?:[:.)]|-|\s)\s*(?=\S)', re.I)
# A reply that names its item after a few words: "Please correct 5.", "Please shorten item 3".
# Without the word item, the number has to end the phrase, so "change 40 to 45" isn't item 40.
# Only items can have a range: "shorten items 1 to 3", but "shorten item 3 to 2 sentences".
NAMED = re.compile(r'(?:[a-z\'\u2019]+\s+){0,5}?(?:items\s+' + RANGE + r'|(?:item\s+|#)' + LIST +
                   r')(?![\d%]|[.,]\d|\s*[-\u2013]\s*\d)'
                   r'|(?:please\s+)?(?:correct|fix|change|undo|restore|remove|shorten|keep|for|on)'
                   r'\s+' + LIST + r'(?=\s*(?:[.,:;!?](?!\d)|$))', re.I)
# "1-3: shorten these" could be a range, or item 1 and a number, and "2.5 is right" is a number, so
# a person places it.
DASHED = re.compile(r'(?:items?\s+|#)?\d{1,2}(?:\s*[-\u2013]\s*\d{1,2}\b|\.\d)'
                    r'|item\s+\d{1,2}\s+to\s+\d{1,2}\s*:', re.I)
MENTIONS = re.compile(r'\bitems?\s*#?\d', re.I)


def entries(spec, part):
    '''A part's entries, each as a dictionary.'''
    found = spec.get(part) or []
    return [x if isinstance(x, dict) else {'text': x}
            for x in (found if isinstance(found, list) else [found])]


def groups(spec, part):
    '''A part's entries as [(the line above them or None, [entry])]. Pictures' descriptions that
    follow one another are a group, whether or not the list makes them one.'''
    found, loose = [], None
    for it in entries(spec, part):
        if it.get('items'):
            found.append((it.get('text'), entries(it, 'items'))); loose = None
        elif part == 'changed' and it.get('describes'):
            if loose is None: loose = []; found.append(('', loose))
            loose.append(it)
        else: found.append((None, [it])); loose = None
    return [(f'Added alt text to {len(its)} figure{"s" * (len(its) > 1)}' if line == '' else line,
             its) for line, its in found]


def covers(first, last):
    '''Which items a group's line is about.'''
    if first == last: return f'(item {first})'
    return f'(items {first} {"and" if last == first + 1 else "to"} {last})'


def named_in(text):
    '''The numbers in "2", "2, 3 and 5" or "1 to 6".'''
    found = []
    for a, b in re.findall(r'(\d+)(?:\s*to\s*(\d+))?', text):
        found += range(int(a), int(b or a) + 1) if int(b or a) >= int(a) else [int(a), int(b)]
    return found


def check_items(spec, folder):
    '''What is wrong with a list of items, as [sentence].'''
    wrong = [f'it needs "{k}"' for k in ('title', 'original', 'copy', 'done', 'text')
             if not spec.get(k)]
    for part in ('done', 'text', 'changed', 'errors', 'structure'):
        listed = []
        for k, it in enumerate(entries(spec, part), 1):
            listed.append((f'"{part}" {k}', it, False))
            if 'items' not in it: continue
            inside = entries(it, 'items')
            if part != 'changed': wrong.append(f'"{part}" {k}: only "changed" can have "items"')
            if not inside: wrong.append(f'"{part}" {k}: its "items" is empty')
            if any('items' in x for x in inside):
                wrong.append(f'"{part}" {k}: a group can\'t hold another group')
            listed += [(f'"{part}" {k}, item {n}', x, True) for n, x in enumerate(inside, 1)]
        for where, it, grouped in listed:
            words = str(it.get('text') or '').strip()
            if not words: wrong.append(f'{where} has no "text"')
            elif (part == 'changed' and not grouped and not it.get('describes')
                  and not DID.match(words)):
                wrong.append(f'{where}: start with what was done (Added, Placed, Moved, Changed, '
                             f'Restored, Left out), not "{words[:40]}"')
            if it.get('describes') and not it.get('picture'):
                wrong.append(f'{where}: give the "picture" it describes, to check it against')
            if it.get('picture') and not os.path.isfile(os.path.join(folder, it['picture'])):
                wrong.append(f'{where}: no such picture: {it["picture"]}')
    return wrong


def new_sheet(title):
    doc = Document()
    props = doc.core_properties
    props.title, props.author, props.comments = title, '', ''
    props.created = props.modified = datetime.now(timezone.utc).replace(tzinfo=None)
    for name, size in (('Normal', 12), ('Heading 1', 18), ('Heading 2', 14)):
        style = doc.styles[name]
        style.font.size, style.font.color.rgb = Pt(size), RGBColor(0, 0, 0)
        fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
        for a in list(fonts.attrib): del fonts.attrib[a]
        for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'): fonts.set(qn(a), 'Arial')
    doc.styles['Normal'].paragraph_format.space_after = Pt(8)
    return doc


def write(spec, folder, out):
    '''
    Primary function: write the sheet. folder is where the items' pictures are.
    '''
    title = f'Review sheet: {spec["title"]}'
    doc, k, asked = new_sheet(title), 0, []
    even = lambda text: re.sub(r'\s*\n\s*', ' ', str(text)).strip()
    def line(*runs):
        p = doc.add_paragraph()
        for i, words in enumerate(runs): p.add_run(words).bold = len(runs) > 1 and i % 2 == 0
        return p
    doc.add_heading(title, 1)
    first = line('')
    line('Original: ', f'{even(spec["original"])}. ', 'For students: ', f'{even(spec["copy"])}.')
    for part, heading in (('done', 'What was done'), ('text', TEXT), ('changed', CHANGED),
                          ('errors', ERRORS)):
        if not entries(spec, part): continue
        doc.add_heading(heading, 2)
        for above, its in groups(spec, part):
            if above:
                p = line(f'{even(above).rstrip(".")} {covers(k + 1, k + len(its))}.')
                p.paragraph_format.keep_with_next = True
            for it in its:
                words = even(it['text'])
                if part == 'done' or part == 'text' and set(it) == {'text'}: line(words); continue
                k += 1
                if it.get('describes'):
                    words = f'Alt text for {even(it["describes"])}: \u201c{words}\u201d'
                if it.get('ask'): asked.append(str(k))
                p = line(f'{k}.{ASKS if it.get("ask") else ""} ', words)
                if it.get('picture'):
                    p.paragraph_format.keep_with_next = True
                    p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.3)
                    pic = p.add_run().add_picture(os.path.join(folder, it['picture']))
                    fit = min(1, Inches(WIDTH) / pic.width, Inches(HEIGHT) / pic.height)
                    pic.width, pic.height = int(pic.width * fit), int(pic.height * fit)
                    pic._inline.docPr.set('descr', f'The picture for item {k}')
    many = ' and '.join(x for x in (', '.join(asked[:-1]), asked[-1]) if x) if asked else ''
    first.runs[0].text = (f'Item{"s" * (len(asked) > 1)} {many} need{"s" * (len(asked) == 1)} an '
                          'answer before students get this.' if asked else
                          'This is a summary of what was done. The files are ready to use.')
    first.runs[0].bold = True
    first.add_run(' The rest is a summary: reply only if you\u2019d like something changed.'
                  if asked else ' If you\u2019d like anything changed, reply below.')
    if spec.get('first'): first.add_run(' ' + even(spec['first']))
    doc.add_heading(REPLY, 2)
    line(HOW + (', except where an answer is needed.' if asked else '.'))
    doc.add_paragraph(); doc.add_paragraph()
    if entries(spec, 'structure'):
        doc.add_heading(STRUCTURE, 2)
        for it in entries(spec, 'structure'): line(even(it['text']))
    doc.save(out)
    return k, asked


def words_of(p):
    '''A paragraph's text as it now reads: with what was typed with Track Changes on, which
    python-docx leaves out, and without what was deleted.'''
    gone = {id(t) for x in p._p.iter(qn('w:moveFrom')) for t in x.iter(qn('w:t'))}
    return ''.join((x.text or '') if x.tag == qn('w:t') else '\n'
                   for x in p._p.iter(qn('w:t'), qn('w:br'))
                   if id(x) not in gone and (x.tag == qn('w:t') or x.get(qn('w:type')) is None))


def comments_of(doc):
    '''{comment's id: its text}.'''
    for rel in doc.part.rels.values():
        if rel.reltype.endswith('/comments'):
            root = etree.fromstring(rel.target_part.blob)
            return {c.get(qn('w:id')): ' '.join(''.join(t.text or '' for t in p.iter(qn('w:t')))
                                                for p in c.iter(qn('w:p'))).strip()
                    for c in root.iter(qn('w:comment'))}
    return {}


def parts_of(path, how=()):
    '''({number: its text}, the numbers that need an answer, the lines typed as replies, every other
    line as (the item it is under, its text), the comments in the same form).'''
    doc = Document(path)
    items, asks, replies, other, part = {}, set(), [], [], None
    comments, said, under = comments_of(doc), [], None
    for p in doc.paragraphs:
        text = words_of(p).strip()
        m = re.match(r'(\d+)\.(' + re.escape(ASKS) + r')? ', text)
        if p.style.name.startswith('Heading') and text: under = None
        elif m and part not in (REPLY, STRUCTURE): under = int(m[1])
        elif part == CHANGED and COVERS.search(text): under = None       # the line above a group
        for x in p._p.iter(qn('w:commentReference')):
            if comments.get(x.get(qn('w:id'))): said.append((under, comments[x.get(qn('w:id'))]))
        if p.style.name.startswith('Heading') and text: part = text; continue
        if not text: continue
        if part == REPLY:
            # the sheet's own instructions; a reply can be typed onto the end of them
            own = next((h for h in how if text.startswith(h)), '')
            replies += [x.strip() for x in text[len(own):].split('\n') if x.strip()]
        elif m and part != STRUCTURE:
            items[int(m[1])] = text[m.end():]
            if m[2]: asks.add(int(m[1]))
        else: other.append((under, text))
    if not any(words_of(p).strip() == REPLY for p in doc.paragraphs):
        sys.exit(f'{path} has no "{REPLY}" heading, so its replies can\'t be read')
    return items, asks, replies, other, said


def read(path, sent):
    '''
    Primary function: ([{'n', 'text', 'reply', 'ask'}], the replies that name no item). sent is the
    copy that went out.
    '''
    before, asked, how, other_before, _ = parts_of(sent)
    items, asks, replies, other, comments = parts_of(path, how)
    asks |= asked                       # still needs an answer, even if those words were taken out
    said, whole, now = {n: [] for n in items}, [], []
    for line in replies:
        dashed = DASHED.match(line)
        m = not dashed and NUMBERS.match(line)
        named = named_in(m[1] or m[2]) if m else []
        if named and all(n in items for n in named):
            now = named
            for n in now: said[n].append(line[m.end():])
        elif ((m := not dashed and NAMED.match(line))
              and not NAMED.search(line, m.end())       # items in one place
              and all(n in items for n in named_in(m[1] or m[2] or m[3]))):
            now = named_in(m[1] or m[2] or m[3])
            for n in now: said[n].append(line)
        elif (now and not named and not dashed          # the last reply, carried on
              and not MENTIONS.search(line) and not NAMED.search(line)):
            for n in now: said[n].append(line)
        else: whole.append(line); now = []
    for n, text in items.items():
        if text != before.get(n): said[n].append(f'(typed into the item) {text}')
    whole += [f'item {n} was deleted{", and it needs an answer" * (n in asked)}: {before[n][:60]}'
              for n in before if n not in items]
    known = {text for _, text in other_before}
    for how, lines in (('typed under the item', [x for x in other if x[1] not in known]),
                       ('a comment', comments)):
        for n, text in lines:
            if n in said: said[n].append(f'({how}) {text}')
            else: whole.append(text)
    whole += [f'this line was deleted or changed: {text[:60]}' for text in known
              if text not in {x for _, x in other}]
    return [{'n': n, 'text': items[n], 'reply': ' '.join(said[n]) or None, 'ask': n in asks}
            for n in sorted(items)], whole


def main():
    ap = argparse.ArgumentParser(description='Write a reading\'s review sheet, or read the '
                                             'instructor\'s replies.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    s = sub.add_parser('write', help='write a sheet from a list of items')
    s.add_argument('items', help='the list (items.json)')
    s.add_argument('-o', '--out', required=True)
    s = sub.add_parser('read', help='list each item and its reply')
    s.add_argument('sheet'); s.add_argument('--sent', required=True,
                                            help='the copy that went to the instructor')
    s.add_argument('--json', action='store_true')
    a = ap.parse_args()
    if a.cmd == 'write':
        if os.path.exists(a.out): sys.exit(f'{a.out} exists; refusing to overwrite')
        try:
            with open(a.items, encoding='utf-8') as fh: spec = json.load(fh)
        except (OSError, ValueError) as err: sys.exit(f'{a.items} can\'t be read: {err}')
        folder = os.path.dirname(os.path.abspath(a.items))
        wrong = check_items(spec, folder)
        if wrong: sys.exit('Nothing written:\n  ' + '\n  '.join(wrong))
        count, asked = write(spec, folder, a.out)
        print(f'wrote {a.out}: {count} items, {len(asked)} that need an answer')
        return
    items, whole = read(a.sheet, a.sent)
    if a.json: print(json.dumps({'items': items, 'replies': whole}, indent=2, ensure_ascii=False))
    else:
        for it in items:
            what = it['reply'] or ('NO ANSWER YET' if it['ask'] else 'no reply: it stays as it is')
            print(f'{it["n"]:>3} {it["text"][:70]}\n      -> {what}')
        for x in whole: print(f'names no item: {x}')
        if whole: print('Place each of these before you leave any item as it is')
        if (any(it['ask'] and not it['reply'] for it in items)
                or any(', and it needs an answer: ' in x for x in whole)):
            print('An item still needs an answer, so the reading isn\'t ready to post')
            typed = [str(it['n']) for it in items if '(typed into the item)' in (it['reply'] or '')]
            if typed:
                print(f'Words were typed into {", ".join(typed)}: check whether they answer it')


if __name__ == '__main__':
    main()
