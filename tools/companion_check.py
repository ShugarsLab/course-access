#!/usr/bin/env python3
'''
companion_check.py -- check a finished Word companion.

A companion is often edited by hand after pptx2word.py writes it, and one can be made with no
converter at all. This looks at the finished .docx for what a listener would trip over. It reports;
it changes nothing.

Usage:
    python3 companion_check.py lecture.docx [--house-style house-style.md | none]

What it flags (see check()):
    the document   no title or language; comments or tracked changes left in
    headings       not one top heading; a level skipped; an empty heading; a heading with nothing
                   under it; a slide number missing or out of order ("Slide 7" after "Slide 5")
    text           an empty paragraph (NVDA says "blank"); a line break inside a paragraph; text or
                   an equation that isn't left aligned; a figure with no description
    tables         no header row marked; an empty table; merged cells; rows that can split over two
                   pages
    equations      one with nothing in it
    house style    quote marks, signs or negative numbers the house style writes another way

The house style is read as pptx2word.py reads it: the nearest house-style.md, or the template's
defaults. Whether the text is right, and how it sounds, need a person: listen to part of it.

Exit status: 0 if nothing is flagged, 1 if something is.
'''
import argparse, os, re, sys, zipfile
try:
    from docx import Document
    from docx.opc.exceptions import PackageNotFoundError
    from docx.oxml.ns import qn
except ImportError:
    sys.exit('companion_check.py needs python-docx: python3 -m pip install -r tools/requirements.txt')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from word_companion.passes import MINUS_RE, NEGATIVE_RE
from word_companion.settings import Settings, find_house_style, read_house_style

# Office Math (M): the equations. W tags are written with python-docx's qn().
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
SLIDE_RE = re.compile(r'\s*Slides?\s+(\d+)(?:\s+to\s+(\d+))?\b')
SIGNS_RE = re.compile(MINUS_RE.pattern + r'|[±≤≥≠→↑↓✓✔✗✘]|[~≈<>]=?\s*[−–-]?\s*[\d.]'
                      r'|[<>]=?\s*negative|\d\s*–\s*\d'
                      r'|negative [\d.,]+%?\s*[−–-]\s*(?:negative|[\d.])')
QUOTES_RE = re.compile(r'[“”"]')


def style_name(p, names):
    '''A paragraph's style name, lower case.'''
    ps = p.find(qn('w:pPr') + '/' + qn('w:pStyle'))
    return names.get(ps.get(qn('w:val')), '') if ps is not None else 'normal'


def text_of(el):
    '''The text of a paragraph or table, its line breaks and tabs included.'''
    return ''.join((t.text or '') if t.tag == qn('w:t') else '\n'
                   for t in el.iter(qn('w:t'), qn('w:br'), qn('w:tab'))
                   if t.getparent().tag != qn('w:tabs'))


def alignments(doc):
    '''How a paragraph and an equation are aligned when they don't say: {style id: alignment}, None
    for the default paragraph style's, and an equation's under M. Word centers an equation on its
    own line unless the document's settings say otherwise.'''
    styles, found = {s.style_id: s.element for s in doc.styles}, {}
    for sid in styles:
        at, seen = sid, set()
        while at in styles and at not in seen:
            seen.add(at); jc = styles[at].find(qn('w:pPr') + '/' + qn('w:jc'))
            if jc is not None: found[sid] = jc.get(qn('w:val')); break
            based = styles[at].find(qn('w:basedOn'))
            at = based.get(qn('w:val')) if based is not None else None
    default = [i for i, s in styles.items()
               if s.get(qn('w:default')) in ('1', 'true') and s.get(qn('w:type')) == 'paragraph']
    found[None] = found.get(default[0]) if default else None
    jc = doc.settings.element.find(M + 'mathPr/' + M + 'defJc')
    found[M] = jc.get(M + 'val', 'centerGroup') if jc is not None else 'centerGroup'
    return found


def is_aligned_left(p, usual):
    '''False for a paragraph, or an equation on its own line, that is centered or on the right, by
    its own setting, its style's or (for an equation) the document's. usual: alignments().'''
    jc, style = p.find(qn('w:pPr') + '/' + qn('w:jc')), p.find(qn('w:pPr') + '/' + qn('w:pStyle'))
    values = [jc.get(qn('w:val')) if jc is not None
              else usual.get(style.get(qn('w:val')) if style is not None else None)]
    for eq in p.iter(M + 'oMathPara'):
        jc = eq.find(M + 'oMathParaPr/' + M + 'jc')
        values.append(jc.get(M + 'val', 'centerGroup') if jc is not None else usual[M])
    return not any(v in ('center', 'centerGroup', 'right', 'end') for v in values)


def check(path, settings):
    '''Primary function: the problems in one companion, as (where, what) pairs in document order.
    where is the last heading passed.'''
    doc = Document(path); body = doc.element.body
    names = {s.style_id: s.name.lower() for s in doc.styles}
    usual = alignments(doc)
    found = []
    def flag(where, what): found.append((where, what))

    if not (doc.core_properties.title or '').strip(): flag('the document', 'no title')
    lang = doc.styles.element.find('.//' + qn('w:rPrDefault') + '//' + qn('w:lang'))
    if lang is None or not lang.get(qn('w:val')): flag('the document', 'no language')
    if any(True for _ in body.iter(qn('w:ins'), qn('w:del'))):
        flag('the document', 'tracked changes left in')
    with zipfile.ZipFile(path) as z:
        if 'word/comments.xml' in z.namelist() and b'<w:comment ' in z.read('word/comments.xml'):
            flag('the document', 'comments left in')

    where, level, last_slide, under = 'the start', 0, 0, True
    tops = 0
    els = list(body.iterchildren(qn('w:p'), qn('w:tbl')))
    for k, el in enumerate(els):
        if el.tag == qn('w:tbl'):
            under = True
            check_table(el, where, flag)
            for p in el.iter(qn('w:p')): check_text(p, where, settings, flag, usual, in_table=True)
            continue
        name, text = style_name(el, names), text_of(el).strip()
        has_math = any(True for _ in el.iter(M + 'oMath'))
        m = re.match(r'heading (\d)', name)
        if m:
            new = int(m.group(1))
            if not under and new <= level: flag(where, 'a heading with nothing under it')
            if not text: flag(f'after {where}', 'an empty heading')
            where = text[:60] or where
            if new == 1: tops += 1
            if level and new > level + 1: flag(where, f'heading level skipped, {level} then {new}')
            level, under = new, False
            s = SLIDE_RE.match(text)
            if s:
                if int(s.group(1)) != last_slide + 1:
                    flag(where, f'slide {s.group(1)} comes after slide {last_slide}')
                last_slide = int(s.group(2) or s.group(1))
                if last_slide < int(s.group(1)): flag(where, 'a range of slides that runs backward')
            continue
        if not text and not has_math and el.find('.//' + qn('w:drawing')) is None:
            between = 0 < k < len(els) - 1 and els[k - 1].tag == els[k + 1].tag == qn('w:tbl')
            at_end = k == len(els) - 1                        # Word needs one after a last table
            if not between and not at_end: flag(where, 'an empty paragraph')
            continue
        under = True
        if name != 'code': check_text(el, where, settings, flag, usual)
    split = [tr for tr in body.iter(qn('w:tr')) if not is_on(tr, 'w:cantSplit')]
    if split:
        n = len({next(tr.iterancestors(qn('w:tbl'))) for tr in split})
        flag('the document', f'rows that can split over two pages, in {n} table{"s"[:n > 1]}: in '
             'Word, select the table, then Table Properties > Row, and turn off "Allow row to '
             'break across pages"')
    if not under: flag(where, 'a heading with nothing under it')
    if tops != 1: flag('the document', f'{tops} top headings (Heading 1); it should have one')
    return found


def is_on(row, name):
    '''Whether a table row has a setting such as w:tblHeader (a header row) or w:cantSplit. The mark
    can be there and switched off.'''
    mark = row.find(qn('w:trPr') + '/' + qn(name))
    return mark is not None and mark.get(qn('w:val')) not in ('0', 'false', 'off')


# A sentence that runs into text with no capital: "... the letter g. model-predicted text". Not
# after an abbreviation, or before a symbol or a name written small.
RUN_IN_RE = re.compile(r'(?<!\bvs)(?<!\bal)(?<!\bie)(?<!\beg)(?<!\betc)(?<!\bi\.e)(?<!\be\.g)'
                       r'(?<!\bcf)(?<!\bapprox)(?<!\.)(?<=[a-z\d)])\.[”"’)]*\s+'
                       r'(?!(?:mu|sigma|beta|alpha|epsilon|lambda|tau|rho|chi|theta)\b)'
                       r'[a-z][a-z-]{2,}')


def check_table(tbl, where, flag):
    '''A table's own problems: no header row marked, nothing in it, or merged cells.'''
    rows = tbl.findall(qn('w:tr'))
    if not text_of(tbl).strip() and not any(True for _ in tbl.iter(M + 'oMath')):
        flag(where, 'an empty table')
    elif len(rows) > 1 and not is_on(rows[0], 'w:tblHeader'):
        flag(where, f'a table with no header row marked (it starts "{text_of(rows[0])[:30]}")')
    elif len(rows) > 1:
        cells = [text_of(c).strip() or c.find('.//' + M + 'oMath') is not None
                 for c in rows[0].findall(qn('w:tc'))]
        for k, c in enumerate(cells[1:], 2):            # the corner above row labels may be blank
            if not c:
                before = str(cells[k - 2])[:30]
                flag(where, f'column {k} of a table has no header (after "{before}")')
    if any(int(x.get(qn('w:val'), '1')) > 1 for x in tbl.iter(qn('w:gridSpan'))) \
            or any(True for _ in tbl.iter(qn('w:vMerge'))):
        flag(where, f'a table with merged cells (it starts "{text_of(rows[0])[:30]}"): repeat the '
             'value in each cell it covers, so every row reads complete')


def check_text(p, where, settings, flag, usual, in_table=False):
    '''One paragraph's problems. in_table: a cell, where a straight quote mark or a sign may be
    program output, so only alignment, equations and negative numbers are checked.'''
    text = text_of(p); said = f'"{" ".join(text.split())[:50]}"' if text.strip() else 'an equation'
    if not is_aligned_left(p, usual): flag(where, f'not left aligned: {said}')
    for om in p.iter(M + 'oMath'):
        if not ''.join(t.text or '' for t in om.iter(M + 't')).strip():
            flag(where, 'an equation with nothing in it')
    if settings.NEGATIVES_AS_WORD and NEGATIVE_RE.search(text):
        flag(where, f'a negative number as typed: {said}')
    if in_table: return
    if any(br.get(qn('w:type')) in (None, 'textWrapping') for br in p.iter(qn('w:br'))):
        flag(where, f'a line break inside a paragraph: {said}')
    marker = settings.FIGURE_PREFIX if text.startswith(settings.FIGURE_PREFIX) else ''
    run_in = RUN_IN_RE.search(text, len(marker))
    if run_in:
        near = text[max(0, run_in.start() - 20):run_in.end() + 15].strip()
        flag(where, f'a sentence that runs into the next: "{near}"')
    if '[No description]' in text: flag(where, 'a figure with no description')
    if settings.REMOVE_QUOTES and QUOTES_RE.search(text): flag(where, f'quote marks: {said}')
    if settings.SIGNS_AS_WORDS and SIGNS_RE.search(text):
        flag(where, f'a sign or range as typed: {said}')


def main():
    ap = argparse.ArgumentParser(description='Check a finished Word companion.')
    ap.add_argument('docx', help='the companion to check; it is not changed')
    ap.add_argument('--house-style', default='auto', metavar='FILE',
                    help='a filled-in house style (default: the nearest house-style.md beside the '
                         'companion or in a folder above it; "none": the template\'s defaults)')
    args = ap.parse_args()
    if not os.path.isfile(args.docx):
        sys.exit(f'companion_check.py: the file was not found: {args.docx}')
    style = find_house_style(args.docx) if args.house_style == 'auto' else args.house_style
    if style and style != 'none' and not os.path.isfile(style):
        sys.exit(f'companion_check.py: the house style was not found: {style}')
    try: settings = read_house_style(style) if style and style != 'none' else Settings()
    except (UnicodeDecodeError, OSError):
        sys.exit(f'companion_check.py: the house style could not be read as a text file: {style}')
    try: found = check(args.docx, settings)
    except (PackageNotFoundError, zipfile.BadZipFile, KeyError, ValueError):
        sys.exit(f'companion_check.py: not a Word file (.docx) that can be opened: {args.docx}')
    print(f'===== {args.docx}')
    named = style if style and style != 'none' else 'none; the template\'s defaults'
    print(f'  house style: {named}')
    for where, what in found: print(f'  {where}: {what}')
    if not found: print('  nothing flagged')
    print('  not checked here: whether the text matches the slides, and how it sounds')
    sys.exit(1 if found else 0)


if __name__ == '__main__':
    main()
