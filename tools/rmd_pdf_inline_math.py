#!/usr/bin/env python3
'''
rmd_pdf_inline_math.py -- the third pass over an Autotagged R Markdown PDF: spoken text for inline
math symbols a screen reader would misread.

pdfTeX draws some inline symbols in ways a screen reader can't voice correctly (the guide's
rmarkdown.md, step 4d):
  \\neq  a negation slash (U+0338; math-symbols font code 0x36) laid over '='  -> heard as "equals"
  \\mu   U+00B5 MICRO SIGN (math-italic font code 0x16)                       -> "micro"
  \\ll   U+226A (math-symbols code 0x1C)                                      -> often silent
This gives each one its own marked content and its own /Span carrying the spoken text (/ActualText);
the '=' under a negation slash gets an empty one. rmd_pdf.py runs it with the other passes; it can
also be run on its own.

Usage:
    python3 rmd_pdf_inline_math.py in.pdf out.pdf config.json

The readings come from the config key `inline_math` ({"neq": ..., "mu": ..., "ll": ...}), or else
DEFAULT.
'''
import json, os, re, sys
import pikepdf
from pikepdf import Name, Dictionary
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from remediate_rmd_pdf import Fixer, refuse_existing

# Readings used when the config gives none ('eq_under_slash': the '=' under the not-equal slash,
# which is silenced so the slash's reading stands for both).
DEFAULT = {'neq': ' not equal to ', 'mu': 'mu ', 'll': ' much less than ', 'eq_under_slash': ''}
# (font name pattern, glyph code, key): which glyph in which font is which symbol.
GLYPHS = [(r'MathSymbols|CMSY', b'6', 'neq'), (r'MathSymbols|CMSY', b'\x1c', 'll'),
          (r'MathItalic|CMMI', b'\x16', 'mu')]
# The operators that show text.
SHOW = ('Tj', 'TJ')

def shown(o, op):
    '''The bytes one show-text operator draws.'''
    return bytes(o[0]) if op == 'Tj' else b''.join(bytes(x) for x in o[0] if isinstance(x, pikepdf.String))

def find_target(f, pi, done):
    '''The first symbol on page pi still to handle: (operator index, MCID, key), or None. A symbol
    drawn by the same operator as other text is logged and left alone.'''
    page = f.pdf.pages[pi]; fonts = page.Resources.Font
    ops = f.ops(pi); stack = []; font = ''; after_slash = False
    for i, (o, op) in enumerate(ops):
        op = str(op)
        if op == 'BDC':
            stack.append(int(o[1].MCID) if isinstance(o[1], Dictionary) and '/MCID' in o[1] else None)
        elif op == 'BMC':
            stack.append(None)
        elif op == 'EMC':
            stack.pop()
        elif op == 'Tf':
            font = str(fonts[str(o[0])].BaseFont)
        elif op in SHOW:
            b = shown(o, op); key = None
            if after_slash and b == b'=':
                key = 'eq_under_slash'
            else:
                for pat, code, k in GLYPHS:
                    if re.search(pat, font) and code in b:
                        key = k
                        if b != code:
                            f.log.append(f'  p{pi+1} op {i}: {k} glyph shares a text op with {b!r}, LEFT ALONE')
                            key = None
            after_slash = key == 'neq'
            if key and stack and stack[-1] is not None and (pi, stack[-1]) not in done:
                return i, stack[-1], key
    return None

def kid_index(f, owner, m):
    '''Where MCID m sits among its owning tag's kids.'''
    for j, k in enumerate(f.kids(owner)):
        if (isinstance(k, int) and int(k) == m) or (isinstance(k, Dictionary) and k.get('/Type') == '/MCR' and int(k.MCID) == m):
            return j
    raise ValueError(f'MCID {m} not in its owner')

def insert_mcid_before(f, pi, owner, m, new):
    '''Add the new MCID to m's owner just before m, and record its owner in the parent tree.'''
    ks = f.kids(owner); ks.insert(kid_index(f, owner, m), new); f.set_kids(owner, ks)
    f.pt_array(f.pdf.pages[pi])[new] = owner

def main():
    '''
    Primary function: on each page, give each symbol its own piece of marked content (splitting off
    the text before or after it) and its own /Span with the spoken text, then save.
    '''
    if len(sys.argv) < 4 or {'-h', '--help'} & set(sys.argv[1:]):
        sys.exit('usage: python3 rmd_pdf_inline_math.py in.pdf out.pdf config.json\n'
                 'Usually run by rmd_pdf.py fix, which runs every pass in order: '
                 'python3 rmd_pdf.py fix --help')
    src, dst, cfgp = sys.argv[1:4]
    refuse_existing(dst)
    with open(cfgp, encoding='utf-8') as fh: cfg = json.load(fh)
    read = dict(DEFAULT, **cfg.get('inline_math', {}))
    f = Fixer(src); done = set()
    for pi in range(len(f.pdf.pages)):
        for _ in range(500):
            t = find_target(f, pi, done)
            if t is None:
                break
            i, m, key = t
            ops = f.ops(pi); s, e = f.mc_span(ops, m)
            texts = [j for j in range(s + 1, e) if str(ops[j][1]) in SHOW]
            arr = f.pt_array(f.pdf.pages[pi]); owner = arr[m]
            tag = ops[s][0][0]
            if texts[0] != i:            # text before the glyph: split it off
                new = f.split_first_part(pi, m, i - 1, tag); insert_mcid_before(f, pi, owner, m, new)
                continue
            if texts[-1] != i:           # text after the glyph: split the glyph off
                new = f.split_first_part(pi, m, i, tag); insert_mcid_before(f, pi, owner, m, new)
                continue
            # the glyph is alone in MCID m: give it its own /Span with ActualText
            if str(owner.S) == '/Span' and len(f.kids(owner)) == 1:
                span = owner
            else:
                span = f.pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.Span, P=owner,
                                                      Pg=f.pdf.pages[pi].obj, K=m))
                ks = f.kids(owner); ks[kid_index(f, owner, m)] = span; f.set_kids(owner, ks)
                arr[m] = span
            span.ActualText = pikepdf.String(read[key])
            done.add((pi, m))
            f.log.append(f'  p{pi+1} MCID {m}: {key} -> {read[key]!r}')
    print('\n'.join(f.log) or 'no inline math symbols found')
    f.pdf.save(dst)
    print('saved', dst)

if __name__ == '__main__':
    main()
