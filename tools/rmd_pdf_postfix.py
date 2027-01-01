#!/usr/bin/env python3
'''
rmd_pdf_postfix.py -- the second pass over an Autotagged R Markdown PDF, after remediate_rmd_pdf.py.

Two corrections the first pass doesn't make (the guide's rmarkdown.md, steps 4b and 4c). rmd_pdf.py
runs it with the other passes; it can also be run on its own.

This script has two main functions:
    tag_fixes     display equations Autotag tagged as text become formulas with their approved
                  reading; the subtitle and date blocks under the title stop being headings
    merge_jumps   top-level blocks that a reading-order jump crosses (a console line Autotag split
                  across two neighboring blocks) are merged and their lines rebuilt in visual
                  order, until no jumps are left

Usage:
    python3 rmd_pdf_postfix.py in.pdf out.pdf config.json

Two optional config keys:
  text_formulas   [{"match": "...", "alt": "..."}]  display equations Autotag tagged as /P text;
                  "match" is compared with the tag's text, spaces removed (e.g. "y^=15784+108x")
  not_headings    ["Course 101", "October 2026"]  heading tags (/H1 to /H6) whose text starts with
                  one of these become /P
'''
import json, os, re, sys
import pikepdf
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from remediate_rmd_pdf import Fixer, refuse_existing, remove_temp_pdfs, temp_pdf

def tag_fixes(f, cfg):
    '''Display equations tagged as text become /Formula with their approved reading; headings
    that aren't (not_headings) become /P. Returns the log of changes.'''
    log = []
    for e, parent in list(f.elems()):
        s = str(e.S); t = f.text(e).strip()
        for tf in cfg.get('text_formulas', []):
            if s == '/P' and t.replace(' ', '') == tf['match']:
                e.S = pikepdf.Name.Formula; e.Alt = pikepdf.String(tf['alt'])
                log.append(f'text -> /Formula: {t!r}')
        if re.match(r'/H\d$', s) and any(t.startswith(p) for p in cfg.get('not_headings', [])):
            e.S = pikepdf.Name.P
            log.append(f'{s} -> /P: {t!r}')
    return log

def merge_jumps(path):
    '''
    Primary function for the reading order: up to four rounds of finding reading-order jumps and,
    for each, merging the two neighboring top-level blocks it crosses (or, within one block,
    rebuilding its lines in visual order). Returns the path of the last file written.
    '''
    cur = path
    for rnd in range(4):
        f = Fixer(cur)
        pos = f.char_positions(cur)
        bad = f.backward_jumps(pos)
        print(f'round {rnd}: reading-order jumps {len(bad)}')
        if not bad:
            return cur
        doc = f.kids(f.root)[0]
        done = set()
        for a, b in bad:
            ba, _ = f.block_of(a); bb, _ = f.block_of(b)
            if ba is None or bb is None:
                continue
            if ba.objgen == bb.objgen:
                f.rebuild_lines(ba, pos); continue
            if ba.objgen in done or bb.objgen in done:
                continue
            dk = f.kids(doc)
            ia = next(i for i, k in enumerate(dk) if f.is_elem(k) and k.objgen == ba.objgen)
            ib = next(i for i, k in enumerate(dk) if f.is_elem(k) and k.objgen == bb.objgen)
            if ib != ia + 1:
                print('  not neighbors, left alone:', a, b); continue
            # A bare MCID takes its page from its parent tag: give it an explicit page before
            # moving it, or it is lost when the merged block is rebuilt.
            moved = []
            for k in f.kids(bb):
                if isinstance(k, int) and '/Pg' in bb:
                    k = pikepdf.Dictionary(Type=pikepdf.Name.MCR, Pg=bb.Pg, MCID=k)
                moved.append(k)
            f.set_kids(ba, f.kids(ba) + moved)
            f.set_kids(doc, [k for k in dk if not (f.is_elem(k) and k.objgen == bb.objgen)])
            f.rebuild_lines(ba, pos)
            done |= {ba.objgen, bb.objgen}
        print('\n'.join(f.log))
        cur = temp_pdf(); f.pdf.save(cur)
    return cur

def main():
    '''Primary function: the tag fixes, then the reading-order merges, then save.'''
    if len(sys.argv) < 4 or {'-h', '--help'} & set(sys.argv[1:]):
        sys.exit('usage: python3 rmd_pdf_postfix.py in.pdf out.pdf config.json\n'
                 'Usually run by rmd_pdf.py fix, which runs every pass in order: '
                 'python3 rmd_pdf.py fix --help')
    src, dst, cfgp = sys.argv[1:4]
    refuse_existing(dst)
    with open(cfgp, encoding='utf-8') as fh: cfg = json.load(fh)
    f = Fixer(src)
    print('\n'.join(tag_fixes(f, cfg)))
    tmp = temp_pdf(); f.pdf.save(tmp)
    final = Fixer(merge_jumps(tmp))
    print('reading-order jumps left:', len(final.backward_jumps(final.char_positions(final.pdf.filename))))
    final.pdf.save(dst)
    print('saved', dst)
    remove_temp_pdfs()

if __name__ == '__main__':
    main()
