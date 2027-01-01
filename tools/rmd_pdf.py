#!/usr/bin/env python3
'''
rmd_pdf.py -- remediate an R Markdown PDF after Acrobat's Autotag, and check the result.

pdfTeX writes no tags, so a knitted PDF gets its first tags from Autotag, which guesses wrong in
consistent ways (the guide's rmarkdown.md, step 4). This corrects them from a config file of
approved texts, and checks the result.

This script has three main functions:
    config   draft the config file from the .Rmd (headings, real lists, the fig.alt texts); the
             equation readings are added by hand, once approved (draft_config())
    fix      correct the tags in passes, from the config, then run check (fix())
    check    report what is still wrong; exit with status 1 if anything is (check())

Usage:
    python3 rmd_pdf.py config source.Rmd [-o config.json] [--not-headings "Course 101" "May 2027"]
    python3 rmd_pdf.py fix  autotagged.pdf config.json [-o out.pdf] [--rmd source.Rmd]
    python3 rmd_pdf.py check remediated.pdf config.json [--rmd source.Rmd] [--against autotagged.pdf]

config.json (all texts approved by the instructor before they are written):
  chart_alts      [...]  one per chart, in document order (the .Rmd's fig.alt)
  formula_alts    [...]  one per display equation Autotag tagged as a figure, in document order
  text_formulas   [{"match": "y^=15784+108x", "alt": "..."}]  display equations tagged as text
  headings        {"2": [...], "3": [...]}  heading text by level
  keep_lists      [...]  text identifying real lists to keep as lists
  keep_tables     [...]  text identifying real tables (modelsummary) to keep, with header cells;
                  a table that starts with ##, as R's printed output does, is never kept, and one
                  with a heading over several columns is left as Autotag tagged it, for you to
                  check by hand
  merge_fragments [[fragment, target], ...]  a heading fragment to join to its paragraph
  not_headings    [...]  text starting a heading that isn't one (the course line, the date, a bold
                  lead-in such as "Covariates.")
  not_figures     [...]  text starting a paragraph Autotag tagged as a figure
  merge_ranges    [[page, first MCID, last MCID], ...]  console blocks to merge (page from 1; after pass 1)
  page_numbers    true (default) or false: page numbers tagged as text become artifacts; with
                  false they stay, and check doesn't flag them
  skip_text       [...]  text that is right to skip, such as a running head. Any other text no tag
                  holds stops fix, and any other in the body marked as decoration fails check; both
                  name it by page
  links           {"https://doi.org/...": "Author, year, journal, at doi.org"}
  inline_math     {"neq": " not equal to ", "mu": "mu ", "ll": " much less than "}

Not done here: a whole page Autotag tagged as one paragraph (split it in Acrobat, or by a script
written for that page). Never run Autotag on a corrected file: it discards the corrections. Every knit needs Autotag and
`fix` again, so the config file is kept beside the .Rmd. qpdf --check, a separate program, is an optional
second look at the output.
'''
import argparse, contextlib, filecmp, io, json, logging, os, re, runpy, shutil, subprocess, sys, tempfile
import pikepdf
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from remediate_rmd_pdf import Fixer, norm

HERE = os.path.dirname(os.path.abspath(__file__))
logging.getLogger('pdfminer').setLevel(logging.ERROR)


def run_script(name, args):
    '''Run one of the pass scripts on files, as if from the command line; its printout returned.'''
    out = io.StringIO()
    argv = sys.argv
    try:
        sys.argv = [name] + args
        with contextlib.redirect_stdout(out):
            runpy.run_path(os.path.join(HERE, name), run_name='__main__')
    except BaseException:
        print(out.getvalue().rstrip())          # what the pass printed before it stopped
        raise
    finally:
        sys.argv = argv
    return out.getvalue()


def merge_range(src, dst, page, m1, m2):
    '''Merge the top-level blocks from the one holding MCID m1 to the one holding m2 (page, from 1)
    into one block, its lines rebuilt in visual order: a console block Autotag split in pieces.'''
    f = Fixer(src); pos = f.char_positions(src)
    doc = f.kids(f.root)[0]; dk = f.kids(doc)
    a, _ = f.block_of((page - 1, m1)); b, _ = f.block_of((page - 1, m2))     # Fixer counts pages from 0
    ia = next(i for i, k in enumerate(dk) if f.is_elem(k) and k.objgen == a.objgen)
    ib = next(i for i, k in enumerate(dk) if f.is_elem(k) and k.objgen == b.objgen)
    moved = []
    for blk in dk[ia + 1:ib + 1]:
        for k in f.kids(blk):
            if isinstance(k, int) and '/Pg' in blk:
                k = pikepdf.Dictionary(Type=pikepdf.Name.MCR, Pg=blk.Pg, MCID=k)
            moved.append(k)
    f.set_kids(a, f.kids(a) + moved)
    a.S = pikepdf.Name.Div
    f.set_kids(doc, dk[:ia + 1] + dk[ib + 1:])
    f.rebuild_lines(a, pos)
    f.pdf.save(dst)
    return f'merged blocks {ia} to {ib} on page {page}'


def not_figures(src, dst, starts):
    '''Figures whose text starts with one of `starts` become paragraphs (a paragraph holding some
    inline math, which would otherwise be taken for a display equation).'''
    f = Fixer(src); n = 0
    for e, _ in f.elems():
        if str(e.S) == '/Figure' and any(norm(f.text(e)).startswith(norm(t)) for t in starts):
            e.S = pikepdf.Name.P; n += 1
            if '/Alt' in e: del e['/Alt']
    f.pdf.save(dst)
    return f'figures that are paragraphs: {n} of {len(starts)}'


def number_paragraphs(f):
    '''[(page index, MCID, tag)] for paragraphs holding only their page's number, in its margin
    (Fixer.is_page_number()): a 4 in the output on page 4 is data. Each page's content is parsed
    once; a paragraph is read in full only if its marked content is the number.'''
    out = []
    for i, page in enumerate(f.pdf.pages):
        arr = f.pt_array(page)
        ops = f.ops(i)
        for m in range(len(arr)):
            el = arr[m]
            if not isinstance(el, pikepdf.Dictionary) or str(el.S) != '/P':
                continue
            span = f.mc_span(ops, m)
            if not span:
                continue
            txt = ''.join(bytes(o[0]).decode('latin-1') if str(op) == 'Tj' else
                          ''.join(bytes(x).decode('latin-1') for x in o[0] if isinstance(x, pikepdf.String))
                          for o, op in ops[span[0] + 1:span[1]] if str(op) in ('Tj', 'TJ'))
            if txt.strip() == str(i + 1) and f.text(el).strip() == str(i + 1) \
                    and len(f.refs(el)) == 1 and f.is_page_number(i, m):
                out.append((i, m, el))
    return out


def page_numbers(src, dst, skip=()):
    '''Page numbers Autotag tagged as their own paragraph become pagination artifacts. skip is the
    config's skip_text, for artifact_orphans().'''
    f = Fixer(src); n = 0
    for i, m, el in number_paragraphs(f):
        par = el.P
        par.K = pikepdf.Array([x for x in par.K if not (isinstance(x, pikepdf.Dictionary) and x.objgen == el.objgen)])
        f.pt_array(f.pdf.pages[i])[m] = None
        n += 1
    f.log = []
    f.artifact_orphans(skip)
    f.pdf.save(dst)
    return f'page numbers made artifacts: {n}' + ('\n' + '\n'.join(f.log) if f.log else '')


def footnotes(src, dst):
    '''Footnote tags side by side (the notes under a model table, a significance-stars legend)
    become one paragraph. A knitted worksheet's footnotes, if any, are left: only notes Autotag
    made from table notes come in runs like this, or stand under a table.'''
    f = Fixer(src); n = 0; done = set()
    for e, parent in list(f.elems()):
        if str(e.S) != '/Footnote' or e.objgen in done:
            continue
        sib = f.kids(parent)
        i = next(k for k, x in enumerate(sib) if f.is_elem(x) and x.objgen == e.objgen)
        run = [e]
        for x in sib[i + 1:]:
            if not (f.is_elem(x) and str(x.S) == '/Footnote'): break
            run.append(x)
        prev = next((x for x in reversed(sib[:i]) if f.is_elem(x)), None)
        if len(run) == 1 and not (prev is not None and str(prev.S) == '/Table'):
            continue
        for b in run[1:]:
            moved = []
            for k in f.kids(b):
                if isinstance(k, int):
                    moved.append(pikepdf.Dictionary(Type=pikepdf.Name.MCR, Pg=b.Pg, MCID=k))
                    f.pt_array(pikepdf.Page(b.Pg))[k] = e
                elif isinstance(k, pikepdf.Dictionary) and k.get('/Type') == '/MCR':
                    moved.append(k); f.pt_array(pikepdf.Page(k.Pg))[int(k.MCID)] = e
                else:
                    if f.is_elem(k): k.P = e
                    moved.append(k)
            f.set_kids(e, f.kids(e) + moved)
            f.set_kids(parent, [k for k in f.kids(parent) if not (f.is_elem(k) and k.objgen == b.objgen)])
            done.add(b.objgen)
        e.S = pikepdf.Name.P; done.add(e.objgen); n += 1
    f.pdf.save(dst)
    return f'table notes tagged as footnotes made paragraphs: {n}'


def _nums_nodes(nt):
    if '/Nums' in nt: yield nt
    for k in nt.get('/Kids', []): yield from _nums_nodes(k)


# An address with a real host. Parentheses may follow it (wikipedia.org/wiki/Mean_(statistics)), so
# code that happens to look like one ends up listed as an undescribed link, not removed.
GOOD_URI = re.compile(r'^(?:mailto:\S+|https?://[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*'
                      r'\.[A-Za-z]{2,}(?::\d+)?(?:[/?#]\S*)?)$')


def false_link_tags(f):
    '''The Link and Reference tags with no link behind them: no link annotation (OBJR) in the tag or
    in anything it holds. Autotag tags bits of code this way ("# ", the $ in pca$x), and a screen
    reader says "link" in the middle of the line. A Reference around a real link isn't one, nor is a
    Reference that holds something else, such as a note's number.'''
    def holds(e, test):
        return any(test(k) or (f.is_elem(k) and holds(k, test)) for k in f.kids(e))
    real = lambda k: isinstance(k, pikepdf.Dictionary) and k.get('/Type') == '/OBJR'
    link = lambda k: f.is_elem(k) and str(k.S) == '/Link'
    return [e for e, _ in f.elems() if str(e.S) in ('/Link', '/Reference') and not holds(e, real)
            and (str(e.S) == '/Link' or holds(e, link))]


def broken_link_tags(f):
    '''The tags that point at a link, or other annotation, that no page has, so there is nothing to
    follow. fix leaves these as they are and check fails: the link may have to be put back.'''
    there = {a.objgen for pg in f.pdf.pages for a in pg.get('/Annots', [])}
    points = lambda k: isinstance(k, pikepdf.Dictionary) and k.get('/Type') == '/OBJR'
    gone = lambda k: k.get('/Obj') is None or k.Obj.objgen not in there
    return [e for e, _ in f.elems() if any(points(k) and gone(k) for k in f.kids(e))]


def links(src, dst, described):
    '''A link Autotag made from code (its address isn't one: "https://sqrt(0.98") is removed: the
    annotation, its entry in the structure, and the Link tag, whose text stays as text. So is a Link
    tag with no link behind it (false_link_tags()). Each other link whose address is in `described`
    gets its description (/Contents); an address there is never removed, since it was approved. The
    addresses removed are listed.'''
    f = Fixer(src); p = f.pdf; bogus = []; n = 0
    for pg in p.pages:
        keep = pikepdf.Array(); changed = False
        for a in pg.get('/Annots', []):
            uri = str(a.get('/A', {}).get('/URI', ''))
            code = uri and uri not in described and not GOOD_URI.match(uri)
            if a.get('/Subtype') == '/Link' and code:
                sp = a.get('/StructParent')
                for node in (_nums_nodes(p.Root.StructTreeRoot.ParentTree) if sp is not None else []):
                    arr = list(node.Nums)
                    for i in range(0, len(arr), 2):
                        if int(arr[i]) == int(sp):
                            el = arr[i + 1]
                            k = el.K if isinstance(el.K, pikepdf.Array) else pikepdf.Array([el.K])
                            el.K = pikepdf.Array([x for x in k if not (isinstance(x, pikepdf.Dictionary) and x.get('/Type') == '/OBJR')])
                            el.S = pikepdf.Name.Span
                            if str(el.P.S) == '/Reference': el.P.S = pikepdf.Name.Span
                            node.Nums = pikepdf.Array(arr[:i] + arr[i + 2:])
                            break
                bogus.append(uri); changed = True
                continue
            if a.get('/Subtype') == '/Link' and uri in described:
                a.Contents = pikepdf.String(described[uri]); n += 1
            keep.append(a)
        if changed: pg.Annots = keep
    false = false_link_tags(f)
    for e in false: e.S = pikepdf.Name.Span
    p.save(dst)
    return (f'links made from code removed: {len(bogus)}; '
            f'link tags with no link made text: {len(false)}; links described: {n}'
            + ''.join(f'\n  removed, check that it is code: {u}' for u in bogus))


def rmd_body(s):
    '''An .Rmd's text outside its YAML header and its code chunks (any language), where its
    headings and lists are.'''
    body = re.sub(r'^```.*?^```[ \t]*$', '', s, flags=re.S | re.M)
    return body.split('\n---\n', 1)[1] if body.startswith('---') else body


def rmd_headings(s):
    '''[(level, text)] for every heading in an .Rmd (# to ######) outside code chunks, in order.
    Pandoc's attributes after a heading ({#id}, {-}, {.unnumbered}) and markdown marks are left
    out, as they aren't in the PDF's text.'''
    out = []
    for m in re.finditer(r'^(#{1,6})[ \t]+(.+?)[ \t]*$', rmd_body(s), flags=re.M):
        text = re.sub(r'\s*\{[^{}]*\}\s*$', '', m.group(2))
        out.append((len(m.group(1)), re.sub(r'[`*_]', '', text).strip()))
    return out


# A chunk's fig.alt, in its header (fig.alt = "..." or '...') or as a chunk option line inside it
# (#| fig.alt: "..." or #| fig-alt: ...).
FIG_ALT_RE = re.compile(r'''fig[.-]alt\s*[=:]\s*(?:(["'])(.*?)(?<!\\)\1|([^"'\s,}][^\n]*?))\s*(?:,|\}|$)''', re.M)


# A chunk option line's value runs to the end of the line, commas included.
FIG_ALT_LINE_RE = re.compile(r'^#\|[ \t]*fig[.-]alt[ \t]*:[ \t]*([^"\'\s|>!][^\n]*?)[ \t]*$', re.M)


def rmd_fig_alts(s):
    '''Each chunk's fig.alt text, in document order (header option or #| option line). A fig.alt
    given by a variable, not text, is listed as written, for the instructor to replace.'''
    out = []
    for chunk in re.finditer(r'^```\{r[^\n]*\}[ \t]*\n.*?^```', s, flags=re.S | re.M):
        line = FIG_ALT_LINE_RE.search(chunk.group(0))
        m = FIG_ALT_RE.search(chunk.group(0))
        if line:
            out.append(line.group(1))
        elif m:
            out.append(m.group(2) if m.group(1) else m.group(3).strip())
    return out


def draft_config(rmd, not_headings):
    '''Primary function for config: a config drafted from the .Rmd: headings by level, the first item of each list (to keep
    real lists as lists), and the fig.alt texts in order. formula_alts starts empty: each display
    equation's reading is drafted and approved, then added in order.'''
    with open(rmd, encoding='utf-8') as fh: s = fh.read()
    strip = lambda t: re.sub(r'[`*_]', '', t).strip()
    body = rmd_body(s)
    heads = {}
    for level, text in rmd_headings(s):
        heads.setdefault(str(level), []).append(text)
    keep, prev_list = [], False
    for line in body.split('\n'):
        m = re.match(r'^\s*(?:[*-]|\d+\.) (.+)$', line)
        if m and not prev_list:
            keep.append(re.sub(r'\s+', ' ', strip(m.group(1)).replace('\\', ''))[:45].strip())
        prev_list = bool(m) or (prev_list and line.startswith('    '))
    return {'chart_alts': rmd_fig_alts(s), 'formula_alts': [], 'headings': heads,
            'keep_lists': keep, 'keep_tables': [], 'text_formulas': [], 'not_headings': not_headings,
            'not_figures': [], 'merge_ranges': [], 'links': {},
            'inline_math': {'neq': ' not equal to ', 'mu': 'mu ', 'll': ' much less than '}}


def fix(src, cfg_path, out, rmd=None):
    '''
    Primary function for correcting an Autotagged PDF's tags from the config, writing out (never
    over an existing file), then run check(). The passes, in order:

      0. not_figures: paragraphs holding some inline math that Autotag tagged as a figure (config).
      1. remediate_rmd_pdf.py (4b, 4c): each figure sorted into a chart (its approved fig.alt text),
         a display equation (a formula with its approved reading) or misfiled text; code and console
         output retagged as text; real lists and tables kept; headings checked against the config;
         text-only pieces of a chart moved out of it; reading order rebuilt where it jumps back.
      2. merge_ranges: console blocks Autotag split, merged by hand-picked range (config, optional).
      3. rmd_pdf_postfix.py (4b, 4c): equations Autotag tagged as text; the subtitle and date
         untagged as headings; blocks a reading-order jump crosses merged and rebuilt.
      4. Page numbers tagged as text become pagination artifacts.
      5. Notes under a table that Autotag tagged as footnotes (a significance-stars legend) become
         one paragraph; a link Autotag made from code ("https://sqrt(0.98") is removed, its text
         kept; a link tag with no link behind it becomes text; each other link gets a description
         (/Contents) from the config.
      6. rmd_pdf_inline_math.py (4d): spoken text for inline symbols pdfTeX draws in ways a screen
         reader misreads (the not-equal slash heard as "equals", mu as "micro").
    '''
    with open(cfg_path, encoding='utf-8') as fh: cfg = json.load(fh)
    if os.path.exists(out):
        sys.exit(f'{out} exists; refusing to overwrite')
    tmp = tempfile.mkdtemp()
    step = [0]
    def nxt():
        step[0] += 1
        return os.path.join(tmp, f'step{step[0]}.pdf')
    first = src
    if cfg.get('not_figures'):
        first = nxt(); print('== 0. ' + not_figures(src, first, cfg['not_figures']))
    cur = nxt()
    print('== 1. figures, equations, code, headings (remediate_rmd_pdf.py)')
    print(run_script('remediate_rmd_pdf.py', [first, cur, cfg_path]).rstrip())
    for page, m1, m2 in cfg.get('merge_ranges', []):
        new = nxt(); print('== 2. ' + merge_range(cur, new, page, m1, m2)); cur = new
    new = nxt()
    print('== 3. text equations, false headings, split blocks (rmd_pdf_postfix.py)')
    print(run_script('rmd_pdf_postfix.py', [cur, new, cfg_path]).rstrip()); cur = new
    if cfg.get('page_numbers', True):
        new = nxt(); print('== 4. ' + page_numbers(cur, new, cfg.get('skip_text', []))); cur = new
    new = nxt(); print('== 5. ' + footnotes(cur, new)); cur = new
    new = nxt(); print('== 5b. ' + links(cur, new, cfg.get('links', {}))); cur = new
    new = nxt()
    print('== 6. inline symbols (rmd_pdf_inline_math.py)')
    print(run_script('rmd_pdf_inline_math.py', [cur, new, cfg_path]).rstrip()); cur = new
    shutil.copyfile(cur, out)
    shutil.rmtree(tmp, ignore_errors=True)
    print(f'wrote {out}')
    return check(out, cfg_path, rmd, src)


def check(path, cfg_path, rmd=None, against=None):
    '''
    Primary function for checking a remediated PDF. Returns the number of 
    failed checks. The checks cover:
    - Marked content with an MCID belongs to a tag, and no text is 
    drawn outside marked content.
    - No text in the body of a page is marked as decoration, which a screen
    reader skips.
    - Chart descriptions match the approved texts in the config, in order.
    - Formula readings match the approved readings in the config. The readings
    are compared without regard to order because the config lists two kinds
    of formulas separately.
    - The document has a language and a title set to display in the window.
    - Links have descriptions, and every link tag has a link behind it, on a page.
    - The script finds no backward jumps in reading order or page numbers
    tagged as text.
    
    If rmd is supplied, compare the PDF's headings with the R Markdown source. 
    If against is supplied, compare rendered pages with the Autotagged PDF.
    
    The function reports its findings and does not change the PDF.
    '''
    with open(cfg_path, encoding='utf-8') as fh: cfg = json.load(fh)
    pdf = pikepdf.open(path); f = Fixer(path)
    fails = []
    def report(ok, what, detail=''):
        print(f'  {"ok  " if ok else "FAIL"} {what}' + (f': {detail}' if detail else ''))
        if not ok: fails.append(what)
    print(f'===== {path}')
    # every marked piece of content belongs to a tag, and no text is drawn outside marked content
    total = bad = loose = 0
    def held(operands, op, named):              # marked content that is an artifact, or has an MCID
        if str(operands[0]) == '/Artifact': return True
        props = operands[1] if op == 'BDC' else {}
        if isinstance(props, pikepdf.Name): props = named.get(str(props)) or {}
        return '/MCID' in props
    for pi, page in enumerate(pdf.pages):
        arr = f.pt_array(page)
        named = (page.get('/Resources') or {}).get('/Properties') or {}
        inside = []                                 # for each marked content we are in, held()
        for operands, op in pikepdf.parse_content_stream(page):
            op = str(op)
            if op in ('BDC', 'BMC'):
                inside.append(held(operands, op, named))
            elif op == 'EMC':
                if inside: inside.pop()
            elif op in ('Tj', 'TJ', "'", '"') and not any(inside):
                loose += 1
            if op == 'BDC' and str(operands[0]) != '/Artifact' and isinstance(operands[1], pikepdf.Dictionary) \
                    and '/MCID' in operands[1]:
                m = int(operands[1].MCID); total += 1
                el = arr[m] if m < len(arr) else None
                if not isinstance(el, pikepdf.Dictionary) or not any(p == pi and mc == m for p, mc, *_ in f.refs(el)):
                    bad += 1
    report(bad == 0, 'all marked content belongs to a tag', f'{total - bad} of {total} pieces')
    report(loose == 0, 'no text outside marked content', f'{loose} text operations' if loose else '')
    hidden = f.skipped_text(path, cfg.get('skip_text', []))
    report(not hidden, 'no text in the body marked as decoration', '; '.join(
        f'page {n}: {t[:50]!r}' for n, t in hidden[:5]) + ('; ...' if len(hidden) > 5 else ''))
    # a figure or formula with no text of its own counts as an empty one, so the lists don't match
    alts = lambda tag: [str(e.get('/Alt', '')) for e, _ in f.elems() if str(e.S) == tag]
    bare = lambda texts: f', {texts.count("")} with no text' if '' in texts else ''
    formulas = alts('/Formula')
    expected = cfg.get('formula_alts', []) + [t['alt'] for t in cfg.get('text_formulas', [])]
    report(sorted(formulas) == sorted(expected), 'formulas carry the approved readings',
           f'{len(formulas)} found, {len(expected)} approved' + bare(formulas))
    charts = alts('/Figure')
    report(charts == cfg.get('chart_alts', []), 'charts carry the approved descriptions, in order',
           f'{len(charts)} found, {len(cfg.get("chart_alts", []))} approved' + bare(charts))
    if rmd:
        hs = [(str(e.S), norm(f.text(e))) for e, _ in f.elems() if re.match(r'/H\d', str(e.S))]
        with open(rmd, encoding='utf-8') as fh: source = fh.read()
        exp = [('/H%d' % level, norm(text)) for level, text in rmd_headings(source)]
        missing = [t for t in exp if t not in hs]; extra = [t for t in hs if t not in exp]
        report(hs == exp, 'headings match the .Rmd', f'{len(hs)} tagged, {len(exp)} in the .Rmd'
               + (f'; missing {missing[:2]}' if missing else '') + (f'; extra {extra[:2]}' if extra else ''))
    title = pdf.docinfo.get('/Title') if pdf.trailer.get('/Info') is not None else None
    vp = pdf.Root.get('/ViewerPreferences')
    report(bool(title and str(title).strip()) and vp is not None and bool(vp.get('/DisplayDocTitle')),
           'a title, shown in the window', str(title or '(none)'))
    report(bool(str(pdf.Root.get('/Lang', '')).strip()), 'a language', str(pdf.Root.get('/Lang', '(none)')))
    links = [a for pg in pdf.pages for a in pg.get('/Annots', []) if a.get('/Subtype') == '/Link']
    undescribed = [str(a.get('/A', {}).get('/URI', '')) for a in links if not str(a.get('/Contents', '')).strip()]
    false = false_link_tags(f)
    report(not false, 'no link tags without a link', f'{len(false)} tags' if false else '')
    broken = broken_link_tags(f)
    report(not broken, 'every link tag reaches a link on a page', f'{len(broken)} don\'t: '
           + '; '.join(repr(f.text(e).strip()[:40]) for e in broken[:3]) if broken else '')
    report(not undescribed, 'every link described', f'{len(links)} links' + (f'; not: {undescribed[:3]}' if undescribed else ''))
    merged = [e for e, _ in f.elems() if str(e.S) in ('/TH', '/TD') and f.spans(e)]
    if merged:
        print(f'  LOOK merged cells in a table, such as {f.text(merged[0]).strip()[:40]!r}: check its '
              'rows and header cells by hand')
    jumps = f.backward_jumps(f.char_positions(path))
    report(not jumps, 'no reading order jumping back', f'{len(jumps)} left, at ' + '; '.join(
        f'page {a[0] + 1} MCID {a[1]} then {b[1]}' for a, b in jumps[:3])
        + ' (merge the blocks with merge_ranges: [page, first MCID, last MCID])' if jumps else '')
    pn = [i + 1 for i, _, _ in number_paragraphs(f)] if cfg.get('page_numbers', True) else []
    report(not pn, 'no page number tagged as text', f'pages {pn[:5]}' if pn else '')
    if against:
        with tempfile.TemporaryDirectory() as t:
            for tag, fp in (('a', against), ('b', path)):
                subprocess.run(['pdftoppm', '-r', '40', '-png', fp, f'{t}/{tag}'], check=True)
            pngs = sorted(x for x in os.listdir(t) if x.startswith('a'))
            same = all(filecmp.cmp(f'{t}/{x}', f'{t}/b{x[1:]}', shallow=False) for x in pngs)
        report(same, 'every page renders as the Autotagged file did', f'{len(pngs)} pages')
    print('  then: Acrobat\'s accessibility checker (fonts reported as not embedded, the plots\' labels, are expected)')
    return len(fails)


def main():
    ap = argparse.ArgumentParser(description='Remediate an Autotagged R Markdown PDF from a config of approved texts, and check it.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    g = sub.add_parser('config', help='draft a config file from the .Rmd')
    g.add_argument('rmd'); g.add_argument('-o', '--out'); g.add_argument('--not-headings', nargs='*', default=[])
    a = sub.add_parser('fix', help='run every pass on an Autotagged PDF, then the checks')
    a.add_argument('pdf'); a.add_argument('config'); a.add_argument('-o', '--out'); a.add_argument('--rmd')
    c = sub.add_parser('check', help='the checks only')
    c.add_argument('pdf'); c.add_argument('config'); c.add_argument('--rmd'); c.add_argument('--against', metavar='autotagged.pdf')
    args = ap.parse_args()
    if args.cmd == 'config':
        out = args.out or re.sub(r'\.Rmd$', '', args.rmd, flags=re.I) + '_pdf_config.json'
        if os.path.exists(out): sys.exit(f'{out} exists; refusing to overwrite')
        cfg = draft_config(args.rmd, args.not_headings)
        json.dump(cfg, open(out, 'w', encoding='utf-8'), indent=1, ensure_ascii=False)
        print(f'wrote {out}: {len(cfg["chart_alts"])} chart descriptions, '
              f'{sum(len(v) for v in cfg["headings"].values())} headings, {len(cfg["keep_lists"])} lists kept')
        print('add formula_alts (each display equation\'s approved reading, in order), and not_headings '
              '(the course line, the date) if not given')
        return
    if args.cmd == 'fix':
        out = args.out or re.sub(r'(_autotagged)?\.pdf$', '', args.pdf) + '_remediated.pdf'
        bad = fix(args.pdf, args.config, out, args.rmd)
    else:
        bad = check(args.pdf, args.config, args.rmd, args.against)
    sys.exit(1 if bad else 0)


if __name__ == '__main__':
    main()
