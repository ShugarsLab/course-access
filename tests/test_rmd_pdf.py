'''Tests for rmd_pdf.py, on an .Rmd and small tagged PDFs built here (no knitted or Autotagged file
is needed): the headings, lists and fig.alt texts drafted from an .Rmd, outside its YAML header and
code chunks; the config command, which never overwrites; which link addresses count as real; the
links pass, which removes a link Autotag made from code, makes a link tag with no link behind it
text, and describes the others; R's printed output, never kept as a table; and check, which passes
a correct file and fails a chart description that isn't the approved one, text outside marked
content or marked as decoration, an undescribed link, a link tag with no link or one that no page
has, and headings that don't match the .Rmd. Text no tag holds stops the repair, and a number is a
page number only in the page's margin. The rest of the passes that need an Autotagged PDF are not
tested here.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import contextlib, io, json, os, subprocess, sys, tempfile, unittest
import pikepdf

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, HERE); sys.path.insert(0, TOOLS)
import remediate_rmd_pdf, rmd_pdf
from papers import Paper

CHART = 'A scatter plot of income against years of schooling, rising steadily.'
READING = 'y hat equals 15784 plus 108 x'

RMD = '''---
title: "Problem set 4"
output: pdf_document
---

# Setup {#setup}

Load the data first.

```{r load}
# a comment, not a heading
library(dplyr)
```

## Data *and* methods {-}

- the survey file
- the codebook

1. Fit the model
2. Plot it

```{r scatter, fig.alt="''' + CHART + '''"}
plot(x, y)
```

```{r}
#| fig-alt: A histogram of the residuals centered on zero
hist(resid(m))
```

```{r, fig.alt=my_alt}
plot(m)
```

```{r noalt}
summary(m)
```

### `lm()` output
'''


def run(*args):
    '''Run rmd_pdf.py; returns the CompletedProcess.'''
    return subprocess.run([sys.executable, os.path.join(TOOLS, 'rmd_pdf.py'), *args],
                          capture_output=True, text=True)


def tagged_pdf(path, blocks, links=(), loose=None, title='Problem set 4', at=(), raw=''):
    '''A one-page tagged PDF with a parent tree, as rmd_pdf.py expects. blocks: (type, visible
    text, alt text or None), each its own marked content. links: (address, visible text,
    description or None), each a link annotation whose Link tag sits in a Reference tag. loose:
    text drawn outside any marked content. at: {block number: how far up the page, in points}, for
    a block somewhere other than its turn. raw: page content added as it is.'''
    pdf = pikepdf.new()
    pdf.add_blank_page()
    page = pdf.pages[0]
    font = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.Font, Subtype=pikepdf.Name.Type1,
                                                BaseFont=pikepdf.Name.Helvetica))
    page.Resources = pikepdf.Dictionary(Font=pikepdf.Dictionary(F1=font))
    root = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.StructTreeRoot))
    doc = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.StructElem,
                                               S=pikepdf.Name.Document, P=root))
    root.K = pikepdf.Array([doc])
    stream, kids, owners, nums, annots = [], [], [], [], []
    def draw(text):
        m = len(owners)
        y = dict(at).get(m, 700 - 24 * m)
        stream.append(f'/P <</MCID {m}>> BDC BT /F1 12 Tf 72 {y} Td ({text}) Tj ET EMC')
        return m
    for kind, text, alt in blocks:
        el = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.StructElem,
                                                  S=pikepdf.Name('/' + kind), P=doc, Pg=page.obj))
        if alt is not None:
            el.Alt = pikepdf.String(alt)
        el.K = draw(text)
        owners.append(el)
        kids.append(el)
    for k, (uri, text, described) in enumerate(links, 1):
        ref = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.StructElem,
                                                   S=pikepdf.Name.Reference, P=doc, Pg=page.obj))
        link = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.StructElem,
                                                    S=pikepdf.Name.Link, P=ref, Pg=page.obj))
        m = draw(text)
        owners.append(link)
        y = 700 - 24 * m
        annot = pdf.make_indirect(pikepdf.Dictionary(
            Type=pikepdf.Name.Annot, Subtype=pikepdf.Name.Link, StructParent=k,
            Rect=pikepdf.Array([72, y - 2, 300, y + 12]),
            A=pikepdf.Dictionary(S=pikepdf.Name.URI, URI=pikepdf.String(uri))))
        if described:
            annot.Contents = pikepdf.String(described)
        objr = pikepdf.Dictionary(Type=pikepdf.Name.OBJR, Obj=annot, Pg=page.obj)
        link.K = pikepdf.Array([m, objr])
        ref.K = link
        kids.append(ref)
        annots.append(annot)
        nums += [k, link]
    if loose:
        stream.append(f'BT /F1 12 Tf 72 100 Td ({loose}) Tj ET')
    stream.append(raw)
    doc.K = pikepdf.Array(kids)
    page.Contents = pdf.make_stream('\n'.join(stream).encode('latin-1'))
    page.StructParents = 0
    if annots:
        page.Annots = pikepdf.Array(annots)
    root.ParentTree = pdf.make_indirect(pikepdf.Dictionary(
        Nums=pikepdf.Array([0, pikepdf.Array(owners)] + nums)))
    pdf.Root.StructTreeRoot = root
    pdf.Root.MarkInfo = pikepdf.Dictionary(Marked=True)
    pdf.Root.Lang = pikepdf.String('en-US')
    pdf.Root.ViewerPreferences = pikepdf.Dictionary(DisplayDocTitle=True)
    pdf.docinfo['/Title'] = title
    pdf.save(path)
    return path


class FromTheRmd(unittest.TestCase):
    def test_headings_outside_the_header_and_code(self):
        self.assertEqual(rmd_pdf.rmd_headings(RMD),
                         [(1, 'Setup'), (2, 'Data and methods'), (3, 'lm() output')])

    def test_fig_alts_in_order(self):
        self.assertEqual(rmd_pdf.rmd_fig_alts(RMD),
                         [CHART, 'A histogram of the residuals centered on zero', 'my_alt'])

    def test_a_single_quoted_fig_alt(self):
        rmd = "```{r, fig.alt='A bar chart, by year', fig.width=6}\nplot(1)\n```\n"
        self.assertEqual(rmd_pdf.rmd_fig_alts(rmd), ['A bar chart, by year'])

    def test_an_unquoted_option_line_keeps_its_commas(self):
        rmd = '```{r}\n#| fig-alt: A histogram of the residuals, centered on zero\nhist(r)\n```\n'
        self.assertEqual(rmd_pdf.rmd_fig_alts(rmd), ['A histogram of the residuals, centered on zero'])

    def test_the_drafted_config(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, 'ps4.Rmd')
            with open(path, 'w', encoding='utf-8') as fh:
                fh.write(RMD)
            cfg = rmd_pdf.draft_config(path, ['Course 101'])
        self.assertEqual(cfg['headings'], {'1': ['Setup'], '2': ['Data and methods'],
                                           '3': ['lm() output']})
        self.assertEqual(cfg['keep_lists'], ['the survey file', 'Fit the model'])
        self.assertEqual(cfg['chart_alts'][0], CHART)
        self.assertEqual(cfg['formula_alts'], [])
        self.assertEqual(cfg['not_headings'], ['Course 101'])

    def test_the_config_command_never_overwrites(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, 'ps4.Rmd')
            with open(path, 'w', encoding='utf-8') as fh:
                fh.write(RMD)
            done = run('config', path)
            self.assertEqual(done.returncode, 0, done.stderr)
            out = os.path.join(tmp, 'ps4_pdf_config.json')
            self.assertIn('3 chart descriptions, 3 headings, 2 lists kept', done.stdout)
            with open(out, encoding='utf-8') as fh:
                written = fh.read()
            done = run('config', path)
            self.assertNotEqual(done.returncode, 0)
            self.assertIn('refusing to overwrite', done.stderr)
            with open(out, encoding='utf-8') as fh:
                self.assertEqual(fh.read(), written)


class LinkAddresses(unittest.TestCase):
    def test_real_addresses(self):
        for uri in ('https://doi.org/10.1093/poq/nfab001', 'http://example.edu',
                    'https://example.com:8080/a/b?q=1#top', 'mailto:someone@example.edu',
                    'https://en.wikipedia.org/wiki/Mean_(statistics)'):
            with self.subTest(uri):
                self.assertRegex(uri, rmd_pdf.GOOD_URI)

    def test_addresses_made_from_code(self):
        for uri in ('https://sqrt(0.98', 'https://lm(y', 'https://x', 'http://', 'www.example.com'):
            with self.subTest(uri):
                self.assertNotRegex(uri, rmd_pdf.GOOD_URI)


class OnAPdf(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.cfg = self.config({'chart_alts': [CHART], 'formula_alts': [READING]})

    def tearDown(self):
        self.tmp.cleanup()

    def path(self, name):
        return os.path.join(self.tmp.name, name)

    def config(self, cfg, name='config.json'):
        with open(self.path(name), 'w', encoding='utf-8') as fh:
            json.dump(cfg, fh)
        return self.path(name)

    def blocks(self, chart=CHART):
        return [('H1', 'Setup', None), ('P', 'Load the data first.', None),
                ('Figure', 'chart', chart), ('Formula', 'yhat', READING)]

    def check(self, pdf, cfg=None, rmd=None):
        '''rmd_pdf.check's count of failures, and what it printed.'''
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            n = rmd_pdf.check(pdf, cfg or self.cfg, rmd)
        return n, out.getvalue()

    def test_a_correct_file_passes(self):
        pdf = tagged_pdf(self.path('ok.pdf'), self.blocks(),
                         links=[('https://doi.org/10.1/x', 'the paper', 'Smith, 2020, at doi.org')])
        n, printed = self.check(pdf)
        self.assertEqual(n, 0, printed)
        self.assertNotIn('FAIL', printed)

    def test_each_failure(self):
        cases = {
            'charts carry the approved descriptions, in order':
                tagged_pdf(self.path('chart.pdf'), self.blocks(chart='A chart.')),
            'no text outside marked content':
                tagged_pdf(self.path('loose.pdf'), self.blocks(), loose='Page 1'),
            'every link described':
                tagged_pdf(self.path('link.pdf'), self.blocks(),
                           links=[('https://doi.org/10.1/x', 'the paper', None)]),
            'a title, shown in the window':
                tagged_pdf(self.path('title.pdf'), self.blocks(), title=''),
        }
        for what, pdf in cases.items():
            with self.subTest(what):
                n, printed = self.check(pdf)
                self.assertEqual(n, 1, printed)
                self.assertIn('FAIL ' + what, printed)

    def test_headings_against_the_rmd(self):
        rmd = self.path('ps4.Rmd')
        with open(rmd, 'w', encoding='utf-8') as fh:
            fh.write('# Setup\n\nText.\n\n## Results\n')
        n, printed = self.check(tagged_pdf(self.path('h.pdf'), self.blocks()), rmd=rmd)
        self.assertEqual(n, 1, printed)
        self.assertIn('FAIL headings match the .Rmd', printed)
        self.assertIn('missing', printed)

    def test_the_links_pass(self):
        src = tagged_pdf(self.path('links.pdf'), self.blocks(), links=[
            ('https://doi.org/10.1/x', 'the paper', None),
            ('https://sqrt(0.98', 'sqrt(0.98)', None)])
        out = self.path('links_fixed.pdf')
        said = rmd_pdf.links(src, out, {'https://doi.org/10.1/x': 'Smith, 2020, at doi.org'})
        self.assertEqual(said, 'links made from code removed: 1; '
                               'link tags with no link made text: 0; links described: 1\n'
                               '  removed, check that it is code: https://sqrt(0.98')
        with pikepdf.open(out) as pdf:
            annots = list(pdf.pages[0].Annots)
            self.assertEqual([str(a.A.URI) for a in annots], ['https://doi.org/10.1/x'])
            self.assertEqual(str(annots[0].Contents), 'Smith, 2020, at doi.org')
            kinds = [str(k.S) for k in pdf.Root.StructTreeRoot.K[0].K]
            self.assertEqual(kinds, ['/H1', '/P', '/Figure', '/Formula', '/Reference', '/Span'])
            code = pdf.Root.StructTreeRoot.K[0].K[5].K
            self.assertEqual(str(code.S), '/Span')                 # its text kept, as text
            self.assertEqual([int(x) for x in code.K], [5])
            nums = pdf.Root.StructTreeRoot.ParentTree.Nums
            self.assertEqual([int(nums[i]) for i in range(0, len(nums), 2)], [0, 1])
        n, printed = self.check(out)
        self.assertEqual(n, 0, printed)

    def test_link_tags_with_no_link(self):
        '''The $ of pca$x, tagged as a link by Autotag with no link behind it: check fails on it,
        and the links pass makes it text. A real link stays, and so does a note's Reference.'''
        src = tagged_pdf(self.path('false.pdf'),
                         self.blocks() + [('Reference', '1', None), ('Link', '$', None)],
                         links=[('https://doi.org/10.1/x', 'the paper', 'Smith, 2020')])
        with pikepdf.open(src, allow_overwriting_input=True) as pdf:
            doc = pdf.Root.StructTreeRoot.K[0]              # Autotag puts a Reference around it
            code = doc.K[5]
            around = pdf.make_indirect(pikepdf.Dictionary(
                Type=pikepdf.Name.StructElem, S=pikepdf.Name.Reference, P=doc, K=code))
            code.P = around
            doc.K[5] = around
            pdf.save(src)
        n, printed = self.check(src)
        self.assertEqual(n, 1, printed)
        self.assertIn('FAIL no link tags without a link: 2 tags', printed)
        out = self.path('text.pdf')
        said = rmd_pdf.links(src, out, {})
        self.assertIn('link tags with no link made text: 2', said)
        with pikepdf.open(out) as pdf:
            kids = pdf.Root.StructTreeRoot.K[0].K
            self.assertEqual([str(k.S) for k in kids][4:], ['/Reference', '/Span', '/Reference'])
            self.assertEqual((str(kids[5].K.S), str(kids[6].K.S)), ('/Span', '/Link'))
        n, printed = self.check(out)
        self.assertEqual(n, 0, printed)

    def test_printed_output_is_never_kept_as_a_table(self):
        '''keep_tables compares letters and digits only, so "Bill length (mm)" also names the
        printed data frame headed bill_length_mm, which starts with ##.'''
        src = tagged_pdf(self.path('tables.pdf'),
                         [('H1', 'Setup', None), ('Table', '## bill_length_mm 39.1', None),
                          ('Table', 'Bill length \\(mm\\) 0.24', None)])
        fixer = remediate_rmd_pdf.Fixer(src)
        kept = []
        fixer.fix_table = lambda t: kept.append(fixer.text(t))
        fixer.run({'chart_alts': [], 'formula_alts': [], 'headings': {'1': ['Setup']},
                   'keep_tables': ['Bill length (mm)']})
        self.assertEqual(kept, ['Bill length (mm) 0.24'])
        kinds = [str(e.S) for e, _ in fixer.elems()]
        self.assertEqual(kinds.count('/Table'), 1)

    def orphan(self, name, n, **kwargs):
        '''self.blocks() and more, with block n cut out of the tags: no tag holds its text.'''
        blocks = self.blocks() + kwargs.pop('more', [])
        src = tagged_pdf(self.path(name), blocks, **kwargs)
        with pikepdf.open(src, allow_overwriting_input=True) as pdf:
            tree = pdf.Root.StructTreeRoot
            tree.K[0].K = pikepdf.Array([k for i, k in enumerate(tree.K[0].K) if i != n])
            tree.ParentTree.Nums[1][n] = None
            pdf.save(src)
        return src

    def run_first_pass(self, src, **cfg):
        '''The first pass's artifact_orphans() on src; returns the Fixer.'''
        fixer = remediate_rmd_pdf.Fixer(src)
        fixer.artifact_orphans(cfg.get('skip_text', []))
        return fixer

    def test_prose_no_tag_holds_stops_the_repair(self):
        src = self.orphan('prose.pdf', 1)
        with self.assertRaises(SystemExit) as stop:
            self.run_first_pass(src)
        self.assertIn("page 1, MCID 1: 'Load the data first.'", str(stop.exception))
        self.assertIn('nothing written', str(stop.exception))
        fixer = self.run_first_pass(src, skip_text=['Load the data first.'])     # approved to skip
        self.assertIn('Untagged marked content made artifacts: 1', fixer.log)

    def test_a_number_is_a_page_number_only_in_the_margin(self):
        '''A 1 on page 1 can be data, such as a count in R's output, tagged or not.'''
        number = [('P', '1', None)]
        for where, y, kept in (('foot', 36, False), ('head', 760, False), ('body', 400, True)):
            with self.subTest(where, tagged=True):
                src = tagged_pdf(self.path(f'{where}.pdf'), self.blocks() + number, at={4: y})
                out = self.path(f'{where}_out.pdf')
                said = rmd_pdf.page_numbers(src, out)
                self.assertIn(f'page numbers made artifacts: {0 if kept else 1}', said)
                texts = [remediate_rmd_pdf.Fixer(out).text(e) for e, _ in
                         remediate_rmd_pdf.Fixer(out).elems() if str(e.S) == '/P']
                self.assertEqual('1' in texts, kept)
            with self.subTest(where, tagged=False):
                src = self.orphan(f'{where}_loose.pdf', 4, more=number, at={4: y})
                if kept:
                    with self.assertRaises(SystemExit): self.run_first_pass(src)
                else:
                    self.run_first_pass(src)

    def test_page_numbers_kept_when_the_config_says_so(self):
        src = tagged_pdf(self.path('n.pdf'), self.blocks() + [('P', '1', None)], at={4: 36})
        n, printed = self.check(src)
        self.assertIn('FAIL no page number tagged as text', printed)
        cfg = self.config({'chart_alts': [CHART], 'formula_alts': [READING],
                           'page_numbers': False}, 'kept.json')
        n, printed = self.check(src, cfg)
        self.assertEqual(n, 0, printed)

    def test_text_marked_as_decoration_in_the_body(self):
        '''Autotag sometimes marks a line of output as an artifact. A page number is meant to be.'''
        line = '/Artifact BMC BT /F1 12 Tf 72 {y} Td ({t}) Tj ET EMC\n'
        src = tagged_pdf(self.path('hidden.pdf'), self.blocks(),
                         raw=line.format(y=300, t='were reversed') + line.format(y=36, t='1'))
        n, printed = self.check(src)
        self.assertEqual(n, 1, printed)
        self.assertRegex(printed, "FAIL no text in the body marked as decoration: page 1: 'were")
        cfg = self.config({'chart_alts': [CHART], 'formula_alts': [READING],
                           'skip_text': ['were reversed']}, 'skip.json')
        self.assertEqual(self.check(src, cfg)[0], 0)

    def test_text_in_a_mark_with_no_tag(self):
        src = tagged_pdf(self.path('span.pdf'), self.blocks(),
                         raw='/Span BMC BT /F1 12 Tf 72 300 Td (A lost line) Tj ET EMC')
        n, printed = self.check(src)
        self.assertEqual(n, 1, printed)
        self.assertIn('FAIL no text outside marked content', printed)

    def test_an_approved_link_is_never_removed(self):
        '''Not even one whose address looks like code.'''
        odd = 'https://localhost/a(b)'
        src = tagged_pdf(self.path('odd.pdf'), self.blocks(),
                         links=[(odd, 'the server', None),
                                ('https://en.wikipedia.org/wiki/Mean_(statistics)', 'mean', None)])
        said = rmd_pdf.links(src, self.path('odd_out.pdf'), {odd: 'The class server'})
        self.assertIn('links made from code removed: 0', said)
        with pikepdf.open(self.path('odd_out.pdf')) as pdf:
            self.assertEqual(len(pdf.pages[0].Annots), 2)

    def test_a_link_tag_whose_link_is_gone(self):
        '''The tag still points at a link, but no page has it, so nothing can be followed.'''
        src = tagged_pdf(self.path('gone.pdf'), self.blocks(),
                         links=[('https://doi.org/10.1/x', 'the paper', 'Smith, 2020')])
        with pikepdf.open(src, allow_overwriting_input=True) as pdf:
            del pdf.pages[0]['/Annots']
            pdf.save(src)
        for path in (src, self.path('gone_out.pdf')):          # the links pass doesn't hide it
            n, printed = self.check(path) if path == src else (
                rmd_pdf.links(src, path, {}) and self.check(path))
            self.assertEqual(n, 1, printed)
            self.assertIn("FAIL every link tag reaches a link on a page: 1 don't: 'the paper'",
                          printed)

    def test_a_figure_with_no_description_is_reported(self):
        blocks = [b if b[0] != 'Figure' else ('Figure', 'chart', None) for b in self.blocks()]
        n, printed = self.check(tagged_pdf(self.path('bare.pdf'), blocks))
        self.assertEqual(n, 1, printed)
        self.assertIn('1 found, 1 approved, 1 with no text', printed)

    def test_fix_never_overwrites(self):
        src = tagged_pdf(self.path('in.pdf'), self.blocks())
        out = tagged_pdf(self.path('out.pdf'), self.blocks())
        with open(out, 'rb') as fh:
            before = fh.read()
        done = run('fix', src, self.cfg, '-o', out)
        self.assertNotEqual(done.returncode, 0)
        self.assertIn('refusing to overwrite', done.stderr)
        with open(out, 'rb') as fh:
            self.assertEqual(fh.read(), before)

    def test_a_kept_table_gets_its_missing_cell_and_its_headers(self):
        '''Autotag leaves an empty cell out, which moves the ones after it a column to the left.'''
        p = Paper()
        table = p.table([['Term', 'Model 1', 'Model 2'], ['Age', '0.24', '0.31'], ['Party', '', '0.5']])
        row = table.K[2]
        row.K = pikepdf.Array([row.K[0], row.K[2]])
        fixer = remediate_rmd_pdf.Fixer(p.save(self.path('model.pdf')))
        table = next(e for e, _ in fixer.elems() if str(e.S) == '/Table')
        fixer.fix_table(table)
        rows = [[(str(c.S), fixer.text(c)) for c in fixer.kids(r)] for r in fixer.kids(table)]
        self.assertEqual(rows[0], [('/TH', 'Term'), ('/TH', 'Model 1'), ('/TH', 'Model 2')])
        self.assertEqual(rows[2], [('/TH', 'Party'), ('/TD', ''), ('/TD', '0.5')])

    def test_a_table_with_merged_cells_is_left_as_it_was(self):
        p = Paper()
        p.table([[('Models', 2), 'Cost'], ['A', 'B', 'C'], ['1', '2', '3']])
        fixer = remediate_rmd_pdf.Fixer(p.save(self.path('merged.pdf')))
        table = next(e for e, _ in fixer.elems() if str(e.S) == '/Table')
        fixer.fix_table(table)
        first = fixer.kids(fixer.kids(table)[0])
        self.assertEqual([fixer.text(c) for c in first], ['Models', 'Cost'])
        self.assertEqual(int(first[0].A.ColSpan), 2)
        self.assertIn("merged cells, such as 'Models'", fixer.log[-1])

    def test_a_label_over_two_rows_is_filled_as_before(self):
        '''Autotag tags a regression table's labels this way: each covers an estimate and the
        interval under it.'''
        p = Paper()
        table = p.table([['Term', 'Model 1'], ['Age', '0.24'], ['', '(0.1, 0.4)']])
        table.K[1].K[0].A = pikepdf.Dictionary(O=pikepdf.Name.Table, RowSpan=2)
        table.K[2].K = pikepdf.Array([table.K[2].K[1]])
        fixer = remediate_rmd_pdf.Fixer(p.save(self.path('labels.pdf')))
        table = next(e for e, _ in fixer.elems() if str(e.S) == '/Table')
        fixer.fix_table(table)
        rows = [[(str(c.S), fixer.text(c)) for c in fixer.kids(r)] for r in fixer.kids(table)]
        self.assertEqual(rows[1:], [[('/TH', 'Age'), ('/TD', '0.24')],
                                    [('/TH', ''), ('/TD', '(0.1, 0.4)')]])

    def test_no_pass_writes_over_a_file(self):
        src = tagged_pdf(self.path('worksheet.pdf'), self.blocks())
        with open(src, 'rb') as fh: before = fh.read()
        for script in ('remediate_rmd_pdf.py', 'rmd_pdf_postfix.py', 'rmd_pdf_inline_math.py'):
            done = subprocess.run([sys.executable, os.path.join(TOOLS, script), src, src, self.cfg],
                                  capture_output=True, text=True)
            self.assertNotEqual(done.returncode, 0)
            self.assertIn('refusing to overwrite', done.stderr)
            with open(src, 'rb') as fh: self.assertEqual(fh.read(), before)


if __name__ == '__main__':
    unittest.main()
