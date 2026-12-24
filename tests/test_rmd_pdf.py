'''Tests for rmd_pdf.py, on an .Rmd and small tagged PDFs built here (no knitted or Autotagged file
is needed): the headings, lists and fig.alt texts drafted from an .Rmd, outside its YAML header and
code chunks; the config command, which never overwrites; which link addresses count as real; the
links pass, which removes a link Autotag made from code and describes the others; and check, which
passes a correct file and fails a chart description that isn't the approved one, text outside
marked content, an undescribed link, and headings that don't match the .Rmd. The passes that need
an Autotagged PDF are not tested here.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import contextlib, io, json, os, subprocess, sys, tempfile, unittest
import pikepdf

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
import rmd_pdf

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


def tagged_pdf(path, blocks, links=(), loose=None, title='Problem set 4'):
    '''A one-page tagged PDF with a parent tree, as rmd_pdf.py expects. blocks: (type, visible
    text, alt text or None), each its own marked content. links: (address, visible text,
    description or None), each a link annotation whose Link tag sits in a Reference tag. loose:
    text drawn outside any marked content.'''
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
        stream.append(f'/P <</MCID {m}>> BDC BT /F1 12 Tf 72 {700 - 24 * m} Td ({text}) Tj ET EMC')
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
                    'https://example.com:8080/a/b?q=1#top', 'mailto:someone@example.edu'):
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
        self.assertEqual(said, 'links made from code removed: 1; links described: 1')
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


if __name__ == '__main__':
    unittest.main()
