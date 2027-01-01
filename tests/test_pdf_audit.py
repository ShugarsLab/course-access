'''Tests for pdf_audit.py on small tagged PDFs built here: a clean file passes --check, and with
--expect-formulas says the count matched; --check flags a figure or formula with no alt text or a
placeholder, the "equation," PowerPoint writes for a one-symbol equation, a shape type PowerPoint
added to alt text, a skipped heading level, a formula count that doesn't match, no language, and a
title that is missing or not shown; custom tags count as the standard tag their RoleMap names; a
tree that refers back to itself is walked once; and the summary, --formulas and --headings list
what they should. The empty structure tree and the title held only in the document info are
tested in test_outputs.py.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os, subprocess, sys, tempfile, unittest
import pikepdf

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')

CHART = 'A bar chart of turnout by age group, rising from 40 percent to 70 percent.'


def run(*args):
    '''Run pdf_audit.py; returns the CompletedProcess.'''
    return subprocess.run([sys.executable, os.path.join(TOOLS, 'pdf_audit.py'), *args],
                          capture_output=True, text=True)


def tagged_pdf(path, tags, lang=True, title='Turnout', shown=True, rolemap=None):
    '''A one-page PDF whose structure tree is a Document tag holding tags, in order. Each tag is
    (type, alt text or None, visible text or None, actual text or None); visible text is drawn in
    marked content the tag refers to by its MCID, so pdfplumber can read it back.'''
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
    if rolemap:
        root.RoleMap = pikepdf.Dictionary({'/' + k: pikepdf.Name('/' + v)
                                           for k, v in rolemap.items()})
    stream, kids, mcid = [], [], 0
    for kind, alt, text, actual in tags:
        el = pikepdf.Dictionary(Type=pikepdf.Name.StructElem, S=pikepdf.Name('/' + kind), P=doc,
                                Pg=page.obj)
        if alt is not None:
            el.Alt = pikepdf.String(alt)
        if actual is not None:
            el.ActualText = pikepdf.String(actual)
        if text is not None:
            el.K = mcid
            y = 700 - 20 * mcid
            stream.append(f'/P <</MCID {mcid}>> BDC BT /F1 12 Tf 72 {y} Td ({text}) Tj ET EMC')
            mcid += 1
        kids.append(pdf.make_indirect(el))
    doc.K = pikepdf.Array(kids)
    page.Contents = pdf.make_stream('\n'.join(stream).encode('latin-1'))
    pdf.Root.StructTreeRoot = root
    pdf.Root.MarkInfo = pikepdf.Dictionary(Marked=True)
    if lang:
        pdf.Root.Lang = pikepdf.String('en-US')
    if title:
        pdf.docinfo['/Title'] = title
    if shown:
        pdf.Root.ViewerPreferences = pikepdf.Dictionary(DisplayDocTitle=True)
    pdf.save(path)
    return path


class PdfAuditTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmp.cleanup()

    def pdf(self, name, tags, **kw):
        return tagged_pdf(os.path.join(self.tmp.name, name), tags, **kw)

    def clean(self, name='clean.pdf', **kw):
        return self.pdf(name, [('H1', None, 'Turnout by age', None),
                               ('P', None, 'Younger people vote less often.', None),
                               ('Figure', CHART, None, None),
                               ('Formula', 'x squared plus y squared', None, None)], **kw)

    def test_a_clean_file_passes(self):
        done = run('--check', self.clean())
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn('nothing flagged', done.stdout)
        done = run('--check', '--expect-formulas', '1', self.clean('again.pdf'))
        self.assertIn('nothing flagged (1 formulas, as expected)', done.stdout)

    def test_each_problem_is_flagged(self):
        pdf = self.pdf('problems.pdf', [
            ('H1', None, 'Turnout', None),
            ('Figure', None, None, None),
            ('Figure', 'image3.png', None, None),
            ('Figure', 'Picture 4', None, None),
            ('Figure', 'Figure 2a', None, None),
            ('Formula', 'equation,', None, None),
            ('Figure', CHART + ' (Grouped Object)', None, None),
            ('H3', None, 'Methods', None)])
        done = run('--check', '--expect-formulas', '2', pdf)
        self.assertEqual(done.returncode, 1)
        for flag in ('p1: a figure with no alt text',
                     'p1: a figure whose alt text is a placeholder (filename): "image3.png"',
                     'p1: a figure whose alt text is a placeholder (generic): "Picture 4"',
                     'p1: a figure whose alt text is a placeholder (generic): "Figure 2a"',
                     'a formula PowerPoint wrote no reading for ("equation,")',
                     'alt text ends in a shape type PowerPoint added',
                     'p1: heading level skipped, H1 then H3',
                     '1 formula tags, 2 expected'):
            with self.subTest(flag):
                self.assertIn(flag, done.stdout)
        self.assertNotIn('nothing flagged', done.stdout)

    def test_language_and_title(self):
        cases = [({'lang': False}, 'no document language'),
                 ({'title': None}, 'no document title'),
                 ({'shown': False}, 'the title is not shown')]
        for kw, flag in cases:
            with self.subTest(flag):
                done = run('--check', self.clean(f'{flag[:6]}.pdf', **kw))
                self.assertEqual(done.returncode, 1)
                self.assertIn(flag, done.stdout)

    def test_custom_tags_count_as_their_standard_tag(self):
        pdf = self.pdf('rolemap.pdf', [('Equation', 'x squared', None, None),
                                       ('Chart', None, None, None)],
                       rolemap={'Equation': 'Formula', 'Chart': 'Figure'})
        done = run(pdf)
        self.assertIn('formulas: 1, with alt text: 1', done.stdout)
        self.assertIn('figures: 1, with alt text: 0', done.stdout)
        done = run('--check', pdf)
        self.assertIn('p1: a figure with no alt text', done.stdout)

    def test_a_tree_that_refers_back_is_walked_once(self):
        path = self.clean('loop.pdf')
        with pikepdf.open(path, allow_overwriting_input=True) as pdf:
            doc = pdf.Root.StructTreeRoot.K[0]
            doc.K.append(doc)                                      # the Document tag inside itself
            pdf.save(path)
        done = run(path)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('Document 1', done.stdout)

    def test_the_summary(self):
        done = run(self.clean())
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('Lang: en-US   tagged: True   pages: 1', done.stdout)
        self.assertIn('Title: Turnout   shown as the window title: True', done.stdout)
        self.assertIn('p1: 2 figure(s) or formula(s); A bar chart of turnout', done.stdout)

    def test_formulas_lists_each_reading_in_full(self):
        long_reading = 'the sum over i from 1 to n of x sub i, divided by n, which is the mean'
        pdf = self.pdf('formulas.pdf', [('Formula', long_reading, None, 'x-bar'),
                                        ('Formula', None, None, None)])
        done = run('--formulas', pdf)
        self.assertIn('formulas: 2', done.stdout)
        self.assertIn('1. p1: ' + long_reading, done.stdout)
        self.assertIn('ActualText: x-bar', done.stdout)
        self.assertIn('2. p1: (no alt text)', done.stdout)

    def test_headings_are_listed_with_their_text(self):
        pdf = self.pdf('headings.pdf', [('H1', None, 'Turnout by age', None),
                                        ('P', None, 'Not a heading.', None),
                                        ('H2', None, 'Who votes', None)])
        done = run('--headings', pdf)
        self.assertEqual(done.returncode, 0, done.stderr)
        lines = [l.split() for l in done.stdout.splitlines()[1:]]
        self.assertEqual([(l[0], ' '.join(l[2:])) for l in lines],
                         [('H1', 'Turnout by age'), ('H2', 'Who votes')])

    def test_words_placed_with_no_spaces_are_kept_apart(self):
        # each text goes between "(" and ") Tj", so these move the next piece along, or down a line
        pdf = self.pdf('gaps.pdf', [('H1', None, 'Data) Tj 30 0 Td (Collection', None),
                                    ('H2', None, 'Openness-) Tj 0 -14 Td (Closedness', None),
                                    ('H2', None, 'Who) Tj 0 -14 Td (votes', None),
                                    ('H2', None, 'Turn) Tj 26 0 Td (out', None)])
        done = run('--headings', pdf)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertEqual([' '.join(l.split()[2:]) for l in done.stdout.splitlines()[1:]],
                         ['Data Collection', 'Openness-Closedness', 'Who votes', 'Turnout'])

    def test_an_empty_container_is_not_a_tagged_pdf(self):
        done = run('--check', self.pdf('container.pdf', []))
        self.assertEqual(done.returncode, 1); self.assertIn('no tag holds any content', done.stdout)

    def edited(self, name, change):
        path = self.pdf(name, [('H1', None, 'Turnout', None)])
        with pikepdf.open(path, allow_overwriting_input=True) as pdf:
            change(pdf, pdf.pages[0]); pdf.save(path)
        return run('--check', path)

    def test_text_outside_every_tag_is_flagged(self):
        def loose(pdf, page):
            page.Contents = pdf.make_stream(page.Contents.read_bytes()
                                            + b'\nBT /F1 12 Tf 72 400 Td (Nobody tagged this) Tj ET')
        done = self.edited('loose.pdf', loose)
        self.assertEqual(done.returncode, 1); self.assertIn('text outside every tag', done.stdout)

    def test_text_in_marked_content_that_no_tag_holds(self):
        def add(mark):
            def change(pdf, page):
                page.Contents = pdf.make_stream(page.Contents.read_bytes() + mark
                                                + b' BT /F1 12 Tf 72 400 Td (More text) Tj ET EMC')
            return self.edited('marked.pdf', change)
        for mark in (b'\n/Span BMC', b'\n/P <</MCID 99>> BDC'):
            done = add(mark)
            self.assertEqual(done.returncode, 1)
            self.assertIn('text outside every tag', done.stdout)
        self.assertEqual(add(b'\n/Artifact BMC').returncode, 0)       # marked as decoration

    def test_a_pdf_with_no_text(self):
        def scan(pdf, page): page.Contents = pdf.make_stream(b'')
        done = self.edited('scan.pdf', scan)
        self.assertEqual(done.returncode, 1); self.assertIn('no text on any page', done.stdout)

    def test_links_to_one_place_side_by_side_are_noted(self):
        def links(second):
            def change(pdf, page):
                def link(rect, to):
                    return pdf.make_indirect(pikepdf.Dictionary(
                        Type=pikepdf.Name.Annot, Subtype=pikepdf.Name.Link, Rect=pikepdf.Array(rect),
                        A=pikepdf.Dictionary(S=pikepdf.Name.URI, URI=pikepdf.String(to))))
                page.Annots = pikepdf.Array([link([72, 700, 80, 712], 'https://example.org/'), link(*second)])
            return change
        for second, noted in ((([84, 700, 200, 712], 'https://example.org/'), True),
                              (([84, 700, 200, 712], 'https://example.org/other'), False),
                              (([72, 600, 200, 612], 'https://example.org/'), False)):
            done = self.edited('links.pdf', links(second))
            self.assertEqual(done.returncode, 0, done.stdout)      # a note, not a problem
            self.assertEqual('may be announced twice: p1 (1)' in done.stdout, noted, second)

    def test_it_says_what_it_does_not_check(self):
        done = run('--check', self.pdf('clean.pdf', [('H1', None, 'Turnout', None)]))
        self.assertIn('not checked here: contrast, clipped text and reading order', done.stdout)


if __name__ == '__main__':
    unittest.main()
