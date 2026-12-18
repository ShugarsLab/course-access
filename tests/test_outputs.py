'''Tests that the checks never write over a file they read (a report given the deck's own path, or a
second name for it), and that pdf_audit.py flags a structure tree with no tags and reads a title
held only in the document info.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import hashlib, os, subprocess, sys, tempfile, unittest
import pikepdf
from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')


def run(script, *args):
    '''Run a script in tools/; returns the CompletedProcess.'''
    return subprocess.run([sys.executable, os.path.join(TOOLS, script), *args],
                          capture_output=True, text=True)


def digest(path):
    with open(path, 'rb') as fh:
        return hashlib.sha256(fh.read()).hexdigest()


def one_page_pdf(path, tree=True, xmp_title=True):
    '''A one-page PDF with visible text, a language, a title in the document info, and a viewer
    told to show it; with tree, an empty structure tree; with xmp_title, the title in XMP too.'''
    pdf = pikepdf.new()
    pdf.add_blank_page()
    page = pdf.pages[0]
    font = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.Font, Subtype=pikepdf.Name.Type1,
                                                BaseFont=pikepdf.Name.Helvetica))
    page.Resources = pikepdf.Dictionary(Font=pikepdf.Dictionary(F1=font))
    page.Contents = pdf.make_stream(b'BT /F1 24 Tf 72 700 Td (Survey lab) Tj ET')
    pdf.Root.Lang = pikepdf.String('en-US')
    pdf.Root.ViewerPreferences = pikepdf.Dictionary(DisplayDocTitle=True)
    pdf.docinfo['/Title'] = 'Survey lab'
    if xmp_title:
        with pdf.open_metadata() as meta:
            meta['dc:title'] = 'Survey lab'
    if tree:
        pdf.Root.StructTreeRoot = pdf.make_indirect(
            pikepdf.Dictionary(Type=pikepdf.Name.StructTreeRoot, K=pikepdf.Array()))
    pdf.save(path)
    return path


class NoOverwriteTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.deck = os.path.join(self.tmp.name, 'lesson.pptx')
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[5]).shapes.title.text = 'Survey lab'
        prs.save(self.deck)
        self.before = digest(self.deck)
        self.alias = os.path.join(self.tmp.name, 'second-name.pptx')
        os.link(self.deck, self.alias)                      # a second name for the same file

    def tearDown(self):
        self.tmp.cleanup()

    def refused(self, done):
        self.assertNotEqual(done.returncode, 0)
        self.assertIn('which this script reads', done.stderr)
        self.assertEqual(digest(self.deck), self.before)

    def test_reports_refuse_the_deck_path(self):
        cases = [('alt_audit.py', '--csv', '{out}', '{deck}'),
                 ('triage.py', '--csv', '{out}', '{deck}'),
                 ('reuse.py', '{other}', '--prior', '{deck}', '--csv', '{out}'),
                 ('order.py', 'snapshot', '{deck}', '-o', '{out}', '--force')]
        other = os.path.join(self.tmp.name, 'new.pptx')
        Presentation(self.deck).save(other)
        for script, *args in cases:
            for out in (self.deck, self.alias):
                with self.subTest(script=script, out=os.path.basename(out)):
                    fill = {'out': out, 'deck': self.deck, 'other': other}
                    self.refused(run(script, *[a.format(**fill) for a in args]))

    def test_a_distinct_report_is_still_written(self):
        out = os.path.join(self.tmp.name, 'findings.csv')
        done = run('alt_audit.py', '--csv', out, self.deck)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertTrue(os.path.exists(out))
        self.assertEqual(digest(self.deck), self.before)


class PdfAuditTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmp.cleanup()

    def test_an_empty_structure_tree_is_flagged(self):
        pdf = one_page_pdf(os.path.join(self.tmp.name, 'empty.pdf'))
        done = run('pdf_audit.py', '--check', pdf)
        self.assertEqual(done.returncode, 1, done.stdout + done.stderr)
        self.assertIn('the structure tree holds no tags', done.stdout)

    def test_no_tree_is_still_not_tagged(self):
        pdf = one_page_pdf(os.path.join(self.tmp.name, 'untagged.pdf'), tree=False)
        done = run('pdf_audit.py', '--check', pdf)
        self.assertIn('not tagged: no structure tree', done.stdout)

    def test_the_summary_reads_a_title_held_only_in_the_document_info(self):
        pdf = one_page_pdf(os.path.join(self.tmp.name, 'info.pdf'), xmp_title=False)
        before = digest(pdf)
        done = run('pdf_audit.py', pdf)
        self.assertIn('Title: Survey lab', done.stdout)
        self.assertEqual(digest(pdf), before)


if __name__ == '__main__':
    unittest.main()
