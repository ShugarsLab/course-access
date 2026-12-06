'''Tests for removing PowerPoint's shape-type suffixes from PDF alt text (tools/pdf_alt.py strip).

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.

Each test builds a small tagged PDF in memory, so no fixture file is needed.'''
import os, sys, unittest
try:
    import pikepdf
    from pikepdf import Array, Dictionary, Name, String
except ImportError:
    raise unittest.SkipTest('needs pikepdf: python3 -m pip install -r tools/requirements.txt')

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
from pdf_alt import strip


def tagged_pdf(alts):
    '''A one-page PDF whose structure tree holds one Figure tag for each alt text in `alts`.'''
    pdf = pikepdf.new()
    pdf.add_blank_page()
    root = pdf.make_indirect(Dictionary(Type=Name.StructTreeRoot))
    figures = Array()
    for alt in alts:
        figures.append(pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.Figure, P=root,
                                                    Pg=pdf.pages[0].obj, Alt=String(alt))))
    root.K = figures
    pdf.Root.StructTreeRoot = root
    return pdf


def alts_after_strip(alts):
    pdf = tagged_pdf(alts)
    strip(pdf)
    return [str(f.Alt) for f in pdf.Root.StructTreeRoot.K]


class StripTest(unittest.TestCase):
    def test_grouped_object(self):
        self.assertEqual(alts_after_strip(['A bell curve (Grouped Object)']), ['A bell curve'])

    def test_shape(self):
        # PowerPoint for Mac added " (Shape)" to a described shape on export (December 2026).
        self.assertEqual(alts_after_strip(['A green parrot silhouette (Shape)']),
                         ['A green parrot silhouette'])

    def test_repeated_suffix(self):
        # Re-exporting a deck whose descriptions already carry a suffix adds another.
        self.assertEqual(alts_after_strip(['A histogram (Grouped Object) (Grouped Object)']),
                         ['A histogram'])

    def test_own_parenthesis_kept(self):
        self.assertEqual(alts_after_strip(['Code for a t-test (Python)']),
                         ['Code for a t-test (Python)'])

    def test_suffix_only_at_the_end(self):
        self.assertEqual(alts_after_strip(['A rectangle (Shape) beside a circle']),
                         ['A rectangle (Shape) beside a circle'])

    def test_changes_listed(self):
        pdf = tagged_pdf(['A parrot (Shape)', 'A bookshelf'])
        changes = strip(pdf)
        self.assertEqual(changes, [(1, '/Figure', 'A parrot (Shape)', 'A parrot')])


if __name__ == '__main__':
    unittest.main()
