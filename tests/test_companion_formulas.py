'''Tests for subscripts and superscripts the Word companion writes as words: a space before the
letter that follows, and charges, mass numbers and note marks left as typed and flagged.'''
import contextlib, io, os, sys, tempfile, unittest
from docx import Document
from pptx import Presentation
from pptx.util import Inches

TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'tools')
sys.path.insert(0, TOOLS)
from word_companion.convert import convert
from word_companion.settings import Settings


def companion(*runs):
    '''The companion's sentence for one line of runs, (text, 'sub', 'sup' or ''), and the report.'''
    with tempfile.TemporaryDirectory() as d:
        p = Presentation(); p.core_properties.title = 'Formulas'
        s = p.slides.add_slide(p.slide_layouts[5]); s.shapes.title.text = 'Formulas'
        box = s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
        para = box.text_frame.paragraphs[0]
        for text, place in runs:
            r = para.add_run(); r.text = text
            if place:
                r._r.get_or_add_rPr().set('baseline', '-25000' if place == 'sub' else '30000')
        deck, out = os.path.join(d, 'f.pptx'), os.path.join(d, 'f.docx')
        said = io.StringIO()
        p.save(deck)
        with contextlib.redirect_stdout(said):
            convert(deck, out=out, settings=Settings(), house_style=None)
        return Document(out).paragraphs[-1].text, said.getvalue()


class Spaces(unittest.TestCase):
    def check(self, expected, *runs): self.assertEqual(companion(*runs)[0], expected)

    def test_a_letter_after_a_subscript(self):
        self.check('Water is H sub 2 O.', ('Water is H', ''), ('2', 'sub'), ('O.', ''))
        self.check('Use beta sub 1 x sub 1 here.', ('Use β', ''), ('1', 'sub'), ('x', ''),
                   ('1', 'sub'), (' here.', ''))

    def test_a_letter_after_a_power(self):
        self.check('Use x squared y here.', ('Use x', ''), ('2', 'sup'), ('y here.', ''))
        self.check('Use x squared y here.', ('Use x²y here.', ''))

    def test_no_space_before_punctuation(self):
        self.check('We emit CO sub 2.', ('We emit CO', ''), ('2', 'sub'), ('.', ''))
        self.check('Both H sub 1, H sub 2.', ('Both H', ''), ('1', 'sub'), (', H', ''),
                   ('2', 'sub'), ('.', ''))


class NotPowers(unittest.TestCase):
    def check(self, expected, *runs):
        text, report = companion(*runs)
        self.assertEqual(text, expected); self.assertIn('not a power', report)

    def test_charges(self):
        self.check('Typed Ca²⁺ here.', ('Typed Ca²⁺ here.', ''))
        self.check('The ion Ca2+ moves.', ('The ion Ca', ''), ('2', 'sup'), ('+', 'sup'),
                   (' moves.', ''))

    def test_numbers_before_their_word(self):
        self.check('Use 14C today.', ('Use ', ''), ('14', 'sup'), ('C today.', ''))
        self.check('Use ¹⁴C today.', ('Use ¹⁴C today.', ''))

    def test_real_powers_still_read(self):
        for want, runs in (('So x squared + 1.', [('So x', ''), ('2', 'sup'), (' + 1.', '')]),
                           ('About 10 to the power of negative 8 here.', [('About 10⁻⁸ here.', '')])):
            text, report = companion(*runs)
            self.assertEqual(text, want); self.assertNotIn('not a power', report)

    def test_an_exponent_in_several_runs(self):
        '''Never "negative 1 squared": the minus and each digit are one number.'''
        for runs in ((('−12', 'sup'),), (('−', 'sup'), ('1', 'sup'), ('2', 'sup')),
                     (('−1', 'sup'), ('2', 'sup')), (('−', 'sup'), ('12', 'sup'))):
            with self.subTest(runs):
                self.assertEqual(companion(('Under 10', ''), *runs, (' here.', ''))[0],
                                 'Under 10 to the power of negative 12 here.')


if __name__ == '__main__': unittest.main()
