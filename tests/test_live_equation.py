'''Tests for live_equation.py: the equation reads as it was typed; it keeps the place, size, color,
id and builds of what it replaces, which stays as the fallback; it has the settings PowerPoint
writes; the Word companion has it as an equation; and LaTeX it can't write is refused with nothing
written.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os, subprocess, sys, tempfile, unittest
from docx import Document
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, HERE); sys.path.insert(0, TOOLS)
import file_check, live_equation, mathspeech, ooxml
from decks import describe, mark_decorative, png
from live_equation import M

SQUARES = r'\sum (y_i - (a + bx_i))^2'


def reading(latex):
    return mathspeech.speak([live_equation.Builder(latex, 24).math()[0]])


class Latex(unittest.TestCase):
    def test_readings(self):
        for latex, said in (
                (SQUARES,
                 'the sum of each y sub i minus all of a plus b times x sub i, all squared'),
                (r'\bar{x} = \frac{1}{n} \sum_{i=1}^{n} x_i',
                 'x bar equals 1 divided by n, times the sum from i equals 1 to n of x sub i'),
                (r'\hat{\beta}_1 \ne 0', 'beta hat sub 1 is not equal to 0'),
                (r'\sqrt{x^2 + 1}', 'the square root of x squared plus 1'),
                (r'P(A \mid B) \le .05', 'P of A, given B, is less than or equal to 0.05'),
                (r'\left| x \right| = 5', 'the absolute value of x equals 5'),
                (r'\lambda x^{-2}', 'lambda times x to the power of negative 2')):
            with self.subTest(latex): self.assertEqual(reading(latex), said)

    def test_a_long_number_as_a_power_needs_braces(self):
        for latex in ('x^12', 'x_10', 'x^2.5'):         # LaTeX would raise or lower one digit
            with self.subTest(latex), self.assertRaisesRegex(live_equation.CantRead, 'braces'):
                live_equation.Builder(latex, 24).math()
        self.assertEqual(reading('x^{12}'), 'x to the power of 12')
        self.assertEqual(reading('x_1^2'), 'x sub 1 squared')

    def test_words_keep_their_spaces(self):
        math = live_equation.Builder(r'\text{total effect} = a', 24).math()
        self.assertEqual(next(math.iter(M + 't')).text, 'total effect')

    def test_a_sum_stops_at_the_next_sign(self):
        math = live_equation.Builder(r'\sum_{i=1}^{n} x_i + c', 24).math()
        inside = math.find('.//' + M + 'nary/' + M + 'e')
        self.assertEqual(''.join(t.text for t in inside.iter(M + 't')), '𝑥𝑖')

    def test_what_it_cannot_read(self):
        for latex in ('', '(a + b', 'a)', 'x^', 'x_a_b', r'\frac{1}', r'\sum_{i}', r'\left( x',
                      r'\begin{matrix} 1 \end{matrix}', r'\foo', r'a & b', '^2'):
            with self.subTest(latex), self.assertRaises(live_equation.CantRead):
                live_equation.Builder(latex, 24).math()


class OnTheSlide(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = tmp.name
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'Least squares'
        box = s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
        r = box.text_frame.paragraphs[0].add_run()
        r.text, r.font.size, r.font.color.rgb = '∑(yi - (a+bxi))2', Pt(30), RGBColor(200, 0, 0)
        describe(box, 'An old reading')
        pic = s.shapes.add_picture(png(os.path.join(self.dir, 'e.png')), Inches(1), Inches(4),
                                   Inches(4), Inches(1))
        mark_decorative(pic)
        two = s.shapes.add_textbox(Inches(1), Inches(6), Inches(4), Inches(1))
        two.text = 'One line\nand another'
        self.box, self.pic, self.two = box.shape_id, pic.shape_id, two.shape_id
        self.deck = os.path.join(self.dir, 'd.pptx'); prs.save(self.deck)

    def put(self, sid, latex=SQUARES, *more):
        out = os.path.join(self.dir, 'out.pptx')
        done = subprocess.run([sys.executable, os.path.join(TOOLS, 'live_equation.py'), self.deck,
                               '--slide', '1', '--id', str(sid), '--latex', latex, '-o', out,
                               *more],
                              capture_output=True, text=True, encoding='utf-8',
                              env={**os.environ, 'PYTHONIOENCODING': 'utf-8'})
        self.assertNotIn('Traceback', done.stderr)
        return done, out

    def equation(self, out):
        return next(Presentation(out).slides[0].shapes._spTree.iter(ooxml.MC + 'AlternateContent'))

    def test_a_typed_equation(self):
        done, out = self.put(self.box)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('all squared', done.stdout)
        wrap = self.equation(out)
        live, old = ooxml.unwrap(wrap), wrap.find(ooxml.MC + 'Fallback')[0]
        for el in (live, old):
            self.assertEqual(ooxml.cnvpr(el).get('id'), str(self.box))
            self.assertIsNone(ooxml.cnvpr(el).get('descr'))
        self.assertEqual(ooxml.own_box(live), ooxml.own_box(old))
        styles = list(live.iter(ooxml.A + 'rPr'))
        self.assertEqual({s.get('sz') for s in styles}, {'3000'})
        self.assertEqual({c.get('val') for s in styles for c in s.iter(ooxml.A + 'srgbClr')},
                         {'C80000'})
        self.assertIn('(yi', ''.join(t.text for t in old.iter(ooxml.A + 't')))
        self.assertEqual(file_check.problems(out), [])

    def test_a_picture_takes_the_size_that_fits(self):
        done, out = self.put(self.pic)
        self.assertEqual(done.returncode, 0, done.stderr)
        live = ooxml.unwrap(self.equation(out))
        self.assertFalse(ooxml.is_decorative(live))
        self.assertNotIn('check:', done.stdout)
        size = int(next(live.iter(ooxml.A + 'rPr')).get('sz'))
        self.assertGreater(size, 2000); self.assertLess(size, 7200)

    def test_a_box_that_is_too_small(self):
        done, _ = self.put(self.box, SQUARES, '--size', '90')
        self.assertIn('check: it needs about', done.stdout)

    def test_the_companion_has_it_as_an_equation(self):
        _, out = self.put(self.box)
        docx = os.path.join(self.dir, 'd.docx')
        subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), out, '-o', docx],
                       capture_output=True, check=True)
        self.assertEqual(len(list(Document(docx).element.body.iter(M + 'oMath'))), 1)

    def test_refused_with_nothing_written(self):
        for sid, latex, why in ((self.box, r'\foo', 'can\'t write'), (99, 'x', 'no object'),
                                (self.two, 'x', '2 lines')):
            with self.subTest(why):
                done, out = self.put(sid, latex)
                self.assertNotEqual(done.returncode, 0); self.assertIn(why, done.stderr)
                self.assertFalse(os.path.exists(out))

    def test_an_equation_already_live(self):
        _, out = self.put(self.box)
        self.deck = out + '.pptx'; os.rename(out, self.deck)
        self.assertIn('live equation already', self.put(self.box)[0].stderr)


if __name__ == '__main__':
    unittest.main()
