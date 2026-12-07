'''Tests for three of the checks: equations.py's lone symbols (E15), contrast.py's 4.5:1 default,
and alt_audit.py's review labels left in descriptions.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import contextlib, io, os, sys, tempfile, unittest
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
sys.path.insert(0, HERE)
import alt_audit, contrast, equations
from decks import A, BETA0, describe, inline_math, png

MU = '<m:r><m:t>μ</m:t></m:r>'
PLUS_MINUS = '<m:r><m:t>±</m:t></m:r>'
MEAN_IS = '<m:r><m:t>μ=190</m:t></m:r>'
MU_BAR = ('<m:acc><m:accPr><m:chr m:val="̅"/></m:accPr>'
          '<m:e><m:r><m:t>μ</m:t></m:r></m:e></m:acc>')


def printed(fn, *args):
    '''What fn prints, and what it returns.'''
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        value = fn(*args)
    return out.getvalue(), value


def sentence(slide, parts):
    '''A text box holding one sentence: strings as runs, anything else as an equation.'''
    box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
    p = box.text_frame.paragraphs[0]
    for part in parts:
        if isinstance(part, str):
            r = etree.SubElement(p._p, '{%s}r' % A)
            etree.SubElement(r, '{%s}t' % A).text = part
        else:
            p._p.append(part)


class Decks(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmp.cleanup()

    def path(self, name):
        return os.path.join(self.tmp.name, name)


class LoneSymbolTest(Decks):
    def deck(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'The normal curve'
        sentence(s, ['The mean is ', inline_math(MU), ', the center of the curve.'])
        sentence(s, ['Between 190 ', inline_math(PLUS_MINUS), ' 6.5'])
        sentence(s, ['The intercept ', inline_math(BETA0), ' is the starting value.'])
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'On its own'
        sentence(s, [inline_math(MU)])                    # a display equation: not E15
        sentence(s, ['Here ', inline_math(MEAN_IS), ' holds.'])   # a short equation, not a symbol
        sentence(s, ['The mean ', inline_math(MU_BAR), ' of the sample'])   # an accent: structure
        prs.save(self.path('symbols.pptx'))
        return self.path('symbols.pptx')

    def test_lone_symbols_in_sentences_are_flagged(self):
        out, expect = printed(equations.count, self.deck())
        self.assertIn('lone symbols stored as equations, in a sentence: 2, on slide(s) 1;', out)
        self.assertEqual(expect, 6)                   # every equation still gets a Formula tag

    def test_list_marks_them(self):
        out, _ = printed(equations.count, self.deck(), True)
        marked = [line for line in out.splitlines() if ' E15 ' in line]
        self.assertEqual(len(marked), 2)

    def test_none_flagged_without_lone_symbols(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'A subscript'
        sentence(s, ['The intercept ', inline_math(BETA0), ' is the starting value.'])
        prs.save(self.path('none.pptx'))
        out, _ = printed(equations.count, self.path('none.pptx'))
        self.assertNotIn('lone symbols', out)


class ContrastTest(Decks):
    def deck(self):
        '''Large bold gray text on white (3.11:1: under 4.5:1, over WCAG's 3:1 for large text), and
        black text on white.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for text, rgb, y in (('going to', RGBColor(0x92, 0x92, 0x92), 1),
                             ('Black text', RGBColor(0, 0, 0), 3)):
            box = s.shapes.add_textbox(Inches(1), Inches(y), Inches(6), Inches(1))
            r = box.text_frame.paragraphs[0].add_run()
            r.text = text; r.font.size = Pt(28); r.font.bold = True; r.font.color.rgb = rgb
        prs.save(self.path('contrast.pptx'))
        return self.path('contrast.pptx')

    def test_large_text_needs_4_5_by_default(self):
        out, fails = printed(contrast.check, self.deck())
        self.assertEqual(fails, 1)
        self.assertIn("FAIL 3.11:1, text 929292 on FFFFFF", out)
        self.assertIn("(needs 4.5:1) [large text: passes WCAG's 3:1]", out)

    def test_wcag_large_allows_3_to_1(self):
        out, fails = printed(contrast.check, self.deck(), False, True)
        self.assertEqual(fails, 0)
        self.assertIn('no contrast failures found', out)


class LabelTest(Decks):
    def test_labels_left_in_descriptions(self):
        img = png(self.path('block.png'))
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'Pictures'
        left = s.shapes.add_picture(img, Inches(1), Inches(2), Inches(2), Inches(2))
        describe(left, '[a] A bar chart of survey responses.')
        clean = s.shapes.add_picture(img, Inches(4), Inches(2), Inches(2), Inches(2))
        describe(clean, 'A bar chart of survey responses.')
        group = s.shapes.add_group_shape()
        inner = group.shapes.add_picture(img, Inches(7), Inches(2), Inches(1), Inches(1))
        describe(inner, None)
        describe(group, '[b2] A diagram of three boxes in a row.')
        prs.save(self.path('labels.pptx'))
        found = alt_audit.labels_left(self.path('labels.pptx'))
        self.assertEqual([(n, alt[:4]) for n, _, alt in found], [(1, '[a] '), (1, '[b2]')])


if __name__ == '__main__':
    unittest.main()
