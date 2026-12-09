'''Tests for three of the checks: equations.py's lone symbols (E15), contrast.py (its 4.5:1 default,
what placeholders inherit, fills with no color, and kinds of text kept apart), and alt_audit.py's
review labels left in descriptions.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import contextlib, io, os, sys, tempfile, unittest
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
sys.path.insert(0, HERE)
import alt_audit, contrast, equations
from decks import A, BETA0, describe, hide, inline_math, png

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


P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
NAVY, WHITE = '1F3864', 'FFFFFF'


def solid(parent, tag, color, alpha=None):
    '''A solidFill (with a color, or empty if color is None) under parent, as tag (solidFill).'''
    f = etree.SubElement(parent, '{%s}%s' % (A, tag))
    if color is not None:
        c = etree.SubElement(f, '{%s}srgbClr' % A, val=color)
        if alpha is not None: etree.SubElement(c, '{%s}alpha' % A, val=str(alpha))
    return f


def title_style(layout, text_color=None, fill=None, alpha=None, as_type=None):
    '''Give a layout's title placeholder a text color and a fill; as_type changes its type.'''
    sp = next(sp for sp in layout.placeholders if sp.placeholder_format.type is not None
              and 'TITLE' in str(sp.placeholder_format.type))._element
    if as_type: sp.find('.//{%s}ph' % P).set('type', as_type)
    if fill:
        sppr = sp.find('{%s}spPr' % P)
        solid(sppr, 'solidFill', fill, alpha)
    if text_color:
        lst = sp.find('{%s}txBody/{%s}lstStyle' % (P, A))
        lvl = etree.SubElement(lst, '{%s}lvl1pPr' % A)
        solid(etree.SubElement(lvl, '{%s}defRPr' % A), 'solidFill', text_color)


class ContrastInheritanceTest(Decks):
    '''What a placeholder inherits from its layout and master, fills with no color, and different
    kinds of text with the same colors, kept apart.'''
    def check(self, prs, name):
        prs.save(self.path(name))
        return printed(contrast.check, self.path(name))

    def test_title_takes_its_layouts_fill(self):
        prs = Presentation()
        layout = prs.slide_layouts[5]                        # Title Only
        title_style(layout, WHITE, NAVY)
        prs.slides.add_slide(layout).shapes.title.text = 'White on the layout\'s navy bar'
        out, fails = self.check(prs, 'layout_fill.pptx')
        self.assertEqual(fails, 0, out)

    def test_see_through_bar_over_a_picture(self):
        prs = Presentation()
        layout = prs.slide_layouts[5]
        title_style(layout, WHITE, NAVY, alpha=91000)
        s = prs.slides.add_slide(layout)
        s.shapes.title.text = 'Over a photo'
        photo = png(self.path('photo.png'))
        s.shapes.add_picture(photo, Inches(0), Inches(0), Inches(10), Inches(3))
        tree = s.shapes._spTree
        title = s.shapes.title._element
        tree.remove(title); tree.append(title)               # drawn over the photo
        out, fails = self.check(prs, 'see_through.pptx')
        self.assertEqual(fails, 0, out)
        self.assertNotIn('not checked', out)

    def test_centered_title_takes_the_layouts_title(self):
        prs = Presentation()
        layout = prs.slide_layouts[0]            # Title Slide: its ctrTitle becomes a title
        title_style(layout, 'BBBBBB', as_type='title')
        s = prs.slides.add_slide(layout)
        s.shapes.title._element.find('.//{%s}ph' % P).set('type', 'ctrTitle')
        s.shapes.title.text = 'Light gray, from the layout'
        out, fails = self.check(prs, 'ctrtitle.pptx')
        self.assertEqual(fails, 1, out)
        self.assertIn('text BBBBBB on FFFFFF', out)

    def test_fill_with_no_color_is_not_checked(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for y, empty_color in ((1, True), (3, False)):
            box = s.shapes.add_textbox(Inches(1), Inches(y), Inches(6), Inches(1))
            box.text_frame.text = 'On a fill with no color'
            sppr = box._element.find('{%s}spPr' % P)
            f = solid(sppr, 'solidFill', None)
            if empty_color: etree.SubElement(f, '{%s}srgbClr' % A)      # <a:srgbClr/>, no value
        out, fails = self.check(prs, 'no_color.pptx')
        self.assertEqual(fails, 0, out)
        self.assertIn("not checked, text over a fill whose color couldn't be worked out", out)

    def test_layout_text_is_reported_apart(self):
        prs = Presentation()
        layout = prs.slide_layouts[5]
        title_style(layout, WHITE)
        box = parse_xml(
            f'<p:sp xmlns:p="{P}" xmlns:a="{A}"><p:nvSpPr><p:cNvPr id="90" name="Footer text"/>'
            '<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="6000000"/>'
            '<a:ext cx="2000000" cy="400000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r>'
            f'<a:rPr sz="1200"><a:solidFill><a:srgbClr val="{WHITE}"/></a:solidFill></a:rPr>'
            '<a:t>Slide</a:t></a:r></a:p></p:txBody></p:sp>')
        layout.shapes._spTree.append(box)
        for text in ('First', 'Second'):
            prs.slides.add_slide(layout).shapes.title.text = text
        hide(prs.slides[1])
        out, fails = self.check(prs, 'layout_text.pptx')
        self.assertEqual(fails, 1, out)
        self.assertIn('in 2 kinds of text', out)
        self.assertIn('title, 58.7 pt: slides 1-2 (hidden: 2)', out)      # 4:3, so sizes scaled
        layout_line = 'text, 16 pt, on the layout slideLayout6.xml, shown on slides 1-2 (hidden: 2)'
        self.assertIn(layout_line, out)


class ContrastOverPictureTest(Decks):
    '''Text over a picture, judged by the picture's own pixels behind it.'''
    def check(self, colors, flip=False):
        '''White text in a box over a picture whose left and right halves are the given colors.'''
        from PIL import Image
        im = Image.new('RGB', (40, 20), colors[0])
        im.paste(Image.new('RGB', (20, 20), colors[1]), (20, 0))
        photo = self.path('photo.png'); im.save(photo)
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        pic = s.shapes.add_picture(photo, Inches(0), Inches(0), Inches(10), Inches(5))
        if flip: pic._element.find('.//{%s}xfrm' % A).set('flipH', '1')
        box = s.shapes.add_textbox(Inches(0), Inches(2), Inches(5), Inches(1))   # the left half
        r = box.text_frame.paragraphs[0].add_run()
        r.text = 'A caption'; r.font.size = Pt(14); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        prs.save(self.path('over.pptx'))
        return printed(contrast.check, self.path('over.pptx'))

    def test_fails_over_a_light_picture(self):
        out, fails = self.check(['white', 'white'])
        self.assertEqual(fails, 1, out)
        self.assertIn('text FFFFFF over a picture', out)
        self.assertIn('100% of the picture behind the text falls short', out)

    def test_passes_over_a_dark_picture(self):
        out, fails = self.check(['navy', 'white'])
        self.assertEqual(fails, 0, out)
        self.assertIn('no contrast failures found', out)
        self.assertNotIn('not checked', out)

    def test_a_flip_is_followed(self):
        out, fails = self.check(['navy', 'white'], flip=True)           # the white half on the left
        self.assertEqual(fails, 1, out)

    def test_a_faded_picture_is_measured_as_drawn(self):
        self.check(['navy', 'navy'])
        prs = Presentation(self.path('over.pptx'))
        pic = [sh for sh in prs.slides[0].shapes if not sh.has_text_frame][0]
        blip = pic._element.find('.//{%s}blip' % A)
        etree.SubElement(blip, '{%s}alphaModFix' % A, amt='20000')    # 20% opaque, over white
        box = [sh for sh in prs.slides[0].shapes if sh.has_text_frame][0]
        box.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 0, 0)
        prs.save(self.path('faded.pptx'))
        out, fails = printed(contrast.check, self.path('faded.pptx'))
        self.assertEqual(fails, 0, out)                        # black on navy would fail

    def test_a_transparent_image_shows_the_slide_through(self):
        from PIL import Image
        Image.new('RGBA', (20, 20), (0, 0, 0, 0)).save(self.path('clear.png'))   # black, invisible
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_picture(self.path('clear.png'), 0, 0, Inches(10), Inches(5))
        box = s.shapes.add_textbox(Inches(1), Inches(2), Inches(5), Inches(1))
        r = box.text_frame.paragraphs[0].add_run()
        r.text = 'White text'; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        prs.save(self.path('clear.pptx'))
        out, fails = printed(contrast.check, self.path('clear.pptx'))
        self.assertEqual(fails, 1, out)                          # white on the white slide
        self.assertIn('FAIL 1.00:1, text FFFFFF over a picture', out)

    def test_each_run_is_judged_on_its_own(self):
        '''In one box over a mostly white picture, a black run is fine and a white run fails,
        whichever comes first.'''
        for order in (('black', 'white'), ('white', 'black')):
            self.check(['white', 'navy'])
            prs = Presentation(self.path('over.pptx'))
            box = [sh for sh in prs.slides[0].shapes if sh.has_text_frame][0]
            box.left, box.width = Inches(3.5), Inches(1.75)   # a seventh over navy
            p = box.text_frame.paragraphs[0]
            p.runs[0].text = 'First'
            p.runs[0].font.color.rgb = RGBColor(*[0xFF if order[0] == 'white' else 0] * 3)
            r = p.add_run(); r.text = ' second'; r.font.size = Pt(14)
            r.font.color.rgb = RGBColor(*[0xFF if order[1] == 'white' else 0] * 3)
            prs.save(self.path('runs.pptx'))
            out, fails = printed(contrast.check, self.path('runs.pptx'))
            self.assertEqual(fails, 1, out)
            self.assertIn('text FFFFFF over a picture', out)

    def test_a_little_light_picture_is_not_checked(self):
        self.check(['navy', 'white'])
        prs = Presentation(self.path('over.pptx'))
        box = [sh for sh in prs.slides[0].shapes if sh.has_text_frame][0]
        box.left, box.width = Inches(3.5), Inches(1.75)     # a seventh over the white half
        prs.save(self.path('mixed.pptx'))
        out, fails = printed(contrast.check, self.path('mixed.pptx'))
        self.assertEqual(fails, 0, out)
        self.assertIn('not checked, text over a picture (1.0:1 to', out)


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
