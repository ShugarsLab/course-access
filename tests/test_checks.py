'''Tests for three of the checks: equations.py's lone symbols (E15), contrast.py (its 4.5:1 default,
what placeholders inherit, fills with no color, kinds of text kept apart, see-through shapes over a
picture, and equations), and alt_audit.py's review labels left in descriptions and the other
objects Check Accessibility lists as missing alt text.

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
import alt_audit, contrast, equations, group, ooxml
from decks import A, BETA0, describe, hide, inline_math, mark_decorative, png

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


class TintAndShadeTest(Decks):
    def color(self, val, mod, amount):
        el = parse_xml(f'<a:srgbClr xmlns:a="{A}" val="{val}">'
                       f'<a:{mod} val="{amount}"/></a:srgbClr>')
        return contrast.hexc(contrast.color_of(el, {}))

    def test_colors(self):
        '''Black with a 75% tint is the gray PowerPoint shows (898989); a shade works the same way;
        a tint or shade of 100% changes nothing.'''
        for val, mod, amount, want in (('000000', 'tint', 75000, '898989'),
                                       ('FFFFFF', 'shade', 50000, 'BCBCBC'),
                                       ('4472C4', 'tint', 100000, '4472C4'),
                                       ('4472C4', 'shade', 100000, '4472C4')):
            with self.subTest(val=val, mod=mod, amount=amount):
                self.assertEqual(self.color(val, mod, amount), want)

    def test_a_subtitle_with_the_layouts_tint_fails(self):
        '''The classic Office theme's subtitle: the theme's black with a 75% tint, on white.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[0])
        s.shapes.title.text = 'Week 3: sampling'; s.placeholders[1].text = 'Why we sample'
        prs.save(self.path('tint.pptx'))
        out, fails = printed(contrast.check, self.path('tint.pptx'))
        self.assertEqual(fails, 1)
        self.assertIn('FAIL 3.50:1, text 898989 on FFFFFF', out)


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


class TurnedOffTest(Decks):
    def test_an_object_turned_off_is_behind_nothing(self):
        '''A white box turned off in the Selection Pane doesn't make dark text on black pass.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for color, off in (('000000', False), ('FFFFFF', True)):
            box = s.shapes.add_shape(1, 0, 0, Inches(6), Inches(4))
            box.fill.solid(); box.fill.fore_color.rgb = RGBColor.from_string(color)
            if off: box._element.nvSpPr.cNvPr.set('hidden', '1')
        run = s.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)) \
            .text_frame.paragraphs[0].add_run()
        run.text = 'Dark'; run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
        prs.save(self.path('off.pptx'))
        out, fails = printed(contrast.check, self.path('off.pptx'))
        self.assertEqual(fails, 1, out)
        self.assertIn('on 000000', out)


class ShortWordsInAWideBoxTest(Decks):
    def test_what_is_behind_the_words_counts(self):
        '''The middle of the box is past the shape, but all of the words are on it.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        back = s.shapes.add_shape(1, Inches(1), Inches(2), Inches(2), Inches(1))
        back.fill.solid(); back.fill.fore_color.rgb = RGBColor(0, 0, 0)
        box = s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
        box.text_frame.paragraphs[0].add_run().text = 'Test'
        prs.save(self.path('wide.pptx'))
        out, fails = printed(contrast.check, self.path('wide.pptx'))
        self.assertEqual(fails, 1, out)
        self.assertIn('text 000000 on 000000', out)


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

    def test_text_whose_color_is_empty_is_not_checked(self):
        '''An empty color fill on a run, or in its box's list style, leaves the rest checked.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        boxes = []
        for y in (1, 2, 3):
            box = s.shapes.add_textbox(Inches(1), Inches(y), Inches(6), Inches(0.6))
            r = box.text_frame.paragraphs[0].add_run(); r.text = f'Line {y}'
            boxes.append((box, r))
        etree.SubElement(boxes[0][1]._r.get_or_add_rPr(), '{%s}solidFill' % A)
        style = boxes[1][0]._element.find('.//{%s}lstStyle' % A)
        level = etree.SubElement(style, '{%s}lvl1pPr' % A)
        etree.SubElement(etree.SubElement(level, '{%s}defRPr' % A), '{%s}solidFill' % A)
        boxes[2][1].font.color.rgb = RGBColor(0xDD, 0xDD, 0xDD)
        out, fails = self.check(prs, 'empty.pptx')
        self.assertEqual(fails, 1, out)
        self.assertIn('not checked: 2 run(s) of text', out)

    def test_see_through_text_passes_nothing(self):
        '''It is fainter than its color: not checked if the color passes, a failure if it fails.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for y, color, alpha in ((1, '000000', '10000'), (2, 'DDDDDD', '50000'),
                                (3, '000000', None)):
            box = s.shapes.add_textbox(Inches(1), Inches(y), Inches(6), Inches(0.6))
            r = box.text_frame.paragraphs[0].add_run(); r.text = f'Line {y}'
            r.font.color.rgb = RGBColor.from_string(color)
            if alpha: etree.SubElement(r._r.find('.//{%s}srgbClr' % A), '{%s}alpha' % A, val=alpha)
        out, fails = self.check(prs, 'faint.pptx')
        self.assertEqual(fails, 1, out)
        self.assertIn("'Line 2'", out)
        self.assertIn("not checked: see-through text on slide 1 (such as 'Line 1')", out)

    def test_text_not_checked_is_listed_by_color(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for y, color in ((1, '000000'), (3, WHITE)):
            box = s.shapes.add_textbox(Inches(1), Inches(y), Inches(6), Inches(1))
            for word in ('B', 'eside a gradient'):       # small caps: a first run of one letter
                run = box.text_frame.paragraphs[0].add_run()
                run.text = word
                run.font.color.rgb = RGBColor.from_string(color)
            box.fill.gradient()
        out, _ = self.check(prs, 'gradients.pptx')
        self.assertIn('not checked, text over a gradFill fill', out)
        for color in ('000000', WHITE):
            self.assertRegex(out, f"color {color}: slide 1: 'Beside a gradient'")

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

    def test_what_is_under_a_see_through_picture_counts(self):
        '''Black text over a clear picture on a box: against a black box it fails, against a white
        one it passes, over a faded one it is judged by the mix, and over a gradient or another
        picture it isn't checked.'''
        from PIL import Image
        Image.new('RGBA', (20, 20), (255, 255, 255, 0)).save(self.path('clear.png'))
        Image.new('RGB', (20, 20), 'black').save(self.path('dark.png'))

        def over(under):
            prs = Presentation()
            s = prs.slides.add_slide(prs.slide_layouts[6])
            at = Inches(1), Inches(1), Inches(6), Inches(3)
            if under == 'picture':
                s.shapes.add_picture(self.path('dark.png'), *at)
            else:
                rect = s.shapes.add_shape(1, *at)
                if under == 'gradient':
                    rect.fill.gradient()
                else:
                    rect.fill.solid(); rect.fill.fore_color.rgb = RGBColor.from_string(under[:6])
                    if under.endswith('faded'):         # a black box, 10% opaque, over the slide
                        color = rect._element.find('.//{%s}srgbClr' % A)
                        etree.SubElement(color, '{%s}alpha' % A, val='10000')
            s.shapes.add_picture(self.path('clear.png'), *at)
            box = s.shapes.add_textbox(Inches(2), Inches(2), Inches(3), Inches(1))
            r = box.text_frame.paragraphs[0].add_run()
            r.text = 'Black text'; r.font.color.rgb = RGBColor(0, 0, 0)
            prs.save(self.path('under.pptx'))
            return printed(contrast.check, self.path('under.pptx'))

        out, fails = over('000000')
        self.assertEqual(fails, 1, out)
        self.assertIn('FAIL 1.00:1, text 000000 over a picture', out)
        for under in ('FFFFFF', '000000 faded'):
            out, fails = over(under)
            self.assertEqual(fails, 0, out)
            self.assertNotIn('not checked', out)
        for under in ('gradient', 'picture'):
            out, fails = over(under)
            self.assertIn('not checked, text over a picture', out)
        # a white cutout with a clear rim: the few clear pixels don't stop the check
        cutout = Image.new('RGBA', (100, 100), (255, 255, 255, 255))
        cutout.paste((0, 0, 0, 0), (0, 40, 100, 41))
        cutout.save(self.path('clear.png'))
        out, fails = over('picture')
        self.assertEqual(fails, 0, out)
        self.assertNotIn('not checked', out)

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

    def test_a_strip_just_behind_the_words_is_not_missed(self):
        '''A black 1 at the left of a wide box, over a white picture with a black strip there: what
        is behind the box is nearly all white, and what is behind the words isn't.'''
        from PIL import Image
        im = Image.new('RGB', (1200, 200), 'white')
        im.paste(Image.new('RGB', (58, 200), 'black'), (0, 0)); im.save(self.path('strip.png'))
        def check(text, x=0):
            prs = Presentation()
            s = prs.slides.add_slide(prs.slide_layouts[6])
            s.shapes.add_picture(self.path('strip.png'), Inches(1), Inches(2), Inches(8), Inches(1))
            box = s.shapes.add_textbox(Inches(1 + x), Inches(2), Inches(8 - x), Inches(1))
            r = box.text_frame.paragraphs[0].add_run()
            r.text = text; r.font.size = Pt(12); r.font.color.rgb = RGBColor(0, 0, 0)
            prs.save(self.path('strip.pptx'))
            return printed(contrast.check, self.path('strip.pptx'))
        out, _ = check('1')
        self.assertIn('not checked, text over a picture (1.0:1 to 21.0:1 behind the text)', out)
        out, fails = check('1', x=1)                    # past the strip
        self.assertNotIn('not checked', out); self.assertEqual(fails, 0, out)

    def test_a_little_light_picture_is_not_checked(self):
        self.check(['navy', 'white'])
        prs = Presentation(self.path('over.pptx'))
        box = [sh for sh in prs.slides[0].shapes if sh.has_text_frame][0]
        box.left, box.width = Inches(3.5), Inches(1.75)     # a seventh over the white half
        prs.save(self.path('mixed.pptx'))
        out, fails = printed(contrast.check, self.path('mixed.pptx'))
        self.assertEqual(fails, 0, out)
        self.assertIn('not checked, text over a picture (1.0:1 to', out)


class SeeThroughShapeTest(Decks):
    '''Text with no fill of its own over a separate see-through box: the box is laid over what is
    under it, a picture or the slide, before the text is measured.'''
    def deck(self, with_picture):
        '''Black text over a gray box, 90% opaque, over a navy picture or the white slide.'''
        from PIL import Image
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        if with_picture:
            Image.new('RGB', (20, 20), 'navy').save(self.path('navy.png'))
            s.shapes.add_picture(self.path('navy.png'), 0, 0, Inches(10), Inches(5))
        rect = s.shapes.add_shape(1, Inches(1), Inches(1), Inches(6), Inches(2))   # a rectangle
        sppr = rect._element.find('{%s}spPr' % P)
        for f in sppr.findall('{%s}solidFill' % A): sppr.remove(f)
        geom = sppr.find('{%s}prstGeom' % A)
        geom.addnext(solid(etree.Element('x'), 'solidFill', '727D85', alpha=90000))
        box = s.shapes.add_textbox(Inches(1.5), Inches(1.5), Inches(5), Inches(1))
        r = box.text_frame.paragraphs[0].add_run()
        r.text = 'Every time I see this string'; r.font.size = Pt(20)
        r.font.color.rgb = RGBColor(0, 0, 0)
        prs.save(self.path('see_through_shape.pptx'))
        return self.path('see_through_shape.pptx')

    def test_over_a_picture_the_picture_shows_through(self):
        out, fails = printed(contrast.check, self.deck(True))
        self.assertEqual(fails, 1, out)                    # it passed against the white slide
        self.assertIn('text 000000 over a picture', out)

    def test_over_the_slide_as_before(self):
        out, fails = printed(contrast.check, self.deck(False))
        self.assertEqual(fails, 0, out)                    # black on the box over white: 6:1


class EquationContrastTest(Decks):
    '''An equation's text is measured like any other run.'''
    def deck(self, color):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        box = s.shapes.add_textbox(Inches(1), Inches(2), Inches(4), Inches(1))
        p = box.text_frame.paragraphs[0]
        p._p.append(inline_math(f'<m:r><a:rPr><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
                                '</a:rPr><m:t>μ=190</m:t></m:r>'))
        prs.save(self.path('equation.pptx'))
        return self.path('equation.pptx')

    def test_a_white_equation_on_white_fails(self):
        out, fails = printed(contrast.check, self.deck('FFFFFF'))
        self.assertEqual(fails, 1, out)
        self.assertIn('FAIL 1.00:1, text FFFFFF on FFFFFF', out)
        self.assertIn("'μ=190'", out)

    def test_a_black_equation_on_white_passes(self):
        out, fails = printed(contrast.check, self.deck('000000'))
        self.assertEqual(fails, 0, out)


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


class DescribedAsDrawings(Decks):
    '''Lines, arrows and circles whose description names the drawing, not what it means.'''
    def test_listed_to_look_at(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        def mark(alt, kind=33):                                   # 33: an arrow, 9: an oval
            shape = s.shapes.add_shape(kind, Inches(1), Inches(1), Inches(1), Inches(1))
            describe(shape, alt)
            return shape
        listed = ['An arrow points from the symbol to the next label.', 'A red underline.']
        mark(listed[0])
        mark(listed[1], 9)
        mark('v sub i means')                                     # its meaning
        mark('The person types line 3 of the code.')              # a line of code, not a drawing
        mark('A box with an arrow in it.').text_frame.text = 'Text'         # not a bare mark
        hidden = mark('An arrow to the mean.')
        mark_decorative(hidden)
        prs.save(self.path('marks.pptx'))
        found = alt_audit.describe_the_drawing(self.path('marks.pptx'))
        self.assertEqual([alt for _, _, _, alt in found], listed)


class HighlightBoxes(Decks):
    '''Decorative outlines over a row of a table or a line of code.'''
    def test_an_outline_over_one_row(self):
        from pptx.dml.color import RGBColor
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_table(4, 2, Inches(1), Inches(1), Inches(4), Inches(2))
        def box(y, filled=False, x=1.0, h=0.5, decorative=True):
            shape = s.shapes.add_shape(1, Inches(x), Inches(y), Inches(4), Inches(h))
            shape.line.color.rgb = RGBColor(200, 0, 0)
            if filled:
                shape.fill.solid()
            else:
                shape.fill.background()
            if decorative:
                mark_decorative(shape)
            else:
                describe(shape, 'The row for Control: 4.2.')
            return str(shape.shape_id)
        over_a_row = box(1.5)
        box(1.5, filled=True)                       # hides cells: cells.py's
        box(1.0, h=2.0)                             # around the whole table
        box(5.0)                                    # over nothing
        box(2.0, decorative=False)                  # described already
        prs.save(self.path('boxes.pptx'))
        self.assertEqual(alt_audit.highlight_boxes(self.path('boxes.pptx')),
                         [(1, False, over_a_row, 'a table')])


class DraftDescriptionTest(unittest.TestCase):
    '''PowerPoint's own draft of a description isn't one until someone has checked it.'''
    def test_powerpoints_own_words(self):
        for said in ('A graph of a function\n\nDescription automatically generated',
                     'A graph with blue dots\n\nAI-generated content may be incorrect.'):
            self.assertEqual(alt_audit.classify(said, 'Picture 3'), 'GENERIC')
        self.assertEqual(alt_audit.classify('A graph of a linear function', ''), 'SUBSTANTIVE')


class UndescribedTest(Decks):
    '''The objects other than pictures that Check Accessibility lists as missing alt text.'''
    def deck(self):
        '''One slide: a box with no text; a callout (a box and its text, grouped) with a build;
        another without one; a figure (two boxes grouped, no description); a described figure; a
        decorative box; a text box; a table.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        box = lambda x, y: s.shapes.add_shape(1, Inches(x), Inches(y), Inches(1), Inches(1))
        def text(x, y):
            t = s.shapes.add_textbox(Inches(x), Inches(y), Inches(1), Inches(1))
            t.text_frame.text = 'A callout'
            return t
        box(0, 0)
        built = group.group_in(s, [box(1, 0).shape_id, text(1, 0).shape_id])[0]
        group.group_in(s, [box(2, 0).shape_id, text(2, 0).shape_id])
        group.group_in(s, [box(3, 0).shape_id, box(3, 1).shape_id])
        group.group_in(s, [box(4, 0).shape_id, box(4, 1).shape_id], alt='Two boxes.')
        group.group_in(s, [box(5, 0).shape_id], decorative=True)
        text(6, 0)
        s.shapes.add_table(2, 2, Inches(0), Inches(3), Inches(3), Inches(1))
        P_ = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
        s._element.append(parse_xml(
            f'<p:timing xmlns:p="{P_[1:-1]}"><p:tnLst><p:par><p:cTn id="1"><p:childTnLst>'
            f'<p:set><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="{built}"/></p:tgtEl>'
            '</p:cBhvr></p:set></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'))
        prs.save(self.path('undescribed.pptx'))
        return self.path('undescribed.pptx')

    def test_each_kind_once(self):
        found = alt_audit.undescribed(self.deck())
        self.assertEqual(sorted(k for _, _, k, _, _ in found),
                         ['build', 'callout', 'figure', 'shape'])

    def test_the_count_check_accessibility_should_give(self):
        deck = self.deck()
        out, _ = printed(alt_audit.report_undescribed, alt_audit.audit(deck),
                         alt_audit.undescribed(deck))
        self.assertIn('Check Accessibility should list 4 as missing alt text', out)
        self.assertIn('groups of text with no build (1): ungroup a callout box', out)

    def test_a_shape_inside_a_group_kept_for_a_build(self):
        '''Only the box in the built group: the one in a callout is seen to when that is ungrouped,
        and a figure's pieces when it is described. A flag or a description takes it off.'''
        deck = self.deck()
        (slide, hidden, sid, _, _), = alt_audit.inside_groups(deck)
        self.assertEqual((slide, hidden), (1, False))
        prs = Presentation(deck)
        box = next(c for c in prs.slides[0]._element.iter(ooxml.P + 'cNvPr') if c.get('id') == sid)
        box.set('descr', 'An outline')
        prs.save(self.path('described.pptx'))
        self.assertEqual(alt_audit.inside_groups(self.path('described.pptx')), [])


class EquationInADecorativeTableTest(Decks):
    def test_it_is_not_expected_in_the_pdf(self):
        '''A table repeated in a build and marked decorative has no Formula tags in the PDF.'''
        prs = Presentation()
        for repeated in (False, True):
            s = prs.slides.add_slide(prs.slide_layouts[6])
            frame = s.shapes.add_table(1, 2, 0, 0, Inches(4), Inches(1))
            frame.table.cell(0, 0).text_frame.paragraphs[0]._p.append(inline_math(BETA0))
            if repeated: mark_decorative(frame)
        prs.save(self.path('tables.pptx'))
        out, expected = printed(equations.count, self.path('tables.pptx'))
        self.assertEqual(expected, 1, out)


class SizeInAGroupTest(Decks):
    def test_a_picture_in_a_scaled_group_counts_as_large_as_it_shows(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        g = s.shapes.add_group_shape()
        g.shapes.add_picture(png(self.path('p.png')), 0, 0, Inches(1), Inches(1))
        g.width, g.height = Inches(6), Inches(6)                    # drawn six times as large
        prs.save(self.path('scaled.pptx'))
        record, = alt_audit.audit(self.path('scaled.pptx'))
        self.assertAlmostEqual(record['size'], 36 / 75, places=2)
        self.assertEqual(record['action'], 'NEEDS-DESCRIPTION')


if __name__ == '__main__':
    unittest.main()
