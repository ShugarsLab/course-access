'''Tests for make_title.py and title_first.py: a heading typed in a text box made the slide's title
with its look kept, and the title put first in reading order, with the strip of a picture hidden
behind the title bar cropped off, or the slide left as it is when something else would cover it. A
decorative heading is never made the title, and slide 0 is refused. A title the layout has no place
for is still the title.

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
import ooxml
from decks import A, BETA0, equation_title, mark_decorative, png

P = 'http://schemas.openxmlformats.org/presentationml/2006/main'


def run(script, *args):
    '''Run a script from tools/; returns the CompletedProcess.'''
    return subprocess.run([sys.executable, os.path.join(TOOLS, script), *args],
                          capture_output=True, text=True)


class Titles(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmp.cleanup()

    def path(self, name):
        return os.path.join(self.tmp.name, name)


class MakeTitleTest(Titles):
    def deck(self):
        '''A blank slide whose heading is a bold 32-point text box, above a smaller line.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])            # Blank: no title placeholder
        for text, size, y in (('Week 3: sampling', 32, 0.3), ('A smaller line', 18, 2)):
            r = s.shapes.add_textbox(Inches(0.5), Inches(y), Inches(9), Inches(1)) \
                .text_frame.paragraphs[0].add_run()
            r.text = text; r.font.size = Pt(size); r.font.bold = size == 32
        prs.save(self.path('typed.pptx'))
        return self.path('typed.pptx')

    def test_heading_becomes_the_title_keeping_its_size(self):
        r = run('make_title.py', self.deck())
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn("title from 'TextBox 1'", r.stdout)
        s = Presentation(self.path('typed_titled.pptx')).slides[0]
        self.assertEqual(s.shapes.title.text_frame.text, 'Week 3: sampling')
        rpr = s.shapes.title._element.find('.//{%s}rPr' % A)
        self.assertEqual(rpr.get('sz'), '3200')
        body = s.shapes.title._element.find('.//{%s}bodyPr' % A)          # its own autofit, kept
        self.assertEqual([c.tag.split('}')[1] for c in body], ['spAutoFit'])

    def test_dry_run_lists_the_guess(self):
        r = run('make_title.py', self.deck(), '--dry-run')
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn("slide 1: would use 'TextBox 1'", r.stdout)
        self.assertFalse(os.path.exists(self.path('typed_titled.pptx')))

    def test_ids_pick_the_shape(self):
        r = run('make_title.py', self.deck(), '--slide', '1', '--ids', '3',
                '-o', self.path('o.pptx'))
        self.assertEqual(r.returncode, 0, r.stderr)
        s = Presentation(self.path('o.pptx')).slides[0]
        self.assertEqual(s.shapes.title.text_frame.text, 'A smaller line')

    def test_ids_must_name_a_text_shape(self):
        prs = Presentation(self.deck())
        s = prs.slides[0]
        s.shapes.add_shape(1, 0, 0, Inches(1), Inches(1))           # an empty rectangle, id 4
        prs.save(self.path('typed.pptx'))
        for ids, why in (('4', 'it has no text'), ('99', 'no shape with that id')):
            r = run('make_title.py', self.path('typed.pptx'), '--slide', '1', '--ids', ids)
            self.assertNotEqual(r.returncode, 0)
            self.assertIn(why, r.stderr)
            self.assertFalse(os.path.exists(self.path('typed_titled.pptx')))

    def test_a_heading_sized_on_its_paragraph(self):
        '''A size set on the paragraph (its defRPr), not the run, is the heading's own: it makes the
        heading the largest text, and nothing is written over it.'''
        from lxml import etree
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for text, y, size in (('Body line', 2, Pt(24)), ('Heading', 0.3, None)):
            box = s.shapes.add_textbox(Inches(0.5), Inches(y), Inches(9), Inches(1))
            p = box.text_frame.paragraphs[0]
            r = p.add_run(); r.text = text
            if size: r.font.size = size
            else: etree.SubElement(p._p.get_or_add_pPr(), '{%s}defRPr' % A, sz='3400')
        prs.save(self.path('para.pptx'))
        r = run('make_title.py', self.path('para.pptx'))
        self.assertEqual(r.returncode, 0, r.stderr)
        title = Presentation(self.path('para_titled.pptx')).slides[0].shapes.title
        self.assertEqual(title.text_frame.text, 'Heading')
        self.assertIsNone(title._element.find('.//{%s}r/{%s}rPr' % (A, A)).get('sz'))

    def test_slide_zero_is_refused(self):
        '''Slides count from 1. Zero once meant every slide.'''
        for script in ('make_title.py', 'title_first.py'):
            for args in ((), ('--dry-run',)):
                with self.subTest(script, args=args):
                    r = run(script, self.deck(), '--slide', '0', '-o', self.path('zero.pptx'),
                            *args)
                    self.assertNotEqual(r.returncode, 0)
                    self.assertIn('no slide 0: slides are numbered 1 to 1', r.stderr)
                    self.assertFalse(os.path.exists(self.path('zero.pptx')))

    def test_a_decorative_heading_is_not_made_the_title(self):
        '''Nor is the next largest text taken in its place, which may be a caption.'''
        prs = Presentation(self.deck())
        mark_decorative(prs.slides[0].shapes[0])
        prs.save(self.path('typed.pptx'))
        r = run('make_title.py', self.path('typed.pptx'))
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn('slide 1: its likeliest heading (id 2) is marked decorative; skipped',
                      r.stdout)
        self.assertFalse(os.path.exists(self.path('typed_titled.pptx')))
        r = run('make_title.py', self.path('typed.pptx'), '--slide', '1', '--ids', '2')
        self.assertNotEqual(r.returncode, 0)
        self.assertIn('it is marked decorative', r.stderr)
        r = run('make_title.py', self.path('typed.pptx'), '--slide', '1', '--ids', '3')
        self.assertEqual(r.returncode, 0, r.stderr)               # another shape, named, is fine

    def test_refuses_an_existing_file(self):
        deck = self.deck()
        open(self.path('typed_titled.pptx'), 'w').close()
        r = run('make_title.py', deck)
        self.assertNotEqual(r.returncode, 0)
        self.assertIn('exists; refusing to overwrite', r.stderr)


class TitleWithNoPlaceTest(Titles):
    '''A title the slide's layout has no place for, as a Keynote export writes it. python-pptx's own
    shapes.title misses it.'''
    def test_it_is_still_the_title(self):
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
        box = s.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
        box.text = 'Finding the residual'
        ph = box._element.nvSpPr.nvPr.makeelement(ooxml.P + 'ph', {'type': 'title',
                                                                   'idx': '4294967295'})
        box._element.nvSpPr.nvPr.append(ph)
        prs.save(self.path('k.pptx'))
        s = Presentation(self.path('k.pptx')).slides[0]
        self.assertIsNone(s.shapes.title)
        self.assertEqual(ooxml.title_text(s), 'Finding the residual')
        self.assertEqual(run('pptx2word.py', self.path('k.pptx')).returncode, 0)
        heads = [p.text for p in Document(self.path('k.docx')).paragraphs
                 if p.style.name.startswith('Heading')]
        self.assertIn('Slide 1: Finding the residual', heads)

    def test_a_title_slide_with_no_title(self):
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1)).text = 'Week 1'
        prs.save(self.path('n.pptx'))
        done = run('pptx2word.py', self.path('n.pptx'))
        self.assertEqual(done.returncode, 0, done.stderr)


class TitleFirstTest(Titles):
    def deck(self, rotate=False):
        '''A navy title bar across the top, drawn after a picture whose top inch sits behind it.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])            # Title Only
        title = s.shapes.title
        title.left, title.top, title.width, title.height = 0, 0, Inches(10), Inches(1.5)
        title.text = 'Results'
        title.fill.solid(); title.fill.fore_color.rgb = RGBColor(0x1F, 0x38, 0x64)
        pic = s.shapes.add_picture(png(self.path('p.png')), 0, Inches(0.5), Inches(10), Inches(4))
        if rotate: pic.rotation = 2
        tree = s.shapes._spTree
        tree.remove(title._element); tree.append(title._element)   # read after the picture
        prs.save(self.path('order.pptx'))
        return self.path('order.pptx')

    def test_title_moved_first_and_the_hidden_strip_cropped(self):
        r = run('title_first.py', self.deck())
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn('slide 1: title moved first', r.stdout)
        s = Presentation(self.path('order_titlefirst.pptx')).slides[0]
        drawn = [el for el in s.shapes._spTree if el.tag.split('}')[1] in ('sp', 'pic')]
        self.assertEqual(drawn[0], s.shapes.title._element)
        pic = drawn[1]
        self.assertEqual(pic.find('.//{%s}off' % A).get('y'), str(Inches(1.5)))
        self.assertEqual(pic.find('.//{%s}ext' % A).get('cy'), str(Inches(3)))
        self.assertEqual(pic.find('.//{%s}srcRect' % A).get('t'), '25000')     # a quarter

    def test_a_rotated_picture_reaching_into_the_bar_is_counted(self):
        '''A picture just below the bar, turned so its corners reach into it, covers the title.'''
        prs = Presentation(self.deck())
        s = prs.slides[0]
        pic = [sh for sh in s.shapes if sh.shape_type == 13][0]
        pic.top, pic.height, pic.rotation = Inches(1.6), Inches(3), 30
        prs.save(self.path('turned.pptx'))
        r = run('title_first.py', self.path('turned.pptx'), '--dry-run')
        self.assertIn('slide 1: title not moved', r.stdout)

    def test_a_placeholder_placed_by_its_layout_is_counted(self):
        '''A filled body placeholder with no position of its own, which its layout puts over the
        title bar, would cover the title.'''
        prs = Presentation()
        layout = prs.slide_layouts[1]                              # Title and Content
        body_ph = [sp for sp in layout.placeholders if sp.placeholder_format.idx == 1][0]
        body_ph.left, body_ph.top = 0, Inches(0.5)
        body_ph.width, body_ph.height = Inches(10), Inches(3)
        s = prs.slides.add_slide(layout)
        s.shapes.title.text = 'Results'
        body = s.placeholders[1]
        body.text = 'Findings'
        body.fill.solid(); body.fill.fore_color.rgb = RGBColor(0xEE, 0xEE, 0xEE)
        tree = s.shapes._spTree
        title = s.shapes.title._element
        tree.remove(title); tree.append(title)                      # read after the body
        prs.save(self.path('layout_placed.pptx'))
        r = run('title_first.py', self.path('layout_placed.pptx'), '--dry-run')
        self.assertIn('slide 1: title not moved', r.stdout)
        self.assertIn('not a picture', r.stdout)

    def framed(self, name, change=None):
        '''A slide with a frame around it, as a theme draws one: a group with a rounded outline and
        a filled dot in one corner. The title is read last. change(outline, dot) alters it.'''
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'Results'
        outline = s.shapes.add_shape(5, Inches(0.1), Inches(0.1), Inches(9.8), Inches(7.3))
        outline.fill.background(); outline.adjustments[0] = 0.02
        dot = s.shapes.add_shape(9, 0, 0, Inches(0.2), Inches(0.2))
        dot.fill.solid(); dot.fill.fore_color.rgb = RGBColor(0x1F, 0x38, 0x64)
        s.shapes.add_group_shape([outline, dot])
        if change: change(outline, dot)
        tree, title = s.shapes._spTree, s.shapes.title._element
        tree.remove(title); tree.append(title)
        prs.save(self.path(name))
        return run('title_first.py', self.path(name), '--dry-run').stdout

    def test_a_frame_around_the_slide_hides_nothing(self):
        self.assertIn('slide 1: title moved first', self.framed('frame.pptx'))

    def test_a_group_that_would_cover_the_title_still_stops_it(self):
        def filled(outline, dot): outline.fill.solid()
        def words(outline, dot): outline.text_frame.text = 'Draft'
        def on_the_title(outline, dot): dot.left, dot.top = Inches(3), Inches(0.6)
        def line_through(outline, dot): outline.top = Inches(0.9)
        def very_round(outline, dot): outline.adjustments[0] = 0.5
        for change in (filled, words, on_the_title, line_through, very_round):
            self.assertIn('slide 1: title not moved', self.framed('g.pptx', change),
                          change.__name__)
            os.remove(self.path('g.pptx'))

    def test_slide_left_as_it_is_when_the_title_would_be_covered(self):
        r = run('title_first.py', self.deck(rotate=True))
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn('slide 1: title not moved', r.stdout)
        self.assertIn('rotated', r.stdout)
        self.assertIn('nothing written', r.stdout)
        self.assertFalse(os.path.exists(self.path('order_titlefirst.pptx')))


class EquationInTheTitleTest(Titles):
    def test_every_script_sees_the_title(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'What is '
        s.shapes.add_textbox(Inches(1), Inches(5), Inches(4), Inches(1)).text_frame.text = 'A slope.'
        title = equation_title(s, BETA0)
        prs.save(self.path('first.pptx'))
        self.assertIn('TITLE 0', run('triage.py', self.path('first.pptx')).stdout)
        self.assertIn('no reading-order problems',
                      run('order.py', 'check', self.path('first.pptx')).stdout)
        s.shapes._spTree.append(title)                                      # now read last
        prs.save(self.path('last.pptx'))
        self.assertIn('read before the title',
                      run('order.py', 'check', self.path('last.pptx')).stdout)
        done = run('title_first.py', self.path('last.pptx'), '-o', self.path('fixed.pptx'))
        self.assertIn('title moved first', done.stdout, done.stderr)
        self.assertIn('no reading-order problems',
                      run('order.py', 'check', self.path('fixed.pptx')).stdout)
        done = run('pptx2word.py', self.path('fixed.pptx'), '-o', self.path('w.docx'),
                   '--house-style', 'none')
        self.assertIn('Slide 1: What is beta sub 0',
                      [p.text for p in Document(self.path('w.docx')).paragraphs], done.stderr)


if __name__ == '__main__':
    unittest.main()
