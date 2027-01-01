'''Tests of apply_edits.py: each kind of edit does what it says; a list with one bad edit writes
nothing; a change to the words needs a note of the instructor's yes; when the reading order changes,
a decorative background stays behind the text drawn over it and a decorative cover stays over what
it hides; the deck given is never changed.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import hashlib, json, os, subprocess, sys, tempfile, unittest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, HERE); sys.path.insert(0, TOOLS)
import apply_edits
import decorate
import ooxml
import order
from decks import inline_math


class Base(unittest.TestCase):
    '''One slide: a title (2), a filled box (3) with a text box over it (4), a second text box (5)
    and two circles (6, 7).'''
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = tmp.name
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'Survey design'
        back = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(2), Inches(4), Inches(1))
        back.fill.solid(); back.fill.fore_color.rgb = RGBColor(0x9E, 0xA9, 0x00)
        over = s.shapes.add_textbox(Inches(1.2), Inches(2.1), Inches(3), Inches(0.8))
        p = over.text_frame.paragraphs[0]
        for text, bold in (('Survey Funde', True), ('mentals', False), (' first', False)):
            r = p.add_run(); r.text = text; r.font.bold = bold; r.font.size = Pt(20)
            r.font.color.rgb = RGBColor(255, 255, 255)
        other = s.shapes.add_textbox(Inches(6), Inches(2), Inches(3), Inches(1))
        other.text = 'Second point'
        for x in (1, 3):
            s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(4), Inches(1), Inches(1))
        self.deck = os.path.join(self.dir, 'lecture.pptx')
        prs.save(self.deck)

    def apply(self, *todo, **top):
        prs = Presentation(self.deck)
        done, wrong, _ = apply_edits.apply(prs, {'slides': {'1': list(todo)}, **top})
        self.slide = prs.slides[0]
        self.prs = prs
        return done, wrong

    def props(self, i):
        return next(c for c in self.slide.shapes._spTree.iter(ooxml.P + 'cNvPr')
                    if c.get('id') == str(i))

    def ids(self):
        return [ooxml.cnvpr(el).get('id') for el in order.objects(self.slide)]


class Edits(Base):
    def test_describe_and_decorative(self):
        done, wrong = self.apply({'do': 'decorative', 'ids': [6, 7]},
                                 {'do': 'describe', 'id': 6, 'text': 'A filled circle: agree.'})
        self.assertEqual((len(done), wrong), (2, []))
        self.assertEqual(self.props(6).get('descr'), 'A filled circle: agree.')
        self.assertFalse(ooxml.is_decorative(self.props(6)))
        self.assertTrue(ooxml.is_decorative(self.props(7)))

    def test_readable(self):
        self.apply({'do': 'decorative', 'ids': [6]}, {'do': 'readable', 'ids': [6]})
        self.assertFalse(ooxml.is_decorative(self.props(6)))

    def test_a_group_can_be_named_in_a_later_edit(self):
        _, wrong = self.apply(
            {'do': 'group', 'ids': [6, 7], 'as': 'scale', 'name': 'Scale', 'text': 'Two circles.'},
            {'do': 'decorative', 'ids': [3]},
            {'do': 'order', 'ids': [2, 'scale', 4, 5]})
        self.assertEqual(wrong, [])
        read = [i for i in self.ids() if not ooxml.is_decorative(self.props(i))]
        self.assertEqual(self.props(read[1]).get('descr'), 'Two circles.')
        self.assertEqual([read[0], *read[2:]], ['2', '4', '5'])

    def test_a_background_stays_behind_its_text(self):
        _, wrong = self.apply({'do': 'decorative', 'ids': [3, 6, 7]},
                              {'do': 'order', 'ids': [4, 5, 2]})
        self.assertEqual(wrong, [])
        self.assertLess(self.ids().index('3'), self.ids().index('4'))

    def test_order_has_to_list_everything_read(self):
        _, wrong = self.apply({'do': 'order', 'ids': [2, 4, 5]})
        self.assertIn('left out: 3 (shape), 6 (shape), 7 (shape)', wrong[0][1])

    def test_words_across_runs_keep_their_formatting(self):
        done, wrong = self.apply({'do': 'text', 'id': 4, 'find': 'Fundementals',
                                  'put': 'Fundamentals', 'approved': 'OK 1, slide 1'})
        self.assertEqual(wrong, [])
        p = next(s for s in self.slide.shapes if s.shape_id == 4).text_frame.paragraphs[0]
        self.assertEqual(p.text, 'Survey Fundamentals first')
        self.assertEqual([(r.text, r.font.bold) for r in p.runs],
                         [('Survey Funda', True), ('mentals', False), (' first', False)])
        self.assertIn('OK 1, slide 1', done[0][1])

    def test_a_change_across_formatting_or_a_link_is_refused(self):
        _, wrong = self.apply({'do': 'text', 'id': 4, 'find': 'Fundementals', 'put': 'Basics',
                               'approved': 'OK 1, slide 1'})
        self.assertIn('change of formatting or a link', wrong[0][1])

    def test_words_put_in_or_taken_out(self):
        for find, put, now in ((' first', ', at first', 'Survey Fundementals, at first'),
                               ('Survey ', '', 'Fundementals first'),
                               ('Survey', 'A Survey', 'A Survey Fundementals first')):
            with self.subTest(now):
                _, wrong = self.apply({'do': 'text', 'id': 4, 'find': find, 'put': put,
                                       'approved': 'OK 1, slide 1'})
                self.assertEqual(wrong, [])
                shape = next(s for s in self.slide.shapes if s.shape_id == 4)
                self.assertEqual(shape.text_frame.text, now)

    def test_what_isnt_a_yes(self):
        for said in (False, None, 0, [], '', 'no', 'No, leave it', 'N/A', 'pending', 'yes',
                     'waiting for instructor response', 'asked in the chat', 'SKIP 2, slide 3',
                     'OK 1, slide 3, still pending', 'not OK 1', 'default, slide 3'):
            with self.subTest(repr(said)):
                done, wrong = self.apply({'do': 'text', 'id': 5, 'find': 'Second', 'put': '2nd',
                                          'approved': said})
                self.assertEqual(done, []); self.assertIn('approved', wrong[0][1])

    def test_what_is_a_yes(self):
        for said in ('OK 1, slide 1', 'ok 2', 'Yes, in the chat', 'OK. For 1, yes, slide 2',
                     'Reply 2, slide 7: "use 2nd, not the default"'):
            with self.subTest(said):
                _, wrong = self.apply({'do': 'text', 'id': 5, 'find': 'Second', 'put': '2nd',
                                       'approved': said})
                self.assertEqual(wrong, [])

    def covered_deck(self, filled=True, over_both=False):
        '''A title (2), an answer (3) with a decorative box (4) over it, and a second text box (5),
        lower down unless the box is over both.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5]); s.shapes.title.text = 'Quiz'
        def text(words, top):
            s.shapes.add_textbox(Inches(1), Inches(top), Inches(4), Inches(1)).text = words
        text('The answer is 42, as we saw last week', 2)
        box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(2), Inches(4), Inches(1))
        box.fill.solid() if filled else box.fill.background()
        decorate.mark_in(s, [box.shape_id])
        text('Second point', 2 if over_both else 4)
        prs.save(self.deck)

    def test_a_cover_stays_over_what_it_hides(self):
        self.covered_deck()
        _, wrong = self.apply({'do': 'order', 'ids': [2, 5, 3]})
        self.assertEqual((wrong, self.ids()), ([], ['2', '5', '3', '4']))

    def test_an_order_that_would_uncover_something_is_refused(self):
        self.covered_deck(over_both=True)
        _, wrong = self.apply({'do': 'order', 'ids': [2, 5, 3]})
        self.assertIn('can\'t keep both', wrong[0][1])
        self.covered_deck(filled=False, over_both=True)         # an outline hides nothing
        self.assertEqual(self.apply({'do': 'order', 'ids': [2, 5, 3]})[1], [])

    def test_text_no_longer_covered_is_listed(self):
        self.covered_deck()
        prs = Presentation(self.deck)
        tree = prs.slides[0].shapes._spTree
        tree.append(next(s for s in prs.slides[0].shapes if s.shape_id == 3)._element)
        prs.save(os.path.join(self.dir, 'after.pptx'))
        look = apply_edits.compare(self.deck, os.path.join(self.dir, 'after.pptx'), {})
        self.assertEqual(len(look), 1); self.assertIn('doesn\'t now', look[0])

    def test_the_slide_itself_isnt_an_object(self):
        _, wrong = self.apply({'do': 'text', 'id': 1, 'find': 'Second', 'put': '2nd',
                               'approved': 'OK 1, slide 1'})
        self.assertIn('no object with id 1', wrong[0][1])

    def test_ids_go_in_a_list(self):
        for ids in ('67', 6, [], [True], [[6]]):
            with self.subTest(repr(ids)):
                self.assertIn('"ids" is', self.apply({'do': 'decorative', 'ids': ids})[1][0][1])

    def test_words_need_a_yes_and_one_place(self):
        for edit, why in (({'find': 'Survey', 'put': 'Poll'}, 'needs approved'),
                          ({'find': 'Survey', 'put': 'Poll', 'approved': ' '}, 'agreed'),
                          ({'find': 'n', 'put': 'm', 'approved': 'OK 1'}, 'not once')):
            with self.subTest(why):
                _, wrong = self.apply({'do': 'text', 'id': 4, **edit})
                self.assertIn(why, wrong[0][1])

    def test_colors(self):
        _, wrong = self.apply({'do': 'color', 'part': 'fill', 'from': '9EA900', 'to': '687000'},
                              {'do': 'color', 'part': 'text', 'from': 'FFFFFF', 'to': '000000',
                               'ids': [4]})
        self.assertEqual(wrong, [])
        shapes = {s.shape_id: s for s in self.slide.shapes}
        self.assertEqual(str(shapes[3].fill.fore_color.rgb), '687000')
        self.assertEqual({str(r.font.color.rgb) for r in shapes[4].text_frame.paragraphs[0].runs},
                         {'000000'})
        _, wrong = self.apply({'do': 'color', 'part': 'fill', 'from': '123456', 'to': '000000'})
        self.assertIn('no fill is 123456', wrong[0][1])

    def test_the_color_of_an_equation(self):
        prs = Presentation(self.deck)
        box = next(s for s in prs.slides[0].shapes if s.shape_id == 5)
        box.text_frame.paragraphs[0]._p.append(inline_math('<m:r><a:rPr><a:solidFill><a:srgbClr val="9EA900"/></a:solidFill>'
                             '</a:rPr><m:t>\u03b2</m:t></m:r>'))
        prs.save(self.deck)
        _, wrong = self.apply({'do': 'color', 'part': 'text', 'from': '9EA900', 'to': '687000'})
        self.assertEqual(wrong, [])
        run = next(self.slide.shapes._spTree.iter(ooxml.M + 'r'))
        self.assertEqual(run.find('.//' + ooxml.A + 'srgbClr').get('val'), '687000')

    def test_box_and_name(self):
        self.apply({'do': 'box', 'id': 5, 'left': 72, 'width': 144},
                   {'do': 'name', 'id': 5, 'name': '[a] Second point'})
        s = next(x for x in self.slide.shapes if x.shape_id == 5)
        self.assertEqual((s.left, s.top, s.width, s.name),
                         (Inches(1), Inches(2), Inches(2), '[a] Second point'))

    def test_title(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1)).text = 'A typed heading'
        prs.save(self.deck)
        _, wrong = self.apply({'do': 'title', 'id': 2})
        self.assertEqual(wrong, [])
        self.assertEqual(self.slide.shapes.title.text_frame.text, 'A typed heading')

    def test_a_new_title_is_read(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1)).text = 'A typed heading'
        prs.save(self.deck)
        done, wrong = self.apply({'do': 'decorative', 'ids': [2]}, {'do': 'title', 'id': 2})
        self.assertEqual(wrong, [])
        self.assertFalse(ooxml.is_decorative(self.props(2)))
        self.assertIn('no title placeholder', done[-1][1])      # what make_title.py says to check

    def test_title_and_language_of_the_deck(self):
        self.apply(title='Week 8: Survey design', language='en-US')
        core = self.prs.core_properties
        self.assertEqual((core.title, core.language), ('Week 8: Survey design', 'en-US'))

    def test_a_list_that_is_wrong_is_refused_before_any_edit(self):
        for todo, why in (([{'do': 'paint', 'id': 3}], '"do" is'),
                          ([{'do': 'describe', 'id': 3}], 'needs text'),
                          ([{'do': 'name', 'id': 3, 'name': 'x', 'size': 2}], 'has no size'),
                          ([{'do': 'order', 'ids': [2]}, {'do': 'readable', 'ids': [2]}], 'last')):
            with self.subTest(why):
                done, wrong = self.apply(*todo)
                self.assertEqual(done, [])
                self.assertIn(why, wrong[0][1])
        prs = Presentation(self.deck)
        self.assertIn('slides are 1 to 1', apply_edits.apply(prs, {'slides': {'2': []}})[1][0][1])


class CommandLine(Base):
    def run_it(self, edits, *more):
        path = os.path.join(self.dir, 'edits.json')
        with open(path, 'w', encoding='utf-8') as fh: json.dump(edits, fh)
        return subprocess.run([sys.executable, os.path.join(TOOLS, 'apply_edits.py'), self.deck,
                               path, *more], capture_output=True, text=True)

    def digest(self):
        with open(self.deck, 'rb') as fh: return hashlib.sha256(fh.read()).hexdigest()

    def test_all_or_nothing(self):
        before, out = self.digest(), os.path.join(self.dir, 'out.pptx')
        good, bad = {'do': 'decorative', 'ids': [6]}, {'do': 'decorative', 'ids': [99]}
        r = self.run_it({'slides': {'1': [good, bad]}}, '-o', out)
        self.assertEqual((r.returncode, os.path.exists(out)), (1, False))
        self.assertIn('no object with id 99', r.stdout)
        r = self.run_it({'slides': {'1': [good]}}, '-o', out, '--dry-run')
        self.assertEqual((r.returncode, os.path.exists(out)), (0, False))
        r = self.run_it({'slides': {'1': [good]}}, '-o', out)
        self.assertEqual((r.returncode, os.path.exists(out)), (0, True))
        self.assertEqual(self.digest(), before)
        self.assertNotEqual(self.run_it({'slides': {'1': [good]}}, '-o', out).returncode, 0)
        self.assertNotEqual(self.run_it({'slides': {'1': [good]}}, '-o', self.deck).returncode, 0)
        self.assertEqual(self.digest(), before)

    def test_text_newly_covered_is_listed(self):
        r = self.run_it({'slides': {'1': [{'do': 'order', 'ids': [2, 4, 3, 5, 6, 7]}]}})
        self.assertIn('now covers', r.stdout)


if __name__ == '__main__':
    unittest.main()
