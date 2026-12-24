'''Tests for triage.py: a build whose later step covers earlier content (one cover over most of it,
or several over part of a table), and the cases that are not that (a cover on screen from the
start, one drawn underneath, a text box with no fill); a cover that animates away, listed
even when it is small; a title marked decorative; four loose pictures, not counting decorative
or grouped ones; a missing, empty or grouped title; hidden slides marked; slides numbered in the
presentation's order; and the CSV.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import contextlib, csv, io, os, subprocess, sys, tempfile, unittest
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, HERE)
sys.path.insert(0, TOOLS)
import triage
from decks import hide, mark_decorative, png

P = 'http://schemas.openxmlformats.org/presentationml/2006/main'


def build(slide, *shapes):
    '''Give the slide a build that brings on each shape in turn, as PowerPoint writes it.'''
    steps = ''.join(
        f'<p:par><p:cTn id="{i + 3}" presetClass="entr"><p:childTnLst><p:set><p:cBhvr>'
        f'<p:cTn id="{i + 100}"/><p:tgtEl><p:spTgt spid="{sh.shape_id}"/></p:tgtEl></p:cBhvr>'
        '</p:set></p:childTnLst></p:cTn></p:par>' for i, sh in enumerate(shapes))
    slide._element.append(etree.fromstring(
        f'<p:timing xmlns:p="{P}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot">'
        '<p:childTnLst><p:seq><p:cTn id="2" nodeType="mainSeq"><p:childTnLst>'
        f'{steps}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
        '</p:timing>'))


def leave(slide, shape):
    '''Make the shape's last effect an exit: a second step after the build that brought it on.'''
    steps = slide._element.find(f'.//{{{P}}}cTn[@nodeType="mainSeq"]/{{{P}}}childTnLst')
    steps.append(etree.fromstring(
        f'<p:par xmlns:p="{P}"><p:cTn id="50" presetClass="exit"><p:childTnLst><p:set><p:cBhvr>'
        f'<p:cTn id="150"/><p:tgtEl><p:spTgt spid="{shape.shape_id}"/></p:tgtEl></p:cBhvr>'
        '</p:set></p:childTnLst></p:cTn></p:par>'))


def box(slide, x, y, w, h, fill=True):
    '''A rectangle; filled, it hides what is under it.'''
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    else:
        sh.fill.background()
    return sh


def text(slide, words, x=1, y=2, w=4, h=2):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.text_frame.text = words
    return tb


def run(*args):
    '''Run triage.py; returns the CompletedProcess.'''
    return subprocess.run([sys.executable, os.path.join(TOOLS, 'triage.py'), *args],
                          capture_output=True, text=True)


class TriageTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.img = png(os.path.join(self.tmp.name, 'block.png'))

    def tearDown(self):
        self.tmp.cleanup()

    def slide(self, prs, title='A slide'):
        s = prs.slides.add_slide(prs.slide_layouts[5])          # title only
        s.shapes.title.text = title
        return s

    def rows(self, prs):
        path = os.path.join(self.tmp.name, 'deck.pptx')
        prs.save(path)
        with contextlib.redirect_stdout(io.StringIO()):
            return triage.triage(path)

    def test_a_later_cover_over_earlier_text_is_a_split(self):
        prs = Presentation()
        s = self.slide(prs)
        text(s, 'The answer is 42')
        build(s, box(s, 0.8, 1.8, 4.4, 2.4))
        row = self.rows(prs)[0]
        self.assertEqual(len(row['split']), 1)
        covered, by, share = row['split'][0]
        self.assertTrue(covered.startswith('text'))
        self.assertGreaterEqual(share, triage.OCCLUSION)
        self.assertEqual(row['animated'], 1)

    def test_covers_that_dont_hide_anything_later(self):
        cases = {}
        prs = Presentation()
        s = self.slide(prs)                                      # on screen from the start
        text(s, 'The answer is 42')
        box(s, 0.8, 1.8, 4.4, 2.4)
        build(s, text(s, 'A later line', y=5, h=1))
        cases['no animation on the cover'] = 0
        s = self.slide(prs)                                      # drawn under the text
        cover = box(s, 0.8, 1.8, 4.4, 2.4)
        text(s, 'The answer is 42')
        build(s, cover)
        cases['the cover drawn underneath'] = 1
        s = self.slide(prs)                                      # a text box, no fill
        text(s, 'The answer is 42')
        build(s, box(s, 0.8, 1.8, 4.4, 2.4, fill=False))
        cases['a cover with no fill'] = 2
        rows = self.rows(prs)
        for name, i in cases.items():
            with self.subTest(name):
                self.assertEqual(rows[i]['split'], [])

    def test_a_reveal_made_of_covers_over_a_table(self):
        prs = Presentation()
        s = self.slide(prs)
        s.shapes.add_table(4, 3, Inches(1), Inches(2), Inches(6), Inches(3))
        covers = [box(s, 5.05, y, 1.9, 0.7) for y in (2.8, 3.55, 4.3)]   # three answer cells
        build(s, *covers)
        row = self.rows(prs)[0]
        self.assertEqual(len(row['split']), 1)
        covered, by, share = row['split'][0]
        self.assertTrue(covered.startswith('table'))
        self.assertEqual(by, '3 shapes')
        self.assertTrue(triage.PARTIAL <= share < triage.OCCLUSION, share)

    def test_one_small_cover_over_part_of_a_table_is_not_a_split(self):
        prs = Presentation()
        s = self.slide(prs)
        s.shapes.add_table(4, 3, Inches(1), Inches(2), Inches(6), Inches(3))
        build(s, box(s, 5.05, 2.8, 1.9, 0.7))
        self.assertEqual(self.rows(prs)[0]['split'], [])

    def test_a_small_cover_that_animates_away(self):
        '''Under 1% of the slide, over a short answer; one that stays is still ignored.'''
        prs = Presentation()
        for leaves in (True, False):
            s = self.slide(prs)
            text(s, '42', 2, 2, 1, 0.5)
            cover = box(s, 2, 2, 1, 0.5)
            build(s, cover)
            if leaves:
                leave(s, cover)
        self.assertEqual([len(row['split']) for row in self.rows(prs)], [1, 0])

    def test_a_cover_over_part_of_something_that_animates_away(self):
        prs = Presentation()
        # a cover over part of the picture; one that stays; an outline; one clear of the picture
        for fill, exits, y in ((True, True, 3), (True, False, 3), (False, True, 3),
                               (True, True, 6.2)):
            s = self.slide(prs)
            s.shapes.add_picture(self.img, Inches(1), Inches(2), Inches(8), Inches(4))
            cover = box(s, 5, y, 3, 1.2, fill=fill)
            build(s, cover)
            if exits:
                leave(s, cover)
        rows = self.rows(prs)
        self.assertEqual([len(r['split']) for r in rows], [1, 0, 0, 0])
        covered, by, share = rows[0]['split'][0]
        self.assertTrue(covered.startswith('picture'))
        self.assertIn(triage.LEAVES.strip(), by)
        self.assertLess(share, triage.PARTIAL)

    def test_a_cover_that_was_there_first_and_animates_away(self):
        prs = Presentation()
        s = self.slide(prs)
        text(s, 'The answer is 42')
        cover = box(s, 0.8, 1.8, 4.4, 2.4)       # on screen from the start: its only effect, an exit
        build(s, text(s, 'A later line', y=5, h=1))
        leave(s, cover)
        self.assertEqual(len(self.rows(prs)[0]['split']), 1)

    def test_a_shape_that_leaves_and_comes_back_is_not_leaving(self):
        prs = Presentation()
        s = self.slide(prs)
        cover = box(s, 5, 3, 3, 1.5)
        build(s, cover)
        leave(s, cover)
        self.assertEqual(triage.exiting(s._element), {str(cover.shape_id)})
        steps = s._element.find(f'.//{{{P}}}cTn[@nodeType="mainSeq"]/{{{P}}}childTnLst')
        steps.append(steps[0])                   # the exit now comes first, the entrance last
        self.assertEqual(triage.exiting(s._element), set())

    def test_a_decorative_title_is_no_heading(self):
        prs = Presentation()
        for decorative in (False, True, True):
            s = self.slide(prs, 'Significance')
            if decorative:
                mark_decorative(s.shapes.title)
        rows = self.rows(prs)
        self.assertEqual([r['title'] for r in rows],
                         [None, triage.DECORATIVE_TITLE, triage.DECORATIVE_TITLE])
        done = run(os.path.join(self.tmp.name, 'deck.pptx'))
        self.assertIn('TITLE 2', done.stdout)
        self.assertRegex(done.stdout, r'title marked decorative.*: slides 2-3')

    def test_loose_pictures(self):
        prs = Presentation()
        counts = []
        for n, decorative, grouped in ((4, 0, 0), (3, 0, 0), (4, 1, 0), (4, 0, 2)):
            s = self.slide(prs)
            pics = [s.shapes.add_picture(self.img, Inches(1 + k), Inches(2)) for k in range(n)]
            for pic in pics[:decorative]:
                mark_decorative(pic)
            if grouped:
                grp = s.shapes.add_group_shape()
                for pic in pics[:grouped]:
                    grp._element.append(pic._element)
            counts.append(n - decorative - grouped)
        rows = self.rows(prs)
        self.assertEqual([r['loose'] for r in rows], counts)
        flagged = [r['slide'] for r in rows if r['loose'] >= triage.LOOSE_PICTURES]
        self.assertEqual(flagged, [1])

    def test_titles(self):
        prs = Presentation()
        self.slide(prs, 'A real title')
        prs.slides.add_slide(prs.slide_layouts[6])               # blank: no title placeholder
        self.slide(prs, '')
        s = self.slide(prs, 'Grouped title')
        grp = s.shapes.add_group_shape()
        grp._element.append(s.shapes.title._element)
        rows = self.rows(prs)
        self.assertEqual([r['title'] for r in rows],
                         [None, 'no title placeholder', 'empty title', 'title inside a group'])

    def test_slides_follow_the_presentations_order_and_hidden_ones_are_marked(self):
        prs = Presentation()
        self.slide(prs, 'Made first')
        second = self.slide(prs, '')
        hide(second)
        lst = prs.slides._sldIdLst
        lst.insert(0, lst[1])                 # the second slide made now comes first
        rows = self.rows(prs)
        self.assertEqual([(r['slide'], r['hidden'], r['title']) for r in rows],
                         [(1, True, 'empty title'), (2, False, None)])

    def test_the_report_and_the_csv(self):
        prs = Presentation()
        s = self.slide(prs)
        text(s, 'The answer is 42')
        build(s, box(s, 0.8, 1.8, 4.4, 2.4))
        hide(self.slide(prs, ''))
        deck = os.path.join(self.tmp.name, 'deck.pptx')
        prs.save(deck)
        out = os.path.join(self.tmp.name, 'findings.csv')
        done = run(deck, '--csv', out)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('2 slides (1 hidden, checked and marked)', done.stdout)
        self.assertIn('SPLIT 1, GROUP 0, TITLE 1 (1 hidden)', done.stdout)
        self.assertIn('slide   2 (hidden)  empty title', done.stdout)
        with open(out, newline='', encoding='utf-8') as fh:
            rows = list(csv.reader(fh))
        self.assertEqual(rows[0], ['slide', 'hidden', 'split', 'animated', 'loose_pictures',
                                   'title'])
        self.assertEqual(rows[2][:2], ['2', 'y'])
        self.assertIn('cover', rows[1][2])


if __name__ == '__main__':
    unittest.main()
