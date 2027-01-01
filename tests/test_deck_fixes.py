'''Tests for the two fixes that change a deck and had none: cells.py (finding table cells hidden
under a shape, and emptying the ones named, in a new file or in place with a dated copy first) and
decorate.py (the decorative flag set and cleared without touching the alt text, and sweep).

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os, subprocess, sys, tempfile, unittest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
sys.path.insert(0, HERE)
import ooxml, group
from decks import describe


def run(script, *args):
    return subprocess.run([sys.executable, os.path.join(TOOLS, script), *args],
                          capture_output=True, text=True)


class CellsTest(unittest.TestCase):
    '''A 2 x 2 table whose answer cell (1, 1) is covered by a filled rectangle.'''
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.deck = os.path.join(self.tmp.name, 'lesson.pptx')
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        table = s.shapes.add_table(2, 2, Inches(1), Inches(1), Inches(4), Inches(2)).table
        cells = {(0, 0): 'Group', (0, 1): 'Mean', (1, 0): 'Treated', (1, 1): '42'}
        for (r, c), text in cells.items():
            table.cell(r, c).text = text
        cover = s.shapes.add_shape(1, Inches(3), Inches(2), Inches(2), Inches(1))   # over (1, 1)
        cover.fill.solid(); cover.fill.fore_color.rgb = RGBColor(255, 255, 255)
        prs.save(self.deck)

    def tearDown(self):
        self.tmp.cleanup()

    def cell(self, path):
        s = Presentation(path).slides[0]
        table = next(sh for sh in s.shapes if sh.has_table).table
        return table.cell(1, 1).text

    def test_detect_lists_the_covered_cell(self):
        done = run('cells.py', 'detect', self.deck)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertRegex(done.stdout, r'1,\s*1')
        self.assertNotRegex(done.stdout, r'\b0,\s*0\b')

    def test_blank_to_a_new_file(self):
        out = os.path.join(self.tmp.name, 'fixed.pptx')
        done = run('cells.py', 'blank', self.deck, '--slide', '1', '--cells', '1,1', '-o', out)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertEqual(self.cell(out), '')
        self.assertEqual(self.cell(self.deck), '42')          # the original is untouched

    def test_blank_in_place_keeps_a_dated_copy(self):
        done = run('cells.py', 'blank', self.deck, '--slide', '1', '--cells', '1,1')
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertEqual(self.cell(self.deck), '')
        snaps = os.listdir(os.path.join(self.tmp.name, '_snapshots'))
        self.assertTrue(snaps)
        self.assertEqual(self.cell(os.path.join(self.tmp.name, '_snapshots', snaps[0])), '42')

    def test_blank_refuses_while_the_deck_is_open(self):
        lock = os.path.join(self.tmp.name, '~$lesson.pptx')
        open(lock, 'w').close()
        done = run('cells.py', 'blank', self.deck, '--slide', '1', '--cells', '1,1')
        self.assertNotEqual(done.returncode, 0)
        self.assertEqual(self.cell(self.deck), '42')


class CoveredTogetherTest(unittest.TestCase):
    def test_a_cell_under_two_covers_side_by_side(self):
        with tempfile.TemporaryDirectory() as tmp:
            for wide, found in ((1.5, True), (0.9, False)):         # together: all of it, or 60%
                prs = Presentation()
                s = prs.slides.add_slide(prs.slide_layouts[6])
                table = s.shapes.add_table(2, 2, Inches(1), Inches(1), Inches(6), Inches(2)).table
                table.cell(1, 1).text = '42'
                for x in (4, 5.5):
                    cover = s.shapes.add_shape(1, Inches(x), Inches(2), Inches(wide), Inches(1))
                    cover.fill.solid(); cover.fill.fore_color.rgb = RGBColor(255, 255, 255)
                deck = os.path.join(tmp, f'{wide}.pptx')
                prs.save(deck)
                self.assertEqual("cell (1,1)" in run('cells.py', 'detect', deck).stdout, found)


class DecorateTest(unittest.TestCase):
    '''A described picture-like shape, and a described group of two shapes.'''
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.deck = os.path.join(self.tmp.name, 'lesson.pptx')
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        logo = s.shapes.add_shape(1, Inches(0.2), Inches(0.2), Inches(1), Inches(1))
        describe(logo, 'The department logo.')
        a = s.shapes.add_shape(1, Inches(3), Inches(2), Inches(1), Inches(2))
        b = s.shapes.add_shape(1, Inches(4.5), Inches(3), Inches(1), Inches(1))
        alt = 'A bar chart with two bars.'
        self.group_id = group.group_in(s, [a.shape_id, b.shape_id], alt=alt)[0]
        self.logo_id, self.pieces = logo.shape_id, (a.shape_id, b.shape_id)
        prs.save(self.deck)

    def tearDown(self):
        self.tmp.cleanup()

    def shape(self, path, sid):
        s = Presentation(path).slides[0]
        tag = '{%s}cNvPr' % ooxml.NS['p']
        el = next(e for e in s._element.iter(tag) if e.get('id') == str(sid))
        return ooxml.is_decorative(el), el.get('descr')

    def test_mark_keeps_the_alt_text_and_unmark_restores_it(self):
        out = os.path.join(self.tmp.name, 'marked.pptx')
        ids = str(self.logo_id)
        done = run('decorate.py', 'mark', self.deck, '--slide', '1', '--ids', ids, '-o', out)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertEqual(self.shape(out, self.logo_id), (True, 'The department logo.'))
        back = os.path.join(self.tmp.name, 'unmarked.pptx')
        done = run('decorate.py', 'unmark', out, '--slide', '1', '--ids', ids, '-o', back)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertEqual(self.shape(back, self.logo_id), (False, 'The department logo.'))

    def test_sweep_marks_the_pieces_of_a_described_group(self):
        out = os.path.join(self.tmp.name, 'swept.pptx')
        done = run('decorate.py', 'sweep', self.deck, '-o', out)
        self.assertEqual(done.returncode, 0, done.stderr)
        for sid in self.pieces:
            self.assertTrue(self.shape(out, sid)[0])
        self.assertEqual(self.shape(out, self.group_id), (False, 'A bar chart with two bars.'))
        self.assertFalse(self.shape(out, self.logo_id)[0])     # not in a group: left alone


class GroupTest(unittest.TestCase):
    def setUp(self):
        prs = Presentation()
        self.slide = prs.slides.add_slide(prs.slide_layouts[6])

    def test_pieces_keep_their_drawing_order_whatever_order_the_ids_are_in(self):
        back = self.slide.shapes.add_shape(1, Inches(1), Inches(1), Inches(4), Inches(2))
        label = self.slide.shapes.add_textbox(Inches(2), Inches(1.5), Inches(2), Inches(1))
        back.name, label.name = 'background', 'label'
        gid = group.group_in(self.slide, [label.shape_id, back.shape_id], alt='A figure.')[0]
        made = next(s for s in self.slide.shapes if str(s.shape_id) == str(gid))
        self.assertEqual([s.name for s in made.shapes], ['background', 'label'])

    def test_a_group_with_no_position_is_refused(self):
        a, b = (self.slide.shapes.add_shape(1, Inches(x), 0, Inches(1), Inches(1)) for x in (1, 3))
        gid = group.group_in(self.slide, [a.shape_id, b.shape_id])[0]
        el = next(s for s in self.slide.shapes if str(s.shape_id) == str(gid))._element
        el.grpSpPr.remove(el.grpSpPr[0])
        with self.assertRaisesRegex(SystemExit, 'where this group is'):
            group.ungroup_in(self.slide, gid)


if __name__ == '__main__':
    unittest.main()
