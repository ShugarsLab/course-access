'''Tests for file_check.py: a deck as python-pptx writes it has nothing to list; two fills in a
table cell, parts out of order, a letter and a sign in one piece of an equation, a doubled id, a
build that points to nothing and a missing part are each listed; and --original leaves out what the
untouched deck has.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os, sys, zipfile
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, HERE); sys.path.insert(0, TOOLS)
import file_check
from decks import basics_deck, inline_math
from ooxml import A, P
from test_whole_file_checks import Files, run

MIXED = '<m:r><m:t>−(𝑎+𝑏)</m:t></m:r>'
APART = ''.join(f'<m:r><m:t>{x}</m:t></m:r>' for x in ('−(', '𝑎', '+', '𝑏', ')', '𝑐𝑑'))


class FileCheck(Files):
    def deck(self, change=None, name='d.pptx'):
        '''A table (2) and a text box (3) on one slide, then a change made to it.'''
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
        table = s.shapes.add_table(2, 2, Inches(1), Inches(1), Inches(4), Inches(1)).table
        cell = table.cell(1, 0); cell.fill.solid(); cell.fill.fore_color.rgb = RGBColor(0, 0, 0)
        s.shapes.add_textbox(Inches(1), Inches(4), Inches(4), Inches(1)).text = 'Words'
        if change: change(s)
        prs.save(self.path(name))
        return self.path(name)

    def kinds(self, change):
        return [(n, kind) for n, kind, _ in file_check.problems(self.deck(change))]

    def test_nothing_to_list(self):
        self.assertEqual(file_check.problems(self.deck()), [])
        self.assertEqual(file_check.problems(basics_deck(self.path('b.pptx'), self.tmp.name)), [])

    def test_two_fills_in_a_cell(self):
        def change(s):
            etree.SubElement(next(s._element.iter(A + 'solidFill')).getparent(), A + 'noFill')
        found = file_check.problems(self.deck(change))
        self.assertEqual([x[:2] for x in found], [(1, 'two fills')])
        self.assertIn('table row 2, column 1', found[0][2])

    def test_parts_out_of_order(self):
        def change(s):
            pr = list(s.shapes)[1]._element.find(P + 'spPr')
            pr.insert(0, pr[-1])                        # the fill before the position
        self.assertEqual(self.kinds(change), [(1, 'order')])

    def test_a_letter_and_a_sign_in_one_piece_of_an_equation(self):
        for math, listed in ((MIXED, [(1, 'equation')]), (APART, [])):
            def change(s):
                list(s.shapes)[1].text_frame.paragraphs[0]._p.append(inline_math(math))
            with self.subTest(math): self.assertEqual(self.kinds(change), listed)

    def test_two_objects_with_one_id(self):
        def change(s): list(s.shapes)[1]._element.find('.//' + P + 'cNvPr').set('id', '2')
        self.assertEqual(self.kinds(change), [(1, 'ids')])

    def test_a_build_that_points_to_nothing(self):
        def change(s): etree.SubElement(etree.SubElement(s._element, P + 'timing'), P + 'spTgt',
                                        spid='99')
        self.assertEqual(self.kinds(change), [(1, 'animation')])

    def test_a_missing_part(self):
        whole, cut = self.deck(), self.path('cut.pptx')
        with zipfile.ZipFile(whole) as a, zipfile.ZipFile(cut, 'w') as b:
            for n in a.namelist():
                if n != 'ppt/slideLayouts/slideLayout7.xml': b.writestr(n, a.read(n))
        found = file_check.problems(cut)
        self.assertEqual({x[:2] for x in found}, {(0, 'missing part')})

    def test_only_what_the_original_lacks(self):
        def math(s): list(s.shapes)[1].text_frame.paragraphs[0]._p.append(inline_math(MIXED))
        def both(s): math(s); list(s.shapes)[0]._element.find('.//' + P + 'cNvPr').set('id', '3')
        before, after = self.deck(math, 'a.pptx'), self.deck(both, 'b.pptx')
        out = run('file_check.py', after, '--original', before).stdout
        self.assertIn('ids:', out); self.assertNotIn('equation:', out)

    def test_the_same_damage_on_another_slide_is_new(self):
        def two(bad, name):
            prs = Presentation()
            for n in (1, 2):
                s = prs.slides.add_slide(prs.slide_layouts[6])
                box = s.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(1))
                if n in bad: etree.SubElement(box._element.find(P + 'spPr'), A + 'noFill')
            prs.save(self.path(name))
            return self.path(name)
        before, after = two({1}, 'a.pptx'), two({1, 2}, 'b.pptx')
        out = run('file_check.py', after, '--original', before).stdout
        self.assertIn('slide   2  two fills', out); self.assertNotIn('slide   1', out)

    def test_it_never_says_the_deck_is_sound(self):
        done = run('file_check.py', self.deck())
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('Not proof', done.stdout)

    def test_a_file_that_is_not_a_deck(self):
        with open(self.path('x.pptx'), 'w', encoding='utf-8') as fh: fh.write('no')
        done = run('file_check.py', self.path('x.pptx'))
        self.assertNotEqual(done.returncode, 0); self.assertNotIn('Traceback', done.stderr)
