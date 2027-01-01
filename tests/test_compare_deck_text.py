'''Tests of compare_deck_text.py: a companion with nothing lost lists nothing; a line left out, a
changed number, an added sentence and a lost equation are each listed; signs written as words count as
the same, and "not equal" isn't "equal"; swapped cells of a table are listed; and between two copies of
a deck, a changed quote mark, a hidden slide and a newly skipped text are.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import contextlib, io, os, sys, tempfile, unittest
from docx import Document
from pptx import Presentation
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
sys.path.insert(0, HERE)
import compare_deck_text
import decks
import decorate
import live_equation
from word_companion.convert import convert


def deck(path, *slides):
    '''Slides given as (title, line, ...), each line in a text box of its own.'''
    prs = Presentation()
    for title, *lines in slides:
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = title
        for i, line in enumerate(lines):
            s.shapes.add_textbox(Inches(1), Inches(2 + i), Inches(8), Inches(1)).text = line
    prs.save(path)
    return path


def word(path, *slides):
    '''A companion given as (heading, line, ...).'''
    doc = Document()
    for heading, *lines in slides:
        doc.add_heading(heading, 2)
        for line in lines: doc.add_paragraph(line)
    doc.save(path)
    return path


def tables(path, *slides):
    '''A slide titled "Scores" for each table, given as rows of cells.'''
    prs = Presentation()
    for rows in slides:
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'Scores'
        t = s.shapes.add_table(len(rows), len(rows[0]), *[Inches(2)] * 4).table
        for r, row in enumerate(rows):
            for c, x in enumerate(row): t.cell(r, c).text = x
    prs.save(path)
    return path


def flat(found, kind):
    return [x for _, kinds in found for x in kinds.get(kind, [])]


class Base(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = tmp.name

    def path(self, name):
        return os.path.join(self.dir, name)

    def compare(self, slides, companion):
        return compare_deck_text.deck_to_word(deck(self.path('a.pptx'), *slides),
                                         word(self.path('a.docx'), *companion))


class DeckToWord(Base):
    def assertClean(self, found):
        for kind in ('left out', 'changed', 'added'): self.assertEqual(flat(found, kind), [])

    def test_the_converters_own_companion_loses_nothing(self):
        for build in (decks.repeats_deck, decks.math_deck, decks.fill_in_deck, decks.agenda_deck,
                      decks.meaning_deck):
            with self.subTest(build.__name__):
                path, out = self.path(build.__name__ + '.pptx'), self.path(build.__name__ + '.docx')
                build(path)
                with contextlib.redirect_stdout(io.StringIO()):
                    convert(path, out=out, house_style='none')
                self.assertEqual(flat(compare_deck_text.deck_to_word(path, out), 'left out'), [])

    def test_signs_in_words_are_the_same(self):
        self.assertClean(self.compare(
            [('Results', 'p<0.05 and μ = 190 ± 6.5 mm', 'Ages 18–44, change of −3%',
              'Wage = $15/hour', '“Many” of them', 'x̄ is within 2SE', 'X ~ N(0, 1)',
              'Week 1 – Intro', 'The χ² test')],
            [('Slide 1: Results', 'p less than 0.05 and mu = 190 plus or minus 6.5 millimeters',
              'Ages 18 to 44, change of negative 3 percent', 'Wage equals 15 dollars per hour',
              'Many of them', 'x bar is within 2 times SE', 'X is distributed as N of 0, 1',
              'Week 1, Intro', 'The chi squared test')]))

    def test_left_out(self):
        found = self.compare([('One', 'First point', 'Second point')],
                             [('Slide 1: One', 'First point')])
        self.assertEqual(flat(found, 'left out'), ['Second point'])

    def test_a_symbol_joined_to_its_meaning(self):
        found = self.compare([('Mean', 'x bar means', 'mean of x')],
                             [('Slide 1: Mean', 'x bar means mean of x')])
        self.assertEqual(flat(found, 'left out'), [])

    def test_a_short_line_isnt_found_inside_a_longer_number(self):
        found = self.compare([('Scores', 'The mean of 14 people', '4')],
                             [('Slide 1: Scores', 'The mean of 14 people')])
        self.assertEqual(flat(found, 'left out'), ['4'])

    def test_a_changed_number_is_shown_both_ways(self):
        found = self.compare([('One', 'The survey reached 512 adults')],
                             [('Slide 1: One', 'The survey reached 521 adults')])
        self.assertEqual(flat(found, 'changed'),
                         [('The survey reached 512 adults', 'The survey reached 521 adults')])

    def test_a_lost_minus_sign(self):
        found = self.compare([('One', 'The slope is −0.32')],
                             [('Slide 1: One', 'The slope is 0.32')])
        self.assertEqual(flat(found, 'changed'), [('The slope is −0.32', 'The slope is 0.32')])
        self.assertEqual(flat(found, 'left out'), [])

    def test_a_power_is_not_a_longer_number(self):
        for typed, right, wrong in (('x = 10\u2074', 'x = 10 to the power of 4', 'x = 104'),
                                    ('x = 10\u207b\u00b3', 'x = 10 to the power of negative 3',
                                     'x = 103'),
                                    ('x = 10\u00b9\u00b2', 'x = 10 to the power of 12',
                                     'x = 1012')):
            deck_ = [('Powers', typed)]
            self.assertClean(self.compare(deck_, [('Slide 1: Powers', right)]))
            self.assertNotEqual(self.compare(deck_, [('Slide 1: Powers', wrong)]), [])

    def test_not_equal_isnt_equal(self):
        for slide, word_, same in (('p ≠ .01', 'p = .01', False), ('x ∉ A', 'x ∈ A', False),
                                   ('p ≠ .01', 'p is not equal to 0.01', True),
                                   ('x ∉ A', 'x is not an element of A', True)):
            with self.subTest(word_):
                found = self.compare([('One', slide)], [('Slide 1: One', word_)])
                self.assertEqual(flat(found, 'changed') + flat(found, 'left out') == [], same)

    def test_one_line_cant_stand_for_two(self):
        found = self.compare([('One', '5', '5')], [('Slide 1: One', '5')])
        self.assertEqual(flat(found, 'left out'), ['5 (the slide says it more often)'])
        self.assertClean(self.compare([('One', '5', '5')], [('Slide 1: One', '5', '5')]))

    def test_a_tables_cells_stay_with_their_rows(self):
        rows = [['Group', 'Mean'], ['A', '5'], ['B', '6']]
        path = tables(self.path('t.pptx'), rows)
        for name, theirs, changed in (
                ('same', rows, []),
                ('swapped', [rows[0], ['A', '6'], ['B', '5']],
                 [('table row 2, column 2: 5', '6'), ('table row 3, column 2: 6', '5')])):
            with self.subTest(name):
                doc = Document(); doc.add_heading('Slide 1: Scores', 2)
                t = doc.add_table(3, 2)
                for r, row in enumerate(theirs):
                    for c, x in enumerate(row): t.cell(r, c).text = x
                doc.save(self.path('t.docx'))
                found = compare_deck_text.deck_to_word(path, self.path('t.docx'))
                self.assertEqual(flat(found, 'changed'), changed)

    def test_a_table_written_as_sentences_is_for_a_person_to_check(self):
        path = tables(self.path('t.pptx'), [['Group', 'Mean'], ['A', '5']])
        out = word(self.path('t.docx'), ('Slide 1: Scores', 'Group', 'Mean', 'A', '5'))
        found = compare_deck_text.deck_to_word(path, out)
        self.assertClean(found)
        self.assertIn('another form', flat(found, 'chart')[0])

    def test_added(self):
        found = self.compare([('One', 'First point')],
                             [('Slide 1: One', 'First point', 'Here, sigma is the spread.')])
        self.assertEqual(flat(found, 'added'), ['Here, sigma is the spread.'])

    def test_a_repeat_in_a_build_is_counted_not_listed(self):
        found = self.compare(
            [('Build', 'First point'), ('Build', 'First point', 'Second point')],
            [('Slide 1: Build', 'First point'), ('Slide 2: Build', 'Second point')])
        self.assertClean(found)
        self.assertEqual(flat(found, 'earlier'), ['First point'])

    def test_the_same_line_on_an_unrelated_slide_doesnt_count(self):
        found = self.compare([('One', 'First point'), ('Two', 'First point')],
                             [('Slide 1: One', 'First point'), ('Slide 2: Two', 'Nothing')])
        self.assertEqual(flat(found, 'left out'), ['First point'])

    def test_a_missing_slide(self):
        found = self.compare([('One', 'First point'), ('Two', 'Second point')],
                             [('Slide 1: One', 'First point')])
        self.assertIn('(the companion has no heading for it)', flat(found, 'left out'))

    def test_a_hidden_slide_isnt_numbered(self):
        path = deck(self.path('h.pptx'), ('One', 'A'), ('Key', 'The answer'), ('Two', 'B'))
        prs = Presentation(path)
        decks.hide(prs.slides[1]); prs.save(path)
        out = word(self.path('h.docx'), ('Slide 1: One', 'A'), ('Slide 2: Two', 'B'))
        self.assertEqual(compare_deck_text.deck_to_word(path, out), [])

    def test_decorative_text_isnt_expected(self):
        path = deck(self.path('d.pptx'), ('One', 'First point', 'A repeat'))
        prs = Presentation(path)
        s = prs.slides[0]
        decorate.mark_in(s, [list(s.shapes)[2].shape_id]); prs.save(path)
        out = word(self.path('d.docx'), ('Slide 1: One', 'First point'))
        self.assertEqual(compare_deck_text.deck_to_word(path, out), [])

    def test_a_companion_with_no_slide_headings_stops(self):
        with self.assertRaises(SystemExit):
            self.compare([('One', 'First point')], [('Introduction', 'First point')])


class DeckToDeck(Base):
    def setUp(self):
        super().setUp()
        self.before = deck(self.path('before.pptx'), ('One', 'The “architecture” of it', 'Second'),
                           ('Two', 'Third'))

    def after(self, change):
        prs = Presentation(self.before)
        change(prs)
        prs.save(self.path('after.pptx'))
        return compare_deck_text.deck_to_deck(self.before, self.path('after.pptx'))

    def test_no_change(self):
        self.assertEqual(self.after(lambda prs: None), [])

    def test_a_quote_mark_counts(self):
        def change(prs): list(prs.slides[0].shapes)[1].text_frame.text = 'The architecture of it'
        self.assertEqual(flat(self.after(change), 'changed'),
                         [('The “architecture” of it', 'The architecture of it')])

    def test_now_skipped(self):
        def change(prs):
            s = prs.slides[0]
            decorate.mark_in(s, [list(s.shapes)[2].shape_id])
        found = self.after(change)
        self.assertEqual(flat(found, 'now skipped'), ['Second'])
        self.assertEqual(flat(found, 'left out'), [])

    def test_slides_moved_are_matched_by_id(self):
        def change(prs):
            ids = prs.slides._sldIdLst
            ids.append(ids[0])
        self.assertEqual(self.after(change), [])

    def test_text_turned_on_in_the_selection_pane(self):
        prs = Presentation(self.path('before.pptx'))
        box = list(prs.slides[0].shapes)[1]
        words = box.text_frame.text
        box._element.nvSpPr.cNvPr.set('hidden', '1')
        prs.save(self.path('off.pptx'))
        found = compare_deck_text.deck_to_deck(self.path('off.pptx'), self.path('before.pptx'))
        self.assertIn((f'{words} (turned off in the Selection Pane)', f'{words} (shown)'),
                      flat(found, 'changed'))

    def test_one_of_two_hidden_answers_turned_on(self):
        '''Counted line by line, and once each inside a group in a group.'''
        prs = Presentation(self.path('before.pptx'))
        s = prs.slides[0]
        outer = s.shapes.add_group_shape(); inner = outer.shapes.add_group_shape()
        for shapes in (s.shapes, s.shapes, inner.shapes):
            shapes.add_textbox(Inches(1), Inches(4), Inches(1), Inches(1)).text_frame.text = '42'
        def turn(name, *off):
            for sh in (*[x for x in s.shapes if x.has_text_frame][-2:], outer, inner):
                sh._element.xpath('./*/p:cNvPr')[0].set('hidden', '1' if sh in off else '0')
            prs.save(self.path(name)); return self.path(name)
        boxes = [x for x in s.shapes if x.has_text_frame][-2:]
        off = turn('off.pptx', *boxes, outer, inner)
        shown = ('42 (turned off in the Selection Pane)', '42 (shown)')
        for name, still, count in (('one.pptx', (boxes[0], outer, inner), 1),
                                   ('two.pptx', (outer, inner), 2), ('group.pptx', boxes, 1),
                                   ('half.pptx', (*boxes, outer), 0)):
            found = compare_deck_text.deck_to_deck(off, turn(name, *still))
            self.assertEqual(flat(found, 'changed'), [shown] * count, name)

    def test_a_slide_hidden_or_shown(self):
        found = self.after(lambda prs: decks.hide(prs.slides[0]))
        self.assertEqual(flat(found, 'changed'),
                         [('(the slide is shown)', '(the slide is hidden)')])

    def test_swapped_cells(self):
        a = tables(self.path('a.pptx'), [['Group', 'Mean'], ['A', '5'], ['B', '6']])
        b = tables(self.path('b.pptx'), [['Group', 'Mean'], ['A', '6'], ['B', '5']])
        self.assertEqual(flat(compare_deck_text.deck_to_deck(a, b), 'changed'),
                         [('table row 2, column 2: 5', '6'), ('table row 3, column 2: 6', '5')])

    def test_an_equations_structure_counts(self):
        def equation(latex, name):
            prs = Presentation(self.before)
            box = list(prs.slides[0].shapes)[2]
            live_equation.replace(prs.slides[0], box.shape_id, latex)
            prs.save(self.path(name))
            return self.path(name)
        for a, b in (('x', r'\sqrt{x}'), ('(a+b)c', 'a+bc'), ('x^{a+b}', 'x^a+b'),
                     (r'\frac{a+b}{c}', r'a+\frac{b}{c}'), (r'\sqrt{x+y}', r'\sqrt{x}+y')):
            with self.subTest(a):
                one, two = equation(a, 'a.pptx'), equation(b, 'b.pptx')
                self.assertNotEqual(compare_deck_text.deck_to_deck(one, two), [])
                self.assertEqual(compare_deck_text.deck_to_deck(one, one), [])

    def test_a_slide_taken_out(self):
        def change(prs):
            ids = prs.slides._sldIdLst
            ids.remove(ids[1])
        self.assertEqual(flat(self.after(change), 'left out'), ['(the whole slide)'])


if __name__ == '__main__':
    unittest.main()
