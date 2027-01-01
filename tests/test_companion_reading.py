'''Tests for how the Word companion reads from line to line: descriptions of arrows and lines, the
labels of questions, figures and tables, headings side by side, text split across lines, and what
is said again from one slide to the next. The slides are built from the kinds of layout that used to
need fixing by hand.'''
import os
import re
import sys
import tempfile
import unittest

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path[:0] = [TOOLS, HERE]
from decks import describe, inline_math, mark_decorative, png  # noqa: E402
from test_companion_listening import Deck  # noqa: E402

RUN = '<m:r><m:t>%s</m:t></m:r>'
ARROW, BOX = 33, 1
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'


def place(slide, text, x, y, w=2.0, h=0.5):
    '''A text box at a place on the slide, one paragraph for each line of text.'''
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.text_frame.text = text
    return tb


def arrow(slide, description, x=1.0, y=2.5):
    shape = slide.shapes.add_shape(ARROW, Inches(x), Inches(y), Inches(1), Inches(0.2))
    describe(shape, description)
    return shape


class ArrowsAndLines(unittest.TestCase):
    def test_a_sentence_is_a_line_of_its_own(self):
        d = Deck(); s = d.slide('Predicting')
        arrow(s, 'The person types through the letter g.')
        place(s, 'model-predicted text', 3, 3)
        d.convert()
        self.assertEqual(d.lines[1:], ['Figure. The person types through the letter g.',
                                       'model-predicted text'])

    def test_a_lead_in_runs_on(self):
        d = Deck(); s = d.slide('Predicting')
        arrow(s, 'v sub i means')
        place(s, 'a single observed value', 3, 3)
        d.convert()
        self.assertEqual(d.lines[1:], ['v sub i means a single observed value'])

    def test_a_braces_lead_in_runs_on_too(self):
        '''A brace is often a picture. The same words on the next slide lead into its own label.'''
        with tempfile.TemporaryDirectory() as tmp:
            brace = png(os.path.join(tmp, 'brace.png'))
            d = Deck()
            for title, label in (('Spread of x', 'Standard deviation of x'),
                                 ('Spread of y', 'Standard deviation of y')):
                s = d.slide(title)
                pic = s.shapes.add_picture(brace, Inches(1), Inches(2.5), Inches(2), Inches(0.3))
                describe(pic, 'The square root in the denominator is the')
                place(s, label, 1, 3)
            d.convert()
        said = [x for x in d.lines if 'square root' in x]
        self.assertEqual(said, [f'The square root in the denominator is the standard deviation of {v}'
                                for v in 'xy'])

    def test_a_text_box_with_a_description(self):
        '''Both are written, in the PDF's order, unless the description repeats the words.'''
        d = Deck(); s = d.slide('Correlation')
        describe(place(s, '(Ignore this for a moment)', 1, 2, w=4), 'The numerator is x minus x bar.')
        describe(place(s, '= 4', 1, 4), 'Equals 4.')
        d.convert()
        self.assertEqual(d.lines[1:], ['Figure. The numerator is x minus x bar.',
                                       '(Ignore this for a moment)', '= 4'])
        self.assertIn('Equals 4.', d.report)

    def test_a_shape_whose_description_has_no_period_is_listed(self):
        '''It runs on into the next text, as a lead-in should; most aren't one.'''
        cloud, listed = 179, 'the description of a shape'
        for said, flagged in (('Normal curve with the right tail shaded', True),
                              ('Normal curve with the right tail shaded.', False),
                              ('The shaded area is the', False)):
            d = Deck(); s = d.slide('Area')
            describe(s.shapes.add_shape(cloud, Inches(1), Inches(2), Inches(3), Inches(2)), said)
            place(s, 'Area under the curve is 1.', 1, 5, w=5)
            d.convert()
            self.assertEqual(f'slide 1: {listed}, "{said}", runs on' in d.report, flagged, said)
        d = Deck(); s = d.slide('Predicting')
        arrow(s, 'v sub i means'); place(s, 'a single observed value', 3, 3)
        self.assertNotIn(listed, d.convert().report)

    def test_the_rest_of_the_label_stays_with_its_lead_in(self):
        d = Deck(); s = d.slide('Variance')
        arrow(s, 'v sub i means')
        place(s, 'A single observed value.\nFor the mean we summed all of these!', 3, 3, w=4)
        d.convert()
        self.assertEqual(d.lines[1:], ['v sub i means a single observed value. '
                                       'For the mean we summed all of these!'])

    def test_a_repeat_in_a_build_is_skipped(self):
        d = Deck()
        for extra in (None, 'Something new'):
            s = d.slide('Predicting')
            arrow(s, 'The person types through the letter g.')
            if extra:
                place(s, extra, 3, 4)
        d.convert()
        self.assertEqual(d.lines.count('Figure. The person types through the letter g.'), 1)


    def test_an_arrow_far_from_the_next_text(self):
        '''Its meaning is about what it points at, not the next symbol on the slide; and a symbol
        its description names isn't read bare first.'''
        d = Deck(); s = d.slide('Power')
        arrow(s, 'this box means we reject the null', x=1, y=6)
        place(s, 'β', 8, 1.5, w=0.4)
        arrow(s, 'Beta refers to a false negative', x=7, y=1.6)
        d.convert()
        self.assertEqual(d.lines[1:], ['this box means we reject the null.',
                                       'Beta refers to a false negative'])

    def test_a_label_and_the_line_it_is_about(self):
        d = Deck(); s = d.slide('Predicting')
        for y, label in ((2, 'Human-entered text'), (4, 'Model-predicted text')):
            place(s, label, 1, y, w=3)
            arrow(s, f'The part for {label[:5]}.', y=y + 0.6)
        d.convert()
        self.assertEqual(d.lines[1:], ['Human-entered text: The part for Human.',
                                       'Model-predicted text: The part for Model.'])

    def test_a_label_and_a_circle_stay_apart(self):
        '''A circle is a mark on something ("Agree"), not a line drawn from a label.'''
        d = Deck(); s = d.slide('Battery')
        place(s, 'Agree', 1, 2, w=1)
        mark = s.shapes.add_shape(9, Inches(1), Inches(2.6), Inches(0.3), Inches(0.3))
        describe(mark, 'Selected.')
        d.convert()
        self.assertEqual(d.lines[1:], ['Agree', 'Figure. Selected.'])


class Labels(unittest.TestCase):
    def test_a_question_label_joins_its_question(self):
        for in_a_group in (False, True):
            d = Deck(); s = d.slide('Battery')
            on = s.shapes.add_group_shape() if in_a_group else s
            for k, text in enumerate(('How often do you vote?', 'How often do you volunteer?')):
                place(on, f'Q{k + 1}', 0.3, 2 + k, w=0.6)
                place(on, text, 1, 2 + k, w=6)
            d.convert()
            self.assertEqual(d.lines[1:], ['Q1. How often do you vote?',
                                           'Q2. How often do you volunteer?'])

    def test_a_question_label_read_late_is_flagged(self):
        '''Read after its question, a label is never joined to the next one.'''
        d = Deck(); s = d.slide('Battery')
        for k, text in enumerate(('How often do you vote?', 'How often do you volunteer?')):
            place(s, text, 1, 2 + k, w=6)
            place(s, f'Q{k + 1}', 0.3, 2 + k, w=0.6)
        d.convert()
        self.assertNotIn('Q1. How often do you volunteer?', d.lines)
        self.assertIn('How often do you volunteer?', d.lines)
        self.assertIn('the label "Q1" is not read just before a question beside it', d.report)

    def test_headings_side_by_side_are_not_a_label_and_its_value(self):
        d = Deck(); s = d.slide('Designs')
        for k, text in enumerate(('Before the reform', 'After the reform passed in 2010')):
            place(s, text, 1 + 2.1 * k, 2)
        d.convert()
        self.assertEqual(d.lines[1:], ['Before the reform', 'After the reform passed in 2010'])

    def test_a_label_the_description_already_says(self):
        for said, extra in (('A normal curve, higher than the last, where mu equals 190.', []),
                            ('A normal curve, higher than the last.', ['mu equals 190'])):
            d = Deck(); s = d.slide('Normal')
            curve = s.shapes.add_group_shape()
            for x in (1, 3.5):
                curve.shapes.add_shape(BOX, Inches(x), Inches(2.5), Inches(2.5), Inches(3))
            describe(curve, said)
            label = place(s, '', 2.5, 3)
            label.text_frame.paragraphs[0]._p.append(inline_math(RUN % 'μ=190'))
            d.convert()
            self.assertEqual(d.lines[1:], ['Figure. ' + said] + extra)


    def test_a_label_with_a_number_the_description_leaves_out(self):
        '''Its words alone are in the description: "mean", "group", "Democrats".'''
        for said, label, extra in (
                ('A histogram of sample means, with the mean marked by a line.', 'Mean = 52', True),
                ('Support by party: Democrats highest, then Republicans.', 'Democrats 81%', True),
                ('By party: Democrats 81%, then Republicans 5.23%.', 'Democrats 81%', False),
                ('By party: Democrats 81%, then Republicans 5.23%.', 'Republicans 23%', True),
                ('A curve with a shaded tail at each end.', 'Tail', False)):
            d = Deck(); s = d.slide('Results')
            chart = s.shapes.add_group_shape()
            for x in (1, 3.5):
                chart.shapes.add_shape(BOX, Inches(x), Inches(2.5), Inches(2.5), Inches(3))
            describe(chart, said)
            place(s, label, 2.5, 3)
            d.convert()
            self.assertEqual(len(d.lines[2:]), int(extra), label)
            if extra: self.assertRegex(d.lines[2], re.escape(label.split()[0]))


class TableLabels(unittest.TestCase):
    ROWS = [['', '0', '1'], ['N', '124', '29'], ['Y', '1040', '1220']]

    def deck(self, *labels, rows=ROWS):
        d = Deck(); s = d.slide('Checking')
        for text, x, y in labels:
            place(s, text, x, y, w=1.5, h=0.4)
        d.y = 3; d.table(*rows)                                # at 1 to 7 inches across
        for shape in s.shapes:
            if shape.has_table:
                shape.left = Inches(2.6)
        return d.convert()

    def test_the_headings_of_a_two_way_table(self):
        d = self.deck(('Any fireplace', 4, 2.55), ('Central air', 1, 3.3))
        self.assertEqual([x for x in d.lines[1:] if x],
                         ['Columns: Any fireplace. Rows: Central air.', self.ROWS])

    def test_a_caption_is_not_a_heading(self):
        '''One label alone, or a table that names its first column.'''
        d = self.deck(('Our training set', 4, 2.55))
        self.assertEqual(d.lines[1], 'Our training set')
        d = self.deck(('Any fireplace', 4, 2.55), ('Central air', 1, 3.3),
                      rows=[['Case', '0', '1']] + self.ROWS[1:])
        self.assertEqual(d.lines[1:3], ['Any fireplace', 'Central air'])

    def grouped(self, d, title, *labels, rows=None):
        '''A slide whose table is grouped with labels, (text, x, y) in inches: its columns end at 3,
        5 and 7, its rows at 3, 3.5 and 4.'''
        s = d.slide(title); d.y = 2.5
        d.table(*(rows or [['', 'True', 'False'], ['Keep', 'Right', 'A miss'],
                           ['Reject', 'An alarm', 'Right']]))
        frame = next(x for x in s.shapes if x.has_table)
        for row in frame.table.rows:
            row.height = Inches(0.5)
        group = s.shapes.add_group_shape()
        for text, x, y in labels:
            place(group, text, x, y, w=0.6, h=0.3)
        group._element.append(frame._element)
        return s

    BESIDE = (('β', 7.1, 3.1), ('Power', 7.1, 3.6), ('α', 3.7, 4.1))
    SAID = ('A miss labeled β, Right in the row for Reject labeled Power and An alarm labeled α')

    def test_labels_grouped_with_a_table_name_their_cells(self):
        d = Deck()
        self.grouped(d, 'One', *self.BESIDE)
        self.grouped(d, 'Two', *self.BESIDE)
        place(self.grouped(d, 'Two', *self.BESIDE), 'Something new', 1, 6)
        self.grouped(d, 'Three')
        self.grouped(d, 'Three', ('β', 7.1, 3.1))
        d.convert()
        self.assertEqual([x for x in d.lines if isinstance(x, str) and x], [
            'Slide 1: One', f'On the table: {self.SAID}.',
            'Slide 2: Two', 'Table. The same as on slide 1.',
            'Slide 3: Two', 'Something new',
            'Slide 4: Three', 'Table. The same as on slide 1.',
            'Slide 5: Three', 'On the table: A miss labeled β.'])
        self.assertIn('labels on a table: β; Power; α', d.report)

    def test_a_label_beside_a_number_names_the_row(self):
        d = Deck()
        self.grouped(d, 'One', ('beta', 7.1, 3.1), ('k', 3.7, 4.1),
                     rows=[['', 'n', 'p'], ['Age', '3', '.2'], ['Rent', '4', '.3']])
        d.convert()
        self.assertIn('On the table: the row for Age labeled beta and the column for n labeled k.',
                      d.lines)

    def test_a_grouped_label_that_no_cell_explains_stays(self):
        '''One as wide as the table (its caption), or beside its header row.'''
        d = Deck(); s = self.grouped(d, 'One', ('Top', 7.1, 2.6))
        place(next(x for x in s.shapes if x.shape_type == 6), 'IV', 1.5, 4.1, w=5)
        d.convert()
        self.assertIn('Top', d.lines); self.assertIn('IV', d.lines)
        self.assertIn('label "Top" comes from a group', d.report)

    def test_a_tables_description_is_listed(self):
        d = Deck(); s = d.slide('One'); d.table(('A', 'B'), ('1', '2'))
        describe(next(x for x in s.shapes if x.has_table), 'Two groups make one test.')
        d.convert()
        self.assertIn('a table has a description, which isn\'t in the companion: "Two groups make '
                      'one test."', d.report)

    def test_a_bare_label_beside_a_table_is_flagged(self):
        d = self.deck(('Power', 8.65, 3.6))
        self.assertIn('the label "Power" is beside a table', d.report)


class SaidAgain(unittest.TestCase):
    '''Two slides with one title, the second not a build: "Only on the first" isn't on it.'''
    LONG = 'We will split the rows into a training set and a test set'

    def second(self, *lines, new=('Something new',), bullets=False, **settings):
        '''What the second slide says, where both slides have lines and only the second has new.'''
        d = Deck()
        for texts in (('Only on the first',) + lines, lines + new):
            s = d.slide('Example')
            for k, text in enumerate(texts):
                tb = place(s, text, 1, 1.6 + 0.6 * k, w=8)
                if bullets and text in lines:
                    for p in tb.text_frame.paragraphs:
                        etree.SubElement(p._p.get_or_add_pPr(), A + 'buChar').set('char', '•')
        d.convert(**settings)
        return d.lines[d.lines.index('Slide 2: Example') + 1:], d.report

    def test_a_sentence_is_left_out_and_listed(self):
        lines, report = self.second(self.LONG)
        self.assertEqual(lines, ['Something new'])
        self.assertIn('a sentence also on the slide before: ' + self.LONG[:40], report)
        self.assertEqual(self.second(self.LONG, REPEATED_SENTENCES=True)[0],
                         [self.LONG, 'Something new'])

    def test_short_lines_stay(self):
        self.assertEqual(self.second('Effect size')[0], ['Effect size', 'Something new'])

    def test_what_something_else_needs_stays(self):
        for lines, new in (
                ([self.LONG], ('This means we lose half the rows',)),           # points back to it
                ([self.LONG], ('We will split the rows into a training set by hand',)),   # a set
                (['V2: the number of times that only the first coder agreed'], ('Next',)),
                (['The spread is one standard deviation (SD) on each side of it'], ('Next',)),
                (['Our null hypothesis is this one:', self.LONG], ('Next',)),  # what it names
                (['How often do you think that people split their rows?', self.LONG], ('Never',))):
            with self.subTest(lines=lines, new=new):
                self.assertEqual(self.second(*lines, new=new)[0], lines + list(new))

    def test_a_list_goes_whole_or_not_at_all(self):
        both = self.LONG + '\n' + 'Then we will fit the model with only the training set'
        self.assertEqual(self.second(both, bullets=True)[0], ['Something new'])
        mixed = self.LONG + '\n' + 'Fit it'
        self.assertEqual(self.second(mixed, bullets=True)[0],
                         [self.LONG, 'Fit it', 'Something new'])

    def test_a_list_that_keeps_one_item_keeps_them_all(self):
        both = self.LONG + '\nWe will measure how many predictions are correct.'
        new = 'This tells us how well the model works.'         # points back to the last item
        self.assertEqual(self.second(both, new=(new,), bullets=True)[0], both.split('\n') + [new])

    def test_a_line_that_what_is_new_finishes_stays(self):
        lead = 'The estimated probability that this household will move'
        for end, new in ((' is', '42%'), (' =', '42%'), (' is approximately', '42%'), (':', '42%'),
                         ('', '42%'), (' =', 'High'), (':', 'High')):
            with self.subTest(end=end, new=new):
                self.assertEqual(self.second(lead + end, new=(new,))[0], [lead + end, new])

    def test_a_lead_in_stays_when_the_table_is_about_something_else(self):
        '''The slide before had no table, so this one doesn't say what the line leads to.'''
        for new in ('42%', 'High risk'):
            d = Deck()
            for k in range(2):
                s = d.slide('Example')
                place(s, 'We can sort these results into the following groups:', 1, 2, w=8)
                if k == 0:
                    place(s, 'Only on the first', 1, 6)
                else:
                    place(s, new, 1, 3)
                    d.y = 5
                    d.table(('Year', 'Rent'), ('2019', '$900'))
            d.convert()
            with self.subTest(new=new):
                self.assertIn('We can sort these results into the following groups:',
                              d.lines[d.lines.index('Slide 2: Example') + 1:])

    def test_a_lead_in_goes_when_a_table_says_what_is_new(self):
        d = Deck()
        for value in ('', 'Correct'):
            s = d.slide('Outcomes')
            place(s, 'When we study the evidence, four things can happen:', 1, 1.2, w=8)
            if not value: place(s, 'Only on the first', 1, 6)
            d.table(('Decision', 'Null is true'), ('Keep the null', value))
        d.convert()
        self.assertEqual(sum('four things' in x for x in d.lines if isinstance(x, str)), 1)

    def test_a_lead_in_with_a_table_on_both_slides(self):
        '''It goes when the second table carries on from the first, and stays when it doesn't.'''
        lead = 'We can sort these results into the following groups:'
        for rows, kept in (([('Group', 'Size'), ('A', '30')], False),
                           ([('Year', 'Rent'), ('2019', '$900')], True)):
            d = Deck()
            for text, table in (('Only on the first', [('Group', 'Size'), ('A', '22')]),
                                ('High risk', rows)):
                s = d.slide('Results')
                place(s, lead, 1, 2, w=8); place(s, text, 1, 3)
                d.y = 5; d.table(*table)
            d.convert()
            with self.subTest(rows=rows):
                self.assertEqual(lead in d.lines[d.lines.index('Slide 2: Results') + 1:], kept)

    def test_a_formula_stays_with_its_new_labels(self):
        d = Deck()
        d.slide('Spread'); d.box(self.LONG); d.box('Gone next'); d.math(RUN % 'x=a+b+c+d+e')
        s = d.slide('Spread'); d.box(self.LONG); d.math(RUN % 'x=a+b+c+d+e')
        arrow(s, 'a means', y=4); place(s, 'the first part', 2.2, 4)
        d.convert()
        self.assertEqual(d.lines[d.lines.index('Slide 2: Spread') + 1:],
                         ['x=a+b+c+d+e', 'a means the first part'])


class SameTable(unittest.TestCase):
    '''What counts as the table heard already.'''
    def after(self, change):
        '''Two slides with one table, the second changed: the deck converted.'''
        d = Deck()
        for title in ('Before', 'After'):
            d.slide(title)
            t = d.table(('Case', 'Value', 'Other'), ('A', '10', ''), ('B', '10', '15'))
            if title == 'After':
                change(t)
        return d.convert()

    def test_a_merge_makes_it_another_table(self):
        d = self.after(lambda t: t.cell(1, 1).merge(t.cell(1, 2)))
        self.assertEqual([x for x in d.lines if isinstance(x, list)][-1][1], ['A', '10', '10'])

    def test_a_new_color_or_a_lost_header_is_listed(self):
        def highlight(t):
            t.cell(1, 1).fill.solid()
            t.cell(1, 1).fill.fore_color.rgb = RGBColor(255, 0, 0)
        for change, said in ((highlight, 'table cells set apart by color'),
                             (lambda t: setattr(t, 'first_row', False), 'no header row marked')):
            with self.subTest(said):
                d = self.after(change)
                self.assertIn('Table. The same as on slide 1.', d.lines)
                self.assertIn(said, d.report)
        self.assertNotIn('set apart by color', self.after(lambda t: None).report)

    def test_no_line_points_to_a_table_that_was_filled_in(self):
        for ranges in (False, True):
            with self.subTest(ranges=ranges):
                d = Deck()
                for value in ('', '4.2', ''):
                    d.slide('Errors'); d.table(('Group', 'Mean'), ('Control', value))
                d.convert(BUILD_RANGES=ranges)
                self.assertEqual(d.lines[d.lines.index('Slide 3: Errors') + 1:],
                                 [[['Group', 'Mean'], ['Control', '']], ''])


class Spacing(unittest.TestCase):
    def test_no_space_just_inside_parentheses(self):
        for typed, heard in (('A large one ( > 30 rows)', 'A large one (greater than 30 rows)'),
                             ('Take exp(-.3 ) here', 'Take exp(-.3) here'),
                             ('Fill in (        ) here', 'Fill in (        ) here')):
            d = Deck(); d.slide('One'); d.box(typed)
            d.convert(NEGATIVES_AS_WORD=False)
            self.assertEqual(re.sub(r'\s+', ' ', d.lines[1]), re.sub(r'\s+', ' ', heard))

    def test_a_bullet_two_levels_down_is_the_next_level(self):
        d = Deck(); s = d.slide('One')
        tb = place(s, 'An idea\nIts detail\nAnother idea', 1, 2, w=6)
        for p, level in zip(tb.text_frame.paragraphs, (0, 2, 0)):
            ppr = p._p.get_or_add_pPr(); ppr.set('lvl', str(level))
            etree.SubElement(ppr, A + 'buChar').set('char', '•')
        d.convert()
        items = [p._p.pPr.numPr for p in d.doc.paragraphs if p.style.name == 'List Bullet']
        self.assertEqual([n.ilvl.val for n in items], [0, 1, 0])
        self.assertEqual(len({n.numId.val for n in items}), 1)


class SplitText(unittest.TestCase):
    def test_a_step_and_its_text(self):
        d = Deck(); s = d.slide('Training')
        place(s, 'Step 1:\nExtract patterns from data', 1, 2, w=4)
        d.convert()
        self.assertEqual(d.lines[1], 'Step 1: Extract patterns from data')
        d.convert(COLONS_TO_COMMAS=True)
        self.assertTrue(d.lines[1].startswith('Step 1, '), d.lines[1])

    def test_the_space_after_a_symbol_is_kept(self):
        d = Deck(); s = d.slide('Residuals')
        tb = place(s, 'Residuals if\n = 0.1', 1, 2, w=4)
        tb.text_frame.paragraphs[1]._p.insert(0, inline_math(RUN % 'β'))
        d.convert()
        self.assertEqual(d.lines[1], 'Residuals if beta = 0.1')

    def test_a_list_after_a_colon_keeps_its_lines(self):
        d = Deck(); s = d.slide('Training')
        place(s, 'Bring:\nA laptop\nA charger', 1, 2, w=4)
        d.convert()
        self.assertEqual(d.lines[1:], ['Bring:', 'A laptop', 'A charger'])


class CloseToTheSlides(unittest.TestCase):
    '''REPEATS_IN_FULL: each slide written as it stands.'''
    LONG = SaidAgain.LONG

    def section(self, d, n, **settings):
        d.convert(REPEATS_IN_FULL=True, **settings)
        at = [k for k, x in enumerate(d.lines) if str(x).startswith('Slide ')] + [len(d.lines)]
        return d.lines[at[n - 1] + 1:at[n]]

    def test_repeated_text_is_written_again(self):
        d = Deck()
        for lines in ((self.LONG, 'Effect size'), (self.LONG, 'Effect size', 'New')):
            s = d.slide('Example')
            for k, text in enumerate(lines): place(s, text, 1, 1.6 + 0.6 * k, w=8)
        self.assertEqual(self.section(d, 2), [self.LONG, 'Effect size', 'New'])
        d.convert()
        self.assertEqual(d.lines[-1], 'New')

    def test_a_table_built_in_steps_stands_at_each_step(self):
        steps = [[['Group', 'Mean'], ['A', '']], [['Group', 'Mean'], ['A', '4']]]
        d = Deck()
        for rows in steps + steps[-1:]:
            d.slide('Means'); d.table(*rows)
        for n, rows in enumerate(steps + steps[-1:], 1):
            self.assertEqual([x for x in self.section(d, n) if x], [rows])
        self.assertNotIn('Added to the table', str(d.lines))

    def test_a_build_keeps_its_own_headings(self):
        d = Deck()
        for lines in (('One',), ('One', 'Two')):
            s = d.slide('Steps')
            for k, text in enumerate(lines): place(s, text, 1, 2 + k)
        for join in ('all kept', 'same title'):
            self.assertEqual(self.section(d, 2, BUILD_RANGES=True, BUILD_JOIN=join), ['One', 'Two'])

    def decorative_deck(self):
        '''A question repeated on slides 2 and 3 as decorative, with a space at its end; a footer
        that is decorative everywhere; and new text.'''
        d = Deck()
        for n in (1, 2, 3):
            s = d.slide('Example')
            box = place(s, self.LONG + ' ' * (n - 1), 1, 2, w=8)
            if n > 1: mark_decorative(box)
            mark_decorative(place(s, 'Comm 101', 1, 6))
            place(s, f'Answer {n}', 1, 4)
        return d

    def test_a_repeat_marked_decorative_is_written_again(self):
        d = self.decorative_deck()
        for n in (2, 3):                    # on 3 it repeats what was itself a repeat
            self.assertEqual([x.strip() for x in self.section(d, n)], [self.LONG, f'Answer {n}'])
        self.assertNotIn('Comm 101', str(d.lines))
        self.assertIn('check that it comes where it belongs', d.report)
        d.convert()
        self.assertEqual(str(d.lines).count(self.LONG), 1)

    def test_a_repeated_table_marked_decorative_is_written_again(self):
        rows = [['Group', 'Mean'], ['A', '4']]
        d = Deck()
        for n in (1, 2):
            d.slide('Means' if n == 1 else 'What the means show'); d.table(*rows)
        mark_decorative(next(x for x in d.s.shapes if x.has_table))
        self.assertEqual([x for x in self.section(d, 2) if x], [rows])

    def test_a_repeated_figure(self):
        '''Marked decorative: written again if it kept a description, or a line saying where one
        is.'''
        for kept in ('A map of the region.', None):
            with self.subTest(kept=kept), tempfile.TemporaryDirectory() as tmp:
                d = Deck()
                for n in (1, 2):
                    s = d.slide('Map')
                    pic = s.shapes.add_picture(png(os.path.join(tmp, 'map.png')),
                                               Inches(1), Inches(2))
                    describe(pic, 'A map of the region.' if n == 1 else kept)
                    if n == 2: mark_decorative(pic)
                self.assertEqual(self.section(d, 2), ['Figure. A map of the region.' if kept
                                                      else 'Figure. The same as on slide 1.'])

    def test_a_repeated_figure_with_only_a_file_name(self):
        '''A file name or placeholder left on the copy isn't read: a line says where the
        description is. A copy described in other words keeps its own.'''
        for left, wanted in (('Screenshot 2023-10-20.png', 'The same as on slide 1.'),
                             ('Picture 3', 'The same as on slide 1.'),
                             ('The same map, unchanged.', 'The same map, unchanged.')):
            with self.subTest(left), tempfile.TemporaryDirectory() as tmp:
                d = Deck()
                for text in ('A map of the region.', left):
                    s = d.slide('Map')
                    pic = s.shapes.add_picture(png(os.path.join(tmp, 'map.png')), Inches(1),
                                               Inches(2))
                    describe(pic, text)
                mark_decorative(pic)
                self.assertEqual(self.section(d, 2), ['Figure. ' + wanted])

    def grouped(self, described):
        '''Three scores in a group, on slides 1 to 3: described on slide 1 or not, and marked
        decorative with no description on slides 2 and 3.'''
        d = Deck()
        for n in (1, 2, 3):
            s = d.slide('Scores')
            group = s.shapes.add_group_shape()
            for k in (1, 2, 3):
                box = group.shapes.add_textbox(Inches(2 * k), Inches(2), Inches(1), Inches(0.5))
                box.text_frame.text = f'Score {k}'
            if n > 1: mark_decorative(group)
            elif described: describe(group, 'Three scores in a row.')
            place(s, f'Answer {n}', 1, 4)
        return d

    def test_a_repeated_group_with_its_description_cleared(self):
        '''Its text was never heard, only its description, so a line says where that is.'''
        d = self.grouped(True)
        for n in (2, 3):
            self.assertEqual(self.section(d, n), ['Figure. The same as on slide 1.', f'Answer {n}'])
        self.assertIn('check that it comes where it belongs', d.report)

    def test_a_repeated_group_heard_as_text(self):
        d = self.grouped(False)
        for n in (2, 3):
            self.assertEqual(self.section(d, n), ['Score 1', 'Score 2', 'Score 3', f'Answer {n}'])

    def test_a_repeated_group_of_pictures(self):
        with tempfile.TemporaryDirectory() as tmp:
            d = Deck()
            for n in (1, 2):
                s = d.slide('Two maps'); group = s.shapes.add_group_shape()
                for k, rgb in enumerate(((0, 114, 178), (230, 159, 0))):
                    image = png(os.path.join(tmp, f'{k}.png'), rgb=rgb)
                    describe(group.shapes.add_picture(image, Inches(1 + 3 * k), Inches(2)), None)
                if n == 1: describe(group, 'Two maps, side by side.')
                else: mark_decorative(group)
                place(s, f'Answer {n}', 1, 5)
            self.assertEqual(self.section(d, 2), ['Figure. The same as on slide 1.', 'Answer 2'])

    def test_only_the_repeat_comes_back_from_a_changed_group(self):
        '''One label of a decorative group repeats and the other is new: the new one may have been
        left out on purpose, so it stays out, and is listed.'''
        d = Deck()
        for n, other in ((1, 'Below'), (2, 'Above')):
            s = d.slide('Labels'); group = s.shapes.add_group_shape()
            for k, text in enumerate(('Value', other)):
                box = group.shapes.add_textbox(Inches(1 + 3 * k), Inches(2), Inches(2), Inches(1))
                box.text_frame.text = text
            if n == 2: mark_decorative(group)
            place(s, f'Answer {n}', 1, 5)
        self.assertEqual(self.section(d, 2), ['Value', 'Answer 2'])
        self.assertIn('part of that group is written again: "Above"', d.report)


if __name__ == '__main__':
    unittest.main()
