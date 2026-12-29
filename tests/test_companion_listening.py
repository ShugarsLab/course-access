'''Tests for what the Word companion changes for listening, and what it keeps from slide to slide:
negative numbers and signs across formatting, equations, table notes, repeats under a repeated
title, tables under a new title, steps numbered by their text box, and the flags for links, marks
and fill-in lines.'''
import contextlib, io, os, sys, tempfile, unittest
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from lxml import etree
from pptx import Presentation
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS); sys.path.insert(0, HERE)
from decks import A, M, describe, inline_math, mark_decorative, png
from word_companion.convert import convert
from word_companion.settings import Settings

RUN = '<m:r><m:t xml:space="preserve">%s</m:t></m:r>'
FORMULA = RUN % 'σ=' + '<m:f><m:num>' + RUN % 'a+b' + '</m:num><m:den>' + RUN % 'n' + '</m:den></m:f>'


class Deck:
    '''A deck built line by line and converted: lines (the document after its title: each paragraph's
    text, each table's rows), report and doc (python-docx).'''
    def __init__(self): self.prs = Presentation(); self.prs.core_properties.title = 'Test'

    def slide(self, title):
        self.s = self.prs.slides.add_slide(self.prs.slide_layouts[5]); self.s.shapes.title.text = title
        self.y = 1.5
        return self.s

    def box(self, *runs, x=1.0):
        '''A text box on one line: strings, or (string, 'i', 'b', 'sup', 'sub' or 'link').'''
        tb = self.s.shapes.add_textbox(Inches(x), Inches(self.y), Inches(8), Inches(0.5)); self.y += 0.8
        for run in runs:
            text, how = run if isinstance(run, tuple) else (run, '')
            r = tb.text_frame.paragraphs[0].add_run(); r.text = text
            if how == 'i': r.font.italic = True
            if how == 'b': r.font.bold = True
            if how == 'sup': r._r.get_or_add_rPr().set('baseline', '30000')
            if how == 'sub': r._r.get_or_add_rPr().set('baseline', '-25000')
            if how == 'link': r.hyperlink.address = 'https://example.org/'
        return tb

    def math(self, omath, lead=''):
        tb = self.box(*([lead] if lead else []))
        tb.text_frame.paragraphs[0]._p.append(inline_math(omath))
        return tb

    def table(self, *rows):
        t = self.s.shapes.add_table(len(rows), len(rows[0]), Inches(1), Inches(self.y), Inches(6), Inches(1)).table
        self.y += 1.5
        for r, row in enumerate(rows):
            for c, text in enumerate(row): t.cell(r, c).text = text
        return t

    def convert(self, **settings):
        with tempfile.TemporaryDirectory() as d:
            deck, out = os.path.join(d, 'd.pptx'), os.path.join(d, 'd.docx')
            said = io.StringIO(); self.prs.save(deck)
            with contextlib.redirect_stdout(said): convert(deck, out=out, settings=Settings(**settings))
            self.doc = Document(out)
        self.report = said.getvalue(); self.lines = []
        for el in self.doc.element.body.iterchildren(qn('w:p'), qn('w:tbl')):
            if el.tag == qn('w:p'):
                self.lines.append(''.join(t.text or '' for t in el.iter(qn('w:t'), '{%s}t' % M)))
            else: self.lines.append([[c.text for c in r.cells] for r in Table(el, self.doc).rows])
        self.lines = self.lines[1:]
        return self


def said(*runs, **settings):
    '''The companion's line for one text box, and the report.'''
    d = Deck(); d.slide('One'); d.box(*runs); d.convert(**settings)
    return d.lines[1], d.report


class NegativeNumbers(unittest.TestCase):
    def test_in_a_sentence(self):
        for typed in ('-0.32', '−0.32', '–0.32'):
            self.assertEqual(said(f'The slope is {typed}.')[0], 'The slope is negative 0.32.')
        self.assertEqual(said('From (-1.5, 2) to −$40')[0], 'From (negative 1.5, 2) to negative $40')
        self.assertEqual(said('Here x=-3')[0], 'Here x= negative 3')

    def test_with_a_comparison_or_a_range(self):
        self.assertEqual(said('When z < -1.96')[0], 'When z less than negative 1.96')
        self.assertEqual(said('From -5–5')[0], 'From negative 5 to 5')

    def test_a_subtraction_is_kept(self):
        for typed in ('Take 5 -3 here', 'So 5-3 = 2', 'Use (rows - 1)(columns -1)',
                      'COVID-19 in 2026-11-24'):
            self.assertEqual(said(typed)[0], typed)
        self.assertIn('may be a subtraction', said('Take 5 -3 here')[1])

    def test_a_subtraction_from_a_letter(self):
        for typed in ('n-1', 'n - 1', 'n -1', 'n−1', 'n – 1'):
            self.assertEqual(said(f'We use {typed} here')[0], 'We use n minus 1 here')
        self.assertEqual(said('Use (N-1) and k−1, r−1')[0],
                         'Use (N minus 1) and k minus 1, r minus 1')
        self.assertEqual(said('So df = n-1')[0], 'So df = n minus 1')
        self.assertEqual(said('Here σ − 2')[0], 'Here σ minus 2')
        for typed in ('A rate of 1e-5', 'Take vitamin B-12', 'Fish with ω-3 fats', 'Code b-12-4'):
            self.assertEqual(said(typed)[0], typed)
        text, report = said('With a -1 there')                    # the article, or a letter
        self.assertEqual(text, 'With a -1 there'); self.assertIn('may be a subtraction', report)
        self.assertEqual(said('We use n-1 here', SIGNS_AS_WORDS=False)[0], 'We use n-1 here')

    def test_a_range_with_two_negative_numbers(self):
        for typed in ('-0.45 – -0.12', '-0.45–-0.12', '−0.45–−0.12'):
            self.assertEqual(said(f'From {typed} here')[0],
                             'From negative 0.45 to negative 0.12 here')
        self.assertEqual(said('Here CI = -0.45–-0.12')[0], 'Here CI = negative 0.45 to negative 0.12')
        self.assertEqual(said('From -0.45--0.12 here')[0],
                         'From negative 0.45 to negative 0.12 here')

    def test_in_a_sum_the_hyphen_is_kept(self):
        for typed, heard in (('Here x = -2-4', 'Here x = negative 2-4'),
                             ('Here x = 2 + 5-3', 'Here x = 2 + 5-3')):
            text, report = said(typed)
            self.assertEqual(text, heard); self.assertIn('kept as typed, in a sum', report)

    def test_a_time_is_not_a_negative_number(self):
        for typed in ('Open 2:30pm -4pm today', 'Open 10 a.m. -2 today',
                      'Open noon -2pm today', 'From 1:30 PM -3:00'):
            text, report = said(typed)
            self.assertEqual(text, typed); self.assertIn('kept as typed, a time', report)

    def test_in_a_table(self):
        d = Deck(); d.slide('One'); d.table(('Term', 'Slope'), ('Age', '-0.32'), ('Size', '0.5')); d.convert()
        self.assertEqual(d.lines[1][1], ['Age', 'negative 0.32'])
        self.assertIn('negative: -0.32 -> negative 0.32', d.report)

    def test_as_typed(self):
        self.assertEqual(said('The slope is -0.32.', NEGATIVES_AS_WORD=False)[0], 'The slope is -0.32.')
        self.assertEqual(said('At -0.32, ages 18-44', SIGNS_AS_WORDS=False)[0], 'At negative 0.32, ages 18-44')


class NumberPatterns(unittest.TestCase):
    '''Each pattern of numbers and signs (~ stands for the dash) with each dash it can be typed with,
    in a sentence, in a sentence whose formatting changes at every character, and in a table cell.'''
    NEGATIVE = {'[~2,~1]': '[negative 2, negative 1]', '[~2, ~1]': '[negative 2, negative 1]',
                '(~0.45,~0.12)': '(negative 0.45, negative 0.12)', '(3,~4)': '(3, negative 4)',
                'z < ~1.96': 'z less than negative 1.96', 'z≤~1.96': 'z less than or equal to negative 1.96',
                '~2 < z < 2': 'negative 2 less than z less than 2', '~3 to 3': 'negative 3 to 3',
                '~1,234': 'negative 1,234', 'values ≥ ~2%': 'values at least negative 2%'}
    RANGE = {'ages 18~44': 'ages 18 to 44', '1,200~1,500': '1,200 to 1,500', '10/5~10/7': '10/5 to 10/7',
             'CI = (0.2~0.7)': 'CI = (0.2 to 0.7)', 'M = 3.2 (2.8~3.6)': 'M = 3.2 (2.8 to 3.6)',
             'items 1,3~5': 'items 1,3 to 5', 'a die (1~6)': 'a die (1 to 6)'}
    SUBTRACTION = ('t = (5~3)/2', 'x = 2/5~3', 'x = 2/5~3/4', 'so 3*(5~2)', 'so 2(5~3)', 'df = (10~1)',
                   'x = 2 + 5~3', '5~3 = 2', 'x<5~3')

    def check(self, cases):
        '''cases: [(typed, heard)].'''
        d = Deck()
        for typed, _ in cases:
            d.slide('One'); d.box(f'Here {typed} now')
            d.slide('Two'); d.box(*[(c, 'i') if k % 2 else c for k, c in enumerate(f'Here {typed} now')])
        d.slide('Three'); d.table(('Typed', 'Kind'), *((typed, 'x') for typed, _ in cases))
        d.convert(); cells = [row[0] for row in d.lines[-2 if d.lines[-1] == '' else -1][1:]]
        for k, (typed, heard) in enumerate(cases):
            with self.subTest(typed=typed):
                self.assertEqual(d.lines[4 * k + 1], f'Here {heard} now')
                self.assertEqual(d.lines[4 * k + 3], f'Here {heard} now')
        return dict(zip((typed for typed, _ in cases), cells))

    def test_negative_numbers(self):
        for dash in '-−–':
            cells = self.check([(t.replace('~', dash), h) for t, h in self.NEGATIVE.items()])
            for typed, heard in self.NEGATIVE.items():
                if 'values' in typed: heard = 'values negative 2% or more'     # nothing after it in a cell
                self.assertEqual(cells[typed.replace('~', dash)], heard)

    def test_ranges(self):
        for dash in ('-', '–', ' – '):
            cells = self.check([(t.replace('~', dash), h) for t, h in self.RANGE.items()])
            self.assertEqual(list(cells.values()), list(self.RANGE.values()))

    def test_subtractions_are_kept(self):
        for dash in '-−–':
            typed = [t.replace('~', dash) for t in self.SUBTRACTION]
            cells = self.check([(t, t) for t in typed])
            self.assertEqual(list(cells.values()), typed)
        self.assertIn('kept as typed, in a sum', said('Here t = (5-3)/2 now')[1])

    def test_an_arrow_or_a_comparison_is_kept_and_listed(self):
        text, report = said('Here x<-2 now')
        self.assertEqual(text, 'Here x<-2 now'); self.assertIn('may be an assignment', report)

    def test_two_comparisons_around_a_variable(self):
        for typed, heard in (('0 < p < 1', '0 less than p less than 1'),
                             ('18 ≤ age ≤ 24', '18 less than or equal to age less than or equal to 24')):
            self.assertEqual(said(f'Here {typed} now')[0], f'Here {heard} now')

    def test_a_comparison_at_the_end_of_a_sentence(self):
        self.assertEqual(said('The cutoff is <5.')[0], 'The cutoff is less than 5.')


class Comparisons(unittest.TestCase):
    '''A comparison keeps what it compares, and a space on each side.'''
    def test_after_a_word_or_a_number(self):
        for typed, heard in (('Adults, age≥18', 'Adults, age greater than or equal to 18'),
                             ('Here 5≥4 holds', 'Here 5 greater than or equal to 4 holds'),
                             ('Here 5 ≥ 4 holds', 'Here 5 greater than or equal to 4 holds'),
                             ('Children, age<18', 'Children, age less than 18'),
                             ('Here x≠0 holds', 'Here x not equal to 0 holds'),
                             ('When p<=0.05', 'When p less than or equal to 0.05')):
            self.assertEqual(said(typed)[0], heard)

    def test_a_threshold_on_its_own(self):
        self.assertEqual(said('We need ≥30')[0], 'We need 30 or more')
        self.assertEqual(said('In homes with ≤4 people')[0], 'In homes with at most 4 people')


class WorkedArithmetic(unittest.TestCase):
    '''A minus sign or an asterisk in a worked calculation is a word, since both can go unread.'''
    def test_a_minus_or_an_asterisk_in_a_line_with_an_equals_sign(self):
        self.assertEqual(said('29.5 - 49.4 = -19.9')[0], '29.5 minus 49.4 = negative 19.9')
        self.assertEqual(said('29.5 − 49.4 = 5')[0], '29.5 minus 49.4 = 5')
        self.assertEqual(said('3 * 30 = 90')[0], '3 times 30 = 90')

    def test_its_numbers_stay_digits(self):
        self.assertEqual(said('500000 − 306196 = 193804', NUMBER_RULE='words')[0],
                         '500000 minus 306196 = 193804')

    def test_what_stays_as_typed(self):
        for typed in ('5-2 = 3', 'Call 555 - 1234 today', 'See note 3 * 4 apply'):
            self.assertEqual(said(typed)[0], typed)

    def test_a_range_in_a_line_with_an_equals_sign_is_not_a_subtraction(self):
        for typed in ('n = 40, ages 18 - 24', 'M = 3.2, range 1 - 5', '0.2 - 0.5 = small'):
            self.assertEqual(said(typed)[0], typed)
        self.assertEqual(said('df = 10 - 1')[0], 'df = 10 minus 1')
        self.assertEqual(said('y = 0.5 - 1.2x')[0], 'y = 0.5 minus 1.2x')

    def test_a_star_for_significance_is_not_a_multiplication(self):
        self.assertEqual(said('b = 0.45* (0.12)')[0], 'b = 0.45* (0.12)')
        self.assertEqual(said('60*(1/6) = 10')[0], '60 times (1/6) = 10')

    def test_a_subscript_that_is_a_word(self):
        self.assertEqual(said('Y', ('predicted', 'sub'), ' is on the line')[0],
                         'Y sub predicted is on the line')


class SignsAcrossFormatting(unittest.TestCase):
    '''Formatting inside an expression doesn't change how it is read.'''
    def test_pairs(self):
        for plain, runs in (('5-2 = 3', (('5-2', 'i'), ' = 3')), ('p≤0.05.', (('p', 'i'), '≤0.05.')),
                            ('p<0.05', (('p', 'i'), '<0.05')), ('Ages 18–44', ('Ages 18', ('–44', 'b'))),
                            ('A -0.3 slope', ('A -', ('0.3', 'b'), ' slope')), ('p<0.05', ('p<0', '.05'))):
            self.assertEqual(said(*runs)[0], said(plain)[0], plain)

    def test_a_superscript_is_read_on_its_own(self):
        self.assertEqual(said('About 5', ('-2', 'sup'), ' here')[0], 'About 5 to the power of negative 2 here')

    def test_a_superscript_minus_typed_apart_from_its_number(self):
        want = 'About 10 to the power of negative 6 here'
        self.assertEqual(said('About 10', ('−', 'sup'), ('6', 'sup'), ' here')[0], want)
        self.assertEqual(said('About 10', ('−6', 'sup'), ' here')[0], want)
        self.assertEqual(said('A Cl', ('−', 'sup'), ' ion')[0], 'A Cl− ion')     # a charge

    def test_a_link_keeps_its_text(self):
        d = Deck(); d.slide('One'); d.box('See ages 18–44 in ', ('the survey', 'link'), ' (p<0.05)'); d.convert()
        p = [p for p in d.doc.paragraphs if p.hyperlinks][0]
        self.assertEqual(p.hyperlinks[0].text, 'the survey')
        self.assertEqual(p.text, 'See ages 18 to 44 in the survey (p less than 0.05)')


class Equations(unittest.TestCase):
    def eq(self, omath):
        d = Deck(); d.slide('One'); d.math(omath); d.convert()
        return d.lines[1], d

    def test_spaces_around_symbols_removed(self):
        self.assertEqual(self.eq(RUN % 'y = a + b x + c z')[0], 'y=a+bx+cz')
        self.assertEqual(self.eq(RUN % 'y\u00a0=' + RUN % '\u00a0' + FORMULA)[0], 'y=σ=a+bn')

    def test_spaces_between_words_kept(self):
        self.assertEqual(self.eq(RUN % 'total effect = a + b + c')[0], 'total effect=a+b+c')
        self.assertEqual(self.eq(RUN % 'f(x) = 0 if x > 3')[0], 'f(x)=0 if x>3')

    def test_spaces_between_digits_kept(self):
        self.assertEqual(self.eq(RUN % 'y = 1 2/3')[0], 'y=1 2/3')
        self.assertEqual(self.eq(RUN % 'y = 1' + RUN % ' 2/3')[0], 'y=1 2/3')

    def test_a_long_gap_kept_and_flagged(self):
        text, d = self.eq(RUN % 'y = (        ) + 2a')
        self.assertEqual(text, 'y=(        )+2a'); self.assertIn('long gap', d.report)

    def test_left_aligned(self):
        d = Deck(); d.slide('One')
        g = d.s.shapes.add_group_shape(); describe(g, 'sigma equals a plus b')
        for k, t in enumerate((RUN % 'σ=', RUN % 'a+b+c+d')):
            g.shapes.add_textbox(Inches(1 + k), Inches(2), Inches(1), Inches(1)).text_frame.paragraphs[0]._p.append(inline_math(t))
        d.convert()
        m = '{%s}' % M
        paras = list(d.doc.element.body.iter(m + 'oMathPara'))
        self.assertTrue(paras)
        self.assertEqual([x.find(f'{m}oMathParaPr/{m}jc').get(m + 'val') for x in paras], ['left'])

    def test_spaces_beside_plus_or_minus(self):
        d = Deck(); s = d.slide('One')
        a = s.shapes.add_shape(1, Inches(1), Inches(1.5), Inches(1), Inches(0.2))
        describe(a, 'The total is')
        d.box('190 ', '±', ' (1 x 6.5)'); d.convert()
        self.assertEqual('The total is 190 plus or minus (1 x 6.5)', d.lines[1])
        for t in d.doc.element.body.iter(qn('w:t')):
            if t.text != t.text.strip():
                self.assertEqual(t.get('{http://www.w3.org/XML/1998/namespace}space'), 'preserve')


    def test_a_symbol_stored_as_an_equation(self):
        for before, symbol, after, heard in (('Here 190', '±', '(1 x 6.5)', 'Here 190 plus or minus (1 x 6.5)'),
                                             ('Here (', 'β', 's) are', 'Here (betas) are'),
                                             ('Here ', 'μ', ' is', 'Here mu is')):
            d = Deck(); d.slide('One'); p = d.math(RUN % symbol, before).text_frame.paragraphs[0]
            p.add_run().text = after; d.convert()
            self.assertEqual(d.lines[1], heard)


class TableNotes(unittest.TestCase):
    ROWS = (('Term', 'Slope'), ('Age', '0.32*'))

    def test_a_note_moves_before_its_table(self):
        d = Deck(); d.slide('One'); d.table(*self.ROWS); d.box('* p < .05'); d.box('Another line'); d.convert()
        self.assertEqual(d.lines[1:], ['Table notes. * p less than .05', [list(r) for r in self.ROWS], 'Another line'])

    def test_other_lines_stay(self):
        d = Deck(); d.slide('One'); d.table(('Term', 'Slope'), ('Age', '0.32')); d.box('* p < .05'); d.convert()
        self.assertEqual(d.lines[2], '* p less than .05')
        d = Deck(); d.slide('One'); d.table(*self.ROWS); d.box('*Always* check'); d.convert()
        self.assertEqual(d.lines[2], '*Always* check')

    def test_a_note_that_starts_with_the_word_note(self):
        for typed in ('Note. * p < .05', 'Notes: * p < .05', 'NOTE: * p < .05'):
            d = Deck(); d.slide('One'); d.table(*self.ROWS); d.box(typed); d.convert()
            self.assertEqual([x for x in d.lines[1:] if x],
                             ['Table notes. * p less than .05', [list(r) for r in self.ROWS]])
        d = Deck(); d.slide('One'); d.table(*self.ROWS)
        d.box(('Note.', 'i'), ' * p < .05'); d.convert()            # the label in its own run
        self.assertEqual(d.lines[1], 'Table notes. * p less than .05')
        d = Deck(); d.slide('One'); d.table(*self.ROWS)
        d.box(('Note', 'i'), '. * p < .05'); d.convert()            # the period apart from the word
        self.assertEqual(d.lines[1], 'Table notes. * p less than .05')
        d = Deck(); d.slide('One'); d.table(*self.ROWS)
        d.box('Note. Ages are in years'); d.convert()
        self.assertEqual(d.lines[2], 'Note. Ages are in years')

    def test_a_mark_without_a_note_is_flagged(self):
        d = Deck(); d.slide('One'); d.table(('Term', 'Slope'), ('Age', '0.32†')); d.convert()
        self.assertIn('a table cell has a mark (†)', d.report)

    def test_stars_without_a_key_are_a_convention(self):
        d = Deck(); d.slide('One'); d.table(*self.ROWS); d.convert()
        self.assertNotIn('a table cell has a mark', d.report)

    def test_two_tables_each_with_its_note(self):
        d = Deck(); d.slide('One'); second = (('Term', 'Slope'), ('Size', '0.5*'))
        d.table(*self.ROWS); d.box('* estimates')
        d.table(*second); d.box('* predictions'); d.convert()
        self.assertEqual([x for x in d.lines[1:] if x],
                         ['Table notes. * estimates', [list(r) for r in self.ROWS],
                          'Table notes. * predictions', [list(r) for r in second]])

    def test_a_note_two_tables_may_share_stays(self):
        d = Deck(); d.slide('One'); second = (('Term', 'Slope'), ('Size', '0.5*'))
        d.table(*self.ROWS); d.table(*second); d.box('* estimates'); d.convert()
        self.assertEqual(d.lines[-1], '* estimates')
        self.assertIn('may explain more than one table', d.report)

    def test_each_mark_needs_its_own_note(self):
        rows = (('Term', 'Slope'), ('Age', '0.32*'), ('Size', '0.5†'))
        d = Deck(); d.slide('One'); d.table(*rows); d.box('* estimates'); d.convert()
        self.assertIn('a table cell has a mark (†)', d.report)
        d = Deck(); d.slide('One'); d.table(*rows); d.box('* estimates, † predictions'); d.convert()
        self.assertNotIn('a table cell has a mark', d.report)

    def filled_in(self, **settings):
        '''A table with a mark, completed on the next slide, its note under it on both.'''
        d = Deck()
        for size in ('', '0.5*'):
            d.slide('Results'); d.table(('Term', 'Slope'), ('Age', '0.32*'), ('Size', size)); d.box('* p < .05')
        d.convert(**settings)
        self.assertNotIn('that no line on the slide starts with', d.report)
        return [x for x in d.lines if x]

    def test_a_table_filled_in_keeps_its_note(self):
        table = [['Term', 'Slope'], ['Age', '0.32*'], ['Size', '0.5*']]
        note = 'Table notes. * p less than .05'
        self.assertEqual(self.filled_in(),
                         ['Slide 1: Results', 'A table starts here; the full table is on slide 2. '
                          'Columns: Term and Slope. Rows: Size. So far: Age, Slope: 0.32*.',
                          'Slide 2: Results', note,
                          'Added to the table: Size, Slope: 0.5*. The full table:', table])
        self.assertEqual(self.filled_in(BUILD_RANGES=True), ['Slides 1 to 2: Results', note, table])
        self.assertEqual(self.filled_in(SLIDE_HEADINGS=False), ['Results', note, table])


class TableCells(unittest.TestCase):
    '''What a table cell's text looks like on the slide is what is heard: its lines and its spaces.'''
    def cell(self, build):
        d = Deck(); d.slide('One'); t = d.table(('Term', 'Slope'), ('Age', ''))
        build(t.cell(1, 1).text_frame); d.convert()
        return [p.text for p in d.doc.tables[0].cell(1, 1).paragraphs]

    def runs(self, *runs):
        def build(frame):
            for text, how in runs:
                r = frame.paragraphs[0].add_run(); r.text = text
                if how == 'b': r.font.bold = True
                if how == 'sup': r._r.get_or_add_rPr().set('baseline', '30000')
        return self.cell(build)

    def test_each_line_is_its_own_paragraph(self):
        for typed, heard in (('0.32\n-0.15', ['0.32', 'negative 0.15']), ('12\n3', ['12', '3']),
                             ('0.32\n(0.10)', ['0.32', '(0.10)']), ('0.32\v-0.15', ['0.32', 'negative 0.15']),
                             ('Type I error\n\n(False positive)', ['Type I error', '(False positive)'])):
            with self.subTest(typed=typed):
                self.assertEqual(self.cell(lambda f, t=typed: setattr(f, 'text', t)), heard)

    def test_spaces_beside_a_formatted_word(self):
        self.assertEqual(self.runs(('Type ', ''), ('I', 'b'), (' error', '')), ['Type I error'])
        self.assertEqual(self.runs(('in price', ''), (' overall', 'b')), ['in price overall'])

    def test_a_superscript_sign_typed_apart(self):
        def up(*runs):
            def build(frame):
                for text, sup in runs:
                    r = frame.paragraphs[0].add_run(); r.text = text
                    if sup: r._r.get_or_add_rPr().set('baseline', '30000')
            return self.cell(build)
        self.assertEqual(up(('10', 0), ('−', 1), ('6', 1)), ['10 to the power of negative 6'])
        self.assertEqual(up(('Ca', 0), ('2', 1), ('+', 1)), ['Ca2+'])       # a charge, not a power
        self.assertEqual(up(('Cl', 0), ('−', 1)), ['Cl−'])
        self.assertEqual(up(('10', 0), ('−', 1), ('1', 1), ('2', 1)),
                         ['10 to the power of negative 12'])

    def test_a_power_typed_as_a_character(self):
        '''Read as in a sentence, unless the setting leaves powers as typed.'''
        for typed, heard in (('R²', 'R-squared'), ('10⁻¹²', '10 to the power of negative 12'),
                             ('Ca²⁺', 'Ca²⁺')):
            with self.subTest(typed):
                self.assertEqual(self.cell(lambda f, t=typed: setattr(f, 'text', t)), [heard])
        d = Deck(); d.slide('One'); d.table(('Term', 'Fit'), ('Model', 'R²'))
        self.assertEqual(d.convert(SUPERSCRIPTS_AS_WORDS=False).lines[1][1][1], 'R²')

    def test_no_row_splits_over_two_pages(self):
        d = Deck(); d.slide('One'); d.table(('Term', 'Slope'), ('Age', '0.32')); d.convert()
        for row in d.doc.tables[0].rows:
            self.assertIsNotNone(row._tr.find(qn('w:trPr') + '/' + qn('w:cantSplit')))

    def test_a_letter_after_a_power(self):
        self.assertEqual(self.runs(('x', ''), ('2', 'sup'), ('y', '')), ['x squared y'])
        self.assertEqual(self.runs(('10', ''), ('4', 'sup'), (' people', '')), ['10 to the power of 4 people'])


class NumberedSteps(unittest.TestCase):
    def test_numbers_set_on_the_text_box(self):
        '''Numbers that come from the text box's list style, not from each line, starting at 5.'''
        d = Deck(); d.slide('Steps'); box = d.box('Draw a sample')
        box.text_frame.add_paragraph().text = 'Take its mean'
        style = box._element.find('.//' + '{%s}lstStyle' % A)
        level = etree.SubElement(style, '{%s}lvl1pPr' % A)
        etree.SubElement(level, '{%s}buAutoNum' % A, type='arabicPeriod', startAt='5')
        d.convert()
        steps = [p for p in d.doc.paragraphs if p.text in ('Draw a sample', 'Take its mean')]
        self.assertEqual([p.style.name for p in steps], ['List Number'] * 2)
        starts = [x.get(qn('w:val')) for x in
                  d.doc.part.numbering_part.element.iter(qn('w:startOverride'), qn('w:start'))]
        self.assertIn('5', starts)


class UnclearLetters(unittest.TestCase):
    def test_brackets_after_a_letter_stay_an_equation(self):
        '''f(x + 1) could be f of x + 1 or f times it, so it is never put into words.'''
        for typed in ('f(x)', 'f(x+1)', 'f (x)', 'u(x+1)', 'P(A)', 'n(n\u22121)', 'N(0,1)',
                      'log(x)'):
            with self.subTest(typed):
                d = Deck(); d.slide('One'); d.math(RUN % typed, 'Here is '); d.convert()
                self.assertEqual(len(list(d.doc.element.body.iter('{%s}oMath' % M))), 1)
                self.assertNotIn(' times ', ' '.join(d.lines))
        d = Deck(); d.slide('One'); d.math(RUN % '(\u03bc)', 'The mean '); d.convert()
        self.assertEqual(d.lines[1], 'The mean (mu)')


class ChangedFormulas(unittest.TestCase):
    '''A formula that changes only in how it is built (x sub 2, then x squared) isn't a repeat.'''
    SUB = RUN % 'y=' + '<m:sSub><m:e>' + RUN % 'x' + '</m:e><m:sub>' + RUN % '2' + '</m:sub></m:sSub>'
    SUP = SUB.replace('sSub', 'sSup').replace('m:sub>', 'm:sup>')
    HAT = '<m:acc><m:accPr><m:chr m:val="\u0302"/></m:accPr><m:e>' + RUN % 'y' + '</m:e></m:acc>' + RUN % '=a+b+c+d'
    BAR = HAT.replace('\u0302', '\u0304')
    FLAT = RUN % 'a+bn=c+d+e'
    BUILT = '<m:f><m:num>' + RUN % 'a+b' + '</m:num><m:den>' + RUN % 'n' + '</m:den></m:f>' + RUN % '=c+d+e'

    def equations(self, *omaths, **settings):
        d = Deck()
        for x in omaths: d.slide('Same'); d.math(x)
        return d.convert(**settings)

    def test_an_equation(self):
        for ranges in (False, True):
            for first, second in ((self.SUB, self.SUP), (self.HAT, self.BAR), (self.FLAT, self.BUILT)):
                with self.subTest(ranges=ranges, second=second[:40]):
                    d = self.equations(first, second, BUILD_RANGES=ranges)
                    self.assertEqual(len(list(d.doc.element.iter('{%s}oMath' % M))), 2, d.lines)
                    self.assertNotIn('Nothing new on this slide.', d.lines)

    def test_the_same_equation_is_a_repeat(self):
        cut = self.SUP.replace(RUN % 'y=', RUN % 'y' + RUN % '=')      # the same, cut into more runs
        for again in (self.SUP, cut):
            self.assertEqual(self.equations(self.SUP, again).lines[-1], 'Nothing new on this slide.')

    def test_text_and_a_table_cell(self):
        for table in (False, True):
            for positions in (('-25000', '30000'), ('30000', '30000')):
                d = Deck()
                for position in positions:
                    d.slide('Same')
                    frame = (d.table(('Item', 'Value'), ('A', 'x')).cell(1, 1) if table else d.box('Value = x')).text_frame
                    r = frame.paragraphs[0].add_run(); r.text = '2'
                    r._r.get_or_add_rPr().set('baseline', position)
                d.convert()
                self.assertEqual('Nothing new on this slide.' in d.lines, positions[0] == positions[1], d.lines)

    def test_boxes_with_a_power_are_not_made_a_table(self):
        d = Deck(); s = d.slide('One')
        for r, row in enumerate((('Term', 'Count', 'Share'), ('first part', '12', '20'), ('second part', '30', '80'))):
            for c, text in enumerate(row):
                b = s.shapes.add_textbox(Inches(1 + 2.5 * c), Inches(1.5 + r), Inches(2), Inches(0.5))
                b.text_frame.text = text
        p = b.text_frame.paragraphs[0].add_run(); p.text = '2'; p._r.get_or_add_rPr().set('baseline', '30000')
        d.convert(); self.assertFalse(d.doc.tables); self.assertIn('80 squared', ' '.join(d.lines))


class RepeatedTitles(unittest.TestCase):
    '''A slide with the title of the one before it, and what they share.'''
    def test_not_a_build_is_written_in_full(self):
        '''The next slide drops a line and labels the formula: the formula is heard with its labels.'''
        d = Deck()
        d.slide('Spread'); d.box('We need a measure of spread'); d.math(FORMULA)
        d.slide('Spread'); d.math(FORMULA); d.box('The mean goes here'); d.convert()
        self.assertEqual(d.lines, ['Slide 1: Spread', 'We need a measure of spread', 'σ=a+bn',
                                   'Slide 2: Spread', 'σ=a+bn', 'The mean goes here'])

    def test_a_table_and_a_figure_on_both_get_a_line(self):
        d = Deck(); rows = (('Group', 'Mean'), ('Control', '4.2'))
        for only in ('A first line', 'A second line', 'A third line'):
            s = d.slide('Results'); d.table(*rows); d.box(only)
            fig = s.shapes.add_shape(1, Inches(1), Inches(5), Inches(1), Inches(1))
            g = s.shapes.add_group_shape([fig]); describe(g, 'Two bars of equal height.')
            g.shapes.add_picture(png(os.path.join(tempfile.gettempdir(), 'bars.png')), 0, 0)
        d.convert()
        table, again = [list(r) for r in rows], ['Table. The same as on slide 1.', 'Figure. The same as on slide 1.']
        self.assertEqual(d.lines, ['Slide 1: Results', table, 'A first line', 'Figure. Two bars of equal height.',
                                   'Slide 2: Results', again[0], 'A second line', again[1],
                                   'Slide 3: Results', again[0], 'A third line', again[1]])

    def test_a_build_writes_only_what_it_adds(self):
        d = Deck()
        d.slide('Steps'); d.box('One thing')
        d.slide('Steps'); d.box('One thing'); d.box('Another thing')
        d.slide('Steps'); d.box('One thing'); d.box('Another thing'); d.convert()
        self.assertEqual(d.lines, ['Slide 1: Steps', 'One thing', 'Slide 2: Steps', 'Another thing',
                                   'Slide 3: Steps', 'Nothing new on this slide.'])
        d.convert(BUILD_RANGES=True)
        self.assertEqual(d.lines, ['Slides 1 to 3: Steps', 'One thing', 'Another thing'])

    def pictures(self, description, crop=0):
        '''Two slides with one title, one line and one description, on two pictures (or, with crop,
        on one picture and part of it).'''
        d = Deck()
        with tempfile.TemporaryDirectory() as t:
            for k, rgb in enumerate(((200, 0, 0), (200, 0, 0) if crop else (0, 0, 200))):
                s = d.slide('Results'); d.box('One thing')
                image = png(os.path.join(t, f'{k}.png'), rgb=rgb)
                p = s.shapes.add_picture(image, Inches(1), Inches(4))
                p.crop_left = crop * k; describe(p, description)
        return d.convert()

    def test_a_changed_picture_is_not_a_repeat(self):
        for crop in (0, 0.25):
            d = self.pictures('Bars for each group.', crop)
            both = ['One thing', 'Figure. Bars for each group.']
            self.assertEqual(d.lines, ['Slide 1: Results'] + both + ['Slide 2: Results'] + both)
            self.assertIn('slide 2: a different figure from the slide before', d.report)
        d = self.pictures('image.png')
        self.assertEqual(d.lines.count('Figure. image.png'), 2)
        self.assertNotIn('Nothing new', ' '.join(d.lines))

    def test_the_same_picture_is_a_repeat(self):
        d = Deck()
        with tempfile.TemporaryDirectory() as t:
            for k in range(2):
                s = d.slide('Results'); d.box('One thing')
                p = s.shapes.add_picture(png(os.path.join(t, 'a.png')), Inches(1), Inches(4))
                describe(p, 'Bars for each group.')
        d.convert()
        self.assertEqual(d.lines[3:], ['Slide 2: Results', 'Nothing new on this slide.'])

    def test_a_needed_repeat_marked_decorative_is_flagged(self):
        d = Deck()
        d.slide('Quiz'); d.box('What is the mean of 2 and 4?'); d.box('Think, then vote')
        d.slide('Quiz'); mark_decorative(d.box('What is the mean of 2 and 4?'))
        d.box('It is 3'); d.convert()
        self.assertEqual(d.lines[3:], ['Slide 2: Quiz', 'It is 3'])
        self.assertIn('slide 2: text marked decorative as a repeat', d.report)
        self.assertIn('repeats marked decorative: What is the mean of 2 and 4? -> left out',
                      d.report)

    def test_a_build_with_its_repeats_marked_decorative(self):
        d = Deck()
        d.slide('Steps'); d.box('One thing')
        d.slide('Steps'); mark_decorative(d.box('One thing')); d.box('Another thing')
        d.slide('Steps'); mark_decorative(d.box('One thing'))
        mark_decorative(d.box('Another thing')); d.convert()
        self.assertEqual(d.lines, ['Slide 1: Steps', 'One thing', 'Slide 2: Steps', 'Another thing',
                                   'Slide 3: Steps', 'Nothing new on this slide.'])
        self.assertNotIn('text marked decorative as a repeat', d.report)

    def test_a_repeated_picture_marked_decorative(self):
        '''A picture is all the slide has: its heading gets a line. A new picture marked decorative
        isn't a repeat, so nothing is claimed.'''
        for rgb, line in (((200, 0, 0), ['Nothing new on this slide.']), ((0, 0, 200), [])):
            d = Deck()
            with tempfile.TemporaryDirectory() as t:
                for k, color in enumerate(((200, 0, 0), rgb)):
                    s = d.slide('Results')
                    p = s.shapes.add_picture(png(os.path.join(t, f'{k}.png'), rgb=color), Inches(1), Inches(4))
                    describe(p, 'Bars for each group.')
                    if k: mark_decorative(p)
                d.convert()
            self.assertEqual(d.lines[2:], ['Slide 2: Results'] + line)

    def test_a_group_whose_text_changed(self):
        d = Deck()
        for text in ('Before', 'After', 'After'):
            g = d.slide('Results').shapes.add_group_shape(); describe(g, 'Two boxes joined by an arrow.')
            g.shapes.add_textbox(Inches(1), Inches(2), Inches(2), Inches(1)).text_frame.text = text
            g.shapes.add_shape(1, Inches(4), Inches(2), Inches(2), Inches(1))
        d.convert()
        self.assertEqual(d.lines.count('Figure. Two boxes joined by an arrow.'), 2, d.lines)
        self.assertEqual(d.lines[-1], 'Nothing new on this slide.')
        self.assertIn('slide 2: a different figure from the slide before', d.report)

    def test_the_last_description_beside_a_joined_label(self):
        '''Each question's marked answer, a described circle, is read before the next question. The
        last has nothing after it, and its nearest text is a label joined to its question.'''
        d = Deck(); s = d.slide('Battery')
        for q in (1, 2):
            label = d.box(f'Q{q}', x=0.3); label.width = Inches(0.6); d.y -= 0.8
            d.box(f'Question number {q} is here')
            mark = s.shapes.add_shape(9, Inches(0.4), Inches(d.y - 0.2), Inches(0.3), Inches(0.3))
            describe(mark, f'Marked answer: {q}.'); d.y += 0.5
        d.convert()
        self.assertEqual(d.lines[1:], ['Q1. Question number 1 is here', 'Figure. Marked answer: 1.',
                                       'Q2. Question number 2 is here',
                                       'Figure. Marked answer: 2.'])

    def test_a_question_label_after_a_description(self):
        d = Deck(); s = d.slide('Battery'); d.box('Agree or disagree?')
        mark = s.shapes.add_shape(1, Inches(1), Inches(2.4), Inches(0.2), Inches(0.2)); describe(mark, 'Selected, Agree.')
        d.box('Q2'); d.convert()
        self.assertEqual(d.lines[1:], ['Agree or disagree?', 'Figure. Selected, Agree.', 'Q2'])


class TablesUnderTitles(unittest.TestCase):
    EMPTY, FULL = (('Group', 'Mean'), ('Control', '')), (('Group', 'Mean'), ('Control', '4.2'))

    def deck(self, *slides):
        d = Deck()
        for title, rows in slides: d.slide(title); d.table(*rows)
        return d

    def test_the_same_table_under_a_new_title(self):
        for settings in ({}, {'BUILD_RANGES': True}):
            d = self.deck(('Errors', self.FULL), ('Remember', self.FULL)).convert(**settings)
            full = [list(r) for r in self.FULL]
            self.assertEqual([x for x in d.lines if x],
                             ['Slide 1: Errors', full, 'Slide 2: Remember',
                              'Table. The same as on slide 1.'])
        d = self.deck(('Errors', self.FULL), ('Remember', self.FULL)).convert(SLIDE_HEADINGS=False)
        self.assertEqual([x for x in d.lines if x], ['Errors', full, 'Remember', full])

    def test_a_table_seen_earlier_under_the_same_title(self):
        '''A slide between without it: the table is still a line pointing back, with what is new
        beside it. After another title it is written again.'''
        d = Deck(); full = [list(r) for r in self.FULL]
        d.slide('Errors'); d.table(*self.FULL)
        d.slide('Errors'); d.box('A slide between')
        s = d.slide('Errors'); t = d.table(*self.FULL)
        note = s.shapes.add_textbox(Inches(7.1), Inches(2), Inches(1), Inches(0.4))
        note.text_frame.text = '< 0.01'
        d.slide('Other'); d.box('Something else')
        d.slide('Errors'); d.table(*self.FULL); d.convert()
        self.assertEqual([x for x in d.lines if x],
                         ['Slide 1: Errors', full, 'Slide 2: Errors', 'A slide between',
                          'Slide 3: Errors', 'Table. The same as on slide 1, with "less than 0.01" '
                          'beside the row for Control.',
                          'Slide 4: Other', 'Something else', 'Slide 5: Errors', full])

    def test_each_step_says_what_it_adds(self):
        '''Three steps of a table, each beside a line of its own.'''
        d = Deck()
        for only, cells in (('One', ('', '')), ('Two', ('4.2', '')), ('Three', ('4.2', '5.1'))):
            d.slide('Errors'); d.box(only); d.table(('Group', 'Mean'), ('Control', cells[0]), ('Treated', cells[1]))
        d.convert()
        full = [['Group', 'Mean'], ['Control', '4.2'], ['Treated', '5.1']]
        self.assertEqual([x for x in d.lines if x], [
            'Slide 1: Errors', 'One', 'A table starts here; the full table is on slide 3. '
            'Columns: Group and Mean. Rows: Control and Treated.',
            'Slide 2: Errors', 'Two', 'Added to the table: Control, Mean: 4.2.',
            'Slide 3: Errors', 'Three',
            'Added to the table: Treated, Mean: 5.1. The full table:', full])

    def test_a_symbol_beside_a_table_that_is_filled_in(self):
        '''A symbol just under a column belongs to its last cell, in the line for this step of the
        table and in the full table.'''
        d = Deck()
        d.slide('Errors'); t = d.table(*self.FULL)
        d.y = 1.5 + sum(row.height for row in t.rows) / 914400
        box = d.math(RUN % 'μ=4'); box.left, box.width = Inches(4.5), Inches(1.5)
        d.slide('Errors'); d.table(*self.FULL, ('Treated', '5.1')); d.convert()
        self.assertIn('Control, Mean: 4.2, mu equals 4.', d.lines[1])
        self.assertIn([['Group', 'Mean'], ['Control', '4.2, mu equals 4'], ['Treated', '5.1']],
                      d.lines)

    def test_many_values_at_once_are_counted(self):
        d = Deck(); rows = [('Case', 'Rank')] + [(c, '') for c in 'ABCDEFGH']
        d.slide('Ranks'); d.table(*rows)
        d.slide('Ranks'); d.table(rows[0], *((c, str(k)) for k, (c, _) in enumerate(rows[1:], 1)))
        d.convert()
        self.assertIn('Added to the table: 8 values under Rank. The full table:', d.lines)

    def test_a_build_then_a_new_title(self):
        d = self.deck(('Errors', self.EMPTY), ('Errors', self.FULL), ('Remember', self.FULL)).convert(BUILD_RANGES=True)
        full = [list(r) for r in self.FULL]
        self.assertEqual([x for x in d.lines if x],
                         ['Slides 1 to 2: Errors', full, 'Slide 3: Remember',
                          'Table. The same as on slide 2.'])


class TextBoxesLaidOutAsATable(unittest.TestCase):
    ROWS = (('Text', 'Frequency', None), ('What you are going to', '40 times', '(40%)'),
            ('What you are going in', '30 times', '(30%)'), ('What you are guarding', '5 times', '(5%)'))

    def deck(self, rows):
        d = Deck(); s = d.slide('Predictive text')
        for c in range(3):                                      # column by column, as an animation leaves them
            for r, row in enumerate(rows):
                if row[c] is None: continue
                box = s.shapes.add_textbox(Inches(1 + 2.6 * c), Inches(2 + 0.8 * r), Inches(2.5), Inches(0.5))
                box.text_frame.text = row[c]
        return d.convert()

    def test_rows_are_kept_together(self):
        d = self.deck(self.ROWS)
        self.assertEqual(d.lines[1], [['Text', 'Frequency'],         # the asides join their values
                                      ['What you are going to', '40 times (40%)'],
                                      ['What you are going in', '30 times (30%)'],
                                      ['What you are guarding', '5 times (5%)']])
        self.assertIn('its top row marked as headers', d.report)
        self.assertIsNotNone(d.doc.tables[0].rows[0]._tr.find('.//' + qn('w:tblHeader')))

    def test_a_rating_scale_is_not_a_table(self):
        d = self.deck((('Agree', 'Neither', 'Disagree'),) * 3)
        self.assertEqual(len(d.doc.tables), 0)


class Flags(unittest.TestCase):
    def test_a_fill_in_line(self):
        self.assertIn('fill-in line', said('The mean is ____ here')[1])
        self.assertNotIn('fill-in line', said('Use the snake_case name')[1])

    def test_a_link_to_another_slide(self):
        d = Deck(); d.slide('One'); tb = d.box('Check your answer'); d.slide('Two')
        d.box('Done'); tb.click_action.target_slide = d.prs.slides[1]; d.convert()
        self.assertIn('slide 1: "Check your answer" is a link to slide 2', d.report)


class Defaults(unittest.TestCase):
    TYPED = 'Note: the “mean” of 36,803 people'

    def test_punctuation_and_numbers_as_typed(self):
        self.assertEqual(said(self.TYPED)[0], self.TYPED)

    def test_the_reduced_forms_as_options(self):
        text, report = said(self.TYPED, REMOVE_QUOTES=True, COLONS_TO_COMMAS=True, NUMBER_RULE='digits')
        self.assertEqual(text, 'Note, the mean of 36803 people')
        self.assertIn('quote marks removed: “mean” -> mean', report)


if __name__ == '__main__':
    unittest.main()
