'''Tests for what the Word companion says of a build: a slide that repeats the one before it and
adds to it. Nothing new may be lost because it looks like a repeat (a second "True"), read under the
wrong heading, or shown only by how it looks (an answer in bold). Also: words crossed out.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os
import sys
import tempfile
import unittest

from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path[:0] = [TOOLS, HERE]
from decks import describe, png  # noqa: E402
from test_companion_listening import Deck  # noqa: E402

SAME = 'the same words as the slide before'
CROSSED = 'crossed out on the slide'


def bullets(deck, title, *lines):
    '''A slide with a bulleted list: lines, or (line, level). Returns its paragraphs.'''
    s = deck.prs.slides.add_slide(deck.prs.slide_layouts[1])
    s.shapes.title.text = title
    frame = s.placeholders[1].text_frame
    for i, line in enumerate(lines):
        text, level = line if isinstance(line, tuple) else (line, 0)
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.text = text; p.level = level
    return frame.paragraphs


def after(deck, heading):
    '''The lines under a slide's heading.'''
    return deck.lines[deck.lines.index(heading) + 1:]


class SecondOnes(unittest.TestCase):
    '''A line that is on the slide more often than on the slide before is new.'''
    ONE = ['A larger sample lowers the standard error.', ('True', 1)]
    TWO = ['A 99% interval is wider than a 95% one.', ('True', 1)]

    def test_a_second_answer(self):
        d = Deck()
        bullets(d, 'True or false', *self.ONE)
        bullets(d, 'True or false', *self.ONE, *self.TWO)
        d.convert()
        self.assertEqual(after(d, 'Slide 2: True or false'),
                         ['A 99% interval is wider than a 95% one.', 'True'])

    def test_a_second_answer_in_a_box_of_its_own(self):
        d = Deck()
        for asked in (1, 2):
            d.slide('Quick check')
            for q in ('Is the median resistant?', 'Is the IQR resistant?')[:asked]:
                d.box(q); d.box('Yes')
        d.convert()
        self.assertEqual(after(d, 'Slide 2: Quick check'), ['Is the IQR resistant?', 'Yes'])

    def test_an_answer_added_under_a_question_already_shown(self):
        d = Deck()
        bullets(d, 'True or false', *self.ONE, self.TWO[0])
        bullets(d, 'True or false', *self.ONE, *self.TWO)
        bullets(d, 'True or false', *self.ONE, *self.TWO, 'The mean is resistant.')
        d.convert()
        self.assertEqual(after(d, 'Slide 2: True or false'),
                         ['A 99% interval is wider than a 95% one.', 'True',
                          'Slide 3: True or false', 'The mean is resistant.'])

    def test_a_second_icon(self):
        with tempfile.TemporaryDirectory() as tmp:
            check = png(os.path.join(tmp, 'check.png'))
            d = Deck()
            for shown in (1, 2):
                s = d.slide('Which are valid?')
                for text in ('Random sample', 'Stratified sample')[:shown]:
                    pic = s.shapes.add_picture(check, Inches(0.3), Inches(d.y), Inches(0.4))
                    describe(pic, 'Check mark: valid')
                    d.box(text)
            d.convert()
        self.assertEqual(after(d, 'Slide 2: Which are valid?'),
                         ['Figure. Check mark: valid', 'Stratified sample'])

    def test_a_repeated_answer_shown_above_the_first(self):
        '''The first of two answers comes second: the new one is on the review list, since the
        companion writes the one that was there.'''
        listed = 'is here again above it'
        q1, q2, false = self.ONE[0], self.TWO[0], ('False', 1)
        d = Deck()
        bullets(d, 'True or false', q1, q2, false)
        bullets(d, 'True or false', q1, false, q2, false)
        d.convert()
        self.assertIn(f'slide 2: "False" was on the slide before, and {listed}', d.report)
        d = Deck()
        bullets(d, 'True or false', q1, false, q2)
        bullets(d, 'True or false', q1, false, q2, false)
        d.convert()
        self.assertNotIn(listed, d.report)
        # the same label under both questions doesn't hide it
        label, deep = ('Answer', 1), ('False', 2)
        for first, flagged in (([q1, label, q2, label, deep], True),
                               ([q1, label, deep, q2, label], False)):
            d = Deck()
            bullets(d, 'True or false', *first)
            bullets(d, 'True or false', q1, label, deep, q2, label, deep)
            d.convert()
            self.assertEqual(listed in d.report, flagged, first)

    def test_the_same_number_of_times_is_still_a_repeat(self):
        d = Deck()
        for _ in range(2): bullets(d, 'True or false', *self.ONE, *self.TWO)
        d.convert()
        self.assertEqual(after(d, 'Slide 2: True or false'), ['Nothing new on this slide.'])


class UnderTheRightHeading(unittest.TestCase):
    '''A new item under a repeated one brings it along.'''
    def test_items_filled_in_under_bullets(self):
        for settings, second in (({}, ['Slide 2: Two designs']), ({'BUILD_RANGES': True}, [])):
            d = Deck()
            bullets(d, 'Two designs', 'Strengths', 'Weaknesses')
            bullets(d, 'Two designs', 'Strengths', ('Fast', 1), 'Weaknesses', ('Costly', 1))
            d.convert(**settings)
            self.assertEqual(d.lines[1:], ['Strengths', 'Weaknesses', *second, 'Strengths', 'Fast',
                                           'Weaknesses', 'Costly'])

    def test_plain_lines_over_two_lists(self):
        '''Headings typed as plain lines in the same box, each with its own bullets.'''
        def plain(paragraphs, *which):
            for i in which:
                ppr = paragraphs[i]._p.get_or_add_pPr()
                ppr.append(ppr.makeelement(qn('a:buNone'), {}))
        d = Deck()
        plain(bullets(d, 'Two designs', 'Strengths', 'Fast', 'Weaknesses', 'Costly'), 0, 2)
        plain(bullets(d, 'Two designs', 'Strengths', 'Fast', 'Cheap to plan', 'Weaknesses',
                      'Costly'), 0, 3)
        d.convert()
        self.assertEqual(after(d, 'Slide 2: Two designs'), ['Strengths', 'Cheap to plan'])

    def test_only_what_is_over_the_new_item(self):
        d = Deck()
        first = ['Strengths', ('Fast', 1), 'Weaknesses', ('Costly', 1)]
        bullets(d, 'Two designs', *first)
        bullets(d, 'Two designs', *first, ('Slow to plan', 1))
        d.convert()
        self.assertEqual(after(d, 'Slide 2: Two designs'), ['Weaknesses', 'Slow to plan'])


class ShownByLook(unittest.TestCase):
    CHOICES = ['Which is resistant to outliers?', 'Mean', 'Median', 'Range']

    def test_an_answer_in_bold_or_in_color_is_listed(self):
        for how in ('bold', 'color', 'underline'):
            d = Deck()
            bullets(d, 'Check', *self.CHOICES)
            font = bullets(d, 'Check', *self.CHOICES)[2].runs[0].font
            if how == 'color': font.color.rgb = RGBColor(0, 128, 0)
            else: setattr(font, how, True)
            d.convert()
            self.assertIn(f'slide 2: {SAME}, with other words bold, underlined or in color',
                          d.report, how)

    def test_steps_put_in_order_are_listed(self):
        d = Deck()
        steps = ['Collect data', 'State a hypothesis', 'Draw a conclusion']
        bullets(d, 'Put these in order', *steps)
        bullets(d, 'Put these in order', steps[1], steps[0], steps[2])
        d.convert()
        self.assertIn(f'slide 2: {SAME}, in another order', d.report)

    def test_what_looks_the_same_is_not_listed(self):
        d = Deck()
        for _ in range(2):
            bullets(d, 'Check', *self.CHOICES)[2].runs[0].font.bold = True
        bullets(d, 'Another title', *self.CHOICES)
        d.convert()
        self.assertNotIn(SAME, d.report)


class CrossedOut(unittest.TestCase):
    def strike(self, tb, run):
        tb.text_frame.paragraphs[0].runs[run]._r.get_or_add_rPr().set('strike', 'sngStrike')

    def test_words_crossed_out_are_listed_once(self):
        d = Deck()
        for more in ([], ['And then?']):
            d.slide('Wording')
            self.strike(d.box('We ', 'accept', ' fail to reject the null.'), 1)
            for line in more: d.box(line)
        d.convert()
        self.assertIn(f'slide 1: {CROSSED}, and read as if it weren\'t: "accept"', d.report)
        self.assertEqual(d.report.count(CROSSED), 1)

    def test_crossed_out_by_a_build(self):
        d = Deck()
        for crossed in (False, True):
            d.slide('Wording')
            box = d.box('We ', 'accept', ' the null.')
            if crossed: self.strike(box, 1); d.box('We fail to reject it.')
        d.convert()
        self.assertIn(f'slide 2: {CROSSED}', d.report)

    def test_in_a_table(self):
        d = Deck(); d.slide('Decisions')
        cell = d.table(['Test', 'Decision'], ['A', 'accept']).cell(1, 1)
        cell.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().set('strike', 'sngStrike')
        d.convert()
        self.assertIn(f'slide 1: {CROSSED}', d.report)


if __name__ == '__main__':
    unittest.main()
