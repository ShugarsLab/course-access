'''Tests for program output that the Word companion makes a table: each value under its own heading,
in output where R leaves blanks, prints a term with a space in it, or prints a very small number.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path[:0] = [TOOLS, HERE]
from test_companion_listening import Deck  # noqa: E402

LAVAAN = ['                   Estimate  Std.Err  z-value  P(>|z|)   Std.lv  Std.all',
          '  visual =~                                                             ',
          '    x1                1.000                               0.900    0.772',
          '    x2                0.554    0.100    5.554    0.000    0.498    0.424']


def converted(*lines, **settings):
    '''The companion of one slide of output, in a code font.'''
    d = Deck(); d.slide('Output')
    box = d.box(lines[0])
    for line in lines[1:]: box.text_frame.add_paragraph().text = line
    for p in box.text_frame.paragraphs:
        for r in p.runs: r.font.name = 'Courier New'
    return d.convert(**settings)


def table(d):
    return next(x for x in d.lines if isinstance(x, list))


class Columns(unittest.TestCase):
    def test_a_fixed_loading_leaves_blanks(self):
        self.assertEqual(table(converted(*LAVAAN)), [
            ['Path', 'Label', 'Estimate', 'Std.Err', 'z-value', 'p-value', 'Std.lv', 'Std.all'],
            ['visual =~ x1', '', '1.000', '', '', '', '0.900', '0.772'],
            ['visual =~ x2', '', '0.554', '0.100', '5.554', '0.000', '0.498', '0.424']])

    def test_without_the_standardized_columns(self):
        rows = table(converted(*[x[:55] for x in LAVAAN]))
        self.assertEqual(rows[1], ['visual =~ x1', '', '1.000', '', '', ''])

    def test_a_term_with_a_space_in_it(self):
        rows = table(converted(
            '                 Df Sum Sq Mean Sq F value  Pr(>F)    ',
            'poly(x, 2)        2  120.5   60.25   12.10 1.2e-05 ***',
            'ns(age, df = 3)   3   30.0   10.00    5.00 0.00300 ** ',
            'Residuals        97  483.0    4.98                    '))
        self.assertEqual(rows[1:], [
            ['poly(x, 2)', '2', '120.5', '60.25', '12.10', '1.2e-05', '***'],
            ['ns(age, df = 3)', '3', '30.0', '10.00', '5.00', '0.00300', '**'],
            ['Residuals', '97', '483.0', '4.98', '', '', '']])

    def test_models_compared(self):
        rows = table(converted('  Res.Df    RSS Df Sum of Sq      F  Pr(>F)  ',
                               '1     98 500.00                             ',
                               '2     97 480.00  1        20 4.0417 0.04716 *'))
        self.assertEqual(rows[1:], [['1', '98', '500.00', '', '', '', '', ''],
                                    ['2', '97', '480.00', '1', '20', '4.0417', '0.04716', '*']])

    def test_a_very_small_r_squared(self):
        d = converted('            Estimate Std. Error t value Pr(>|t|)',
                      '(Intercept)  1.00000    0.10000  10.000   <2e-16 ***',
                      'x            0.00100    0.01000   0.100    0.920    ',
                      'Multiple R-squared:  8.193e-05,\tAdjusted R-squared:  0.01012 ')
        self.assertIn('Multiple R-squared 8.193e-05, adjusted R-squared 0.01012', d.lines)


if __name__ == '__main__':
    unittest.main()
