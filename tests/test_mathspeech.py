'''Tests for mathspeech.py, the spoken reading of an equation that the Word companion uses for a
symbol or two in a sentence and equations.py drafts for comparison with PowerPoint's: relations,
powers (squared, a negative power), subscripts, a short and a long fraction, a square root, a bar
and a hat, a sum with its limits, Greek letters, plus or minus, and a bar over a subscripted
symbol, each built here as Office Math. The readings follow the guide's equations chapter.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os, sys, unittest
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
import mathspeech

M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
BAR, HAT = '\u0305', '\u0302'


def r(text):
    '''A run of math text.'''
    return f'<m:r><m:t>{text}</m:t></m:r>'


def sup(base, power):
    return f'<m:sSup><m:e>{base}</m:e><m:sup>{power}</m:sup></m:sSup>'


def sub(base, index):
    return f'<m:sSub><m:e>{base}</m:e><m:sub>{index}</m:sub></m:sSub>'


def frac(num, den):
    return f'<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>'


def accent(mark, base):
    return f'<m:acc><m:accPr><m:chr m:val="{mark}"/></m:accPr><m:e>{base}</m:e></m:acc>'


def group(inner):
    '''Something in parentheses, as PowerPoint builds them.'''
    return f'<m:d><m:e>{inner}</m:e></m:d>'


def total(inner):
    '''The sum over i of something.'''
    return ('<m:nary><m:naryPr><m:chr m:val="\u2211"/></m:naryPr>'
            f'<m:sub>{r("i")}</m:sub><m:sup/><m:e>{inner}</m:e></m:nary>')


def speak(inner):
    '''mathspeech's reading of one equation, given its m:oMath element's inner XML.'''
    return mathspeech.speak([etree.fromstring(f'<m:oMath xmlns:m="{M}">{inner}</m:oMath>')])


class ReadingTest(unittest.TestCase):
    def test_readings(self):
        cases = {
            'x equals 5': r('x') + r('=') + r('5'),
            'x squared': sup(r('x'), r('2')),
            '10 to the power of negative 8': sup(r('10'), r('\u22128')),
            'x sub i': sub(r('x'), r('i')),
            'a divided by b': frac(r('a'), r('b')),
            ('a fraction where the numerator is x minus mu '
             'and the denominator is sigma divided by n'):
                frac(r('x') + r('\u2212') + r('\u03bc'), r('\u03c3') + r('/') + r('n')),
            'the square root of n': ('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>'
                                     f'<m:e>{r("n")}</m:e></m:rad>'),
            'x bar': accent(BAR, r('x')),
            'y hat equals 15784 plus 108 times x':
                accent(HAT, r('y')) + r('=') + r('15784') + r('+') + r('108') + r('x'),
            'the sum from i equals 1 to n of x sub i':
                ('<m:nary><m:naryPr><m:chr m:val="\u2211"/></m:naryPr>'
                 f'<m:sub>{r("i")}{r("=")}{r("1")}</m:sub><m:sup>{r("n")}</m:sup>'
                 f'<m:e>{sub(r("x"), r("i"))}</m:e></m:nary>'),
            'beta is not equal to 0': r('\u03b2') + r('\u2260') + r('0'),
            '190 plus or minus 6.5': r('190') + r('\u00b1') + r('6.5'),
            'X is distributed as N of 0, 1': r('X\u223cN(0,1)'),
            'X is distributed as N of mu, sigma squared':
                (r('X\u223cN') + '<m:d><m:e>' + r('\u03bc,') + sup(r('\u03c3'), r('2'))
                 + '</m:e></m:d>'),
            'y is distributed as a times all of b plus c': r('y\u223ca(b+c)'),
            'mu bar sub i': sub(accent(BAR, r('\u03bc')), r('i')),
        }
        for reading, xml in cases.items():
            with self.subTest(reading):
                self.assertEqual(speak(xml), reading)

    def test_where_a_power_a_root_or_a_subscript_ends(self):
        '''Two different equations never get the same words.'''
        root = lambda x: f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{x}</m:e></m:rad>'
        a, b, plus = r('a'), r('b'), r('+')
        cases = {
            'e to the power of a plus b, end of the power, equals c':
                sup(r('e'), a + plus + b) + r('=') + r('c'),
            'e to the power of a plus b': sup(r('e'), a + plus + b),
            'e to the power of a, plus b': sup(r('e'), a) + plus + b,
            'e to the power of a, times b': sup(r('e'), a) + b,
            'the square root of a plus b': root(a + plus + b),
            'the square root of a, plus b': root(a) + plus + b,
            'the square root of a plus b, end of the square root, plus c':
                root(a + plus + b) + plus + r('c'),
            'x sub i plus 1, end of the subscript': sub(r('x'), r('i') + plus + r('1')),
            'x sub i plus 1': sub(r('x'), r('i')) + plus + r('1'),
            'y sub ij': sub(r('y'), r('i') + r('j')),
            'the sum over i of e to the power of i plus 1, end of the power, plus c':
                total(sup(r('e'), r('i') + plus + r('1'))) + plus + r('c'),
        }
        for reading, xml in cases.items():
            with self.subTest(reading): self.assertEqual(speak(xml), reading)

    def test_a_colon_is_a_pause(self):
        self.assertEqual(speak(sub(r('H'), r('0')) + r(':') + r('\u03bc=5')),
                         'H sub 0: mu equals 5')
        self.assertEqual(speak(r('3:1')), '3:1')

    def test_a_group_raised_to_a_power(self):
        square = sup(group(r('a\u2212b')), r('2'))
        cases = {
            'a minus b, all squared': square,
            'a minus b, all squared, plus c': square + r('+c'),
            'a minus b, all cubed': sup(group(r('a\u2212b')), r('3')),
            'a minus b, all to the power of k': sup(group(r('a\u2212b')), r('k')),
            'c times all of a minus b, squared': r('c') + square,
            '1 minus all of a minus b, squared': r('1\u2212') + square,
            'x sub i squared': sup(group(sub(r('x'), r('i'))), r('2')),
            'a divided by b, all squared': sup(group(frac(r('a'), r('b'))), r('2')),
            ('a fraction where the numerator is a minus b, all squared, '
             'and the denominator is c'): frac(square, r('c')),
        }
        for reading, xml in cases.items():
            with self.subTest(reading):
                self.assertEqual(speak(xml), reading)

    def test_a_sum_of_squares_and_the_square_of_a_sum(self):
        self.assertEqual(speak(total(sup(group(r('x\u2212m')), r('2')))),
                         'the sum over i of each x minus m, all squared')
        self.assertEqual(speak(sup(group(total(r('x'))), r('2'))),
                         'the sum over i of x, the whole sum squared')

    def test_a_group_is_marked_only_where_it_matters(self):
        cases = {
            'a(b+c)': 'a times all of b plus c', '(a+b)c': 'all of a plus b, times c',
            'a\u2212(b+c)': 'a minus all of b plus c',
            'a/(b\u00d7c)': 'a divided by all of b times c',
            '\u2212(a+b)': 'negative all of a plus b',
            'a+(b+c)': 'a plus b plus c', 'a=(b+c)': 'a equals b plus c',
            '190\u00b1(1\u00d76.5)': '190 plus or minus 1 times 6.5', 'b(age)': 'b times age',
            # the inner square is said once, though its group is inside another
            '((a+b)c+d)e': 'all of all of a plus b, times c plus d, times e',
        }
        for typed, reading in cases.items():
            with self.subTest(typed):
                self.assertEqual(speak(r(typed)), reading)
        nested = group(sup(group(r('a\u2212b')), r('2')) + r('+c'))
        self.assertEqual(speak(nested + r('d')), 'all of a minus b, all squared, plus c, times d')

    def test_a_number_in_several_runs(self):
        '''A formatting change inside a number splits it; it is still one number.'''
        for runs in (('p&lt;0.', '05'), ('p&lt;0', '.05'), ('p&lt;', '0', '.', '0', '5')):
            self.assertEqual(speak(''.join(map(r, runs))), 'p is less than 0.05')
        self.assertEqual(speak(r('1') + r('2')), '12')
        self.assertEqual(speak(sup(r('10'), r('\u2212') + r('1') + r('2'))),
                         '10 to the power of negative 12')
        self.assertEqual(speak(r('C') + sub(r('1'), r('Yes'))), 'C1 sub Yes')
        self.assertEqual(speak(r('2') + r('x')), '2 times x')

    def test_what_follows_a_percent_sign(self):
        self.assertEqual(speak(r('12%+2%')), '12 percent plus 2 percent')
        self.assertEqual(speak(r('12%\u22122%')), '12 percent minus 2 percent')
        self.assertEqual(speak(r('k!')), 'k factorial')
        self.assertEqual(speak(r('(n\u22121)!')), 'all of n minus 1, factorial')

    def test_scripts_typed_as_characters(self):
        for typed, reading in (('x²', 'x squared'), ('10⁻¹²', '10 to the power of negative 12'),
                               ('σ²+1', 'sigma squared plus 1'), ('β₁x', 'beta sub 1 times x'),
                               ('(a+b)²', 'a plus b, all squared'), ('Ca²⁺', 'Ca 2 plus')):
            with self.subTest(typed):
                self.assertEqual(speak(r(typed)), reading)

    def test_a_probability(self):
        '''P(A) is P of A. The same letter before a sum is multiplied by it.'''
        cases = {
            'P(A)=0.31': 'P of A equals 0.31', 'P(Y=k)': 'P of Y equals k',
            'P(visit|women)=0.44': 'P of visit, given women, equals 0.44',
            'odds(visit|men)': 'odds of visit, given men', 'P(A)P(B)': 'P of A, times P of B',
            '1\u2212P(A)': '1 minus P of A', 'p(p+1)': 'p times all of p plus 1',
            'np(1\u2212p)': 'np times all of 1 minus p', 'p(x)': 'p of x',
            'c(age)': 'c times age', '|x|+1': 'the absolute value of x, plus 1',
        }
        for typed, reading in cases.items():
            with self.subTest(typed):
                self.assertEqual(speak(r(typed)), reading)
        built = group(r('A') + r('|') + r('B'))                 # brackets built by PowerPoint
        self.assertEqual(speak(r('P') + built), 'P of A, given B')
        parts = ('<m:d><m:dPr><m:sepChr m:val="|"/></m:dPr>'
                 f'<m:e>{r("A")}</m:e><m:e>{r("B")}</m:e></m:d>')
        self.assertEqual(speak(r('P') + parts), 'P of A, given B')

    def test_a_log_typed_as_letters(self):
        self.assertEqual(speak(r('log') + r('price')), 'the log of price')
        self.assertEqual(speak(r('log') + frac(r('a'), r('b'))), 'the log of a divided by b')

    def test_what_could_be_a_function_or_a_product(self):
        def unclear(typed):
            return mathspeech.unclear([etree.fromstring(f'<m:oMath xmlns:m="{M}">{r(typed)}'
                                                        '</m:oMath>')])
        self.assertEqual(unclear('f(x)+c(age)'), ['f(x)', 'c(age)'])
        for typed in ('P(A)', 'n(n\u22121)', 'p(y|x)', 'N(0,1)', 'log(x)', '(a+b)'):
            self.assertEqual(unclear(typed), [], typed)


if __name__ == '__main__':
    unittest.main()
