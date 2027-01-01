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
            'y tilde a times all of b plus c': r('y\u223ca(b+c)'),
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
            'np(1\u2212p)': 'n times p times all of 1 minus p', 'p(x)': 'p of x',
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

    def test_where_a_fraction_a_log_or_an_absolute_value_ends(self):
        '''In words where leaving it out would change the math; a comma before an equals sign.'''
        half = frac(r('p+1'), r('2'))
        log = lambda x: f'<m:func><m:fName>{r("log")}</m:fName><m:e>{group(x)}</m:e></m:func>'
        size = lambda x: ('<m:d><m:dPr><m:begChr m:val="|"/><m:endChr m:val="|"/></m:dPr>'
                          f'<m:e>{x}</m:e></m:d>')
        root = ('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>'
                f'<m:e>{r("n")}</m:e></m:rad>')
        whole = 'a fraction where the numerator is p plus 1 and the denominator is 2'
        cases = {
            whole: half,
            whole + ', end of the fraction, minus q': half + r('\u2212q'),
            whole + ', equals 3': half + r('=3'),
            'the square root of n, divided by s': frac(root, r('s')),
            'the log of a plus b': log(r('a+b')),
            'the log of a, plus b': log(r('a')) + r('+b'),
            'the log of a plus b, end of the log, plus c': log(r('a+b')) + r('+c'),
            'the log of a plus b, equals c': log(r('a+b')) + r('=c'),
            'the log of a equals c': r('log(a)=c'),
            'the absolute value of a squared': size(sup(r('a'), r('2'))),
            'the absolute value of a, squared': sup(size(r('a')), r('2')),
            'the absolute value of a minus b, plus c': r('|a\u2212b|+c'),
            'a divided by b, divided by c': frac(r('a'), r('b')) + r('/c'),
            'a divided by all of b divided by c': r('a/') + frac(r('b'), r('c')),
            'a divided by all of b times c, plus d': r('a/(b\u00d7c)+d'),
            'a divided by all of b times c plus d': r('a/(b\u00d7c+d)'),
            'a squared, all squared': sup(group(sup(r('a'), r('2'))), r('2')),
        }
        for reading, xml in cases.items():
            with self.subTest(reading): self.assertEqual(speak(xml), reading)

    def test_two_sums_in_brackets_stay_together(self):
        two = r('[') + total(r('x')) + r('+') + total(r('y')) + r(']')
        self.assertEqual(speak(frac(r('1'), r('n')) + two),
                         '1 divided by n, times all of the sum over i of x plus the sum over i of y')
        self.assertEqual(speak(r('2(') + total(r('x')) + r(')')), '2 times the sum over i of x')

    def test_a_derivative(self):
        cases = {
            'the derivative with respect to x of e to the power of x':
                frac(r('d'), r('dx')) + sup(r('e'), r('x')),
            'the partial derivative with respect to b': frac(r('\u2202'), r('\u2202b')),
            'the derivative of y with respect to x equals 2': frac(r('dy'), r('dx')) + r('=2'),
            'd divided by n': frac(r('d'), r('n')),
        }
        for reading, xml in cases.items():
            with self.subTest(reading): self.assertEqual(speak(xml), reading)

    def test_words_names_and_long_numbers(self):
        cases = {
            'total\u00a0effect=c': 'total effect equals c', 'log\u2212odds=1': 'log-odds equals 1',
            '86.6+(-1.24*30)': '86.6 plus negative 1.24 times 30',
            '\u222b(a+b)dx': 'the integral of all of a plus b, with respect to x',
            'post\u2212pre': 'post minus pre', 'y=mx+b': 'y equals m times x plus b',
            '2x+3': '2 times x plus 3', 'df=2': 'df equals 2', 'n=27,755': 'n equals 27,755',
            'N(50,100)': 'N of 50 and 100', 'k=1,2,3': 'k equals 1, 2, 3',
            'E[X]=1': 'E of X equals 1', 'Var(X)=1': 'Var of X equals 1',
            'b\u2208\u211d': 'b is an element of the real numbers',
            'P(X&gt;1,000)=0.2': 'P of X is greater than 1,000, equals 0.2',
            'log(1,000)': 'the log of 1,000', 'N(1,000, 25)': 'N of 1,000 and 25',
            'log x\u00b2': 'the log of x squared', 'log\u2082x': 'the log base 2 of x',
            'P(A\u222aB)=1': 'P of A union B, equals 1',
            'e(k=1,2)': 'e, where k equals 1, 2', 'y\u223cx': 'y tilde x',
            'y\u223cN(0,1)': 'y is distributed as N of 0, 1',
        }
        for typed, reading in cases.items():
            with self.subTest(typed): self.assertEqual(speak(r(typed)), reading)
        self.assertEqual(speak(r('n=27') + r(',') + r('755')), 'n equals 27,755')
        self.assertEqual(speak(r('P') + sub(r('C'), r('1'))), 'PC sub 1')
        self.assertEqual(speak(sub(r('b'), r('2,j')) + r('x')),
                         'b sub 2, j, end of the subscript, times x')
        self.assertEqual(speak(sup(r('f'), r('\u2032'))), 'f prime')
        self.assertEqual(speak(sub(r('x'), r('ij'))), 'x sub ij')            # indices, not a product

    def test_a_hat_typed_over_a_letter(self):
        hat = f'<m:limUpp><m:e>{r("y")}</m:e><m:lim>{r(HAT)}</m:lim></m:limUpp>'
        self.assertEqual(speak(sub(hat, r('i'))), 'y hat sub i')

    def test_equations_on_lines_of_their_own(self):
        self.assertEqual(speak(f'<m:eqArr><m:e>{r("y=a+c")}</m:e><m:e>{r("z=d")}</m:e></m:eqArr>'),
                         'y equals a plus c; z equals d')

    def test_a_sign_with_no_words_is_listed(self):
        self.assertEqual(mathspeech.unread(speak(r('a\u229eb'))), ['\u229e'])
        self.assertEqual(mathspeech.unread(speak(r('\u03b2+1'))), [])

    def test_a_log_with_a_base(self):
        base = lambda name, n: sub(r(name), r(n))
        self.assertEqual(speak(base('log', '10') + r('(100)=2')), 'the log base 10 of 100 equals 2')
        self.assertEqual(speak(r('lo') + base('g', 'e') + r('(x)')), 'the log base e of x')
        self.assertEqual(speak(r('log') + r('P(A)')), 'the log of P of A')
        for runs in (('log\u20828',), ('log', '\u20828'), ('log', '\u2082', '8'), ('log\u2082', '8')):
            self.assertEqual(speak(''.join(map(r, runs))), 'the log base 2 of 8')

    def test_a_log_typed_as_letters(self):
        self.assertEqual(speak(r('log') + r('price')), 'the log of price')
        self.assertEqual(speak(r('log') + frac(r('a'), r('b'))), 'the log of a divided by b')

    def test_what_could_be_a_function_or_a_product(self):
        def unclear(typed):
            return mathspeech.unclear([etree.fromstring(f'<m:oMath xmlns:m="{M}">{r(typed)}'
                                                        '</m:oMath>')])
        self.assertEqual(unclear('f(x)+c(age)'), ['f(x)', 'c(age)'])
        self.assertEqual(unclear('f(x+1)'), ['f(x+1)'])
        self.assertEqual(unclear('f (x)'), ['f (x)'])
        for typed in ('u(x+1)', 'p(x+1)', 'P(A\u2212B)'): self.assertEqual(unclear(typed), [typed])
        for typed in ('p(p+1)', 'P(A|B)', 'E(X)'): self.assertEqual(unclear(typed), [], typed)
        built = etree.fromstring(f'<m:oMath xmlns:m="{M}">{r("f") + group(r("x"))}</m:oMath>')
        self.assertEqual(mathspeech.unclear([built]), ['f(x)'])
        for typed in ('P(A)', 'n(n\u22121)', 'p(y|x)', 'N(0,1)', 'log(x)', '(a+b)'):
            self.assertEqual(unclear(typed), [], typed)


    def test_a_bar_or_hat_inside_a_subscript(self):
        '''sigma sub x is the standard deviation of x; sigma sub x bar, the standard error.'''
        bar = f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{r("x")}</m:e></m:bar>'
        for index, said in ((accent(BAR, r('x')), 'x bar'), (bar, 'x bar'),
                            (accent(HAT, r('p')), 'p hat'), (sub(r('i'), r('1')), 'i sub 1'),
                            (frac(r('1'), r('2')), '1 divided by 2'), (r('ij'), 'ij')):
            self.assertTrue(speak(sub(r('\u03c3'), index)).startswith(f'sigma sub {said}'),
                            speak(sub(r('\u03c3'), index)))


if __name__ == '__main__':
    unittest.main()
