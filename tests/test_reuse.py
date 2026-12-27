'''Tests for reuse.py: a slide repeated from an earlier deck is "reused", one with words added is
"reused+edited" with those words listed, a rewrite under the same title is "related", anything else
is "new"; the counts of descriptions and decorative flags come from the shipped deck; a picture
with no description that is the same image as one described or marked decorative in the shipped
deck is listed with what it had there; and the CSV.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import contextlib, csv, io, os, subprocess, sys, tempfile, unittest
from pptx import Presentation
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, HERE)
sys.path.insert(0, TOOLS)
import reuse
from decks import describe, mark_decorative, png

REGRESSION = ('A regression line', 'The line that best fits the points predicts y from x. '
              'Its slope says how much y changes when x goes up by one.')
SAMPLING = ('Sampling', 'A sample is drawn from the population. Random sampling gives every '
            'member the same chance of being chosen, so the sample resembles the population.')
SURVEYS = ('Surveys', 'A survey asks the same questions of every respondent, so their answers '
           'can be compared. Question wording shapes the answers people give.')


def deck(path, slides, pictures=()):
    '''A deck of title-and-content slides, each (title, body); pictures: (slide from 0, image file,
    description, decorative).'''
    prs = Presentation()
    made = []
    for title, body in slides:
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = title
        s.placeholders[1].text = body
        made.append(s)
    for k, image, descr, decorative in pictures:
        pic = made[k].shapes.add_picture(image, Inches(6), Inches(5), Inches(1), Inches(1))
        describe(pic, descr)
        if decorative:
            mark_decorative(pic)
    prs.save(path)
    return path


def run(*args):
    '''Run reuse.py; returns the CompletedProcess.'''
    return subprocess.run([sys.executable, os.path.join(TOOLS, 'reuse.py'), *args],
                          capture_output=True, text=True)


class ReuseTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.blue = png(self.path('blue.png'))
        self.orange = png(self.path('orange.png'), rgb=(230, 159, 0))
        self.green = png(self.path('green.png'), rgb=(0, 158, 115))
        self.untouched = deck(self.path('week2.pptx'), [REGRESSION, SAMPLING, SURVEYS],
                              [(0, self.blue, None, False), (1, self.orange, None, False)])
        # As shipped: the chart described, the logo marked decorative.
        self.shipped = deck(self.path('week2_shipped.pptx'), [REGRESSION, SAMPLING, SURVEYS],
                            [(0, self.blue, 'A scatter plot of exam score against hours studied, '
                                            'with a rising line through the points.', False),
                             (1, self.orange, None, True)])

    def tearDown(self):
        self.tmp.cleanup()

    def path(self, name):
        return os.path.join(self.tmp.name, name)

    def rows(self, new_slides, untouched=True):
        new = reuse.slides(deck(self.path('week5.pptx'), new_slides))
        shipped = reuse.slides(self.shipped)
        prior = {'week2_shipped': (reuse.slides(self.untouched) if untouched else shipped, shipped)}
        return reuse.match_slides(new, prior, 0.75)

    def test_statuses(self):
        edited = (REGRESSION[0], REGRESSION[1] + ' Residuals measure the misses.')
        rewrite = (SURVEYS[0], 'A survey asks the same questions of every respondent. '
                               'Online panels recruit volunteers, which changes who answers.')
        brand_new = ('Ethics', 'Informed consent comes before any data are collected.')
        for untouched in (True, False):
            with self.subTest(untouched=untouched):
                rows = self.rows([SAMPLING, edited, rewrite, brand_new], untouched)
                self.assertEqual([r['status'] for r in rows],
                                 ['reused', 'reused+edited', 'related', 'new'])
                self.assertEqual((rows[0]['prior'], rows[0]['orig'], rows[0]['shipped']),
                                 ('week2_shipped', 2, 2))
                self.assertEqual(rows[1]['new_words'], 'measure misses. residuals')
                self.assertEqual(rows[2]['orig'], 3)
                self.assertEqual(rows[3]['prior'], '')

    def test_the_shipped_slide_gives_the_counts(self):
        rows = self.rows([REGRESSION, SAMPLING])
        self.assertEqual((rows[0]['shipped_alts'], rows[0]['shipped_decorative']), (1, 0))
        self.assertEqual((rows[1]['shipped_alts'], rows[1]['shipped_decorative']), (0, 1))

    def test_words_joins_a_split_run(self):
        self.assertEqual(reuse.words('i n the sample'), {'in', 'the', 'sample'})

    def test_pictures_already_remediated(self):
        new = deck(self.path('week5.pptx'), [REGRESSION, SAMPLING, SURVEYS],
                   [(0, self.blue, None, False),               # described in week 2
                    (1, self.orange, 'logo.png', False),       # a file name: decorative in week 2
                    (2, self.green, None, False),              # never seen
                    (2, self.blue, 'A scatter plot with a rising line.', False)])  # described
        found = reuse.match_pictures(new, {'week2_shipped': self.shipped})
        self.assertEqual([(n, deck_name, there) for n, _, deck_name, there, _ in found],
                         [(1, 'week2_shipped', 1), (2, 'week2_shipped', 2)])
        self.assertTrue(found[0][4].startswith('A scatter plot of exam score'))
        self.assertIsNone(found[1][4])

    def test_the_report_and_the_csv(self):
        new = deck(self.path('week5.pptx'), [REGRESSION, ('Ethics', 'Consent first.')],
                   [(0, self.blue, None, False)])
        out = self.path('reuse.csv')
        done = run(new, '--prior', self.untouched, self.shipped, '--csv', out)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('2 slides: 1 reused, 0 reused with edits, 0 related, 1 new', done.stdout)
        self.assertIn('1 picture(s) without a description, already remediated elsewhere',
                      done.stdout)
        self.assertIn('as in week2_shipped slide 1', done.stdout)
        with open(out, newline='', encoding='utf-8') as fh:
            rows = list(csv.DictReader(fh))
        self.assertEqual([r['status'] for r in rows], ['reused', 'new'])

    def test_two_earlier_decks_with_one_file_name(self):
        '''A reused slide is found whichever of the two is named first.'''
        paths = []
        for year, slides in (('2024', [REGRESSION]), ('2025', [SURVEYS])):
            os.mkdir(self.path(year)); paths.append(deck(self.path(f'{year}/week1.pptx'), slides))
        new = deck(self.path('week5.pptx'), [REGRESSION])
        for first, second in (paths, paths[::-1]):
            done = run(new, '--prior', first, '--prior', second)
            self.assertIn('2024/week1 slide 1', done.stdout, done.stderr)
            self.assertIn('1 reused, 0 reused with edits', done.stdout)

    def test_more_than_two_prior_decks_in_one_group_is_an_error(self):
        done = run(self.shipped, '--prior', self.untouched, self.shipped, self.shipped)
        self.assertEqual(done.returncode, 2)
        self.assertIn('--prior takes one or two decks', done.stderr)

    def test_a_deck_with_no_slides_gets_a_message(self):
        empty = self.path('empty.pptx'); Presentation().save(empty)
        for args in ((empty, '--prior', self.shipped), (self.shipped, '--prior', empty)):
            done = run(*args)
            self.assertEqual(done.returncode, 1)
            self.assertNotIn('Traceback', done.stderr); self.assertIn('no slides to compare', done.stderr)


if __name__ == '__main__':
    unittest.main()
