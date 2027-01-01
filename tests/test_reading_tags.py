'''Tests for the tools that work on a reading's tags, on small PDFs built in papers.py: fix_tags.py
corrects headings, running heads and tables from a list, drafts that list, and saves nothing when a
fix fits the wrong number of tags or something is still to check; tagged_to_transcript.py turns
tags into a transcript that build_transcript.py takes; and pdf_audit.py notes what often goes wrong
in a long document and sorts readings by route.

Run from the repository's top folder: python3 -m unittest discover tests
They need the packages in tools/requirements.txt. Those that compare pages also need poppler, and
are skipped without it.'''
import json, os, re, shutil, subprocess, sys, tempfile, unittest
import pdfplumber, pikepdf
from docx import Document

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from papers import Paper

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
POPPLER = unittest.skipUnless(shutil.which('pdftoppm'), 'needs poppler')


def run(tool, *args):
    return subprocess.run([sys.executable, os.path.join(TOOLS, tool), *map(str, args)],
                          capture_output=True, text=True)


def article(path, pages=4):
    '''What Autotag makes of an article: the title a level too low, an author as a heading, the
    sections under them, a running head and page numbers in no tag.'''
    p = Paper(pages, title='')
    p.tag('H2', p.text('Turnout Among Young Voters', size=20))
    p.tag('H3', p.text('Ana B. Reyes and Tom Hale', y=670))
    p.tag('H3', p.text('Method', y=640))
    p.tag('P', p.text('We asked 900 people whether they voted.', y=620))
    p.tag('H4', p.text('Sample', y=600))
    p.tag('P', p.text('They live in three cities.', y=580))
    for n in range(1, pages + 1):
        p.text('Turnout Studies', y=760, page=n); p.text(str(20 + n), x=500, y=30, page=n)
        if n > 1: p.tag('P', p.text(f'Paragraph {n} goes on.', page=n))
    p.tag('H2', p.text('References', y=660, page=pages))
    return p.save(path)


class Files(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(); self.at = lambda n: os.path.join(self.tmp.name, n)

    def tearDown(self): self.tmp.cleanup()

    def fixes(self, *fixes, **top):
        with open(self.at('fixes.json'), 'w') as fh:
            json.dump({'title': 'Turnout', 'lang': 'en-US', 'to_check': [], 'fixes': list(fixes),
                       **top}, fh)
        return self.at('fixes.json')


@POPPLER
class FixTagsTest(Files):
    def fix(self, pdf, fixes, original=None):
        return run('fix_tags.py', 'fix', pdf, fixes, '--original', original or pdf,
                   '-o', self.at('new.pdf'))

    def test_draft_then_fix(self):
        pdf = article(self.at('a.pdf'))
        done = run('fix_tags.py', 'draft', pdf, '-o', self.at('fixes.json'))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        with open(self.at('fixes.json')) as fh: draft = json.load(fh)
        self.assertEqual(draft['title'], 'Turnout Among Young Voters')
        # nothing is made while anything is left to check
        stopped = self.fix(pdf, self.at('fixes.json'))
        self.assertNotEqual(stopped.returncode, 0)
        self.assertFalse(os.path.exists(self.at('new.pdf')))
        draft['to_check'] = []
        with open(self.at('fixes.json'), 'w') as fh: json.dump(draft, fh)
        done = self.fix(pdf, self.at('fixes.json'))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        heads = run('pdf_audit.py', '--headings', self.at('new.pdf')).stdout
        found = [' '.join(x.split()) for x in heads.splitlines()[1:]]
        self.assertEqual(found, ['H1 p1 Turnout Among Young Voters', 'H2 p1 Method',
                                 'H3 p1 Sample', 'H2 p4 References'])
        check = run('pdf_audit.py', '--check', self.at('new.pdf'))
        self.assertIn('nothing flagged', check.stdout)

    def test_a_pdf_of_slides(self):
        p = Paper(2, title='Polls')
        p.tag('Slide', p.tag('H1', p.text('Reading the polls this year'), up=False),
              p.tag('Figure', p.text('', y=500), up=False))
        p.tag('Slide', p.tag('P', p.text('No title here', page=2), up=False),
              p.tag('Formula', p.text('+', y=600, page=2), up=False, alt='equation,'),
              p.tag('Formula', p.text('m = 5', y=560, page=2), up=False, alt='m equals 5'))
        run('fix_tags.py', 'draft', p.save(self.at('a.pdf')), '-o', self.at('fixes.json'))
        with open(self.at('fixes.json')) as fh: draft = json.load(fh)
        asked = ' '.join(draft['to_check'])
        self.assertIn('page 1: figure 1 needs a description', asked)        # not taken for a logo
        self.assertIn('page 2 has no heading', asked)
        made = [(q['page'], q['nth']) for q in draft['fixes'] if q.get('is') == 'Formula']
        self.assertEqual(made, [(2, 1)])

    def test_figures_keep_their_numbers(self):
        p = Paper(3, title='Polls')
        p.tag('H1', p.text('Reading the polls this year'))
        for k in range(3): p.tag('Figure', p.text('', y=500 - 50 * k, page=3))
        pdf = p.save(self.at('a.pdf'))
        run('fix_tags.py', 'draft', pdf, '-o', self.at('fixes.json'))
        with open(self.at('fixes.json')) as fh: draft = json.load(fh)
        for q in draft['fixes']:                        # skip the second, and describe the others
            if q.get('is') == 'Figure' and q['nth'] == 2: q.pop('alt'); q['artifact'] = True
            elif q.get('is') == 'Figure': q['alt'] = f'Figure {q["nth"]}'
        draft['to_check'] = []
        with open(self.at('fixes.json'), 'w') as fh: json.dump(draft, fh)
        done = self.fix(pdf, self.at('fixes.json'))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        listed = run('fix_tags.py', 'list', self.at('new.pdf')).stdout
        self.assertEqual(re.findall(r"ALT: '(Figure \d)'", listed), ['Figure 1', 'Figure 3'])

    def test_skipped_text_is_listed(self):
        p = Paper(title='Polls'); p.tag('H1', p.text('Reading the polls this year'))
        p.tag('P', p.text('A sentence that matters.', y=500))
        done = self.fix(p.save(self.at('a.pdf')), self.fixes(
            {'is': 'P', 'starts': 'A sentence', 'artifact': True}))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn("page 1: 'A sentence that matters.'", done.stdout)
        p = Paper(4, title='Polls'); p.tag('H1', p.text('Reading the polls this year'))
        for k, n in enumerate(('183.5', '196.5', '177', '203', '203')):       # four numbers, not two
            p.tag('P', p.text(n, y=500 - 20 * k))
        for n in range(1, 5): p.tag('P', p.text(str(n + 16), y=20, page=n))   # page numbers
        os.remove(self.at('new.pdf'))
        done = self.fix(p.save(self.at('b.pdf')), self.fixes(
            {'is': 'P', 'matches': r'[\d.]+', 'count': 'any', 'artifact': True}))
        for n in ('183.5', '196.5', '177'): self.assertIn(f"page 1: '{n}'", done.stdout)
        self.assertIn("page 1 (2 times): '203'", done.stdout)
        self.assertIn('page numbers 17 to 20, on pages 1, 2, 3, 4', done.stdout)

    def test_a_long_tag_is_listed_in_full(self):
        p = Paper(); p.tag('Figure', p.text(''), alt='word ' * 30 + 'end')
        pdf = p.save(self.at('a.pdf'))
        self.assertIn('...', run('fix_tags.py', 'list', pdf).stdout)
        self.assertIn('word end', run('fix_tags.py', 'list', pdf, '--full').stdout)

    def test_a_publishers_good_headings_are_kept(self):
        p = Paper(3, title='Online Networks and Health')
        p.tag('H', p.text('Online Networks and Health', size=20))
        for n, (kind, words) in enumerate((('H1', 'ABSTRACT'), ('H1', 'Method'),
                                           ('H2', 'Networks and Health'))):
            p.tag(kind, p.text(words, y=600 - 40 * n, page=2))
        p.tag('P', p.text('Text.', page=3))
        run('fix_tags.py', 'draft', p.save(self.at('a.pdf')), '-o', self.at('fixes.json'))
        with open(self.at('fixes.json')) as fh: fixes = json.load(fh)['fixes']
        self.assertEqual([(q['starts'], q['tag']) for q in fixes if 'starts' in q],
                         [('Online Networks and Health', 'H1'), ('ABSTRACT', 'H2'),
                          ('Method', 'H2'), ('Networks and Health', 'H3')])

    def test_a_chapter_behind_a_publishers_cover(self):
        '''The chapter's title is asked about. A section with the same name as the chapter isn't
        taken for the title, which would make what is above it plain text.'''
        p = Paper(3, title='')
        p.tag('H1', p.text('Research Library Online', size=20))
        p.tag('H1', p.text('How to Plan and Run Good Studies', y=670, size=18))
        for page, y, words in ((2, 700, 'Survey Designs'), (2, 600, 'Learning Objectives'),
                               (3, 700, 'Survey Designs')):
            p.tag('H3', p.text(words, y=y, page=page))
        run('fix_tags.py', 'draft', p.save(self.at('a.pdf')), '-o', self.at('fixes.json'))
        with open(self.at('fixes.json')) as fh: made = json.load(fh)
        self.assertIn("own title is H1 instead: 'Survey Designs'?", made['to_check'][0])
        self.assertEqual([q['tag'] for q in made['fixes'] if q.get('is') == 'H3'], ['H2'] * 3)
        run('fix_tags.py', 'draft', article(self.at('b.pdf')), '-o', self.at('b.json'))
        with open(self.at('b.json')) as fh: self.assertNotIn('cover', fh.read())

    def test_a_label_in_place_of_a_description(self):
        p = Paper(4)
        p.tag('H1', p.text('Turnout Among Young Voters'))
        for page, alt in ((3, 'Figure 2a'), (4, 'A line chart: turnout rises from 40% to 55%.')):
            p.tag('Figure', p.text(' ', page=page), alt=alt)
        run('fix_tags.py', 'draft', p.save(self.at('a.pdf')), '-o', self.at('fixes.json'))
        with open(self.at('fixes.json')) as fh: made = json.load(fh)
        self.assertEqual([q['page'] for q in made['fixes'] if 'alt' in q], [3])
        self.assertIn("which says only 'Figure 2a'", ' '.join(made['to_check']))

    def test_a_cell_over_several_rows_is_right(self):
        p = Paper(2)
        p.tag('H1', p.text('Turnout Among Young Voters'))
        t = p.table([['City', 'Year', 'Voted'], ['North', '2022', '61'], ['2024', '64']])
        drafted = lambda: 'table 1' in run('fix_tags.py', 'draft', p.save(self.at('a.pdf')), '-o',
                                           self.at(f'{len(os.listdir(self.tmp.name))}.json')).stdout
        self.assertTrue(drafted())
        t.K[1].K[0].A = pikepdf.Dictionary(O=pikepdf.Name.Table, RowSpan=2)
        self.assertFalse(drafted())

    def test_a_heading_that_starts_like_one_above_it(self):
        '''"References to power" is right as it is, so the fix for "References" is for the second
        that starts that way.'''
        p = Paper(4, title='Online Networks and Health')
        p.tag('H1', p.text('Online Networks and Health', size=20))
        for y, kind, words in ((600, 'H2', 'Results'), (560, 'H3', 'References to power'),
                               (520, 'H3', 'References')):
            p.tag(kind, p.text(words, y=y, page=4))
        run('fix_tags.py', 'draft', p.save(self.at('a.pdf')), '-o', self.at('fixes.json'))
        with open(self.at('fixes.json')) as fh: fixes = json.load(fh)['fixes']
        self.assertEqual([q for q in fixes if 'starts' in q],
                         [{'is': 'H3', 'page': 4, 'starts': 'References', 'tag': 'H2', 'nth': 2}])

    def test_a_file_with_almost_no_tags_is_refused(self):
        p = Paper(3); p.tag('P', p.text('Tagged.'))
        for n in (2, 3): p.text('Not marked.', page=n, marked=False)
        done = run('fix_tags.py', 'draft', p.save(self.at('a.pdf')), '-o', self.at('fixes.json'))
        self.assertIn('run Acrobat\'s Autotag', done.stderr)
        self.assertFalse(os.path.exists(self.at('fixes.json')))

    def test_a_fix_that_fits_the_wrong_number_saves_nothing(self):
        pdf = article(self.at('a.pdf'))
        done = self.fix(pdf, self.fixes({'is': 'H3', 'tag': 'H2'}))
        self.assertNotEqual(done.returncode, 0)
        self.assertIn('2 tags found', done.stdout + done.stderr)
        self.assertFalse(os.path.exists(self.at('new.pdf')))

    def test_text_that_may_be_part_of_the_reading_is_not_skipped(self):
        p = Paper(3)
        for n in (1, 2, 3):
            p.tag('P', p.text(f'Paragraph {n}.', page=n)); p.text('Journal', y=760, page=n)
        p.text('A sentence Autotag missed.', y=300, page=2)
        done = self.fix(p.save(self.at('a.pdf')), self.fixes({'orphans': True}))
        self.assertNotEqual(done.returncode, 0)
        self.assertIn('A sentence Autotag missed.', done.stdout + done.stderr)
        self.assertFalse(os.path.exists(self.at('new.pdf')))

    def test_repeated_labels_away_from_the_edge_are_not_skipped(self):
        p = Paper(3)
        for n in (1, 2, 3):
            p.tag('P', p.text(f'Paragraph {n}.', page=n))
            p.text('Journal', y=760, page=n); p.text(f'Hypothesis {n}', y=400, page=n)
        pdf = p.save(self.at('a.pdf'))
        said = run('fix_tags.py', 'draft', pdf, '-o', self.at('draft.json')).stdout
        self.assertIn('will be skipped. Is any of this part of the reading? '
                      '\'Journal\' (page 1 and 2 more)', said)
        self.assertIn('page 2: \'Hypothesis 2\' is in no tag', said)
        done = self.fix(pdf, self.fixes({'orphans': True}))
        self.assertIn('Hypothesis 2', done.stderr)
        self.assertFalse(os.path.exists(self.at('new.pdf')))

    def test_a_cover_whose_words_are_in_a_drawing_stops_it(self):
        def cover(drawn):
            p = Paper(2); p.text('Downloaded from a library', y=50, marked=False)
            p.tag('P', p.text('Text.', page=2))
            if drawn:
                fonts = p.pdf.pages[0].Resources.Font
                p.pdf.pages[0].Resources = pikepdf.Dictionary(
                    Font=fonts, XObject=pikepdf.Dictionary(Fm0=p.pdf.make_stream(
                        b'BT /F1 14 Tf 72 600 Td (The title) Tj ET', Type=pikepdf.Name.XObject,
                        Subtype=pikepdf.Name.Form, BBox=pikepdf.Array([0, 0, 612, 792]),
                        Resources=pikepdf.Dictionary(Font=fonts))))
                p.streams[0].append('/Fm0 Do')
            p.save(self.at('a.pdf'))
            with pikepdf.open(self.at('a.pdf'), allow_overwriting_input=True) as pdf:
                del pdf.pages[0].obj['/StructParents']; pdf.save(self.at('a.pdf'))
            return self.fix(self.at('a.pdf'), self.fixes({'whole_page': 1}))
        self.assertIn('part of a drawing', cover(True).stderr)
        self.assertFalse(os.path.exists(self.at('new.pdf')))
        done = cover(False)
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)

    def test_a_lost_minus_sign_stops_it(self):
        for name, words in (('a.pdf', 'A change of -125 votes.'),
                            ('b.pdf', 'A change of 125 votes.')):
            p = Paper(); p.tag('P', p.text(words)); p.save(self.at(name))
        done = self.fix(self.at('b.pdf'), self.fixes({'orphans': True}), self.at('a.pdf'))
        self.assertIn('page 1: lost \'-\'', done.stderr)
        self.assertFalse(os.path.exists(self.at('new.pdf')))

    def test_pieces_of_one_line_in_a_cell_keep_their_order(self):
        p = Paper(); marks = []
        for k in range(8):                      # sizes differ, so the tops of the pieces do too
            y = 600 - 20.5 * k
            marks += [p.text(f'Row {k}', 72, y), p.text('one', 250, y, size=11),
                      p.text('two', 280, y), p.text('three', 330, y, size=10)]
        p.tag('Table', p.tag('TR', p.tag('TD', *marks, up=False), up=False))
        rows = [round(792 - 600 + 20.5 * k + 6, 1) for k in range(7)]
        done = self.fix(p.save(self.at('a.pdf')), self.fixes(
            {'is': 'Table', 'table': {'cols': [200], 'rows': rows}}))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertEqual(run('fix_tags.py', 'list', self.at('new.pdf')).stdout
                         .count("'one two three'"), 8)

    def damaged(self, name, letters, words='We define a flock.'):
        '''A one-page file whose font says that its letters are others: {"i": "x"}.'''
        p = Paper(1); p.tag('P', p.text(words)); p.save(self.at(name))
        with pikepdf.open(self.at(name), allow_overwriting_input=True) as pdf:
            lines = ''.join(f'<{ord(c):02X}> <{ord(letters.get(c, c)):04X}>\n'
                            for c in map(chr, range(32, 127)))
            pdf.pages[0].Resources.Font.F1.ToUnicode = pdf.make_stream(
                ('/CIDInit /ProcSet findresource begin 12 dict begin begincmap\n'
                 '1 begincodespacerange <00> <FF> endcodespacerange\n'
                 f'95 beginbfchar\n{lines}endbfchar endcmap end end').encode())
            pdf.save(self.at(name))
        return self.at(name)

    def test_letters_that_autotag_broke_are_put_back(self):
        good, bad = self.damaged('good.pdf', {}), self.damaged('bad.pdf', {'i': 'x', 'l': 'x'})
        compare = lambda new: run('compare_reading_text.py', good, new).returncode
        self.assertEqual(compare(bad), 1)
        done = self.fix(bad, self.fixes({'orphans': True}), good)
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn('the original\'s are back', done.stdout)
        self.assertEqual(compare(self.at('new.pdf')), 0)

    def test_words_that_cannot_be_put_back_stop_it(self):
        good = self.damaged('good.pdf', {})
        other = self.damaged('other.pdf', {}, words='We define a flood.')
        done = self.fix(other, self.fixes({'orphans': True}), good)
        self.assertNotEqual(done.returncode, 0)
        self.assertIn('page 1: lost', done.stderr)
        self.assertFalse(os.path.exists(self.at('new.pdf')))

    def unnamed(self, name, bullets, says=None, words='A point.'):
        '''A one-page file whose bullets have no character of their own, or the one in says.'''
        p = Paper(1); p.tag('P', p.text('\x7f' * bullets + words)); p.save(self.at(name))
        with pikepdf.open(self.at(name), allow_overwriting_input=True) as pdf:
            if says:
                pdf.pages[0].Resources.Font.F1.ToUnicode = pdf.make_stream(
                    ('/CIDInit /ProcSet findresource begin 12 dict begin begincmap\n'
                     '1 begincodespacerange <00> <FF> endcodespacerange\n'
                     f'1 beginbfchar\n<7F> <{ord(says):04X}>\nendbfchar endcmap end end').encode())
            pdf.save(self.at(name))
        return self.at(name)

    def test_a_guess_at_an_unnamed_character_is_not_damage(self):
        good, guess = self.unnamed('good.pdf', 2), self.unnamed('guess.pdf', 2, '\u2039')
        with pdfplumber.open(good) as pdf: self.assertIn('(cid:', pdf.pages[0].extract_text())
        done = self.fix(guess, self.fixes({'orphans': True}), good)
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn('page 1: 2 read as \u2039', done.stdout)

    def test_other_damage_beside_an_unnamed_character_still_stops_it(self):
        good = self.unnamed('good.pdf', 2)
        for words in ('A paint.', 'A points.', 'A pont.'):         # changed, added, lost
            other = self.unnamed('other.pdf', 2, '\u2039', words)
            done = self.fix(other, self.fixes({'orphans': True}), good)
            self.assertNotEqual(done.returncode, 0, words)
            self.assertIn('page 1: lost', done.stderr)
            self.assertFalse(os.path.exists(self.at('new.pdf')))

    def test_a_sideways_table_is_built_again(self):
        p = Paper(1)
        cells = [['City', 'Voted'], ['North', '61'], ['South', '48']]
        marks = {(i, j): p.text(w, 100 + 30 * i, 100 + 200 * j, sideways=True)
                 for j in (0, 1) for i, w in ((i, r[j]) for i, r in enumerate(cells))}
        # scrambled, as Autotag leaves one: a row for each column
        p.tag('Table', *[p.tag('TR', *[p.tag('TD', marks[i, j], up=False) for i in range(3)],
                               up=False) for j in (0, 1)])
        pdf = p.save(self.at('a.pdf'))
        shown = run('fix_tags.py', 'table', pdf, 1, '--turned').stdout
        how = json.loads(shown.splitlines()[0])
        done = self.fix(pdf, self.fixes({'is': 'Table', 'table': how}))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        run('tagged_to_transcript.py', self.at('new.pdf'), '-o', self.at('t'))
        with open(self.at('t/new.md')) as fh: text = fh.read()
        self.assertIn('| City | Voted |\n| North | 61 |\n| South | 48 |', text)


class TranscriptFromTagsTest(Files):
    def transcript(self, p, *args):
        done = run('tagged_to_transcript.py', p.save(self.at('a.pdf')), '-o', self.at('t'), *args)
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        with open(self.at('t/a.md'), encoding='utf-8') as fh: return fh.read(), done.stdout

    def test_paragraphs_links_and_pages(self):
        p = Paper(2)
        p.tag('H1', p.text('Turnout', size=20))
        link = p.tag('Link', p.text('the data', 190, 660), {'to': 'https://example.org/d'},
                     up=False)
        p.tag('P', p.text('We looked at', 72, 660), link, p.text('of a demo-', 250, 660),
              p.text('graphic survey, a well-', 72, 645),
              p.text('known one. Demographic and well-known', 72, 700, page=2))
        text, _ = self.transcript(p, '--first-page', '102')
        self.assertIn('title: Turnout\nlang: en-US\nfirst page: 102\n', text)
        self.assertIn('# Turnout', text)
        self.assertIn('We looked at [the data](https://example.org/d) of a demographic survey, a '
                      '{p103}well-known one.', text)

    def test_a_space_that_the_next_letter_covers_is_dropped(self):
        # some publishers store "profit- making" and print the m over the space
        p = Paper()
        p.tag('P', p.text('a profit- ', 72, 700), p.text('making firm', 112.7, 700))
        self.assertIn('a profit-making firm', self.transcript(p)[0])

    def test_lists_keep_their_labels(self):
        p = Paper()
        item = lambda label, words, y: p.tag(
            'LI', p.tag('Lbl', p.text(label, 72, y), up=False),
            p.tag('LBody', p.text(words, 100, y), up=False), up=False)
        p.tag('L', item('a)', 'cost', 700), item('b)', 'time', 680))
        p.tag('L', item('1', 'A note.', 640), item('2', 'Another.', 620))
        p.tag('L', item('[12]', 'Reyes (2020).', 580)); p.tag('L', item('\u2022', 'a bullet', 540))
        text, _ = self.transcript(p)
        for line in ('a) cost', 'b) time', '1. A note.', '2. Another.', '[12] Reyes (2020).',
                     '- a bullet'):
            self.assertIn('\n' + line + '\n', text)
        done = run('build_transcript.py', self.at('t/a.md'), '-o', self.at('t'), '--word-only')
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn('[12] Reyes (2020).',
                      [x.text for x in Document(self.at('t/a.docx')).paragraphs])

    def test_a_category_goes_in_front_of_the_rows_under_it(self):
        p = Paper()
        p.table([['Tool', 'Seen'], [('Social media', 2)], ['Wikis', 'High'], ['Blogs', 'Low'],
                 ['Total', '2']])
        text, _ = self.transcript(p)
        self.assertIn('| Tool | Seen |\n| Social media: Wikis | High |\n'
                      '| Social media: Blogs | Low |\n| Total | 2 |', text)

    @POPPLER
    def test_pictures(self):
        p = Paper()
        inline = p.tag('Figure', p.text('?', 200, 700), up=False, alt='shrugging emoticon')
        p.tag('P', p.text('The title', 72, 700), inline, p.text('is a joke.', 230, 700))
        p.tag('Figure', p.text('chart', 72, 500))
        text, said = self.transcript(p)
        self.assertIn('The title (shrugging emoticon) is a joke.', text)
        self.assertIn('![NEEDS A DESCRIPTION](page-1-figure-1.png)', text)
        self.assertTrue(os.path.exists(self.at('t/page-1-figure-1.png')))
        self.assertIn('page 1: a figure with no description', said)

    @POPPLER
    def test_a_figure_that_splits_a_paragraph_goes_after_it(self):
        p = Paper()
        figure = p.tag('Figure', up=False, alt='A flowchart of three steps.', Pg=p.pdf.pages[0].obj,
                       A=pikepdf.Dictionary(O=pikepdf.Name.Layout, BBox=[72, 300, 400, 600]))
        caption = p.tag('Caption', p.text('Figure 1. The steps', y=290), up=False)
        p.tag('P', p.text('We read the remaining', 72, 700), figure, caption,
              p.text('articles twice.', 72, 250))
        text, _ = self.transcript(p)
        self.assertIn('We read the remaining articles twice.\n\n![A flowchart of three steps.]('
                      'page-1-figure-1.png)\n\ncaption: Figure 1. The steps', text)

    def test_a_note_and_two_categories_in_a_table(self):
        p = Paper()
        p.table([['Tool', 'Seen'], [('Online', 2)], [('Social media', 2)], ['Wikis', 'High'],
                 ['0', '0'], [('Note. From a survey.', 2)]])
        text, said = self.transcript(p)
        self.assertIn('| Tool | Seen |\n| Online: Social media: Wikis | High |\n'
                      '| Online: Social media: 0 | 0 |\n\nNote. From a survey.\n', text)
        self.assertIn('or a note? \'Online / Social media\'', said)

    @POPPLER
    def test_what_is_beside_the_words_is_kept(self):
        p = Paper(2)
        p.tag('Figure', p.text('40', 90, 720), p.tag('Caption', p.text('Figure 1. Turnout'),
                                                     up=False), alt='A bar chart.')
        inner = p.tag('L', p.tag('LI', p.tag('LBody', p.text('Inside.', y=640), up=False),
                                 up=False), up=False)
        p.tag('L', p.tag('LI', p.tag('Lbl', p.text('1.', y=660), up=False),
                         p.tag('LBody', p.text('First.', 90, 660), inner, up=False),
                         p.tag('P', p.text('Its second paragraph.', y=620), up=False), up=False))
        table = p.table([['City', 'Voted'], ['North', '61']], y=500)
        source = p.tag('P', p.text('Source: a survey.', y=440), up=False)
        source.P = table; table.K.append(source)
        p.text('Loose words', page=2); p.text('Unmarked', y=600, page=2, marked=False)
        text, said = self.transcript(p)
        self.assertIn('{p1}\n\n![A bar chart.](page-1-figure-1.png)\n\n'
                      'caption: Figure 1. Turnout\n\n1. First.\n\n- Inside.\n\n'
                      'Its second paragraph.', text)
        self.assertIn('| North | 61 |\n\nSource: a survey.', text)
        for line in ('words in a figure, left out, so its description has to give what matters in '
                     'them: \'40\'', 'page 2: in no tag, so it isn\'t here: \'Loose words\'',
                     'page 2: not marked as text, so it isn\'t here: \'Unmarked\''):
            self.assertIn(line, said)

    def test_spaces_and_hyphens_inside_a_line(self):
        # each word placed by a gap, with no space stored, and one stored where none shows
        p = Paper()
        for y, words in ((700, ['pre-', 'and', 'post-tests,', 'a', 'well-', 'known', 'result']),):
            draw = ' '.join(f'({w}) -300' for w in words)
            p.tag('P', self.drawn(p, f'1 0 0 1 72 {y} Tm [{draw}] TJ'))
        p.tag('P', self.drawn(p, '1 0 0 1 72 660 Tm [(profi) ( ) 278 (les)] TJ'))
        text, _ = self.transcript(p)
        self.assertIn('pre- and post-tests, a well-known result', text)
        self.assertIn('\nprofiles\n', text)

    def drawn(self, p, how):
        n = p.numbers[0]; p.numbers[0] += 1
        p.streams[0].append(f'/P <</MCID {n}>> BDC BT /F1 12 Tf {how} ET EMC')
        return 1, n

    def test_words_split_over_a_line(self):
        p = Paper()
        p.tag('P', *[p.text(w, y=700 - 15 * i) for i, w in enumerate(
            ['a demo-', 'graphic of micro-', 'or face-to-', 'face groups, then-', 'AOL.'])])
        text, said = self.transcript(p)
        self.assertIn('a demographic of micro- or face-to-face groups, then-AOL.', text)
        self.assertIn('demo-graphic', said)
        self.assertIn('unless it is one word: micro- or', said)

    @POPPLER
    def test_a_moved_figure_does_not_turn_the_page_back(self):
        p = Paper(2)
        figure = p.tag('Figure', up=False, alt='A flowchart of three steps.', Pg=p.pdf.pages[0].obj,
                       A=pikepdf.Dictionary(O=pikepdf.Name.Layout, BBox=[72, 100, 400, 300]))
        caption = p.tag('Caption', p.text('Figure 1. The steps', y=90), up=False)
        p.tag('P', p.text('We read the remaining', 72, 700), figure, caption,
              p.text('articles twice.', 72, 700, page=2))
        text, _ = self.transcript(p)
        self.assertEqual([text.count('{p1}'), text.count('{p2}')], [1, 1])

    def test_the_word_file(self):
        p = Paper(2)
        p.tag('H1', p.text('Turnout', size=20)); p.tag('P', p.text('One.', y=650))
        p.tag('P', p.text('Two.', page=2)); p.table([['City', 'Voted'], ['North', '61']], page=2)
        self.transcript(p)
        done = run('build_transcript.py', self.at('t/a.md'), '-o', self.at('t'), '--word-only')
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        doc = Document(self.at('t/a.docx'))
        self.assertEqual([x.text for x in doc.paragraphs if x.text.strip()][:3],
                         ['Page 1', 'Turnout', 'One.'])
        self.assertIn('Page 2', ' '.join(x.text for x in doc.paragraphs))
        self.assertEqual([c.text for c in doc.tables[0].rows[1].cells], ['North', '61'])


class AuditOfReadingsTest(Files):
    def check(self, p, **info):
        return run('pdf_audit.py', '--check', p.save(self.at('a.pdf'), **info)).stdout

    def test_language_has_to_be_a_code(self):
        p = Paper(lang='English'); p.tag('P', p.text('Text.'))
        self.assertIn('the document language is "English"', self.check(p))
        p = Paper(lang='en'); p.tag('P', p.text('Text.'))
        self.assertIn('nothing flagged', self.check(p))

    def test_few_headings(self):
        p = Paper(9)
        for n in range(1, 10): p.tag('P', p.text('Text.', page=n))
        self.assertIn('9 pages and no headings', self.check(p))
        # PowerPoint tags a deck's titles its own way
        self.assertNotIn('no headings', self.check(p, Creator='Microsoft PowerPoint'))

    def test_tables(self):
        p = Paper()
        p.table([['City', 'Voted', 'Of'], ['North', '61', '100'], [('South', 2), '48']])
        self.assertNotIn('a table', self.check(p))
        p.table([['City', 'Voted'], ['North', '61', '5']], y=400)
        self.assertIn('p1: a table whose rows have different numbers of cells (2, 3)',
                      self.check(p))
        p = Paper()
        t = p.table([['City', 'Voted'], ['North', '61']])
        for c in t.K[0].K: c.S = pikepdf.Name.TD
        self.assertIn('p1: a table with no header cells', self.check(p))
        t.K[1].K[1].S = pikepdf.Name.TH
        self.assertIn('none in its first row or column', self.check(p))

    def test_a_caption_without_its_tag(self):
        p = Paper()
        p.tag('P', p.text('Table 3. Turnout by city'))
        p.tag('P', p.text('Table 4 shows it.', y=600))
        said = self.check(p)
        self.assertIn('p1: a caption, "Table 3", and no table tag', said)
        self.assertNotIn('"Table 4"', said)

    def test_hidden_hyphens(self):
        p = Paper(); p.tag('P', p.text('A demo\u00adgraphic survey'))
        for _, font in p.pdf.pages[0].Resources.Font.items():   # what each letter stands for
            font.ToUnicode = p.pdf.make_stream(
                b'/CIDInit /ProcSet findresource begin 12 dict begin begincmap\n'
                b'1 begincodespacerange <00> <FF> endcodespacerange\n'
                b'2 beginbfrange <20> <7E> <0020> <AD> <AD> <00AD> endbfrange endcmap end end')
        self.assertIn('hidden (soft) hyphens in the stored text: 1, on p1', self.check(p))

    def test_sideways_text_and_a_scan(self):
        p = Paper(); p.tag('P', p.text('A table printed sideways', 300, 100, sideways=True))
        self.assertIn('text printed sideways: p1', self.check(p))
        p = Paper(); p.picture(); p.tag('P', p.text('Recognized text.'))
        self.assertIn('this looks like a scan', self.check(p))
        self.assertNotIn('scan', self.check(p, Creator='Microsoft PowerPoint'))
        p = Paper(); p.picture(); p.tag('Slide', p.text('A slide.'))     # it doesn't name itself
        self.assertNotIn('scan', self.check(p))

    def test_route(self):
        def route(p, tagged=True, **info):
            return run('pdf_audit.py', '--route', p.save(self.at('a.pdf'), tagged, **info)).stdout
        def paper(size=(612, 792)):
            p = Paper(size=size)
            for k in range(4): p.tag('P', p.text(f'Line {k}.', y=700 - 20 * k))
            return p
        self.assertIn('tagged by its publisher: repair', route(paper()))
        self.assertIn('no tags', route(paper(), False))
        self.assertIn('web page saved as a PDF: replace',
                      route(paper(), False, Creator='Safari'))
        self.assertIn('web page saved as a PDF: replace', route(paper((612, 4000)), False))
        p = paper(); p.picture()
        self.assertIn('scan, with text from an earlier recognition', route(p, False))
        p = Paper(); p.picture()
        self.assertIn('scan, with no text', route(p, False))
        p = paper(); p.tag('Slide', p.text('A slide.'))
        self.assertIn('slides from PowerPoint: ask for the deck first', route(p))
        self.assertIn('slides from another program', route(paper(), Creator='Keynote'))
        p = Paper(2); p.tag('Slide', p.text('A slide.')); p.tag('P', p.text('Another.', page=2))
        self.assertIn('no slide tag on p2: keep the other tags, and tag that page by hand',
                      route(p))
        slides = route(paper((960, 540)), False)
        self.assertIn('are these slides?', slides)
        for size in ((960, 540), (612, 792)):       # after Autotag, which leaves some text out
            p = paper(size); p.text('A title in no tag.', y=750)
            again = route(p)
            self.assertIn('don\'t run Autotag again', again)
            self.assertEqual('guide/slide-pdf.md' in again, size[0] > size[1])
        self.assertIn('If there is none, run Acrobat\'s Autotag', slides)


if __name__ == '__main__':
    unittest.main()
