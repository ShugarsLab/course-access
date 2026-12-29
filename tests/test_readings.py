'''Tests for the tools that make an accessible copy of a reading from its text, on small files built
here: build_transcript.py writes a Word file with real headings, lists, tables, links and notes, or
nothing at all when a line is wrong; draft_transcript.py copies an article out of a saved web page
by its fonts and lists what no rule covers; compare_reading_text.py finds a lost sign, a lost raised
number and a lost sentence; review_sheet.py writes a sheet and matches each reply to its item; and
read_scan.py lists the words two readings of a scan disagree on.

Run from the repository's top folder: python3 -m unittest discover tests
They need the packages in tools/requirements.txt. The PDF is tested only where LibreOffice is
installed, and reading a scan only where Tesseract and poppler are.'''
import copy, json, os, shutil, subprocess, sys, tempfile, unittest
import pikepdf
from docx import Document
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path[:0] = [HERE, TOOLS]
from papers import Paper

OFFICE = shutil.which('soffice') or os.path.exists('/Applications/LibreOffice.app')

READING = '''title: Turnout Among Young Voters
lang: en-US
author: Ana Reyes
first page: 5

# Turnout Among Young Voters

We asked 900 people, from [three cities](https://example.org/c), whether they *voted*.[^1]

## What we asked

(a) whether they voted
(b) why, or why not

- one city was left out

![A bar chart. Turnout rises with age, from 40 to 70 percent.](chart.png 2)

caption: Figure 1. Turnout by age

The survey ran {p6} for a week.

| City | Voted |
| North | 61 |
| South | -48 |

[^1]: Or said they had.
'''


def run(tool, *args):
    return subprocess.run([sys.executable, os.path.join(TOOLS, tool), *map(str, args)],
                          capture_output=True, text=True)


class Files(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        Image.new('RGB', (60, 40), 'gray').save(self.at('chart.png'))

    def tearDown(self): self.tmp.cleanup()

    def at(self, name): return os.path.join(self.tmp.name, name)

    def write(self, name, text):
        with open(self.at(name), 'w', encoding='utf-8') as fh: fh.write(text)
        return self.at(name)


class BuildTranscriptTest(Files):
    def build(self, text, *args):
        return run('build_transcript.py', self.write('r.md', text), '-o', self.at('out'), *args)

    def test_the_word_file(self):
        done = self.build(READING, '--word-only')
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        doc = Document(self.at('out/r.docx'))
        self.assertEqual([(p.style.name, p.text) for p in doc.paragraphs
                          if p.style.name.startswith('Heading')],
                         [('Heading 1', 'Turnout Among Young Voters'),
                          ('Heading 2', 'What we asked')])
        self.assertIn('(Page 6)', ' '.join(p.text for p in doc.paragraphs))
        self.assertEqual([[c.text for c in r.cells] for r in doc.tables[0].rows],
                         [['City', 'Voted'], ['North', '61'], ['South', '-48']])
        self.assertEqual((doc.core_properties.title, doc.core_properties.language),
                         ('Turnout Among Young Voters', 'en-US'))
        body, numbers = doc.element.xml, doc.part.numbering_part.element.xml
        self.assertIn('descr="A bar chart.', body)
        self.assertIn('w:tblHeader', body)
        self.assertIn('w:footnoteReference', body)
        self.assertIn('w:val="(%1)"', numbers)               # lettered lists stay lettered
        self.assertIn('lowerLetter', numbers)
        self.assertIn('https://example.org/c', [r.target_ref for r in doc.part.rels.values()
                                                if r.is_external])

    def test_a_line_it_cannot_take_leaves_no_file(self):
        for old, new, why in (('## What', '### What', 'heading level skipped'),
                              ('![A bar chart. Turnout rises with age, from 40 to 70 percent.]',
                               '![]', 'no description'),
                              ('| North | 61 |', '| North |', 'cells'),
                              ('![A bar chart. Turnout rises with age, from 40 to 70 percent.]',
                               '![NEEDS A DESCRIPTION]', 'no description'),
                              ('[^1]: Or said they had.\n', '', 'note 1'),
                              ('first page: 5\n\n# Turnout', 'first page: 5\n# News: Turnout',
                               'the lines at the top'),
                              ('lang: en-US\n', '', '"lang:"')):
            done = self.build(READING.replace(old, new), '--word-only')
            self.assertNotEqual(done.returncode, 0, new)
            self.assertIn(why, done.stdout + done.stderr)
            self.assertFalse(os.path.exists(self.at('out/r.docx')), new)

    def test_stars_and_missing_values_are_kept(self):
        text = ('title: T\nlang: en\n\n# T\n\n*p < .05, **p < .01. Read *Open*AI and **this**, '
                '5 * 3 * 2.\n\n| City | Voted |\n| --- | --- |\n| - | - |\n')
        self.assertEqual(self.build(text, '--word-only').returncode, 0)
        doc = Document(self.at('out/r.docx'))
        self.assertEqual(doc.paragraphs[1].text,
                         '*p < .05, **p < .01. Read OpenAI and this, 5 * 3 * 2.')
        self.assertEqual([r.text for r in doc.paragraphs[1].runs if r.italic or r.bold],
                         ['Open', 'this'])
        self.assertEqual([[c.text for c in r.cells] for r in doc.tables[0].rows],
                         [['City', 'Voted'], ['-', '-']])

    def test_it_does_not_write_over_a_file(self):
        self.build(READING, '--word-only')
        self.assertNotEqual(self.build(READING, '--word-only').returncode, 0)

    @unittest.skipUnless(OFFICE, 'needs LibreOffice')
    def test_the_pdf_has_every_word_and_passes_the_check(self):
        done = self.build(READING)
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        check = run('pdf_audit.py', '--check', self.at('out/r.pdf'))
        self.assertIn('nothing flagged', check.stdout)
        with pikepdf.open(self.at('out/r.pdf')) as pdf:
            self.assertEqual([p.label for p in pdf.pages], ['5', '6'])
        self.assertNotIn('PAGE', Document(self.at('out/r.docx')).sections[0].footer._element.xml)

    @unittest.skipUnless(OFFICE, 'needs LibreOffice')
    def test_a_printed_page_that_runs_over(self):
        long = 'We asked them about the news they had read that week. ' * 90
        done = self.build(READING.replace('for a week.',
                                          f'for a week. {long}\n\n{{p7}}The end.'))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn('takes more than one page', done.stdout)
        with pikepdf.open(self.at('out/r.pdf')) as pdf: self.assertNotIn('/PageLabels', pdf.Root)
        import pdfplumber
        with pdfplumber.open(self.at('out/r.pdf')) as pdf:
            pages = [p.extract_text() for p in pdf.pages]
        self.assertTrue(pages[-1].startswith('Page 7\nThe end.'), pages[-1][:80])
        self.assertIn('(Page 6) for a week.', pages[1])
        check = run('pdf_audit.py', '--check', self.at('out/r.pdf'))
        self.assertIn('nothing flagged', check.stdout)


class DraftTranscriptTest(Files):
    def test_the_article_is_told_from_the_menu(self):
        p = Paper(size=(612, 3000))
        p.text('SUBSCRIBE NOW', y=2950, size=9); p.text('Who Votes', y=2900, size=24, font='F2')
        p.text('Young people vote less often than', y=2860, size=14)
        p.text('older people do.', y=2842, size=14); p.text('An advertisement', y=2700, size=11)
        pdf = p.save(self.at('web.pdf'), tagged=False)
        self.assertIn('Times-Bold', run('draft_transcript.py', 'fonts', pdf).stdout)
        rules = self.write('rules.json', json.dumps({'rules': [
            {'font': 'Times-Bold', 'role': 'h1'}, {'font': 'Helvetica', 'size': 14, 'role': 'p'},
            {'size': 9, 'role': 'skip'}]}))
        done = run('draft_transcript.py', 'draft', pdf, rules, '-o', self.at('body.md'))
        with open(self.at('body.md'), encoding='utf-8') as fh: text = fh.read()
        self.assertIn('# Who Votes\n\nYoung people vote less often than older people do.', text)
        self.assertNotIn('SUBSCRIBE', text)
        self.assertIn('An advertisement', done.stdout)        # no rule covers it, so it is listed
        self.assertNotIn('SUBSCRIBE', done.stdout)


class CompareReadingTextTest(Files):
    def compare(self, before, after):
        for name, text in (('a', before), ('b', after)):
            doc = Document(); doc.add_paragraph(text); doc.save(self.at(name + '.docx'))
        done = run('compare_reading_text.py', self.at('a.docx'), self.at('b.docx'))
        return done.returncode, done.stdout

    def test_the_same_words_pass(self):
        code, said = self.compare('It\u2019s a \u201cwell-known\u201d result, 5\u201310.',
                                  'It\'s a "well-known" result, 5-10.')
        self.assertEqual(code, 0, said)

    def test_a_lost_sign_number_or_word_is_listed(self):
        for before, after in (('a change of \u2212125 votes', 'a change of 125 votes'),
                              ('10\u2075 votes', '10 votes'), ('did not vote', 'did vote')):
            code, said = self.compare(before, after)
            self.assertEqual(code, 1, before)
            self.assertIn('left out', said)


    def test_two_columns(self):
        p = Paper()
        columns = [['Turnout rose in', 'every city last', 'year, by a lot.'],
                   ['It fell again in', 'the spring, but', 'not in the north.']]
        for c, lines in enumerate(columns):
            for i, line in enumerate(lines): p.text(line, 72 + 250 * c, 700 - 15 * i)
        p.save(self.at('a.pdf'), tagged=False)
        for lost in ('', 'not '):
            doc = Document(); doc.add_paragraph(' '.join(sum(columns, [])).replace(lost, ''))
            doc.save(self.at('b.docx'))
            said = run('compare_reading_text.py', self.at('a.pdf'), self.at('b.docx')).stdout
            self.assertIn(f'{1 if lost else 0} left out, 0 added', said)


class ReviewSheetTest(Files):
    SPEC = {'title': 'Reyes (2020)', 'original': 'Reyes_2020.pdf',
            'copy': 'Reyes_2020_accessible.pdf',
            'first': 'Item 2 is worth a look.',
            'done': 'The article was saved from a website.',
            'text': ['Every word is in the copy.',
                     {'text': 'Page 4 is faint. Is this number 125?', 'picture': 'chart.png',
                      'ask': True}],
            'changed': [{'describes': 'the photo', 'text': 'A bar chart.',
                         'picture': 'chart.png'},
                        'Added the full citation. The original gives only the author.'],
            'errors': ['"Febuary" on page 2.'],
            'structure': ['The headline is the one heading.']}

    def sheet(self, **change):
        items = self.write('items.json', json.dumps({**self.SPEC, **change}))
        return run('review_sheet.py', 'write', items, '-o', self.at('sheet.docx'))

    def replies(self, *lines, edit=None):
        """What read says once the lines are typed under "Your replies"."""
        doc = Document(self.at('sheet.docx'))
        spot = [p.text for p in doc.paragraphs].index('Your replies') + 2
        blank = doc.paragraphs[spot]
        for line in lines: blank.insert_paragraph_before(line)
        if edit:
            next(p for p in doc.paragraphs if p.text.startswith(edit[0])).add_run(edit[1])
        doc.save(self.at('back.docx'))
        done = run('review_sheet.py', 'read', self.at('back.docx'), '--sent',
                   self.at('sheet.docx'), '--json')
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        found = json.loads(done.stdout)
        return {it['n']: it['reply'] for it in found['items']}, found['replies']

    def test_the_sheet(self):
        self.assertEqual(self.sheet().returncode, 0)
        doc = Document(self.at('sheet.docx'))
        text = [p.text for p in doc.paragraphs if p.text.strip()]
        self.assertEqual([p.text for p in doc.paragraphs if p.style.name == 'Heading 2'],
                         ['What was done', 'Is the text complete?', 'Added or changed',
                          'Possible errors, left as printed', 'Your replies', 'Structure'])
        self.assertEqual(text[1],
                         'Item 1 needs an answer before students get this. The rest is a summary: '
                         'reply only if you\u2019d like something changed. Item 2 is worth a look.')
        self.assertIn('1. (needs an answer) Page 4 is faint. Is this number 125?', text)
        here = text.index('Added alt text to 1 figure (item 2).')
        self.assertEqual(text[here + 1], '2. Alt text for the photo: \u201cA bar chart.\u201d')
        self.assertEqual(len(doc.inline_shapes), 2)

    GROUPS = {'text': ['Every word is in the copy.'], 'errors': [],
              'changed': [{'describes': f'chart {n}', 'text': 'A chart.', 'picture': 'chart.png'}
                          for n in (1, 2, 3)] +
                         [{'text': 'Added a reading to each of the 9 equations. Two are below.',
                           'items': ['The mean: x bar.', 'The variance: s squared.']},
                          'Added header rows to 4 tables.']}

    def test_a_line_above_a_group(self):
        done = self.sheet(**self.GROUPS)
        self.assertEqual(done.returncode, 0, done.stderr)
        text = [p.text for p in Document(self.at('sheet.docx')).paragraphs if p.text.strip()]
        here = text.index('Added or changed')
        self.assertEqual(text[here + 1:here + 9],
                         ['Added alt text to 3 figures (items 1 to 3).',
                          '1. Alt text for chart 1: \u201cA chart.\u201d',
                          '2. Alt text for chart 2: \u201cA chart.\u201d',
                          '3. Alt text for chart 3: \u201cA chart.\u201d',
                          'Added a reading to each of the 9 equations. Two are below (items 4 and '
                          '5).', '4. The mean: x bar.', '5. The variance: s squared.',
                          '6. Added header rows to 4 tables.'])
        # the list's own line takes the place of the one the sheet would write
        mine = [{'text': 'Added alt text to the 3 figures, since the PDF has none',
                 'items': self.GROUPS['changed'][:3]}]
        os.remove(self.at('sheet.docx'))
        self.sheet(**{**self.GROUPS, 'changed': mine})
        text = [p.text for p in Document(self.at('sheet.docx')).paragraphs]
        self.assertIn('Added alt text to the 3 figures, since the PDF has none (items 1 to 3).',
                      text)
        self.assertFalse(any(x.startswith('Added alt text to 3') for x in text))

    def test_replies_to_a_group(self):
        self.sheet(**self.GROUPS)
        items, whole = self.replies('1 to 3: shorten these', '4 and 5 are fine')
        self.assertEqual([items[n] for n in range(1, 7)],
                         ['shorten these'] * 3 + ['are fine'] * 2 + [None])
        self.assertEqual(whole, [])
        # typed onto the line above a group: it names no item, and isn't put on the item before it
        items, whole = self.replies(edit=('Added a reading', ' Show me all nine'))
        self.assertEqual(set(items.values()), {None})
        self.assertTrue(any('Show me all nine' in x for x in whole))

    def test_nothing_to_answer(self):
        self.sheet(text=['Every word is in the copy.'], errors=[], first='')
        text = [p.text for p in Document(self.at('sheet.docx')).paragraphs]
        self.assertEqual(text[1], 'This is a summary of what was done. The files are ready to use. '
                                  'If you\u2019d like anything changed, reply below.')
        self.assertNotIn('Possible errors, left as printed', text)

    def test_replies(self):
        self.sheet()
        items, whole = self.replies()
        self.assertEqual((items, whole), ({1: None, 2: None, 3: None, 4: None}, []))
        items, whole = self.replies('Looks good overall', '1: yes, 125', '2, 3: shorten these',
                                    'and use fewer words', '9: what is this?')
        self.assertEqual(items, {1: 'yes, 125', 2: 'shorten these and use fewer words',
                                 3: 'shorten these and use fewer words', 4: None})
        self.assertEqual(whole, ['Looks good overall', '9: what is this?'])
        items, _ = self.replies(edit=('4. ', ' Please fix'))
        self.assertIn('Please fix', items[4])
        said = run('review_sheet.py', 'read', self.at('sheet.docx'), '--sent',
                   self.at('sheet.docx')).stdout
        self.assertIn('NO ANSWER YET', said)
        self.assertIn('isn\'t ready to post', said)

    def test_replies_typed_elsewhere(self):
        self.sheet(); items, whole = self.replies()
        doc = Document(self.at('sheet.docx'))
        item = lambda n: next(p for p in doc.paragraphs if p.text.startswith(f'{n}. '))
        item(3)._p.addnext(copy.deepcopy(doc.paragraphs[-1]._p))        # a line under item 3
        under = doc.paragraphs[[p.text for p in doc.paragraphs].index(item(3).text) + 1]
        under.text = 'Use APA style'
        spot = [p.text for p in doc.paragraphs].index('Your replies') + 2
        run_ = doc.paragraphs[spot].add_run('1: yes, 125')._r           # with Track Changes on
        tracked = OxmlElement('w:ins'); tracked.set(qn('w:id'), '90')
        tracked.set(qn('w:author'), 'Reviewer')
        run_.addprevious(tracked); tracked.append(run_)
        self.comment(doc, item(4), 'Leave this out')
        doc.save(self.at('back.docx'))
        done = run('review_sheet.py', 'read', self.at('back.docx'), '--sent', self.at('sheet.docx'),
                   '--json')
        found = json.loads(done.stdout)
        self.assertEqual({it['n']: it['reply'] for it in found['items']},
                         {1: 'yes, 125', 2: None, 3: '(typed under the item) Use APA style',
                          4: '(a comment) Leave this out'})
        self.assertEqual(found['replies'], [])
        self.assertNotEqual(run('review_sheet.py', 'read', self.at('back.docx')).returncode, 0)

    def comment(self, doc, par, words):
        '''Add a Word comment by hand, since older versions of python-docx can't.'''
        w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        part = Part(PackURI('/word/comments.xml'), 'application/vnd.openxmlformats-officedocument.'
                    'wordprocessingml.comments+xml',
                    f'<w:comments xmlns:w="{w}"><w:comment w:id="0" w:author="Reviewer"><w:p><w:r>'
                    f'<w:t>{words}</w:t></w:r></w:p></w:comment></w:comments>'.encode(),
                    doc.part.package)
        doc.part.relate_to(part, 'http://schemas.openxmlformats.org/officeDocument/2006/'
                                 'relationships/comments')
        mark = OxmlElement('w:commentReference'); mark.set(qn('w:id'), '0')
        par.add_run()._r.append(mark)

    def test_what_a_sheet_needs(self):
        for change, why in (({'text': []}, '"text"'),
                            ({'changed': ['The full citation, under the title.']},
                             'start with what was done'),
                            ({'changed': [{'describes': 'Photo', 'text': 'A chart.'}]},
                             'give the "picture"'),
                            ({'changed': [{'text': 'Added two readings', 'items': []}]},
                             '"items" is empty'),
                            ({'changed': [{'text': 'Two readings', 'items': ['x', 'y']}]},
                             'start with what was done'),
                            ({'errors': [{'text': 'Two typos', 'items': ['x', 'y']}]},
                             'only "changed" can have "items"')):
            done = self.sheet(**change)
            self.assertNotEqual(done.returncode, 0)
            self.assertIn(why, done.stderr)
            self.assertFalse(os.path.exists(self.at('sheet.docx')))


class ReadScanTest(Files):
    def test_doubtful_words(self):
        import read_scan as r
        word = lambda text, sure=95: r.Word(text, sure, (0, 0.5, 0.1, 0.55), 1, 1)
        words = [word('about'), word('175'), word('mg'), word('<i'), word('soil', 20)]
        found = r.doubts(words, ['about', '175', 'mg', '<1', 'soil'],
                         ['about', '125', 'mg', '<1', 'soil'], False)
        self.assertEqual([i for i, *_ in found], [1, 3, 4])

    def test_words_the_draft_does_not_have(self):
        import read_scan as r
        words = [r.Word(x, 95, (0, 0.5, 0.1, 0.55), 1, 1) for x in 'The rate fell by mg'.split()]
        self.assertEqual(r.gaps(words, 'The rate never fell by mg'.split(),
                                'The rate never fell by 125 mg'.split()),
                         [(2, 'never', 'never'), (4, '', '125')])

    def test_words_split_over_a_line(self):
        import read_scan as r
        lines = ['A well-', 'known demo-', 'graphic of pre-', 'and post-war towns']
        words = [r.Word(w, 95, (0, 0.5, 0.1, 0.55), 1, i)
                 for i, line in enumerate(lines) for w in line.split()]
        text, notes = r.draft([words], set(), 17)
        self.assertEqual(text, ['{p17}A wellknown demographic of pre- and post-war towns'])
        self.assertIn('well-known, demo-graphic', notes[0])
        self.assertIn('pre- and', notes[1])

    @unittest.skipUnless(shutil.which('tesseract') and shutil.which('pdftoppm'),
                         'needs Tesseract and poppler')
    def test_a_page_whose_hidden_text_is_wrong(self):
        p = Paper(); p.text('The library lent 125 books in May.', size=16)
        p.save(self.at('page.pdf'), tagged=False)
        subprocess.run(['pdftoppm', '-r', '200', '-png', '-singlefile', self.at('page.pdf'),
                        self.at('page')], check=True)
        Image.open(self.at('page.png')).convert('RGB').save(self.at('scan.pdf'), resolution=200)
        with pikepdf.open(self.at('scan.pdf'), allow_overwriting_input=True) as pdf:
            page = pdf.pages[0]
            page.Resources.Font = pikepdf.Dictionary(F1=pikepdf.Dictionary(
                Type=pikepdf.Name.Font, Subtype=pikepdf.Name.Type1,
                BaseFont=pikepdf.Name.Helvetica))
            page.contents_add(pdf.make_stream(b'BT 3 Tr /F1 16 Tf 72 700 Td '
                                              b'(The library lent 175 books in May.) Tj ET'))
            pdf.save(self.at('scan.pdf'))
        done = run('read_scan.py', self.at('scan.pdf'), '-o', self.at('out'))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        with open(self.at('out/scan.md')) as fh: self.assertIn('lent 125 books', fh.read())
        with open(self.at('out/check.json')) as fh: self.assertIn('175', fh.read())


if __name__ == '__main__':
    unittest.main()
