'''Tests for the tools that make an accessible copy of a reading from its text, on small files built
here: build_transcript.py writes a Word file with real headings, lists, tables, links and notes, or
nothing at all when a line is wrong; draft_transcript.py copies an article out of a saved web page
by its fonts and lists what no rule covers; compare_reading_text.py finds a lost sign, a lost raised
number and a lost sentence; review_sheet.py writes a sheet and matches each reply to its item; and
read_scan.py lists the words two readings of a scan disagree on, and punctuation that can't be
right, and finds a phrase on the scan.

Run from the repository's top folder: python3 -m unittest discover tests
They need the packages in tools/requirements.txt. The PDF is tested only where LibreOffice is
installed, and reading a scan only where Tesseract and poppler are.'''
import collections, contextlib, copy, io, json, os, shutil, subprocess, sys, tempfile, unittest
from unittest import mock

import pikepdf
from docx import Document
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image, ImageDraw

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

    def test_lowered_and_raised_numbers(self):
        text = 'title: T\nlang: en\n\n# T\n\nWritten as H{sub 0}, a lift{sup 1} in {1, 2}.\n'
        self.assertEqual(self.build(text, '--word-only').returncode, 0)
        par = Document(self.at('out/r.docx')).paragraphs[1]
        self.assertEqual(par.text, 'Written as H0, a lift1 in {1, 2}.')
        self.assertEqual([(r.text, bool(r.font.subscript), bool(r.font.superscript))
                          for r in par.runs if r.font.subscript or r.font.superscript],
                         [('0', True, False), ('1', False, True)])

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
    def test_a_table_with_lines(self):
        p = Paper()
        for y, row in ((600, ('Question', 'Null')), (580, ('Does it *work?', 'No effect'))):
            for x, words in zip((80, 230), row): p.text(words, x=x, y=y)
        p.streams[0].append(' '.join(f'72 {y} m 372 {y} l S' for y in (615, 595, 575)) + ' '
                            + ' '.join(f'{x} 575 m {x} 615 l S' for x in (72, 222, 372)))
        p.text('Not in a table', y=400)
        said = run('draft_transcript.py', 'tables', p.save(self.at('t.pdf'), tagged=False)).stdout
        self.assertIn('| Question | Null |\n| Does it \\*work? | No effect |', said)
        self.assertNotIn('Not in a table', said)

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

    def test_a_reply_that_names_its_item_later(self):
        self.sheet()
        items, whole = self.replies('2: fine', 'Please correct 4. No need to note it.',
                                    'Could you shorten item 3 a bit?')
        self.assertEqual((items, whole), (
            {1: None, 2: 'fine', 3: 'Could you shorten item 3 a bit?',
             4: 'Please correct 4. No need to note it.'}, []))
        for line in ('Change 3 to 4', 'Please change 3.5 to 4', 'It took 3 tries',
                     'Please correct 9.', 'Only item 3% of readers'):
            items, whole = self.replies(line)
            self.assertEqual((set(items.values()), whole), ({None}, [line]))

    def test_a_reply_that_names_several_items(self):
        '''A range goes to every item in it. A reply that names items in two places is left to be
        placed by hand, not given to the first.'''
        self.sheet()
        for line, given in (('Shorten items 1 to 3', {1, 2, 3}),
                            ('Please shorten items 3 and 4', {3, 4}),
                            ('Shorten item 3 to 2 sentences', {3}),
                            ('Item 2 to 4 words, please', {2}),
                            ('2 to 4: shorten these', {2, 3, 4}),
                            ('Please shorten items 1-3', set()),
                            ('1-3: shorten these', set()),
                            ('Items 2-4: shorten', set()),
                            ('On 2, fine. On 3, shorter.', set()),
                            ('Keep 3, but remove 4', set()),
                            ('2.5 is correct', set()),
                            ('1 - 3: move these', set()),
                            ('Item 1 to 3: yes', set())):
            items, whole = self.replies(line)
            self.assertEqual({n for n, reply in items.items() if reply}, given, line)
            self.assertEqual(whole, [] if given else [line])
            # after another reply, it isn't taken for more of that one
            items, whole = self.replies('1: yes', line)
            self.assertEqual(items[1], 'yes' if 1 not in given else f'yes {line}', line)
            self.assertEqual(whole, [] if given else [line])

    def test_a_reply_on_the_end_of_the_instructions(self):
        self.sheet()
        items, whole = self.replies(edit=('Type below', '\n2: Please shorten this'))
        self.assertEqual((items[2], whole), ('Please shorten this', []))
        items, whole = self.replies(edit=('Type below', ' Looks good'))
        self.assertEqual(whole, ['Looks good'])

    def test_an_answer_is_needed_even_if_the_sheet_no_longer_says_so(self):
        self.sheet()
        for gone in ('(needs an answer) ', None):
            doc = Document(self.at('sheet.docx'))
            par = next(p for p in doc.paragraphs if p.text.startswith('1. (needs'))
            text = par.text
            for r in list(par.runs): r._r.getparent().remove(r._r)
            par.add_run(text.replace(gone, '') if gone else '')
            doc.save(self.at('back.docx'))
            said = run('review_sheet.py', 'read', self.at('back.docx'), '--sent',
                       self.at('sheet.docx')).stdout
            self.assertIn('isn\'t ready to post', said)
            self.assertIn('NO ANSWER YET' if gone else 'item 1 was deleted, and it needs an answer',
                          said)

    def test_words_typed_into_another_item_may_be_the_answer(self):
        self.sheet()
        read = lambda: run('review_sheet.py', 'read', self.at('back.docx'), '--sent',
                           self.at('sheet.docx')).stdout
        self.replies(edit=('2. ', ' It is blue.'))
        self.assertIn('NO ANSWER YET', read())              # still the instructor's to confirm
        self.assertIn('Words were typed into 2: check whether they answer it', read())
        self.replies('1: yes, 125', edit=('2. ', ' It is blue.'))
        self.assertNotIn('Words were typed', read())
        self.replies()
        self.assertNotIn('Words were typed', read())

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
                         [(2, 'never', 'never', range(2, 3)), (4, '', '125', ())])

    def test_words_split_over_a_line(self):
        import read_scan as r
        lines = ['A well-', 'known demo-', 'graphic of pre-', 'and post-war towns']
        words = [r.Word(w, 95, (0, 0.5, 0.1, 0.55), 1, i)
                 for i, line in enumerate(lines) for w in line.split()]
        text, notes = r.draft([words], set(), 17)
        self.assertEqual(text, ['{p17}A wellknown demographic of pre- and post-war towns'])
        self.assertIn('well-known, demo-graphic', notes[0])
        self.assertIn('pre- and', notes[1])

    def marks(self, *pages, english=True):
        '''The words listed for their punctuation. Each page is a list of paragraphs.'''
        import read_scan as r
        built = [[r.Word(w, 95, (0, 0.5, 0.1, 0.55), k, 1)
                  for k, par in enumerate(page) for w in par.split()] for page in pages]
        return [built[n][i].text for n, i in sorted(r.odd_marks(built, set(), english))]

    def test_punctuation_that_cannot_be_right(self):
        for text, odd in (('a threat to face, The person', 'face,'),
                          ('face-work often. relies on it', 'often.'),
                          ('that comes into .play which', '.play'),
                          ('to counteract “incidents’ and other events', '“incidents’'),
                          ('at once, this ‘provides him with a way', '‘provides'),
                          ('his social] relationship with others', 'social]'),
                          ('a grant (No. 702 for a study', '(No.')):
            self.assertEqual(self.marks([text]), [odd], text)

    def test_punctuation_that_is_right(self):
        for text in ('He said, “The person is ‘in face,’” and left.',
                     'the others’ face (or his own)',
                     'See Smith et al. (2014), vol. 2, ed. by H. Lee.',
                     'a) one reason, b) another', 'the site (https://example.org/a,b), then',
                     'by Dr. boyd, e.g. in the U.S. and at doi:10.1/x', 'the ‘90s, ‘til then'):
            self.assertEqual(self.marks([text]), [], text)

    def test_a_quotation_over_two_pages(self):
        first, then = 'He said, “it is one', 'and the same,” and left.'
        self.assertEqual(self.marks([first], [then]), [])
        self.assertEqual(self.marks([first], ['and left.']), ['“it'])

    def test_capitals_after_commas_only_in_english(self):
        self.assertEqual(self.marks(['das Haus, In dem'], english=False), [])

    def test_finding_a_phrase(self):
        import read_scan as r
        words = [r.Word(w, 95, (0, 0.5, 0.1, 0.55), 1, 1) for w in
                 'and so on, or when he sees a way of learn- ing that he sees'.split()]
        self.assertEqual(r.find(words, 'so on, er when he')[0], [(1, 6)])
        self.assertEqual(r.find(words, 'way of learning that')[0], [(8, 13)])
        self.assertEqual(r.find(words, 'he sees')[0], [(5, 7), (13, 15)])
        self.assertEqual(r.find(words, 'nothing like any of this')[0], [])

    def test_marks_beside_the_text(self):
        '''A shadow's marks go. A note's number, a table's last column and a number's sign stay.'''
        import read_scan as r
        words, kept, marks = self.beside(('0.301', 12, 5, 0.85), ('21.', 90, 4, 0.1),
                                         ('gre', 31, 3, 0.85), ('|', 95, 2, 0.85),
                                         ('7', 14, 1, 0.12), ('-', 90, 0, 0.82),
                                         ('20', 90, 0, 0.85))
        self.assertEqual(sorted(w.text for _, w in marks), ['7', 'gre', '|'])
        self.assertEqual(len(kept), 28)
        self.assertTrue({'0.301', '21.', '-', '20'} <= {w.text for w in kept})
        self.assertEqual(r.tidy(words[:6]), (words[:6], []))            # too few lines to tell

    def beside(self, *more):
        '''Six lines of text, with more: (a word, how sure, its line, its left edge). Returns the
        words, those that tidy keeps, and the marks it leaves out.'''
        import read_scan as r
        words, line = [], 0
        for text in ('people often meet here', 'before going anywhere else',
                     'because nobody asks why', 'though many have wondered',
                     'about what happens later', 'when everyone goes home'):
            for k, w in enumerate(text.split()):
                box = 0.2 + 0.15 * k, 0.1 + 0.05 * line, 0.33 + 0.15 * k, 0.13 + 0.05 * line
                words.append(r.Word(w, 95, box, (1, 1), (1, 1, line)))
            line += 1
        for text, sure, k, left in more:
            box = left, 0.1 + 0.05 * k, left + 0.02, 0.13 + 0.05 * k
            words.append(r.Word(text, sure, box, (1, 1), (1, 1, k)))
        words.sort(key=lambda w: (w.line, w.box[0]))
        return (words, *r.tidy(words))

    def test_a_word_left_out_beside_the_text_is_listed(self):
        '''A number, or a word this scan has elsewhere, that either reading left out.'''
        import read_scan as r
        _, kept, marks = self.beside(('gre', 31, 3, 0.85), ('7', 14, 1, 0.12))
        _, _, others = self.beside(('home', 25, 2, 0.85), ('zq', 25, 4, 0.85), ('1', 9, 1, 0.12))
        found = r.lost(kept, marks, others, {'home', 'when'})
        self.assertEqual([(i, one, two) for i, _, one, two in found],
                         [(4, '7', '1'), (12, '', 'home')])

    def test_a_tilted_page_is_straightened(self):
        import read_scan as r
        with Image.new('L', (1200, 1600), 255) as page:
            for y in range(200, 1400, 50): page.paste(0, (150, y, 1050, y + 18))
            page.save(self.at('level.png'))
            page.rotate(1.5, fillcolor=255).save(self.at('tilted.png'))
        self.assertEqual(r.tilt(self.at('level.png')), 0)
        self.assertAlmostEqual(r.tilt(self.at('tilted.png')), -1.5, delta=0.15)
        with mock.patch.object(r, 'tesseract', lambda *_: []):       # its words don't matter here
            r.straight([self.at('tilted.png')], 'eng')
        self.assertAlmostEqual(r.tilt(self.at('tilted.png')), 0, delta=0.15)

    @unittest.skipUnless(shutil.which('tesseract'), 'needs Tesseract')
    def test_sloping_lines_are_not_a_tilt(self):
        '''A page that reads worse once it is turned is left as it was.'''
        import read_scan as r
        p = Paper()
        for k in range(8):
            p.text('The library lent more books in May than in June.', x=72, y=700 - 24 * k,
                   size=14)
        p.save(self.at('page.pdf'), tagged=False)
        subprocess.run(['pdftoppm', '-r', '300', '-gray', '-png', '-singlefile',
                        self.at('page.pdf'), self.at('page')], check=True)
        with Image.open(self.at('page.png')) as im: page = im.convert('L')
        draw = ImageDraw.Draw(page)
        for y in range(1500, 2700, 100): draw.line((300, y, 2200, y - 266), fill=0, width=8)
        page.save(self.at('page.png'))
        self.assertLess(r.tilt(self.at('page.png')), -5)
        words, other = r.straight([self.at('page.png')], 'eng')
        self.assertEqual(sum(w.text == 'library' for w in words), 8)
        self.assertIsNotNone(other)

    def test_a_word_that_reads_differently_at_another_angle(self):
        import read_scan as r
        some = lambda text, sure: [r.Word(w, sure, (0, 0.5, 0.1, 0.55), 1, 1)
                                   for w in text.split()]
        known = collections.Counter(2 * 'it is only a shift ing small part'.split() + ['tate'])
        def ask(one, two, listed=(), sure=85):
            return [(i, ' '.join(w.text for w in there), none) for i, there, none in
                    r.other_angle(some(one, 85), some(two, sure), listed, known)]
        self.assertEqual(ask('it ts only', 'it is only'), [(1, 'is', False)])
        self.assertEqual(ask('it ts only', 'it is only', {1}), [])
        self.assertEqual(ask('it is only', 'it 1s only'), [])
        self.assertEqual(ask('it is only', 'it as only', sure=96), [(1, 'as', False)])
        self.assertEqual(ask('a small part', 'a Small part'), [])
        self.assertEqual(ask('a shift ing', 'a shift- ing'), [(1, 'shift-', False)])
        # the scan has "tate" once, and this is that one
        self.assertEqual(ask('a tate', 'a rate'), [(1, 'rate', False)])
        self.assertEqual(ask('only', 'seven more things'), [(0, 'seven more things', False)])
        self.assertEqual(ask('it is a part', 'it is not only a part'), [(2, 'not only', True)])
        self.assertEqual(ask('it is a part', 'it is . a part'), [])
        self.assertEqual(ask('a part', 'a part is only small'), [(2, 'is only small', True)])

    def test_where_words_at_the_other_angle_are(self):
        '''Their boxes are put where the same words are on the page that was kept.'''
        import read_scan as r
        with Image.new('L', (1000, 2000), 255) as page:
            page.paste(0, (100, 300, 200, 330)); page.save(self.at('page.png'))
            page.rotate(4, fillcolor=255).save(self.at('turned.png'))
        def spot(name):
            with Image.open(self.at(name)) as im:
                a, b, c, d = im.point(lambda v: 255 - v).getbbox()
            return a / 1000, b / 2000, c / 1000, d / 2000
        [w] = r.moved([r.Word('x', 95, spot('page.png'), 1, 1)], 4, (1000, 2000))
        for a, b in zip(r.middle(w), r.middle(r.Word('x', 95, spot('turned.png'), 1, 1))):
            self.assertAlmostEqual(a, b, delta=0.002)

    @unittest.skipUnless(shutil.which('tesseract') and shutil.which('pdftoppm'),
                         'needs Tesseract and poppler')
    def test_the_other_angles_words_go_on_the_list(self):
        import read_scan as r
        p = Paper(); p.text('The library lent more books in May.', size=16)
        p.save(self.at('page.pdf'), tagged=False)

        def straight(images, lang):
            words = r.tesseract(images[0], lang)
            other = [w._replace(text='more') if w.text == 'lent' else w for w in words]
            return words, other[:5] + [other[5]._replace(text='never')] + other[5:]

        args = ['read_scan.py', self.at('page.pdf'), '-o', self.at('out')]
        with mock.patch.object(r, 'straight', straight), mock.patch.object(sys, 'argv', args), \
                contextlib.redirect_stdout(io.StringIO()), \
                contextlib.redirect_stderr(io.StringIO()): r.main()
        with open(self.at('out/check.json'), encoding='utf-8') as fh: found = json.load(fh)
        self.assertEqual([(x['draft'], x['why']) for x in found],
                         [('lent', ['at another angle: more']),
                          ('', ['not in the draft; at another angle: never'])])

    def test_a_sign_or_a_hyphen_that_one_reading_lost(self):
        import read_scan as r
        some = lambda text: [r.Word(w, 95, (0, 0.5, 0.1, 0.55), 1, 1) for w in text.split()]
        for one, two in (('15', '+15'), ('15', '\u226415'), ('\u221215', '15'), ('im', 'im-')):
            [(_, _, again, _)] = r.doubts(some(f'is {one} now'), ['is', two, 'now'], None, False)
            self.assertEqual(again, two)
        self.assertEqual(r.doubts(some('\u201cis \u221215, now'), ['"is', '-15', 'now.'], None,
                                  False), [])
        self.assertEqual(r.gaps(some('is 15 now'), 'is - 15 now'.split(), None),
                         [(1, '-', None, range(1, 2))])

    def test_a_short_line_that_both_readings_skipped(self):
        import read_scan as r
        line = lambda n, text, sure=95: [
            r.Word(w, sure, (0.1 + 0.1 * k, 0.1 * n, 0.18 + 0.1 * k, 0.1 * n + 0.03), 1, n)
            for k, w in enumerate(text.split())]
        words = line(1, 'The first line is') + line(5, 'and the last one')
        third = lambda *more: words[:4] + sum(more, []) + words[4:]
        found = r.skipped(words, words, third(line(2, 'Yes'), line(3, '-15'), line(4, 'gr', 40)))
        self.assertEqual([said for *_, said in found], ['Yes', '-15'])
        found = r.skipped(words, words, third(line(3, '\u2014 15', 52)))
        self.assertEqual([said for *_, said in found], ['\u2014 15'])
        found = r.skipped(words, words, third(line(3, 'oo 15 =s', 52)))         # a picture's specks
        self.assertEqual(found, [])

    def test_the_picture_shows_the_missing_words(self):
        import read_scan as r
        words = [r.Word(w, 95, (0.1, y, 0.2, y + 0.03), 1, y) for w, y in
                 (('here', 0.1), ('No', 0.8))]
        self.assertEqual(r.around(words[:1], 1), words[0].box)
        again = [words[1]._replace(box=words[0].box), *words]        # "No" is there twice
        [(_, _, _, where)] = r.gaps(again[:2], [w.text for w in again], None)
        self.assertEqual(r.span([again[k] for k in where]), words[1].box)

    def test_a_line_that_both_readings_skipped(self):
        import read_scan as r
        lines = ['The first line is', 'the second line was', 'and the third one']
        third = [r.Word(w, 95, (0.1 + 0.1 * k, 0.1 + 0.1 * n, 0.18 + 0.1 * k, 0.13 + 0.1 * n), 1, n)
                 for n, line in enumerate(lines) for k, w in enumerate(line.split())]
        words = third[:4] + third[8:]
        [(at, box, said)] = r.skipped(words, words, third)
        self.assertEqual((at, said), (4, lines[1]))
        self.assertEqual([round(x, 2) for x in box], [0.1, 0.2, 0.48, 0.23])
        self.assertEqual(r.skipped(words, third, third), [])        # the second reading has it
        tall = r.Word('stretched', 90, (0.1, 0.1, 0.5, 0.25), 1, 0)     # by a pen's underline
        self.assertEqual(len(r.skipped(words, words + [tall], third)), 1)
        specks = [w._replace(sure=20) for w in third]
        self.assertEqual(r.skipped(words, words, specks), [])

    def test_a_line_in_the_wrong_order(self):
        import read_scan as r
        lines = [['the', 'first', 'line'], ['the', 'last', 'line'], ['a', 'middle', 'line']]
        words = [r.Word(w, 95, (0.1 + 0.2 * k, y, 0.25 + 0.2 * k, y + 0.03), 1, y)
                 for line, y in zip(lines, (0.1, 0.8, 0.4)) for k, w in enumerate(line)]
        self.assertEqual(r.jumps(words, set()), [('the last line', 'a middle line')])
        self.assertEqual(r.jumps(words[:6], set()), [])
        beside = [w._replace(box=(w.box[0] + 0.7, *w.box[1:])) if w.line == 0.4 else w
                  for w in words]                                       # a second column
        self.assertEqual(r.jumps(beside, set()), [])

    def test_hidden_text_that_is_gibberish(self):
        import read_scan as r
        said = 'people often meet here before going anywhere else because nobody asks'.split() * 4
        words = [r.Word(w, 95, (0, 0.5, 0.1, 0.55), 1, 1) for w in said]
        self.assertFalse(r.gibberish(words, [w + ',' for w in said[:9]]))
        self.assertTrue(r.gibberish(words, 'zz oo =ti vFi ztiiti meet'.split()))
        self.assertFalse(r.gibberish(words[:8], ['zz']))                # too few words to tell

    def test_a_notes_number_is_not_a_page_number(self):
        import read_scan as r
        page = lambda n, first: [r.Word(first, 95, (0, 0.05, 0.1, 0.08), 0, 0),
                                 r.Word('Notes', 95, (0, 0.5, 0.1, 0.55), 1, 1)]
        self.assertEqual(r.running([page(n, f'{n}.') for n in (19, 29, 31)])[1], [])
        self.assertEqual(r.running([page(n, str(n)) for n in (19, 29, 31)])[1], ['19', '29', '31'])

    @unittest.skipUnless(shutil.which('tesseract') and shutil.which('pdftoppm'),
                         'needs Tesseract and poppler')
    def test_sideways_sheets_with_two_book_pages(self):
        '''The pages meet well to the right of the middle, and the first sheet is on its side.'''
        lines = (('The library lent more books in May than in any other month',
                  'of the year, and most of them were borrowed by people',
                  'who had not been inside the building before, or who had',
                  'come once, years ago, and had not thought of it since,',
                  'even though it is on the main street, beside the station.'),
                 ('Visitors were asked', 'which shelves they', 'had found first, and',
                  'whether they planned', 'to come back in June.'))
        p = Paper(size=(792, 612))
        for x, side in ((60, lines[0]), (560, lines[1])):
            for k, line in enumerate(side): p.text(line, x=x, y=500 - 30 * k, size=16)
        p.save(self.at('sheet.pdf'), tagged=False)
        subprocess.run(['pdftoppm', '-r', '200', '-png', '-singlefile', self.at('sheet.pdf'),
                        self.at('sheet')], check=True)
        with Image.open(self.at('sheet.png')) as im:
            sheet = im.convert('RGB')
        sheet.rotate(90, expand=True).save(self.at('scan.pdf'), resolution=200, save_all=True,
                                           append_images=[sheet])
        done = run('read_scan.py', self.at('scan.pdf'), '--split', '-o', self.at('out'))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertRegex(done.stdout, r'turned upright.*: page of the file 1\n')
        with open(self.at('out/scan.md'), encoding='utf-8') as fh: text = fh.read()
        for n, side in enumerate(lines + lines, 1):
            self.assertIn(f'{{p{n}}}' + ' '.join(side)[:60], text)
        with open(self.at('odd.txt'), 'w', encoding='utf-8') as fh:
            fh.write('2: which shelves they had found')
        done = run('read_scan.py', self.at('scan.pdf'), '--split', '--show', self.at('odd.txt'),
                   '-o', self.at('seen'))
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        done = run('read_scan.py', self.at('scan.pdf'), '-o', self.at('whole'))
        self.assertIn('then use --split', done.stdout)

    @unittest.skipUnless(shutil.which('tesseract') and shutil.which('pdftoppm'),
                         'needs Tesseract and poppler')
    def test_showing_phrases(self):
        import read_scan as r
        p = Paper(); p.text('The library lent 125 books in May.', size=16)
        p.save(self.at('page.pdf'), tagged=False)

        def ask(text):
            with open(self.at('odd.txt'), 'w', encoding='utf-8') as fh: fh.write(text)
            return run('read_scan.py', self.at('page.pdf'), '--show', self.at('odd.txt'),
                       '--first-page', '17', '-o', self.at('seen'))

        for wrong, why in (('17 lent 125', 'line 1'), ('18: lent 125', 'pages 17 to 17')):
            done = ask(wrong)
            self.assertNotEqual(done.returncode, 0); self.assertIn(why, done.stderr)
            self.assertFalse(os.path.exists(self.at('seen')))
        done = ask('17: library lent 175 books\n\n17: a museum of modern art\n')
        self.assertEqual(done.returncode, 1); self.assertIn('a museum', done.stderr)
        self.assertIn('a possible match only, read there as: library lent 125 books', done.stdout)
        with Image.open(self.at('seen/page-17-1.png')) as im:
            self.assertGreater(im.width, im.height)
        with open(self.at('seen/phrases.html'), encoding='utf-8') as fh: page = fh.read()
        self.assertIn('page-17-1.png', page); self.assertIn('Not found', page)
        shutil.rmtree(self.at('seen'))
        done = ask('17: The library lent 175 books in May.\n17: The library lent 125 books in May')
        self.assertEqual(done.stdout.count('a possible match only'), 1)
        for one, two in (('3.2 to 4.9', '3.2% to 4.9%'), ('-15', '15'), ('0.5', '05')):
            self.assertNotEqual(r.exact(one), r.exact(two))
        self.assertEqual(r.exact('\u201clearn- ing, 125\u201d'), r.exact('Learning 125.'))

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
