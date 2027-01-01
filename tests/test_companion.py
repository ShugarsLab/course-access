'''Tests for the Word companion converter (tools/pptx2word.py) on decks built by decks.py.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.

The expected results describe what the converter does now, so a change in behavior shows up here.
Passing them shows the converter works as before. It doesn't show that a companion is accessible:
that still needs a person's review.'''
import json, os, re, shutil, subprocess, sys, tempfile, unittest
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from pptx import Presentation
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
EXAMPLE = os.path.join(os.path.dirname(HERE), 'guide', 'house-style-example.md')
sys.path.insert(0, HERE)
from decks import (A, BETA0, M, inline_math, agenda_deck, basics_deck, case_deck, fill_in_deck, math_deck, meaning_deck,
                   repeats_deck, slips_deck)

def body(path):
    '''The document's paragraphs and tables in order: ('p', style, text) or ('table', rows).'''
    d = Document(path); out = []
    for el in d.element.body.iterchildren():
        tag = el.tag.rsplit('}', 1)[1]
        if tag == 'p':
            p = Paragraph(el, d); out.append(('p', p.style.name, p.text))
        elif tag == 'tbl':
            out.append(('table', [[c.text for c in r.cells] for r in Table(el, d).rows]))
    return out

class Basics(unittest.TestCase):
    '''The basics deck converted with no house style and with the worked example.'''
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp()
        cls.deck = basics_deck(os.path.join(cls.dir, 'basics.pptx'), cls.dir)
        cls.runs = {}
        for name, style in (('none', 'none'), ('example', EXAMPLE)):
            out = os.path.join(cls.dir, name + '.docx')
            r = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), cls.deck, '-o', out,
                                '--house-style', style], capture_output=True, text=True)
            cls.runs[name] = (r, out)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def doc(self, name='none'):
        r, out = self.runs[name]
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        return body(out)

    def texts(self, name='none', style=None):
        return [x[2] for x in self.doc(name) if x[0] == 'p' and (style is None or x[1] == style)]

    def test_title_and_slide_headings(self):
        d = self.doc()
        self.assertEqual(d[0], ('p', 'Heading 1', 'Week 1: A Test Deck'))
        self.assertEqual(self.texts(style='Heading 2'), [
            'Slide 1: Week 1: A Test Deck', 'Slide 2: Three ideas', 'Slide 3: Some figures',
            'Slide 4: A small table', 'Slide 5: Some code', 'Slide 6: The sample'])

    def test_hidden_slide_left_out(self):
        self.assertNotIn('This text should not appear.', self.texts())
        self.assertIn('hidden slides skipped and not numbered, as in the exported PDF: 4', self.runs['none'][0].stdout)

    def test_bullets_keep_order_and_level(self):
        d = self.doc(); i = d.index(('p', 'Heading 2', 'Slide 2: Three ideas'))
        self.assertEqual(d[i + 1:i + 5], [
            ('p', 'List Bullet', 'The first idea'),
            ('p', 'List Bullet', 'A detail of the first idea'),
            ('p', 'List Bullet', 'The second idea'), ('p', 'List Bullet', 'The third idea')])
        # one Word list with levels, so a screen reader can say the detail is under the idea
        from docx import Document
        from docx.oxml.ns import qn
        ps = [p for p in Document(self.runs['none'][1]).paragraphs if p.style.name == 'List Bullet']
        nums = [p._p.pPr.numPr for p in ps[:4]]
        self.assertEqual([n.ilvl.val for n in nums], [0, 1, 0, 0])
        self.assertEqual(len({n.numId.val for n in nums}), 1)

    def test_figures(self):
        figs = [t for t in self.texts() if t.startswith('Figure.')]
        self.assertEqual(figs, [   # the decorative picture is left out
            'Figure. A bar chart of survey responses: most people chose the middle option.',
            'Figure. block.png', 'Figure. [No description]'])
        out = self.runs['none'][0].stdout
        self.assertIn('slide 3: figure description is a file name, not a description: "block.png"', out)
        self.assertIn('slide 3: figure with no description', out)

    def test_table(self):
        tables = [x[1] for x in self.doc() if x[0] == 'table']
        self.assertEqual(tables, [[['Group', 'Mean'], ['Control', '4.2'], ['Treatment', '5.1']]])
        tbl = Document(self.runs['none'][1]).tables[0]._tbl
        self.assertTrue(tbl.xpath('.//w:tblHeader'), 'header row not marked')

    def test_code_markers(self):
        d = self.doc(); i = d.index(('p', 'Heading 2', 'Slide 5: Some code'))
        # Begin before the code; no End before a heading (only before plain text: add_code_markers)
        self.assertEqual(d[i + 1:i + 4], [('p', 'Code', 'Begin code block.'), ('p', 'Code', 'x <- mean(y)'),
                                         ('p', 'Heading 2', 'Slide 6: The sample')])
        self.assertIn(('p', 'Code', 'Begin R code block.'), self.doc('example'))

    def test_numbers_and_ranges_follow_the_house_style(self):
        self.assertIn('The survey reached 36,803 people.', self.texts('none'))
        self.assertIn('The survey reached thirty six thousand eight hundred three people.', self.texts('example'))
        for name in ('none', 'example'):
            self.assertIn('Ages ranged from 18 to 44.', self.texts(name))

    def test_report_and_change_list_saved(self):
        stem = self.runs['none'][1][:-5]
        self.assertTrue(os.path.isfile(stem + '_report.txt'))
        with open(stem + '_changes.csv', encoding='utf-8') as fh: lines = fh.read().splitlines()
        # slide 4 is hidden: the list names PowerPoint's number, and the companion's beside it
        where = 'slide 7 (slide 6 in the companion and PDF)'
        self.assertEqual(lines, ['where,kind,before,after', f'{where},range,18–44,18 to 44'])

    def test_settings_from_a_script_and_two_conversions(self):
        '''convert() with settings passed in, then again without: the second matches the command line.'''
        code = ('import sys; sys.path.insert(0, sys.argv[1]); import pptx2word as P\n'
                'P.convert(sys.argv[2], out=sys.argv[3], settings=P.Settings(FIGURE_PREFIX="Image. "))\n'
                'P.convert(sys.argv[2], out=sys.argv[4], house_style="none")\n')
        a, b = (os.path.join(self.dir, n) for n in ('script_a.docx', 'script_b.docx'))
        r = subprocess.run([sys.executable, '-c', code, TOOLS, self.deck, a, b], capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        self.assertIn('Image. block.png', [x[2] for x in body(a) if x[0] == 'p'])
        self.assertEqual(body(b), self.doc('none'))

class Repeats(unittest.TestCase):
    '''Lines repeated from one slide to the next: when one is skipped and when it is kept.'''
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp()
        deck = repeats_deck(os.path.join(cls.dir, 'repeats.pptx'))
        cls.out = os.path.join(cls.dir, 'repeats.docx')
        cls.result = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), deck, '-o', cls.out,
                                  '--house-style', 'none'], capture_output=True, text=True)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def test_repeated_first_half_of_a_sentence_kept(self):
        '''A repeated line that a new line continues is written with it, not skipped as a repeat
        (which would leave "the penalty is large" alone).'''
        self.assertEqual(self.result.returncode, 0, self.result.stderr[-500:])
        d = body(self.out); i = d.index(('p', 'Heading 2', 'Slide 2: Shrinkage'))
        self.assertEqual(d[i + 1], ('p', 'Normal', 'The estimate shrinks when the penalty is large'))

    def test_build_writes_a_repeat_once(self):
        self.assertEqual(self.result.returncode, 0, self.result.stderr[-500:])
        d = body(self.out); i = d.index(('p', 'Heading 2', 'Slide 3: A build'))
        self.assertEqual(d[i + 1:], [('p', 'Normal', 'First point'), ('p', 'Heading 2', 'Slide 4: A build'),
                                     ('p', 'Normal', 'Second point')])

def run_python(code, *args, cwd=None):
    '''Run code in a fresh Python process with tools/ importable; returns the CompletedProcess.'''
    return subprocess.run([sys.executable, '-c', 'import sys; sys.path.insert(0, sys.argv[1])\n' + code, TOOLS, *args],
                          capture_output=True, text=True, cwd=cwd)

def outputs(docx):
    '''A conversion's results to compare: the document's body, the report (without its first line,
    which names the files) and the change list.'''
    stem = docx[:-5]
    with open(stem + '_report.txt', encoding='utf-8') as fh: report = fh.read().split('\n', 1)[1]
    with open(stem + '_changes.csv', encoding='utf-8') as fh: changes = fh.read()
    return body(docx), report, changes

class Interfaces(unittest.TestCase):
    '''What scripts and the command line can rely on:
        the names to import, and what convert() returns
        conversions one after another in one process, matching separate runs
        where files are written, with and without -o'''
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp()
        cls.a = basics_deck(os.path.join(cls.dir, 'basics.pptx'), cls.dir)
        cls.b = repeats_deck(os.path.join(cls.dir, 'repeats.pptx'))
        cls.alone = {}
        for deck in (cls.a, cls.b):                      # each deck converted on its own, from the command line
            d = os.path.join(cls.dir, 'alone'); os.makedirs(d, exist_ok=True)
            out = os.path.join(d, os.path.basename(deck)[:-5] + '.docx')
            r = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), deck, '-o', out,
                                '--house-style', 'none'], capture_output=True, text=True)
            assert r.returncode == 0, r.stderr[-500:]
            cls.alone[deck] = outputs(out)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def convert_in_one_process(self, tag, decks, fail_first=False):
        d = os.path.join(self.dir, tag); os.makedirs(d)
        code = ('import os, pptx2word as P\n'
                + ('try: P.convert(os.path.join(sys.argv[2], "missing.pptx"), house_style="none")\nexcept Exception: pass\n' if fail_first else '')
                + 'for deck in sys.argv[3:]:\n'
                  '    P.convert(deck, out=os.path.join(sys.argv[2], os.path.basename(deck)[:-5] + ".docx"), house_style="none")\n')
        r = run_python(code, d, *decks)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        return {deck: outputs(os.path.join(d, os.path.basename(deck)[:-5] + '.docx')) for deck in decks}

    def test_public_names(self):
        '''pptx2word.py offers the command line and these names; the converter's internals stay in
        word_companion.'''
        code = ('import json, pptx2word as P\n'
                'print(json.dumps({"all": P.__all__, "missing": [n for n in P.__all__ if not hasattr(P, n)],'
                ' "internal": [n for n in ("continues", "clean_text", "Notes", "notes", "S") if hasattr(P, n)]}))\n')
        r = run_python(code)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        res = json.loads(r.stdout)
        self.assertEqual(res['all'], ['convert', 'ConversionError', 'Settings', 'find_house_style', 'read_house_style', 'main'])
        self.assertEqual(res['missing'], [])
        self.assertEqual(res['internal'], [])

    def test_convert_returns_the_slides_it_skipped(self):
        code = ('import io, contextlib, os, pptx2word as P\n'
                'with contextlib.redirect_stdout(io.StringIO()):\n'
                '    r = P.convert(sys.argv[2], out=os.path.join(sys.argv[3], "r.docx"), house_style="none")\n'
                'print(r)\n')
        d = os.path.join(self.dir, 'returns'); os.makedirs(d)
        r = run_python(code, self.a, d)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        self.assertEqual(r.stdout.strip(), '[]')

    def test_two_decks_in_one_process_match_separate_runs(self):
        for tag, decks in (('ab', [self.a, self.b]), ('ba', [self.b, self.a])):
            got = self.convert_in_one_process(tag, decks)
            for deck in decks:
                self.assertEqual(got[deck], self.alone[deck], f'{os.path.basename(deck)} converted after another deck ({tag})')

    def test_conversion_after_a_failed_one(self):
        got = self.convert_in_one_process('after_failure', [self.a], fail_first=True)
        self.assertEqual(got[self.a], self.alone[self.a])

    def test_edited_master_is_kept(self):
        '''Without -o: deck.docx beside the deck is the instructor's edited version and isn't overwritten;
        the generated copy goes to _snapshots/.'''
        d = os.path.join(self.dir, 'master'); os.makedirs(d)
        deck = shutil.copy(self.a, os.path.join(d, 'deck.pptx'))
        with open(os.path.join(d, 'deck.docx'), 'wb') as fh: fh.write(b'edited by hand')
        r = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), deck, '--house-style', 'none'],
                           capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        with open(os.path.join(d, 'deck.docx'), 'rb') as fh: self.assertEqual(fh.read(), b'edited by hand')
        self.assertIn('NOT overwritten', r.stdout)
        for name in ('deck_generated.docx', 'deck_generated_report.txt', 'deck_generated_changes.csv'):
            self.assertTrue(os.path.isfile(os.path.join(d, '_snapshots', name)), name)

    def test_without_a_master_both_copies_are_written(self):
        d = os.path.join(self.dir, 'fresh'); os.makedirs(d)
        deck = shutil.copy(self.a, os.path.join(d, 'deck.pptx'))
        r = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), deck, '--house-style', 'none'],
                           capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        self.assertEqual(body(os.path.join(d, 'deck.docx')), body(os.path.join(d, '_snapshots', 'deck_generated.docx')))

    def test_out_and_changes_paths(self):
        d = os.path.join(self.dir, 'paths'); os.makedirs(os.path.join(d, 'out')); os.makedirs(os.path.join(d, 'csv'))
        r = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), self.a, '-o', os.path.join(d, 'out', 'x.docx'),
                            '--changes', os.path.join(d, 'csv', 'c.csv'), '--house-style', 'none'], capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        self.assertEqual(sorted(os.listdir(os.path.join(d, 'out'))), ['x.docx', 'x_report.txt'])
        self.assertEqual(os.listdir(os.path.join(d, 'csv')), ['c.csv'])
        self.assertFalse(os.path.exists(os.path.join(os.path.dirname(self.a), '_snapshots')))   # -o: no copy beside the deck

    def test_command_line_from_another_folder(self):
        d = os.path.join(self.dir, 'elsewhere'); os.makedirs(d)
        shutil.copy(self.a, os.path.join(d, 'basics.pptx'))
        r = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), 'basics.pptx', '-o', 'basics.docx',
                            '--house-style', 'none'], capture_output=True, text=True, cwd=d)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        self.assertEqual(outputs(os.path.join(d, 'basics.docx')), self.alone[self.a])


def cli(*args, cwd=None):
    return subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), *args], capture_output=True, text=True, cwd=cwd)

class Mistakes(unittest.TestCase):
    '''A mistake in what was asked stops the command before anything is written. It says what is
    wrong in one line, exits with status 1, and leaves every file as it was.'''
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp()
        cls.deck = basics_deck(os.path.join(cls.dir, 'basics.pptx'), cls.dir)
        with open(cls.deck, 'rb') as fh: cls.deck_bytes = fh.read()

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def refused(self, args, message, cwd=None):
        before = sorted(os.listdir(self.dir))
        r = cli(*args, cwd=cwd)
        self.assertEqual(r.returncode, 1, r.stdout[-300:] + r.stderr[-300:])
        self.assertIn(message, r.stderr)
        self.assertNotIn('Traceback', r.stderr)
        self.assertEqual(sorted(os.listdir(self.dir)), before)          # nothing written
        with open(self.deck, 'rb') as fh: self.assertEqual(fh.read(), self.deck_bytes)

    def test_output_over_the_deck(self):
        self.refused([self.deck, '-o', self.deck, '--house-style', 'none'], 'the Word document would be written over the deck')

    def test_change_list_over_the_deck(self):
        self.refused([self.deck, '-o', os.path.join(self.dir, 'x.docx'), '--changes', self.deck, '--house-style', 'none'],
                     'the change list would be written over the deck')

    def test_output_over_the_deck_through_a_link(self):
        link = os.path.join(self.dir, 'link.pptx')
        os.symlink(self.deck, link)
        try:
            self.refused([self.deck, '-o', link, '--house-style', 'none'], 'the Word document would be written over the deck')
        finally:
            os.remove(link)

    def test_output_over_the_house_style(self):
        hs = os.path.join(self.dir, 'hs.md')
        with open(hs, 'w', encoding='utf-8') as fh: fh.write('### Large numbers\n- **My choice:** default\n')
        try:
            self.refused([self.deck, '-o', os.path.join(self.dir, 'x.docx'), '--changes', hs, '--house-style', hs],
                         'the change list would be written over the house style')
        finally:
            os.remove(hs)

    def test_change_list_over_the_edited_word_document(self):
        '''<deck>.docx is the instructor's edited copy: only -o can name it, and no other output
        may be written over it, by its own name or another.'''
        edited = os.path.splitext(self.deck)[0] + '.docx'
        link = os.path.join(self.dir, 'alias.docx')
        with open(edited, 'wb') as fh: fh.write(b'my edits')
        os.symlink(edited, link)
        said = 'the change list would be written over the edited Word document'
        try:
            for path in (edited, link):
                for args in ([], ['-o', os.path.join(self.dir, 'x.docx')]):
                    with self.subTest(path=os.path.basename(path), args=len(args)):
                        self.refused([self.deck, *args, '--changes', path,
                                      '--house-style', 'none'], said)
                        with open(edited, 'rb') as fh: self.assertEqual(fh.read(), b'my edits')
        finally:
            os.remove(link); os.remove(edited)

    def test_two_outputs_the_same_file(self):
        self.refused([self.deck, '-o', os.path.join(self.dir, 'x.docx'), '--changes', os.path.join(self.dir, 'x_report.txt'),
                      '--house-style', 'none'], 'the report and the change list would be the same file')

    def test_output_folder_missing(self):
        self.refused([self.deck, '-o', os.path.join(self.dir, 'no', 'x.docx'), '--house-style', 'none'],
                     'the folder for the Word document does not exist')

    def test_deck_missing(self):
        self.refused([os.path.join(self.dir, 'nothing.pptx'), '-o', os.path.join(self.dir, 'x.docx')], 'the deck was not found')

    def test_house_style_missing(self):
        self.refused([self.deck, '-o', os.path.join(self.dir, 'x.docx'), '--house-style', os.path.join(self.dir, 'nope.md')],
                     'the house style was not found')

    def test_not_a_deck(self):
        notdeck = os.path.join(self.dir, 'notes.pptx')
        with open(notdeck, 'w', encoding='utf-8') as fh: fh.write('not a presentation')
        try:
            self.refused([notdeck, '-o', os.path.join(self.dir, 'x.docx')], 'not a PowerPoint file (.pptx) that can be opened')
        finally:
            os.remove(notdeck)

    def test_change_list_over_the_deck_through_a_hard_link(self):
        link = os.path.join(self.dir, 'hard.csv')
        os.link(self.deck, link)
        try:
            self.refused([self.deck, '-o', os.path.join(self.dir, 'x.docx'), '--changes', link, '--house-style', 'none'],
                         'the change list would be written over the deck')
        finally:
            os.remove(link)

    def test_house_style_not_text(self):
        hs = os.path.join(self.dir, 'hs.md')
        with open(hs, 'wb') as fh: fh.write('### Large numbers\n- **My choice:** café\n'.encode('cp1252'))
        try:
            self.refused([self.deck, '-o', os.path.join(self.dir, 'x.docx'), '--house-style', hs],
                         'the house style could not be read as a text file (UTF-8)')
        finally:
            os.remove(hs)

    def test_a_word_document_named_as_the_deck(self):
        '''A .docx is a zip file too, so it gets past the first check; it is still refused plainly.'''
        Document().save(os.path.join(self.dir, 'doc.docx'))
        notdeck = os.path.join(self.dir, 'doc.pptx'); os.rename(os.path.join(self.dir, 'doc.docx'), notdeck)
        try:
            self.refused([notdeck, '-o', os.path.join(self.dir, 'x.docx'), '--house-style', 'none'],
                         'not a PowerPoint file (.pptx) that can be opened')
        finally:
            os.remove(notdeck)

    def test_output_open_in_another_program(self):
        lock = os.path.join(self.dir, '~$x.docx')
        with open(lock, 'wb') as fh: fh.write(b'lock')
        try:
            self.refused([self.deck, '-o', os.path.join(self.dir, 'x.docx'), '--house-style', 'none'],
                         'x.docx; close it first, or delete the lock file if it isn\'t open (~$x.docx)')
        finally:
            os.remove(lock)

    def test_a_deck_with_no_slides(self):
        from pptx import Presentation
        empty = os.path.join(self.dir, 'empty.pptx'); Presentation().save(empty)
        try:
            self.refused([empty, '-o', os.path.join(self.dir, 'x.docx'), '--house-style', 'none'],
                         'the deck has no slides to convert (none, or all hidden)')
        finally:
            os.remove(empty)

    def test_a_setting_that_is_not_a_choice(self):
        r = run_python('import pptx2word as P\ntry: P.Settings(BUILD_JOIN="same-title")\n'
                       'except ValueError as e: print("refused:", e)\n')
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        self.assertIn('refused:', r.stdout)
        self.assertIn('same title', r.stdout)                            # the message names the choices

    def test_an_existing_output_is_replaced(self):
        '''Naming an existing file with -o replaces it, after a dated copy in _snapshots/, since it
        may have been edited (only the deck, the house style and the other outputs are protected;
        without -o, an edited <deck>.docx is kept).'''
        d = tempfile.mkdtemp(dir=self.dir)
        out = os.path.join(d, 'x.docx')
        cli(self.deck, '-o', out, '--house-style', 'none')
        self.assertFalse(os.path.exists(os.path.join(d, '_snapshots')))     # nothing was there
        with open(out, 'wb') as fh: fh.write(b'an edited one')
        r = cli(self.deck, '-o', out, '--house-style', 'none')
        self.assertEqual(r.returncode, 0, r.stderr[-300:])
        self.assertIn(('p', 'Heading 1', 'Week 1: A Test Deck'), body(out))
        (kept,) = os.listdir(os.path.join(d, '_snapshots'))
        self.assertIn(kept, r.stdout)
        with open(os.path.join(d, '_snapshots', kept), 'rb') as fh:
            self.assertEqual(fh.read(), b'an edited one')
        shutil.rmtree(d)

FORCE_FAILURE = '''
import word_companion.walk as W
orig, calls = W.emit_figure, [0]
def emit_figure(text, where, *a, **k):
    if where == 'slide 3':
        calls[0] += 1
        if calls[0] == AT: raise RuntimeError('forced failure')
    return orig(text, where, *a, **k)
W.emit_figure = emit_figure
'''

class SkippedSlide(unittest.TestCase):
    '''A slide that can't be converted is skipped and flagged, and the rest of the deck is
    converted as it would be without it. The failure is forced on slide 3 (four pictures).'''
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp()
        cls.deck = basics_deck(os.path.join(cls.dir, 'basics.pptx'), cls.dir)
        cls.clean = os.path.join(cls.dir, 'clean.docx')
        r = cli(cls.deck, '-o', cls.clean, '--house-style', 'none')
        assert r.returncode == 0, r.stderr[-500:]

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def run_failing(self, at):
        '''The command line, with slide 3 failing at its first or second picture.'''
        out = os.path.join(self.dir, f'failed_{at}.docx')
        code = (f'AT = {at}\n' + FORCE_FAILURE +
                'import pptx2word\nsys.argv = ["pptx2word.py", sys.argv[2], "-o", sys.argv[3], "--house-style", "none"]\n'
                'pptx2word.main()\n')
        return run_python(code, self.deck, out), out

    def check(self, at):
        r, out = self.run_failing(at)
        self.assertEqual(r.returncode, 3, r.stderr[-500:])
        self.assertIn('skipped, because it could not be converted: slide 3; see the review list', r.stderr)
        got, clean = body(out), body(self.clean)
        i = got.index(('p', 'Heading 2', 'Slide 3: Some figures'))
        self.assertEqual(got[i + 1], ('p', 'Normal', 'This slide could not be converted; check it in the slides or the PDF.'))
        # everything else is as in a clean run: slide 3's own content (its first picture too) is gone
        j = clean.index(('p', 'Heading 2', 'Slide 3: Some figures'))
        k = clean.index(('p', 'Heading 2', 'Slide 4: A small table'))
        self.assertEqual(got[:i] + got[i + 2:], clean[:j] + clean[k:])
        with open(out[:-5] + '_report.txt', encoding='utf-8') as fh: report = fh.read()
        self.assertIn('slide 3: could not be converted (RuntimeError: forced failure)', report)
        self.assertIn('Traceback', report)
        self.assertNotIn('slide 3: figure', report)                     # its own flags went with it
        with open(out[:-5] + '_changes.csv', encoding='utf-8') as fh, open(self.clean[:-5] + '_changes.csv', encoding='utf-8') as gh:
            self.assertEqual(fh.read(), gh.read())

    def test_failure_before_the_slide_wrote_anything(self):
        self.check(1)

    def test_failure_after_the_slide_wrote_some(self):
        self.check(2)

class Rollback(unittest.TestCase):
    '''Failures that would otherwise leave the document half changed:
        a slide that fails after changing an earlier slide's heading (a build joining it) leaves
          that heading as it was
        a pass over the document that fails is undone, skipped and flagged, and the rest of the
          document is kept'''
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp()
        cls.repeats = repeats_deck(os.path.join(cls.dir, 'repeats.pptx'))
        cls.basics = basics_deck(os.path.join(cls.dir, 'basics.pptx'), cls.dir)
        cls.clean = os.path.join(cls.dir, 'clean.docx')
        r = cli(cls.basics, '-o', cls.clean, '--house-style', 'none')
        assert r.returncode == 0, r.stderr[-500:]

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def command(self, patch, deck, out):
        code = (patch + 'import pptx2word\nsys.argv = ["pptx2word.py", sys.argv[2], "-o", sys.argv[3], "--house-style", "none"]\n'
                'pptx2word.main()\n')
        return run_python(code, deck, out)

    def test_a_build_that_fails_after_joining_the_heading(self):
        patch = ('import word_companion.convert as C\nC.Settings.BUILD_RANGES = True\norig = C.SlideWriter.join_build\n'
                 'def join_build(self, n, *a, **k):\n'
                 '    orig(self, n, *a, **k)\n'
                 '    if n == 4: raise RuntimeError("forced failure")\n'
                 'C.SlideWriter.join_build = join_build\n')
        out = os.path.join(self.dir, 'build.docx')
        r = self.command(patch, self.repeats, out)
        self.assertEqual(r.returncode, 3, r.stderr[-500:])
        d = body(out)
        self.assertIn(('p', 'Heading 2', 'Slide 3: A build'), d)          # not "Slides 3 to 4"
        self.assertIn(('p', 'Heading 2', 'Slide 4: A build'), d)
        self.assertNotIn(('p', 'Heading 2', 'Slides 3 to 4: A build'), d)

    def test_a_pass_that_fails(self):
        patch = ('import word_companion.convert as C\nC.Settings.NUMBER_RULE = "digits"\n'
                 'def number_pass(*a, **k): raise RuntimeError("forced failure")\n'
                 'C.number_pass = number_pass\n')
        out = os.path.join(self.dir, 'pass.docx')
        r = self.command(patch, self.basics, out)
        self.assertEqual(r.returncode, 3, r.stderr[-500:])
        self.assertIn('skipped, because it could not be converted: the large numbers pass', r.stderr)
        with open(out[:-5] + '_report.txt', encoding='utf-8') as fh: report = fh.read()
        self.assertIn('the large numbers pass over the document could not be done', report)
        got, clean = body(out), body(self.clean)
        self.assertEqual([x[:2] for x in got], [x[:2] for x in clean])     # every paragraph and table is there
        self.assertIn('The survey reached 36,803 people.', [x[2] for x in got if x[0] == 'p'])    # as on the slide

def convert_deck(deck, out, *extra):
    r = cli(deck, '-o', out, '--house-style', 'none', *extra)
    assert r.returncode == 0, r.stderr[-500:]
    return r

def run_settings(deck, out, **settings):
    '''Convert from a script with these settings; returns the CompletedProcess.'''
    code = ('import io, contextlib, json, pptx2word as P\n'
            'with contextlib.redirect_stdout(io.StringIO()):\n'
            '    P.convert(sys.argv[2], out=sys.argv[3], settings=P.Settings(**json.loads(sys.argv[4])))\n')
    return run_python(code, deck, out, json.dumps(settings))

class SlideLabels(unittest.TestCase):
    '''The review list names slides by PowerPoint's numbers, with the companion's where hidden
    slides make them differ, for one slide and for several.'''
    def test_labels(self):
        sys.path.insert(0, TOOLS)
        from word_companion import context
        from word_companion.convert import slides_said
        context.numbers[:] = [1, 3, 9, 10]                 # slides 2 and 4 to 8 hidden
        try:
            self.assertEqual(context.slide_label(0), 'slide 1')
            self.assertEqual(context.slide_label(1), 'slide 3 (slide 2 in the companion and PDF)')
            self.assertEqual(slides_said([context.slide_label(0), context.slide_label(1),
                                          context.slide_range_label(2, 3)]),
                             'slides 1, 3, 9 to 10 (1, 2, 3 to 4 in the companion and PDF)')
        finally:
            context.numbers[:] = []


class MoreDecks(unittest.TestCase):
    '''Equations in tables and text, agenda slides, a table filled in by a build, and letter case,
    with slide headings on and off.'''
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp()

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def path(self, name):
        return os.path.join(self.dir, name)

    def test_equations_in_a_table_and_a_sentence(self):
        '''A short equation is written as words (in a table cell as in a sentence); a longer one in a
        table cell stays a live equation, and each is counted once.'''
        deck = math_deck(self.path('math.pptx')); out = self.path('math.docx')
        convert_deck(deck, out)
        d = body(out)
        tables = [x[1] for x in d if x[0] == 'table']
        self.assertEqual(tables[0][:2], [['Term', 'Estimate'], ['beta sub 0', '2.1']])
        self.assertIn(('p', 'Normal', 'The intercept beta sub 0 is the starting value.'), d)
        doc = Document(out)
        M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath'
        self.assertEqual(len(doc.tables[0]._tbl.findall('.//' + M)), 1)
        self.assertIn('y=', ''.join(doc.tables[0]._tbl.find('.//' + M).itertext()))
        with open(out[:-5] + '_report.txt', encoding='utf-8') as fh: report = fh.read()
        self.assertIn('  equations: 3\n', report)
        self.assertIn('  inline equations to words: 2\n', report)

    def test_agenda_slides(self):
        '''Sections come from the agenda; a repeated agenda becomes one line; an agenda slide with no
        list is converted, not an error.'''
        deck = agenda_deck(self.path('agenda.pptx')); out = self.path('agenda.docx')
        convert_deck(deck, out)
        d = body(out)
        self.assertIn(('p', 'Heading 2', 'Analysis'), d)
        self.assertIn(('p', 'Normal', 'Agenda, as on slide 1; next, Analysis.'), d)
        self.assertIn(('p', 'Heading 3', 'Slide 5: Agenda'), d)

    def test_a_table_filled_in_by_a_build(self):
        '''With one heading for a build, the table is written once, complete (no empty heading for
        the first slide). By default each slide has its heading, the first a line saying what the
        table starts with and where it is, and the next what it adds.'''
        deck = fill_in_deck(self.path('fill.pptx')); out = self.path('fill.docx')
        convert_deck(deck, out)
        self.assertEqual([x[2] if x[0] == 'p' else x[1][1] for x in body(out)][1:5],
                         ['Slide 1: Results', 'A table starts here; the full table is on slide 2. '
                          'Columns: Group and Mean. Rows: Control.', 'Slide 2: Results',
                          'Added to the table: Control, Mean: 4.2. The full table:'])
        r = run_settings(deck, out, BUILD_RANGES=True)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        d = body(out)
        self.assertEqual([x for x in d if x[0] == 'table' or x[1].startswith('Heading 2')],
                         [('p', 'Heading 2', 'Slides 1 to 2: Results'), ('table', [['Group', 'Mean'], ['Control', '4.2']])])

    def test_symbol_font_characters(self):
        '''Bullets typed as characters in Symbol or Wingdings (private-use code points) become the
        character they show; one the converter doesn't know is kept and goes on the review list.'''
        from pptx import Presentation
        from pptx.util import Inches
        from lxml import etree
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'Contact'
        box = s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
        p = box.text_frame.paragraphs[0]
        for text, font in (('Instructor ', None), ('\uf0b7', 'Symbol'), (' Email ', None),
                           ('\uf0d8', 'Wingdings'), (' Office ', None), ('\uf021', 'Webdings')):
            r = p.add_run(); r.text = text
            if font:
                etree.SubElement(r._r.get_or_add_rPr(), '{%s}sym' % A, typeface=font)
        deck = self.path('symbols.pptx'); prs.save(deck)
        out = self.path('symbols.docx')
        convert_deck(deck, out)
        texts = [x[2] for x in body(out) if x[0] == 'p']
        self.assertIn('Instructor • Email ➢ Office \uf021', texts)
        with open(out[:-5] + '_report.txt', encoding='utf-8') as fh: report = fh.read()
        self.assertIn('a character typed in a symbol font, U+F021 (Webdings)', report)

    def test_letter_case_on_separate_slides(self):
        '''N and n on different slides are each their own symbol: neither is changed.'''
        deck = case_deck(self.path('case.pptx')); out = self.path('case.docx')
        convert_deck(deck, out)
        texts = [x[2] for x in body(out) if x[0] == 'p']
        self.assertIn('N is the population size', texts)
        self.assertIn('Draw n observations', texts)

    def test_headings_off_keeps_the_slide_labels(self):
        '''With SLIDE_HEADINGS off, the change list and the review list still name the slide each
        change is on, as with headings on, and the passes that work slide by slide do the same.'''
        deck = basics_deck(self.path('basics.pptx'), self.dir)
        on, off = self.path('on.docx'), self.path('off.docx')
        for out, headings in ((on, True), (off, False)):
            r = run_settings(deck, out, SLIDE_HEADINGS=headings)
            self.assertEqual(r.returncode, 0, r.stderr[-500:])
        with open(on[:-5] + '_changes.csv', encoding='utf-8') as a, open(off[:-5] + '_changes.csv', encoding='utf-8') as b:
            self.assertEqual(a.read(), b.read())
        texts = lambda path: [x[2] for x in body(path) if x[0] == 'p' and not x[1].startswith('Heading')]
        self.assertEqual(texts(on), texts(off))
        for out in (self.path('case_on.docx'), self.path('case_off.docx')):
            r = run_settings(case_deck(self.path('case.pptx')), out, SLIDE_HEADINGS=out.endswith('on.docx'))
            self.assertEqual(r.returncode, 0, r.stderr[-500:])
        self.assertEqual(texts(self.path('case_on.docx')), texts(self.path('case_off.docx')))

# A house style with a choice other than the default in every entry the converter reads, plus an
# entry the template doesn't have, one written "not applicable" and one written "default".
VARIANT_HOUSE_STYLE = """# House style

## The companion document

### Spelling variety
- **My choice:** British spelling

### How close to the slides
- **My choice:** balanced

### Quote marks and colons
- **My choice:** Keep quote marks to a minimum; colons become commas

### Large numbers
- **My choice:** Exact whole numbers written out in words, with hyphens (forty-eight)

### Code in the companion document
- **My choice:** Begin Python code block. and End Python code block.

### Program output that is a table
- **My choice:** Keep it as code

### Slide numbers and headings
- **My choice:** Headings only where the title changes; a build shares one heading

### Figures in the companion document
- **My choice:** Image: before each description

### Speaker notes in the companion document
- **My choice:** Include them after each slide

### Short math and signs in the companion's text
- **My choice:** Only single symbols; subscripts as on the slide; negative numbers as typed

### Lists and bullets
- **My choice:** Indented paragraphs

### Labels and values
- **My choice:** Keep them on separate lines

### Table palette
- **My choice:**
| Element | Fill |
|---|---|
| Header | #D6EAF8 |

### Programming language
- **My choice:** Python and R

### Reading structure aloud
- **My choice:** not applicable

### Students who use a screen reader
- **My choice:** default
- **Default:** Yes, one student

### My own entry
- **My choice:** something
"""

class HouseStyle(unittest.TestCase):
    '''Reading a course's house style (guide/house-style-template.md, filled in) into settings.'''
    @classmethod
    def setUpClass(cls):
        sys.path.insert(0, TOOLS)
        import pptx2word
        cls.P = pptx2word
        cls.dir = tempfile.mkdtemp()

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def read(self, text=None, path=None):
        if text is not None:
            path = os.path.join(self.dir, 'house-style.md')
            with open(path, 'w', encoding='utf-8') as fh: fh.write(text)
        return self.P.read_house_style(path)

    def changed(self, st):
        '''The settings that differ from the built-in values.'''
        base = self.P.Settings()
        return {k: getattr(st, k) for k in vars(self.P.Settings) if k.isupper() and getattr(st, k) != getattr(base, k)}

    def test_blank_template_gives_the_built_in_values(self):
        st = self.read(path=os.path.join(os.path.dirname(HERE), 'guide', 'house-style-template.md'))
        self.assertEqual(self.changed(st), {})          # the tools' defaults are the template's defaults
        self.assertIn('house style: "Large numbers" is not filled in; the default is used', st.read_flags)

    def test_worked_example(self):
        st = self.read(path=EXAMPLE)
        self.assertEqual(self.changed(st), {
            'REMOVE_QUOTES': True, 'COLONS_TO_COMMAS': True, 'BUILD_RANGES': True,
            'NUMBER_RULE': 'words', 'CODE_MARKERS': ('Begin R code block.', 'End R code block.'), 'CODE_LANGUAGES': ('R',),
            'TABLE_PALETTE': {'D6EAF8': 'Column headers', 'FBE3D6': 'Row headers', 'F2F2F2': 'Total row and column',
                              'BFBFBF': 'Cells already determined in a worked example'}})
        self.assertEqual(st.read_flags, [])

    def test_a_choice_other_than_the_default_in_every_entry(self):
        st = self.read(VARIANT_HOUSE_STYLE)
        self.assertEqual(self.changed(st), {
            'LANGUAGE': 'en-GB', 'REMOVE_QUOTES': True, 'COLONS_TO_COMMAS': True, 'NUMBER_RULE': 'words',
            'NUMBER_WORD_HYPHENS': True, 'CODE_MARKERS': ('Begin Python code block.', 'End Python code block.'),
            'OUTPUT_TABLES': False, 'SLIDE_HEADINGS': False, 'BUILD_RANGES': True, 'FIGURE_PREFIX': 'Image: ',
            'SHORT_MATH': 'single symbol', 'NEGATIVES_AS_WORD': False, 'SUBSCRIPTS_AS_WORDS': False, 'REAL_BULLETS': False,
            'CODE_LANGUAGES': ('Python', 'R'), 'JOIN_LABELS': False, 'TABLE_PALETTE': {'D6EAF8': 'Header'}})
        # choices the converter can't do yet, and an entry it doesn't know, are flagged
        self.assertEqual(st.read_flags, [
            'house style: "Speaker notes in the companion document": speaker notes in the companion are not built yet; they are left out',
            'house style: "Labels and values": a symbol and its meaning are still joined with means (not a setting yet)',
            'house style: entry "My own entry" is not one of the template\'s; not read'])
        self.assertIn('Reading structure aloud: not applicable (built-in values kept)', st.read_notes)
        self.assertIn('Students who use a screen reader (default): no converter setting', st.read_notes)

    def test_close_to_the_slides(self):
        '''It sets several entries at once. One left at its default doesn't undo that; one with a
        choice of its own does.'''
        close = '### How close to the slides\n- **My choice:** Close to the slides\n'
        sets = {'REPEATS_IN_FULL': True, 'JOIN_LABELS': False, 'SIGNS_AS_WORDS': False,
                'TIMES_AS_WORD': False, 'SUPERSCRIPTS_AS_WORDS': False,
                'SUBSCRIPTS_AS_WORDS': False}
        labels = ('### Labels and values\n- **My choice:** {}\n'
                  '- **Default:** join them into one line\n')
        self.assertEqual(self.changed(self.read(close)), sets)
        for blank in ('default', '______'):
            self.assertEqual(self.changed(self.read(close + labels.format(blank))), sets)
        st = self.read(close + labels.format('join them'))
        self.assertEqual(self.changed(st), {k: v for k, v in sets.items() if k != 'JOIN_LABELS'})
        self.assertIn('How close to the slides: set by their own entries instead: '
                      'JOIN_LABELS = True', st.read_notes)
        # the entry's own choice wins in either order
        self.assertEqual(self.changed(self.read(labels.format('join them') + close)),
                         self.changed(st))

    def test_how_close_other_choices(self):
        entry = '### How close to the slides\n- **My choice:** {}\n'
        self.assertEqual(self.changed(self.read(entry.format('balanced'))), {})
        st = self.read(entry.format('Reads on its own'))
        self.assertEqual(self.changed(st), {'BUILD_RANGES': True, 'BUILD_JOIN': 'same title'})
        self.assertTrue(any('connecting sentences are written by hand' in f for f in st.read_flags))
        self.assertTrue(any('same title share a heading' in f for f in st.read_flags))
        st = self.read(entry.format('Reads on its own') + '### Slide numbers and headings\n'
                       '- **My choice:** every slide; a build shares one heading\n')
        if st.BUILD_JOIN != 'same title':
            self.assertFalse(any('same title share a heading' in f for f in st.read_flags))
        st = self.read(entry.format('balanced, or close to the slides'))
        self.assertEqual(self.changed(st), {})
        self.assertTrue(any('could not be read' in f for f in st.read_flags))
        st = self.read(entry.format('close to the slides') + '### Slide numbers and headings\n'
                       '- **My choice:** every slide; a build shares one heading\n')
        self.assertTrue(any("can't share one heading" in f for f in st.read_flags))

    def test_how_close_in_the_templates_own_words(self):
        '''Each option pasted from the template as it stands, its explanation included.'''
        guide = os.path.join(os.path.dirname(HERE), 'guide', 'house-style-template.md')
        with open(guide, encoding='utf-8') as fh:
            entry = fh.read().split('### How close to the slides')[1]
        options = re.search(r'\*\*Options:\*\* (.*)', entry).group(1).rstrip('.').split('; ')
        self.assertEqual(len(options), 3)
        for option, name in zip(options, ('close to the slides', 'balanced', 'reads on its own')):
            with self.subTest(name):
                self.assertTrue(option.startswith(name + ' ('))
                read = [self.read(f'### How close to the slides\n- **My choice:** {x}\n')
                        for x in (option, name)]
                self.assertEqual(*map(self.changed, read))
                self.assertFalse(any('could not be read' in f for f in read[0].read_flags))

    def test_a_choice_it_cannot_read_keeps_the_built_in_value(self):
        st = self.read('### Large numbers\n- **My choice:** whatever looks nice\n')
        self.assertEqual(self.changed(st), {})
        self.assertIn('house style: "Large numbers" could not be read ("whatever looks nice"); the built-in value is kept, '
                      'so check the document', st.read_flags)
        self.assertIn('house style: no entry "spelling variety"; the built-in value is used', st.read_flags)

    def test_builds_in_other_words(self):
        for choice, shared in (('a build has a heading for each slide', False), ('including builds', False),
                               ('each slide of a build has its own', False), ('builds too', False),
                               ('don\'t join builds', False), ('builds included', False),
                               ('a build shares one heading', True), ('only a build shares one', True),
                               ('a build gets a range (Slides 37 to 40)', True)):
            with self.subTest(choice=choice):
                st = self.read(f'### Slide numbers and headings\n- **My choice:** a heading for every slide; {choice}\n')
                self.assertEqual((st.SLIDE_HEADINGS, st.BUILD_RANGES), (True, shared))
        st = self.read('### Slide numbers and headings\n- **My choice:** a heading for every slide; see me about builds\n')
        self.assertFalse(st.BUILD_RANGES)
        self.assertTrue([f for f in st.read_flags if 'about builds could not be read' in f])

    def test_what_is_only_about_new_descriptions(self):
        for entry, choice in (('Quote marks and colons', 'as typed in the companion; in new descriptions, avoid them'),
                              ('Quote marks and colons', 'as typed; don\'t remove them'),
                              ('Large numbers', 'as typed in the companion; in descriptions, digits without commas')):
            with self.subTest(choice=choice):
                st = self.read(f'### {entry}\n- **My choice:** {choice}\n')
                self.assertEqual(self.changed(st), {})
                self.assertFalse([f for f in st.read_flags if 'could not be read' in f])

    def test_not_applicable_with_a_reason(self):
        st = self.read('### Lists and bullets\n- **My choice:** '
                       'not applicable (no student needs a text-only version yet).\n')
        self.assertIn('Lists and bullets: not applicable (built-in values kept)', st.read_notes)
        self.assertFalse([f for f in st.read_flags if 'could not be read' in f])

    def test_course_decisions_and_posting_are_not_flagged(self):
        st = self.read('### Posting the PowerPoint\n- **My course:** the PDF only\n\n'
                       '## Course decisions beyond the template\n\n### Slide colors\n'
                       '- **My choice:** white text on scarlet\n\n'
                       '## Open questions\n\n### Misspelt entry\n- **My choice:** something\n')
        unknown = [f for f in st.read_flags if 'not one of the template' in f]
        flag = 'house style: entry "Misspelt entry" is not one of the template\'s; not read'
        self.assertEqual(unknown, [flag])

    def test_the_house_style_changes_the_document(self):
        '''End to end: the variant's choices reach the companion (figure prefix, numbers, code markers).'''
        path = os.path.join(self.dir, 'variant.md')
        with open(path, 'w', encoding='utf-8') as fh: fh.write(VARIANT_HOUSE_STYLE)
        deck = basics_deck(os.path.join(self.dir, 'basics.pptx'), self.dir)
        out = os.path.join(self.dir, 'variant.docx')
        r = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), deck, '-o', out, '--house-style', path],
                           capture_output=True, text=True)
        self.assertEqual(r.returncode, 0, r.stderr[-500:])
        texts = [x[2] for x in body(out) if x[0] == 'p']
        self.assertIn('Image: A bar chart of survey responses, most people chose the middle option.', texts)
        self.assertIn('The survey reached thirty-six thousand eight hundred three people.', texts)
        self.assertIn('Begin Python code block.', texts)
class Meaning(unittest.TestCase):
    '''What a listener is told stays what the slide says: a sum isn't read as a range, a comparison
    keeps its variable, a link stays a link (or is listed), and a title taken from the file name is
    flagged.'''
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp()
        cls.deck = meaning_deck(os.path.join(cls.dir, 'lesson.pptx'))
        cls.out = os.path.join(cls.dir, 'lesson.docx')
        cls.done = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), cls.deck,
                                   '-o', cls.out], capture_output=True, text=True)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def texts(self):
        self.assertEqual(self.done.returncode, 0, self.done.stderr[-500:])
        return [x[2] for x in body(self.out) if x[0] == 'p']

    def test_a_sum_is_kept_and_listed(self):
        self.assertIn('5-2 = 3', self.texts())
        self.assertIn('kept as typed, in a sum: 5-2', self.done.stdout)

    def test_a_comparison_keeps_its_variable(self):
        self.assertIn('p less than 0.05 and p less than or equal to 0.05', self.texts())
        self.assertIn('We need p less than or equal to 0.05.', self.texts())   # a full stop after it

    def test_plus_or_minus_follows_the_house_style(self):
        self.assertIn('Flippers of 190 plus or minus 6.5 mm', self.texts())
        style = os.path.join(self.dir, 'signs-as-typed.md')
        with open(style, 'w', encoding='utf-8') as fh:
            fh.write("### Short math and signs in the companion's text\n"
                     '- **My choice:** comparison signs, plus or minus, and ranges as on the slide.\n')
        out = os.path.join(self.dir, 'as-typed.docx')
        done = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), self.deck,
                               '-o', out, '--house-style', style], capture_output=True, text=True)
        self.assertEqual(done.returncode, 0, done.stderr[-500:])
        self.assertIn('Flippers of 190 ± 6.5 mm', [x[2] for x in body(out) if x[0] == 'p'])

    def test_a_comparison_with_a_sum_is_kept(self):
        self.assertIn('Then x < 5-2', self.texts())
        self.assertIn('And 5-2 < 4', self.texts())

    def test_a_real_range_still_reads_to(self):
        self.assertIn('Ages 18 to 44', self.texts())
        self.assertIn('A spike of p=1 around value 4 to 5', self.texts())   # = elsewhere

    def test_a_link_in_a_sentence_stays_a_link(self):
        d = Document(self.out)
        links = [h for p in d.paragraphs for h in p.hyperlinks]
        self.assertEqual([(h.text, h.address) for h in links],
                         [('Download the survey data', 'https://example.org/survey.csv')])

    def test_a_repeated_address_on_another_slide_is_listed_too(self):
        self.assertIn('the link "The survey data" (https://example.org/survey.csv) is not a link',
                      self.done.stdout)

    def test_a_link_not_kept_is_listed(self):
        self.assertIn('the link "The codebook" (https://example.org/codebook.pdf) is not a link in '
                      'the companion', self.done.stdout)

    def test_a_title_from_the_file_name_is_flagged(self):
        self.assertEqual(Document(self.out).core_properties.title, 'lesson')
        self.assertIn('the document title is the file name, "lesson"', self.done.stdout)

    def test_the_word_file_is_not_dated_2013_or_signed_by_the_library(self):
        props = Document(self.out).core_properties
        self.assertEqual((props.author, props.comments), ('', ''))
        self.assertGreater(props.created.year, 2025)
        self.assertEqual(props.created, props.modified)

class Slips(unittest.TestCase):
    '''Slips seen in the companion on the demo deck: a title's colon followed by a comma, a space
    left before ?? where quote marks were removed, a capital kept after a colon became a comma,
    letter tiles apart from their words, and a short equation laid on a figure.'''
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.mkdtemp()
        cls.deck = slips_deck(os.path.join(cls.dir, 'slips.pptx'), cls.dir)
        cls.out = os.path.join(cls.dir, 'slips.docx')
        style = os.path.join(cls.dir, 'fewer-marks.md')         # quote marks and colons aren't kept
        with open(style, 'w', encoding='utf-8') as fh:
            fh.write('### Quote marks and colons\n'
                     '- **My choice:** keep to a minimum; colons become commas or are dropped\n')
        cls.done = subprocess.run([sys.executable, os.path.join(TOOLS, 'pptx2word.py'), cls.deck,
                                   '-o', cls.out, '--house-style', style], capture_output=True, text=True)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.dir, ignore_errors=True)

    def texts(self):
        self.assertEqual(self.done.returncode, 0, self.done.stderr[-500:])
        return [x[2] for x in body(self.out) if x[0] == 'p']

    def test_a_title_over_two_lines_after_a_colon(self):
        self.assertIn('Slide 1: Stat 101: Data, Models, and Society', self.texts())

    def test_no_space_left_before_question_marks(self):
        self.assertIn('What constitutes many??', self.texts())
        self.assertIn('Knit .Rmd to a pdf', self.texts())          # a quoted word keeps its space

    def test_a_common_word_after_a_colon_is_lowercased(self):
        texts = self.texts()
        self.assertIn('Note, you\u2019ll see n minus 1 later', texts)
        self.assertIn('Credit, Okafor drew this', texts)             # a name keeps its capital
        self.assertTrue(any(t.endswith('= 0. The model fits exactly') for t in texts), texts)

    def test_letter_tiles_join_their_words(self):
        texts = self.texts()
        self.assertIn('G, Generative', texts)
        self.assertIn('The model generates new, original text', texts)
        self.assertIn('P, Pre-Trained. The model is trained before you use it', texts)
        self.assertNotIn('G', texts); self.assertNotIn('P', texts)

    def test_a_short_equation_on_a_figure(self):
        texts = self.texts()
        self.assertEqual(texts.count('mu equals 190'), 3)   # 190.1, greater than, or not said: kept
        out = self.done.stdout
        self.assertIn('the label "mu equals 190" on a figure is left out; its description already '
                      'says it', out)
        self.assertIn('the label "mu equals 190" on a figure is written as words', out)


class NumbersAndHiddenObjects(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmp.cleanup()

    def convert(self, *boxes):
        '''The companion's lines, and the converter's output, for a slide with these text boxes:
        (text, left, top in inches, turned off in the Selection Pane).'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'A fair die'
        for text, x, y, off in boxes:
            box = s.shapes.add_textbox(Inches(x), Inches(y), Inches(3 if len(text) > 2 else 0.6),
                                       Inches(0.5))
            box.text_frame.text = text
            if off: box._element.nvSpPr.cNvPr.set('hidden', '1')
        deck, out = (os.path.join(self.tmp.name, n) for n in ('die.pptx', 'die.docx'))
        prs.save(deck)
        done = convert_deck(deck, out)
        self.assertEqual(done.returncode, 0, done.stderr)
        return [(p.style.name, p.text) for p in Document(out).paragraphs][2:], done.stdout

    def test_an_answer_is_not_the_next_lines_step_number(self):
        lines, _ = self.convert(('Probability of rolling a 7?', 1, 2, False), ('0', 5, 2, False),
                                ('Probability of rolling a 4?', 1, 3, False), ('42', 5, 3, False),
                                ('Is the die fair, then?', 1, 5, False))
        self.assertEqual([t for _, t in lines],
                         ['Probability of rolling a 7?', '0', 'Probability of rolling a 4?', '42',
                          'Is the die fair, then?'])
        self.assertNotIn('List Number', [style for style, _ in lines])

    def test_a_number_beside_its_step_still_numbers_it(self):
        lines, _ = self.convert(('1', 0.5, 2, False), ('Roll the die once', 1.3, 2, False),
                                ('2', 0.5, 3, False), ('Write down the number', 1.3, 3, False))
        self.assertEqual(lines, [('List Number', 'Roll the die once'),
                                 ('List Number', 'Write down the number')])

    def test_an_object_turned_off_is_left_out(self):
        lines, said = self.convert(('What is the chance of a 7?', 1, 2, False),
                                   ('There is no 7 on a die', 1, 3, True))
        self.assertEqual([t for _, t in lines], ['What is the chance of a 7?'])
        self.assertIn('slide 1: turned off in the Selection Pane, so left out', said)

    def test_an_answer_above_the_next_question(self):
        lines, _ = self.convert(('How many?', 1, 2, False), ('42', 1, 2.6, False),
                                ('Why?', 1, 3.2, False))
        self.assertEqual([t for _, t in lines], ['How many?', '42', 'Why?'])

    def test_an_answer_with_punctuation_is_an_answer_too(self):
        for answer in ('42.', '02', '7)'):
            lines, _ = self.convert(('How many?', 1, 2, False), (answer, 1, 2.6, False),
                                    ('Why?', 1, 3.2, False))
            self.assertEqual([t for _, t in lines], ['How many?', answer, 'Why?'])
            self.assertNotIn('List Number', [style for style, _ in lines])

    def test_steps_after_a_question(self):
        lines, _ = self.convert(('How do we test it?', 1, 1.5, False),
                                ('1.', 0.5, 2.5, False), ('State a hypothesis', 1.3, 2.5, False),
                                ('2.', 0.5, 3.5, False), ('Collect the data', 1.3, 3.5, False))
        self.assertEqual(lines[1:], [('List Number', 'State a hypothesis'),
                                     ('List Number', 'Collect the data')])

    def test_steps_above_their_text(self):
        lines, said = self.convert(('01', 1, 2, False), ('Plan the survey', 1, 2.6, False),
                                   ('02', 5, 2, False), ('Draft the questions', 5, 2.6, False),
                                   ('07', 1, 6, False))
        self.assertEqual(lines, [('List Number', 'Plan the survey'),
                                 ('List Number', 'Draft the questions'), ('Normal', '07')])
        self.assertIn('a box holding only the number 07', said)

    def test_an_equation_beside_the_title_slides_text(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[0])
        s.shapes.title.text = 'The model'
        s.placeholders[1].text = 'Statistics 101'
        for y, text, math in ((5, 'Coefficient: ', True), (5.8, 'Read chapter 2', False),
                              (6.6, '', True)):
            box = s.shapes.add_textbox(Inches(1), Inches(y), Inches(3), Inches(0.5))
            box.text_frame.text = text
            if math: box.text_frame.paragraphs[0]._p.append(inline_math(BETA0))
        deck, out = (os.path.join(self.tmp.name, n) for n in ('t.pptx', 't.docx'))
        prs.save(deck)
        self.assertEqual(convert_deck(deck, out).returncode, 0)
        doc = Document(out)
        self.assertEqual([p.text for p in doc.paragraphs][1:],
                         ['Slide 1: The model', 'Statistics 101', 'Coefficient: beta sub 0',
                          'Read chapter 2', ''])
        self.assertEqual(len(list(doc.element.body.iter('{%s}oMath' % M))), 1)

    def test_an_equation_made_live_on_the_title_slide_keeps_its_place(self):
        '''live_equation.py wraps the whole box, which python-pptx then leaves out of its shapes.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[0])
        s.shapes.title.text = 'The model'
        s.placeholders[1].text = 'Statistics 101'
        for y, text in ((5, 'x=3'), (5.8, 'Now substitute the value above.')):
            box = s.shapes.add_textbox(Inches(1), Inches(y), Inches(4), Inches(0.5))
            box.text_frame.text = text
            if text == 'x=3': number = box.shape_id
        deck, live, out = (os.path.join(self.tmp.name, n)
                           for n in ('t.pptx', 'live.pptx', 't.docx'))
        prs.save(deck)
        done = subprocess.run([sys.executable, os.path.join(TOOLS, 'live_equation.py'), deck,
                               '--slide', '1', '--id', str(number), '--latex', 'x = 3', '-o', live],
                              capture_output=True, text=True)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertEqual(convert_deck(live, out).returncode, 0)
        lines = [p.text or ('(equation)' if p._p.find('.//{%s}oMath' % M) is not None else '')
                 for p in Document(out).paragraphs]
        self.assertEqual(lines[1:], ['Slide 1: The model', 'Statistics 101', '(equation)',
                                     'Now substitute the value above.'])

    def test_titles_that_differ_by_a_sign_are_two_slides(self):
        for one, two in (('p < 0.05', 'p > 0.05'), ('Mean = \u22122', 'Mean = 2'),
                         ('\u03b1', '\u03b2')):
            prs = Presentation()
            for title in (one, two):
                s = prs.slides.add_slide(prs.slide_layouts[5])
                s.shapes.title.text = title
                s.shapes.add_textbox(Inches(1), Inches(3), Inches(8), Inches(1)) \
                    .text_frame.text = 'Reject the null hypothesis'
            deck, out = (os.path.join(self.tmp.name, n) for n in ('two.pptx', 'two.docx'))
            prs.save(deck)
            done = run_settings(deck, out, SLIDE_HEADINGS=True, BUILD_RANGES=True)
            self.assertEqual(done.returncode, 0, done.stderr)
            self.assertEqual([p.text for p in Document(out).paragraphs][1:],
                             [f'Slide 1: {one}', 'Reject the null hypothesis',
                              f'Slide 2: {two}', 'Reject the null hypothesis'])

    def test_a_limit_is_never_rounded(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'Limits'
        lines = ('It holds when the count is less than 1,049',
                 'It costs less than $10,001.50 for each one', 'We asked about 1,749 people in all',
                 'We asked about 170,800 people in all', 'It cost about 1,200,000,000 in all',
                 'It holds when the cost is less than 123,456,700,000')
        s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3)) \
            .text_frame.text = '\n'.join(lines)
        deck, out = (os.path.join(self.tmp.name, n) for n in ('n.pptx', 'n.docx'))
        prs.save(deck)
        for rule, said in (('digits', ('1049', '1749', 'less than 123456.7 million')),
                           ('words', ('one thousand forty', 'one thousand seven hundred',
                                      'less than 123456.7 million'))):
            self.assertEqual(run_settings(deck, out, NUMBER_RULE=rule).returncode, 0)
            text = '\n'.join(p.text for p in Document(out).paragraphs)
            for x in (*said, '10001.50 dollars', '170.8 thousand', '1.2 billion'):
                self.assertIn(x, text)


if __name__ == '__main__':
    unittest.main()
