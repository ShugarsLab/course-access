'''Tests for guard.py: a deck with a lock file beside it (PowerPoint's, Word's for a long name, or
LibreOffice's) is reported open and never written; a write snapshots the deck first, never over an
earlier snapshot, and records itself, so a later read can say the deck hasn't been saved since;
and a new output file is written without either.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import contextlib, io, os, subprocess, sys, tempfile, unittest
from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
import guard


def run(*args):
    '''Run guard.py; returns the CompletedProcess.'''
    return subprocess.run([sys.executable, os.path.join(TOOLS, 'guard.py'), *args],
                          capture_output=True, text=True)


def read_bytes(path):
    with open(path, 'rb') as fh:
        return fh.read()


def quietly(fn, *args):
    '''Call fn, keeping what it prints; returns (its result, the printout).'''
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        result = fn(*args)
    return result, out.getvalue()


class GuardTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.deck = self.path('lesson.pptx')
        self.prs = Presentation()
        self.prs.slides.add_slide(self.prs.slide_layouts[5]).shapes.title.text = 'Survey lab'
        self.prs.save(self.deck)

    def tearDown(self):
        self.tmp.cleanup()

    def path(self, *parts):
        return os.path.join(self.tmp.name, *parts)

    def lock(self, name):
        with open(self.path(name), 'w') as fh:
            fh.write('')

    def snapshots(self):
        d = self.path(guard.SNAPDIR)
        return sorted(os.listdir(d)) if os.path.isdir(d) else []

    def test_a_deck_with_no_lock_is_not_open(self):
        st = guard.status(self.deck)
        self.assertFalse(st['locked'])
        self.assertTrue(st['safe_to_write'])
        self.assertIsNone(st['last_write'])
        done = run('status', self.deck)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('not open; last script write: none recorded', done.stdout)

    def test_each_kind_of_lock_file_marks_the_deck_open(self):
        long_deck = self.path('Week 3 lecture.pptx')
        self.prs.save(long_deck)
        cases = [(self.deck, '~$lesson.pptx'),                    # PowerPoint
                 (long_deck, '~$ek 3 lecture.pptx'),              # Word, for a long name
                 (self.deck, '.~lock.lesson.pptx#')]              # LibreOffice
        for deck, name in cases:
            with self.subTest(lock=name):
                self.lock(name)
                self.assertEqual(guard.lock_files(deck), [self.path(name)])
                self.assertTrue(guard.status(deck)['locked'])
                done = run('status', deck)
                self.assertEqual(done.returncode, 1)
                self.assertIn('OPEN', done.stdout)
                os.remove(self.path(name))

    def test_a_read_of_an_open_deck_warns_and_goes_on(self):
        self.lock('~$lesson.pptx')
        ok, printed = quietly(guard.report, self.deck, 'read')
        self.assertTrue(ok)
        self.assertIn('is open', printed)
        self.assertIn('Reading it anyway', printed)

    def test_a_write_to_an_open_deck_is_refused_and_changes_nothing(self):
        self.lock('~$lesson.pptx')
        before = read_bytes(self.deck)
        ok, printed = quietly(guard.report, self.deck, 'write')
        self.assertFalse(ok)
        self.assertIn('Not writing', printed)
        self.prs.slides.add_slide(self.prs.slide_layouts[5])
        with self.assertRaises(SystemExit):
            quietly(guard.save, self.prs, self.deck)
        self.assertEqual(read_bytes(self.deck), before)
        self.assertEqual(self.snapshots(), [])

    def test_a_write_snapshots_the_deck_first_and_is_recorded(self):
        before = read_bytes(self.deck)
        self.prs.slides.add_slide(self.prs.slide_layouts[5])
        snap, _ = quietly(guard.save, self.prs, self.deck)
        self.assertTrue(os.path.exists(snap))
        self.assertEqual(os.path.dirname(snap), self.path(guard.SNAPDIR))
        self.assertEqual(read_bytes(snap), before)                # the deck as it was
        self.assertEqual(len(Presentation(self.deck).slides), 2)  # the deck as written
        st = guard.status(self.deck)
        self.assertTrue(st['unchanged_since_last_write'])
        self.assertIsNotNone(st['last_write'])
        self.assertTrue(os.path.exists(self.path(guard.LEDGER)))
        _, printed = quietly(guard.report, self.deck, 'read')
        self.assertIn('has not been saved since the last script write', printed)

    def test_a_save_elsewhere_after_the_write_is_seen(self):
        quietly(guard.save, self.prs, self.deck)
        st = os.stat(self.deck)
        os.utime(self.deck, (st.st_atime, st.st_mtime + 60))     # saved again, a minute later
        self.assertFalse(guard.status(self.deck)['unchanged_since_last_write'])
        _, printed = quietly(guard.report, self.deck, 'read')
        self.assertEqual(printed, '')

    def test_snapshots_in_the_same_second_are_all_kept(self):
        first = guard.snapshot(self.deck)
        second = guard.snapshot(self.deck)
        third = guard.snapshot(self.deck)
        self.assertEqual(len({first, second, third}), 3)
        self.assertEqual(len(self.snapshots()), 3)
        for snap in (first, second, third):
            self.assertEqual(read_bytes(snap), read_bytes(self.deck))

    def test_the_command_line_snapshot(self):
        done = run('snapshot', self.deck)
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('copied to', done.stdout)
        self.assertEqual(len(self.snapshots()), 1)

    def test_a_new_output_file_is_written_without_a_snapshot(self):
        before = read_bytes(self.deck)
        out = self.path('lesson_review.pptx')
        self.assertIsNone(guard.save(self.prs, self.deck, out))
        self.assertTrue(os.path.exists(out))
        self.assertEqual(read_bytes(self.deck), before)
        self.assertEqual(self.snapshots(), [])

    def test_an_existing_output_file_is_treated_like_the_deck(self):
        out = self.path('lesson_review.pptx')
        self.prs.save(out)
        self.lock('~$lesson_review.pptx')
        with self.assertRaises(SystemExit):
            quietly(guard.save, self.prs, self.deck, out)
        os.remove(self.path('~$lesson_review.pptx'))
        snap, _ = quietly(guard.save, self.prs, self.deck, out)
        self.assertTrue(os.path.basename(snap).startswith('lesson_review_'))

    def test_the_ledger_keeps_each_deck_in_the_folder(self):
        other = self.path('other.pptx')
        self.prs.save(other)
        quietly(guard.save, self.prs, self.deck)
        quietly(guard.save, self.prs, other)
        self.assertTrue(guard.status(self.deck)['unchanged_since_last_write'])
        self.assertTrue(guard.status(other)['unchanged_since_last_write'])


if __name__ == '__main__':
    unittest.main()
