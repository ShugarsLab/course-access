'''Tests for review_notes.py: the reply line each block shows, how read decides from the
instructor's replies (only bare OK and SKIP; a reply with words is passed on and its item's default
withheld; a reply with no clear target holds the slide), and clear's refusal while replies wait.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import contextlib, io, json, os, sys, tempfile, unittest
from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
import review_notes

CFG = {'assistant': 'CLAUDE', 'date': '2026-12-08', 'mode': 'single-stage review'}
SPEC = {'open': [{'tag': 'ALTTEXT', 'text': 'the screenshot in [b] ...',
                  'default': 'replace the screenshot with its text'}],
        'done': [{'tag': 'ALTTEXT', 'text': '[a] A bar chart ...'}]}
DEFAULT = 'no reply, the default: replace the screenshot with its text'


def decisions(replies, requests=()):
    '''Each item's decision, the replies for the slide, and the replies not placed, for SPEC's
    block with these replies.'''
    block = review_notes.render(2, SPEC, CFG)
    items, _ = review_notes.parse_block(block, 'CLAUDE')
    out, slide_replies, unread = review_notes.decide(items, replies, 'CLAUDE', requests)
    return {it['n']: it['decision'] for it in out}, slide_replies, unread


class ReplyLineTest(unittest.TestCase):
    def test_reply_line_shows_placeholders(self):
        block = review_notes.render(2, SPEC, CFG)
        self.assertIn('OK / SKIP # / SKIP #: reason / CLAUDE: your request', block)

    def test_reply_line_is_not_read_as_a_reply(self):
        block = review_notes.render(2, SPEC, CFG)
        _, replies = review_notes.parse_block(block, 'CLAUDE')
        self.assertEqual(replies, [])

    def test_earlier_reply_line_is_not_read_either(self):
        block = review_notes.render(2, SPEC, CFG).replace(
            'OK / SKIP # / SKIP #: reason / CLAUDE: your request',
            'OK / SKIP 2 / SKIP 2: reason / CLAUDE: instruction')
        self.assertEqual(review_notes.parse_block(block, 'CLAUDE')[1], [])

    def test_reply_line_filled_in_where_it_stands_is_read(self):
        filled = 'OK / SKIP 2 / SKIP 2: reason / CLAUDE: your request'
        block = review_notes.render(2, SPEC, CFG).replace(
            'OK / SKIP # / SKIP #: reason / CLAUDE: your request', filled)
        self.assertEqual(review_notes.parse_block(block, 'CLAUDE')[1], [filled])


class BareRepliesTest(unittest.TestCase):
    def test_skip_with_and_without_hash(self):
        for reply in ('SKIP 2', 'SKIP #2', 'skip 2.'):
            d, _, unread = decisions([reply])
            self.assertEqual(d, {1: DEFAULT, 2: 'undo'}, reply)
            self.assertEqual(unread, [])

    def test_several_on_one_line(self):
        d, _, _ = decisions(['OK 1, SKIP 2'])
        self.assertEqual(d[1], 'approved: replace the screenshot with its text')
        self.assertEqual(d[2], 'undo')
        d, _, _ = decisions(['SKIP 1, 2'])
        self.assertEqual(d, {1: 'declined', 2: 'undo'})

    def test_ok_with_no_number_is_every_item(self):
        d, _, _ = decisions(['OK'])
        self.assertEqual(d, {1: 'approved: replace the screenshot with its text', 2: 'approved'})

    def test_ok_and_skip_on_one_item(self):
        d, _, unread = decisions(['OK 2', 'SKIP 2'])
        self.assertEqual(d[2], 'conflicting replies: ask')
        self.assertEqual(len(unread), 1)


class WordedRepliesTest(unittest.TestCase):
    '''Replies with words, as instructors write them: passed on, never decided by the script.'''
    def test_replies_naming_an_item_withhold_its_default(self):
        for reply in ('SKIP 1 keep the screenshot', '1: keep it', 'Skip item 1',
                      'Claude, add a description for 1', 'CLAUDE #1: say which cells',
                      'SKIP 1: keep the screenshot'):
            d, slide_replies, unread = decisions([reply])
            self.assertEqual(d[1], f'reply to read: {reply} (default withheld)', reply)
            self.assertEqual(d[2], 'kept')
            self.assertEqual((slide_replies, unread), ([], []))

    def test_every_item_a_reply_names(self):
        spec = {'open': [{'tag': 'CONTENT', 'text': x, 'default': f'change {x}'} for x in 'abc']}
        block = review_notes.render(2, spec, CFG)
        items, _ = review_notes.parse_block(block, 'CLAUDE')
        for reply in ('SKIP 1 and 2: keep the originals', 'OK 1, SKIP 2: keep the original'):
            out, _, _ = review_notes.decide(items, [reply], 'CLAUDE')
            d = {it['n']: it['decision'] for it in out}
            for n in (1, 2): self.assertTrue(d[n].startswith('reply to read'), reply)
            self.assertEqual(d[3], 'no reply, the default: change c')

    def test_a_request_on_a_done_item_is_not_decided_kept(self):
        d, _, _ = decisions(['SKIP 2 please add description for 2'])
        self.assertTrue(d[2].startswith('reply to read'))
        self.assertEqual(d[1], DEFAULT)

    def test_numbers_inside_the_text_are_not_items(self):
        d, slide_replies, _ = decisions(['CLAUDE: change 190.1 to 190'])
        self.assertEqual(slide_replies, ['CLAUDE: change 190.1 to 190'])
        self.assertTrue(d[1].startswith('held'))

    def test_no_clear_target_holds_the_slide(self):
        for reply in ('CLAUDE: [a] shorten this', 'OK / SKIP 2'):
            d, slide_replies, _ = decisions([reply])
            self.assertEqual(slide_replies, [reply])
            self.assertEqual(d[1], 'held: a reply on this slide to read (default withheld)')
            self.assertEqual(d[2], 'held: a reply on this slide to read')

    def test_hash_with_no_number_holds_the_slide(self):
        d, _, unread = decisions(['SKIP #'])
        self.assertTrue(d[1].startswith('held'))
        self.assertEqual(unread, ['SKIP #  (# with no item number)'])

    def test_placeholder_is_listed_not_read(self):
        for reply in ('CLAUDE: your request', 'CLAUDE: Your request.'):
            d, slide_replies, unread = decisions([reply])
            self.assertEqual((d[1], slide_replies), (DEFAULT, []))
            self.assertEqual(len(unread), 1, reply)

    def test_request_in_the_instructors_notes_holds_the_slide(self):
        d, slide_replies, _ = decisions([], requests=['Keep the screenshot.'])
        self.assertEqual(d[1], 'held: a reply on this slide to read (default withheld)')
        self.assertEqual(slide_replies, ['Keep the screenshot.'])


class DeckTest(unittest.TestCase):
    '''read and clear on a saved deck.'''
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        prs = Presentation()
        for _ in range(2): prs.slides.add_slide(prs.slide_layouts[6])
        self.deck = os.path.join(self.tmp.name, 'deck.pptx')
        prs.save(self.deck)
        items = os.path.join(self.tmp.name, 'items.json')
        with open(items, 'w') as fh: json.dump(dict(CFG, slides={'2': SPEC}), fh)
        self.notes = os.path.join(self.tmp.name, 'deck_notes.pptx')
        with contextlib.redirect_stdout(io.StringIO()):
            review_notes.write(self.deck, items, self.notes)

    def tearDown(self):
        self.tmp.cleanup()

    def reply(self, text):
        '''Type text under the reply line on slide 2, as the instructor would.'''
        prs = Presentation(self.notes)
        tf = prs.slides[1].notes_slide.notes_text_frame
        tf.text = tf.text.replace('CLAUDE: your request', 'CLAUDE: your request\n' + text)
        prs.save(self.notes)

    def run_quiet(self, fn, *args):
        out = io.StringIO()
        with contextlib.redirect_stdout(out): fn(*args)
        return out.getvalue()

    def test_read_names_the_slides_waiting(self):
        self.reply('SKIP 1 keep the screenshot')
        out = self.run_quiet(review_notes.read, self.notes, True)
        slide = [r for r in json.loads(out) if r['slide'] == 2][0]
        self.assertTrue(slide['pending'])
        self.assertIn('replies to read on slide(s) 2',
                      self.run_quiet(review_notes.read, self.notes))

    def test_clear_refuses_while_replies_wait(self):
        self.reply('SKIP 1 keep the screenshot')
        out = os.path.join(self.tmp.name, 'cleared.pptx')
        with self.assertRaises(SystemExit) as stop:
            review_notes.clear(self.notes, out)
        self.assertIn('slide(s) 2', str(stop.exception.code))
        self.assertFalse(os.path.exists(out))
        self.run_quiet(review_notes.clear, self.notes, out, True)
        self.assertTrue(os.path.exists(out))

    def test_clear_goes_ahead_with_bare_replies(self):
        self.reply('OK')
        out = os.path.join(self.tmp.name, 'cleared.pptx')
        self.run_quiet(review_notes.clear, self.notes, out)
        self.assertTrue(os.path.exists(out))


if __name__ == '__main__':
    unittest.main()
