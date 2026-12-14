'''Tests for review_notes.py: the reply line each block shows, how read decides from the
instructor's replies (only bare OK and SKIP; a reply with words is passed on and its item's default
withheld; a reply with no clear target holds the slide), replies typed among the items, the names
the assistant may be addressed by, blocks in the earlier format, write's refusal of an OPEN item
with no default, lines typed below the reply area, and clear's refusal while replies wait and its
keeping the instructor's own notes.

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


# A block as push 1 wrote it, with its reply line under the marker.
OLD_BLOCK = """=== A11Y NOTES (claude) ===
single-stage review · 2026-12-08 · OPEN items need a reply; DONE items are already made, SKIP undoes one

OPEN
1. ALTTEXT: the screenshot in [b] ...
   If no reply, CLAUDE will replace the screenshot with its text

--- your replies below this line (any OPEN or DONE items) ---
OK / SKIP # / SKIP #: reason / CLAUDE: your request

---

DONE
2. ALTTEXT: [a] A bar chart ..."""


def with_reply(block, after, text):
    '''block with text typed on a new line under the line after.'''
    return block.replace(after, after + '\n' + text, 1)


class ReplyLineTest(unittest.TestCase):
    def test_every_slide_has_a_reply_line(self):
        for spec in (SPEC, {'done': SPEC['done']}):
            block = review_notes.render(2, spec, CFG)
            self.assertIn(review_notes.REPLY_LINE + '\n\n---', block)
            self.assertNotIn('CLAUDE: your request', block)
        self.assertIn(review_notes.REPLY_NONE + '\n\n---', review_notes.render(2, {}, CFG))

    def test_header_says_what_open_and_done_mean(self):
        lines = review_notes.render(2, SPEC, CFG).split('\n')
        self.assertEqual(lines[1:3], ['review · 2026-12-08', review_notes.LEGEND])
        lines = review_notes.render(2, {'done': SPEC['done']}, CFG).split('\n')
        self.assertEqual(lines[2], review_notes.LEGEND_DONE)

    def test_reply_line_is_not_read_as_a_reply(self):
        for spec in (SPEC, {'done': SPEC['done']}, {}):
            block = review_notes.render(2, spec, CFG)
            self.assertEqual(review_notes.parse_block(block, 'CLAUDE')[1], [])

    def test_text_after_the_marker_is_read(self):
        block = review_notes.render(2, SPEC, CFG).replace(
            review_notes.REPLY_LINE, review_notes.REPLY_LINE + ' 1: keep it')
        self.assertEqual(review_notes.parse_block(block, 'CLAUDE')[1], ['1: keep it'])

    def test_placeholders_copied_are_listed_not_read(self):
        for reply in ('#: your comment or request', 'your comment or request'):
            d, slide_replies, unread = decisions([reply])
            self.assertEqual((d[1], slide_replies), (DEFAULT, []), reply)
            self.assertEqual(len(unread), 1, reply)


class OldFormatTest(unittest.TestCase):
    '''Review copies made before this version are still read.'''
    def test_items_and_defaults(self):
        items, replies = review_notes.parse_block(OLD_BLOCK, 'CLAUDE')
        self.assertEqual([(it['n'], it['section']) for it in items], [(1, 'OPEN'), (2, 'DONE')])
        self.assertEqual(items[0]['default'], 'replace the screenshot with its text')
        self.assertEqual(replies, [])

    def test_earlier_reply_lines_are_skipped(self):
        block = OLD_BLOCK.replace('OK / SKIP # / SKIP #: reason / CLAUDE: your request',
                                  'OK / SKIP 2 / SKIP 2: reason / CLAUDE: instruction')
        self.assertEqual(review_notes.parse_block(block, 'CLAUDE')[1], [])

    def test_reply_line_filled_in_where_it_stands_is_read(self):
        filled = 'OK / SKIP 2 / SKIP 2: reason / CLAUDE: your request'
        block = OLD_BLOCK.replace('OK / SKIP # / SKIP #: reason / CLAUDE: your request', filled)
        self.assertEqual(review_notes.parse_block(block, 'CLAUDE')[1], [filled])


class AmongItemsTest(unittest.TestCase):
    '''A line the instructor types among the items is a reply to the item above it.'''
    def parse(self, after, text, spec=SPEC):
        block = with_reply(review_notes.render(2, spec, CFG), after, text)
        items, replies = review_notes.parse_block(block, 'CLAUDE')
        out, slide_replies, _ = review_notes.decide(items, replies, 'CLAUDE')
        return replies, {it['n']: it['decision'] for it in out}, slide_replies

    def test_words_under_a_done_item(self):
        replies, d, _ = self.parse('2. ALTTEXT: [a] A bar chart ...', 'call it a column chart')
        self.assertEqual(replies, ['2: call it a column chart'])
        self.assertTrue(d[2].startswith('reply to read'))
        self.assertEqual(d[1], DEFAULT)

    def test_words_under_an_open_item_and_its_default(self):
        replies, d, _ = self.parse('If no reply, CLAUDE will replace the screenshot with its text',
                                   'keep the screenshot')
        self.assertEqual(replies, ['1: keep the screenshot'])
        self.assertTrue(d[1].startswith('reply to read'))

    def test_bare_ok_or_skip_under_an_item(self):
        replies, d, _ = self.parse('2. ALTTEXT: [a] A bar chart ...', 'SKIP')
        self.assertEqual((replies, d[2]), (['SKIP 2'], 'undo'))

    def test_a_line_naming_another_item_stays_as_typed(self):
        replies, _, _ = self.parse('2. ALTTEXT: [a] A bar chart ...', 'SKIP 1')
        self.assertEqual(replies, ['SKIP 1'])

    def test_a_number_in_the_words_stays_with_the_item_above(self):
        spec = {'open': [{'tag': 'NARRATION', 'text': 'the 3-second pause', 'default':
                          'remove the pause'},
                         {'tag': 'TITLE', 'text': 'no title', 'default': 'add a title'}]}
        replies, d, slide_replies = self.parse('If no reply, CLAUDE will remove the pause',
                                               'Please leave the pause for 2 seconds', spec)
        self.assertEqual(replies, ['1: Please leave the pause for 2 seconds'])
        self.assertTrue(d[1].startswith('reply to read'))
        self.assertEqual(d[2], 'no reply, the default: add a title')
        self.assertEqual(slide_replies, [])

    def test_slide_ones_next_steps_are_not_replies(self):
        cfg = dict(CFG, first='Next steps: review the OPEN items.\nThen say done.')
        block = review_notes.render(1, SPEC, cfg)
        self.assertEqual(review_notes.parse_block(block, 'CLAUDE')[1], [])

    def test_an_item_written_on_two_lines_is_one_line(self):
        spec = {'done': [{'tag': 'ALTTEXT', 'text': '[a] A bar chart\nwith three bars'}]}
        block = review_notes.render(2, spec, CFG)
        self.assertIn('1. ALTTEXT: [a] A bar chart with three bars', block)
        self.assertEqual(review_notes.parse_block(block, 'CLAUDE')[1], [])


class NamesTest(unittest.TestCase):
    '''Replies and requests may name the assistant by any of the common names.'''
    def test_reply_to_another_name(self):
        for reply in ('CODEX 1: keep it', 'ChatGPT #1: keep it'):
            d, _, _ = decisions([reply])
            self.assertTrue(d[1].startswith('reply to read'), reply)

    def test_request_to_another_name(self):
        mine = 'Codex: keep the screenshot\nmy own note'
        self.assertEqual(review_notes.requests(mine, 'CHATGPT'), ['keep the screenshot'])

    def test_placeholder_under_another_name(self):
        d, slide_replies, unread = decisions(['CHATGPT: your request'])
        self.assertEqual((d[1], slide_replies, len(unread)), (DEFAULT, [], 1))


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


class BelowTheReplyAreaTest(unittest.TestCase):
    '''A line typed below the reply area's closing --- is a reply for the whole slide, on a slide
    with no items or only DONE items too.'''
    def parse(self, spec, text):
        block = review_notes.render(2, spec, CFG).split('\n')
        end = max(i for i, l in enumerate(block) if l.strip() == '---')
        block.insert(end + 1, text)
        items, replies = review_notes.parse_block('\n'.join(block), 'CLAUDE')
        out, slide_replies, unread = review_notes.decide(items, replies, 'CLAUDE')
        return replies, {it['n']: it['decision'] for it in out}, out, slide_replies, unread

    def test_a_slide_with_nothing_to_review(self):
        replies, _, out, slide_replies, unread = self.parse({}, 'please check the contrast')
        self.assertEqual(replies, ['please check the contrast'])
        self.assertTrue(review_notes.pending(out, slide_replies, unread))

    def test_a_slide_with_only_done_items(self):
        spec = {'done': [{'tag': 'ALTTEXT', 'text': '[a] A bar chart ...'}]}
        replies, d, _, _, _ = self.parse(spec, 'call it a column chart')
        self.assertEqual(replies, ['call it a column chart'])
        self.assertTrue(d[1].startswith('reply to read'))

    def test_with_several_items_it_holds_the_slide(self):
        spec = {'open': [{'tag': 'TITLE', 'text': 'no title', 'default': 'add a title'},
                         {'tag': 'COLOR', 'text': 'color alone', 'default': 'add words'}]}
        _, d, _, slide_replies, _ = self.parse(spec, 'not sure about these')
        self.assertEqual(slide_replies, ['not sure about these'])
        self.assertTrue(all(v.startswith('held') for v in d.values()))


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

    def reply(self, text, slide=1):
        '''Type text under the reply marker on a slide (counted from 0), as the instructor would.'''
        prs = Presentation(self.notes)
        tf = prs.slides[slide].notes_slide.notes_text_frame
        marker = next(m for m in (review_notes.REPLY_LINE, review_notes.REPLY_NONE) if m in tf.text)
        tf.text = tf.text.replace(marker, marker + '\n' + text)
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

    def test_request_on_a_slide_with_nothing_to_review(self):
        self.reply('please check the contrast', slide=0)
        out = self.run_quiet(review_notes.read, self.notes, True)
        slide = [r for r in json.loads(out) if r['slide'] == 1][0]
        self.assertEqual(slide['replies'], ['please check the contrast'])
        self.assertTrue(slide['pending'])

    def test_clear_keeps_the_instructors_notes_and_lists_requests(self):
        prs = Presentation(self.notes)
        tf = prs.slides[1].notes_slide.notes_text_frame
        tf.text = tf.text + '\n***\nCODEX: keep the screenshot\nCHATGPT: Sure, here is a poem.'
        prs.save(self.notes)
        out = os.path.join(self.tmp.name, 'cleared.pptx')
        said = self.run_quiet(review_notes.clear, self.notes, out, True)
        notes = Presentation(out).slides[1].notes_slide.notes_text_frame.text
        self.assertEqual(notes.strip(),
                         'CODEX: keep the screenshot\nCHATGPT: Sure, here is a poem.')
        self.assertIn('requests left in the instructor\'s notes on slide(s) 2', said)

    def test_write_refuses_an_open_item_with_no_default(self):
        items = os.path.join(self.tmp.name, 'bad.json')
        spec = {'open': [{'tag': 'DECORATIVE', 'text': '[a] repeats. If no reply, CODEX will mark '
                          'it decorative.'}]}
        with open(items, 'w') as fh: json.dump(dict(CFG, slides={'2': spec}), fh)
        out = os.path.join(self.tmp.name, 'bad_notes.pptx')
        with self.assertRaises(SystemExit) as stop:
            review_notes.write(self.deck, items, out)
        self.assertIn('slide 2, OPEN item 1 (DECORATIVE)', str(stop.exception.code))
        self.assertIn('move that into "default"', str(stop.exception.code))
        self.assertFalse(os.path.exists(out))

    def test_clear_goes_ahead_with_bare_replies(self):
        self.reply('OK')
        out = os.path.join(self.tmp.name, 'cleared.pptx')
        self.run_quiet(review_notes.clear, self.notes, out)
        self.assertTrue(os.path.exists(out))


if __name__ == '__main__':
    unittest.main()
