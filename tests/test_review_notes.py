'''Tests for review_notes.py: the reply line each block shows, how read decides from the
instructor's replies (only bare OK and SKIP; a reply with words is passed on and its item's default
withheld; a reply with no clear target holds the slide), replies typed among the items and
above them, the names the assistant may be addressed by, blocks in the earlier format, write's
refusal of an OPEN item with no default, or whose OK is said only in its text, an unfinished reply,
lines typed below the reply area, and clear's refusal while replies wait and its keeping the
instructor's own notes; what OK approves when an item gives a proposal; and, with the copy sent, edits typed inside items,
missing blocks, moved and deleted slides, a save with no edits, and a second hand-back; and the
refusal to remove a block while the *** line above the instructor's notes is gone or changed.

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


# A block in the earlier format, with its reply line under the marker.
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
    def test_slide_1_with_next_steps_has_something_to_do(self):
        cfg = dict(CFG, first='NEXT STEPS\n6 OPEN items, on slides 4 and 7.')
        for spec in ({'done': SPEC['done']}, {}):
            block = review_notes.render(1, spec, cfg)
            self.assertIn('6 OPEN items', block)
            self.assertNotIn('NO ACTION NEEDED', block)
            self.assertEqual(block.split('\n')[2], review_notes.LEGEND_FIRST)
        items, _ = review_notes.parse_block(review_notes.render(1, {'done': SPEC['done']}, cfg),
                                            'CLAUDE')
        self.assertEqual([it['section'] for it in items], ['DONE'])
        self.assertIn('NO ACTION NEEDED', review_notes.render(2, {'done': SPEC['done']}, cfg))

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


class AboveTheItemsTest(unittest.TestCase):
    '''A line the instructor types above the items, or above the reply marker on a slide with
    nothing open, is a reply for the whole slide.'''
    ASK = 'Please make this chart bigger'

    def above(self, spec, after, n=2, cfg=CFG, same_line=False, sent=False):
        block = review_notes.render(n, spec, cfg)
        lines = block.split('\n')
        at = next(i for i, l in enumerate(lines) if l.startswith(after))
        if same_line: lines[at] += ' ' + self.ASK
        else: lines.insert(at + 1, self.ASK)
        return review_notes.typed_above('\n'.join(lines), block if sent else '', n == 1)

    def test_nothing_typed_gives_nothing(self):
        first = dict(CFG, first='NEXT STEPS\n6 OPEN items, on slides 4 and 7.')
        for n, cfg in ((1, CFG), (2, CFG), (1, first)):
            for spec in (SPEC, {'done': SPEC['done']}, {}):
                block = review_notes.render(n, spec, cfg)
                self.assertEqual(review_notes.typed_above(block, '', n == 1), [])
                self.assertEqual(review_notes.typed_above(block, block, n == 1), [])
        self.assertEqual(review_notes.typed_above(OLD_BLOCK), [])

    def test_a_line_typed_above_is_found(self):
        for spec, after in (({}, 'NO ACTION NEEDED'), ({}, '==='), (SPEC, 'OPEN: your'),
                            ({'done': SPEC['done']}, 'NO ACTION NEEDED')):
            for same_line in (False, True):
                if after == '===' and same_line: continue      # the header itself is then changed
                for sent in (False, True):
                    with self.subTest(after=after, same_line=same_line, sent=sent):
                        found = self.above(spec, after, same_line=same_line, sent=sent)
                        self.assertEqual(len(found), 1, found)
                        self.assertTrue(found[0].endswith(self.ASK), found)

    def test_among_the_first_slides_next_steps_it_takes_the_copy_sent(self):
        cfg = dict(CFG, first='NEXT STEPS\n6 OPEN items, on slides 4 and 7.')
        self.assertEqual(self.above(SPEC, 'NEXT STEPS', 1, cfg), [])
        self.assertEqual(self.above(SPEC, 'NEXT STEPS', 1, cfg, sent=True), [self.ASK])
        # nor in a copy an earlier version wrote, with the next steps under another legend
        block = review_notes.render(1, {'done': SPEC['done']}, cfg).replace(
            review_notes.LEGEND_FIRST, review_notes.LEGEND_DONE)
        self.assertEqual(review_notes.typed_above(block, '', True), [])

    def test_it_reaches_read_and_stops_clear(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = lambda name: os.path.join(tmp, name)
            prs = Presentation()
            for _ in range(2): prs.slides.add_slide(prs.slide_layouts[5])
            prs.save(path('deck.pptx'))
            with open(path('items.json'), 'w') as fh: json.dump(dict(CFG, slides={}), fh)
            with contextlib.redirect_stdout(io.StringIO()):
                review_notes.write(path('deck.pptx'), path('items.json'), path('sent.pptx'))
            prs = Presentation(path('sent.pptx'))
            tf = prs.slides[1].notes_slide.notes_text_frame
            tf.text = with_reply(tf.text, 'NO ACTION NEEDED', self.ASK)
            prs.save(path('back.pptx'))
            for sent in (None, path('sent.pptx')):
                said = io.StringIO()
                with contextlib.redirect_stdout(said):
                    review_notes.read(path('back.pptx'), False, sent)
                self.assertIn('reply for the slide, to read: ' + self.ASK, said.getvalue())
                with self.assertRaises(SystemExit) as stop:
                    review_notes.clear(path('back.pptx'), path('cleared.pptx'), False, sent)
                self.assertIn('replies still to read on slide(s) 2', str(stop.exception.code))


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

    def test_the_number_first_under_another_item(self):
        for line, wanted in (('1. OK', 'OK 1'), ('1. OK, 2. SKIP', 'OK 1, SKIP 2')):
            replies, d, _ = self.parse('2. ALTTEXT: [a] A bar chart ...', line)
            self.assertEqual(replies, [wanted])
            self.assertEqual(d[1], 'approved: replace the screenshot with its text')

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

    def test_the_number_first(self):
        '''"1. OK", as the notes number their items.'''
        yes = 'approved: replace the screenshot with its text'
        for reply in ('1. OK', '1: OK', '1 OK', '1) ok', '#1 OK.'):
            with self.subTest(reply):
                self.assertEqual(decisions([reply]), ({1: yes, 2: 'kept'}, [], []))
        self.assertEqual(decisions(['1. OK, 2. SKIP'])[0], {1: yes, 2: 'undo'})
        for reply in ('1. OK,', '1, 2 OK', '1. OK and', '1. OK but keep the caption'):
            with self.subTest(reply):
                self.assertTrue(decisions([reply])[0][1].startswith(('held', 'reply to read')))

    def test_the_number_first_beside_words(self):
        '''The yes to item 1 isn't lost when item 2 has words: both are passed on to read.'''
        for reply in ('1. OK, 2. keep as is', '1 OK; 2: no thanks', '2. keep as is, 1. OK'):
            with self.subTest(reply):
                d, _, _ = decisions([reply])
                self.assertFalse(d[1].startswith('no reply'), d)
                self.assertFalse(d[2] == 'kept', d)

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

    def test_an_unfinished_reply_approves_nothing(self):
        for reply in ('OK and', 'OK,', 'OK 1, #', 'OK 1 and', 'OK 1,', 'SKIP 1, #', 'OK 1, SKIP #'):
            with self.subTest(reply):
                d, slide_replies, unread = decisions([reply])
                self.assertTrue(all(x.startswith('held') for x in d.values()), d)
                self.assertEqual((slide_replies, len(unread)), ([], 1))
                self.assertTrue(unread[0].startswith(reply))

    def test_a_finished_list_in_any_form(self):
        for reply in ('OK 1, 2', 'OK 1 and 2', 'OK 1, and 2', 'OK #1 #2', 'OK, 1 2.', 'ok 1,2'):
            with self.subTest(reply):
                d, _, unread = decisions([reply])
                self.assertEqual(unread, [])
                self.assertTrue(d[1].startswith('approved'), d)
                self.assertFalse(d[2].startswith('held'), d)

    def test_an_unfinished_reply_under_an_item_is_read(self):
        block = review_notes.render(2, {'open': [CORRECTION, CORRECTION]}, CFG)
        last = block.index('\n\n2. ')
        block = block[:last] + '\nOK and' + block[last:]
        items, replies = review_notes.parse_block(block, 'CLAUDE')
        d, _, _ = review_notes.decide(items, replies, 'CLAUDE')
        self.assertEqual(d[0]['decision'], 'reply to read: 1: OK and (default withheld)')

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

    def test_write_refuses_an_ok_said_only_in_the_text(self):
        '''read would take OK as approving the default, "add nothing".'''
        item = {'tag': 'QUESTION',
                'text': "What is n? If OK, I'll add a sentence to the Word version.",
                'default': 'add nothing'}
        for proposed in (None, 'add the sentence'):
            with self.subTest(proposed=proposed):
                it = dict(item, proposed=proposed) if proposed else item
                items = os.path.join(self.tmp.name, 'ok.json')
                with open(items, 'w') as fh:
                    json.dump(dict(CFG, slides={'2': {'open': [it]}}), fh)
                out = os.path.join(self.tmp.name, 'ok.pptx')
                if proposed:
                    self.run_quiet(review_notes.write, self.deck, items, out)
                else:
                    with self.assertRaises(SystemExit) as stop:
                        review_notes.write(self.deck, items, out)
                    self.assertIn('move it into "proposed" for slide 2, OPEN item 1 (QUESTION)',
                                  str(stop.exception.code))
                self.assertEqual(os.path.exists(out), bool(proposed))

    def test_clear_goes_ahead_with_bare_replies(self):
        self.reply('OK')
        out = os.path.join(self.tmp.name, 'cleared.pptx')
        self.run_quiet(review_notes.clear, self.notes, out)
        self.assertTrue(os.path.exists(out))

    def test_clear_removes_two_letter_labels(self):
        '''A slide with more than 26 objects runs on to [aa].'''
        prs = Presentation(self.notes)
        prs.slides[1].shapes.add_textbox(0, 0, 100, 100).name = '[aa] Q2'
        prs.save(self.notes)
        out = os.path.join(self.tmp.name, 'cleared.pptx')
        self.run_quiet(review_notes.clear, self.notes, out)
        self.assertEqual([s.name for s in Presentation(out).slides[1].shapes], ['Q2'])


CORRECTION = {'tag': 'CONTENT', 'text': 'the bullet says 50; the table says 51. Change 50 to 51?',
              'proposed': 'change 50 to 51', 'default': 'keep 50'}


class ProposalTest(unittest.TestCase):
    '''An item whose default keeps the original says what OK does.'''
    def setUp(self):
        self.block = review_notes.render(2, {'open': [CORRECTION]}, CFG)

    def test_the_block_says_what_ok_does(self):
        self.assertIn('   If OK, CLAUDE will change 50 to 51\n   If no reply, CLAUDE will keep 50',
                      self.block)
        items, replies = review_notes.parse_block(self.block, 'CLAUDE')
        self.assertEqual((items[0]['proposed'], items[0]['default'], replies),
                         ('change 50 to 51', 'keep 50', []))

    def test_ok_approves_the_proposal_and_silence_keeps_the_original(self):
        items, _ = review_notes.parse_block(self.block, 'CLAUDE')
        decide = lambda replies: review_notes.decide(items, replies, 'CLAUDE')[0][0]['decision']
        self.assertEqual(decide(['OK 1']), 'approved: change 50 to 51')
        self.assertEqual(decide(['SKIP 1']), 'declined')
        self.assertEqual(decide([]), 'no reply, the default: keep 50')

    def test_without_a_proposal_ok_approves_the_default(self):
        self.assertEqual(decisions(['OK 1'])[0][1],
                         'approved: replace the screenshot with its text')


class BoundaryTest(unittest.TestCase):
    '''The *** line that keeps the instructor's notes out of the block: while it is gone or
    changed, clear and write refuse, --handled or not, since their notes would go with the block.'''
    MINE = 'Remind them about the lab.'

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        prs = Presentation()
        for k in range(2):
            s = prs.slides.add_slide(prs.slide_layouts[6])
            if k: s.notes_slide.notes_text_frame.text = self.MINE
        prs.save(self.path('deck.pptx'))
        with open(self.path('items.json'), 'w') as fh:
            json.dump(dict(CFG, slides={'1': SPEC, '2': SPEC}), fh)
        with contextlib.redirect_stdout(io.StringIO()):
            review_notes.write(self.path('deck.pptx'), self.path('items.json'),
                               self.path('sent.pptx'))

    def tearDown(self):
        self.tmp.cleanup()

    def path(self, name):
        return os.path.join(self.tmp.name, name)

    def back(self, new, slide=1, old='***'):
        '''The copy that comes back, with old replaced in one slide's notes.'''
        prs = Presentation(self.path('sent.pptx'))
        tf = prs.slides[slide].notes_slide.notes_text_frame
        self.assertIn(old, tf.text)
        tf.text = tf.text.replace(old, new, 1)
        prs.save(self.path('back.pptx'))
        return self.path('back.pptx')

    def refused(self, back, sent):
        for fn, args in ((review_notes.clear, (back, self.path('out.pptx'), True, sent)),
                         (review_notes.write, (back, self.path('items.json'),
                                               self.path('out.pptx'), True, sent))):
            with self.subTest(fn.__name__, sent=bool(sent)):
                with self.assertRaises(SystemExit) as stop: fn(*args)
                self.assertIn('slide(s) 2: the *** line above', str(stop.exception))
                self.assertFalse(os.path.exists(self.path('out.pptx')))

    def test_a_changed_line(self):
        for line in ('**', '****', '* * *', '***  see below'):
            with self.subTest(line):
                back = self.back(line)
                self.refused(back, None)
                self.refused(back, self.path('sent.pptx'))
        out = io.StringIO()
        with contextlib.redirect_stdout(out): review_notes.read(back)
        self.assertIn('to ask about: the *** line above', out.getvalue())

    def test_a_line_deleted_whole_is_noticed_with_the_copy_sent(self):
        self.refused(self.back('\n'), self.path('sent.pptx'))

    def test_without_the_copy_sent_clear_says_to_check(self):
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            review_notes.clear(self.back('\n'), self.path('out.pptx'), True)
        self.assertIn('check that the instructor\'s own notes are still there', out.getvalue())

    def test_nothing_is_refused_when_the_line_is_there_or_was_never_needed(self):
        '''An edit in the notes; and a reply with asterisks on a slide with no notes of its own.'''
        for k, (slide, old, new) in enumerate((
                (1, self.MINE, self.MINE + ' And the quiz.'),
                (0, review_notes.REPLY_LINE, review_notes.REPLY_LINE + '\n** please fix **'))):
            back = self.back(new, slide, old)
            with self.subTest(slide), contextlib.redirect_stdout(io.StringIO()):
                review_notes.clear(back, self.path(f'fine{k}.pptx'), True, self.path('sent.pptx'))
                prs = Presentation(self.path(f'fine{k}.pptx'))
                self.assertIn(self.MINE, review_notes.notes_text(prs.slides[1]))

    def test_both_the_line_and_the_notes_deleted(self):
        '''Nothing is left to lose, so nothing is refused.'''
        back = self.back('', old='***\n' + self.MINE)
        with contextlib.redirect_stdout(io.StringIO()):
            review_notes.clear(back, self.path('out.pptx'), False, self.path('sent.pptx'))


class SentCopyTest(unittest.TestCase):
    '''read, clear and write with --sent: the returned blocks compared with the blocks sent.'''
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        prs = Presentation()
        for title in ('Welcome', 'Survey lab', 'Results'):
            prs.slides.add_slide(prs.slide_layouts[5]).shapes.title.text = title
        deck = self.path('deck.pptx')
        prs.save(deck)
        items = self.path('items.json')
        slides = {'2': {'open': [CORRECTION], 'done': SPEC['done']},
                  '3': {'done': [{'tag': 'ALTTEXT', 'text': '[a] A parrot on a branch.'}]}}
        with open(items, 'w') as fh: json.dump(dict(CFG, slides=slides), fh)
        self.sent = self.path('sent.pptx')
        with contextlib.redirect_stdout(io.StringIO()):
            review_notes.write(deck, items, self.sent)
        self.back = self.path('back.pptx')
        Presentation(self.sent).save(self.back)          # saved again, with no edits

    def tearDown(self):
        self.tmp.cleanup()

    def path(self, name):
        return os.path.join(self.tmp.name, name)

    def edit(self, slide, old, new):
        '''Replace old with new in a slide's notes (counted from 1), as the instructor would.'''
        prs = Presentation(self.back)
        tf = prs.slides[slide - 1].notes_slide.notes_text_frame
        self.assertIn(old, tf.text)
        tf.text = tf.text.replace(old, new, 1)
        prs.save(self.back)

    def report(self, sent=True):
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            review_notes.read(self.back, True, self.sent if sent else None)
        data = json.loads(out.getvalue())
        slides = data['slides'] if sent else data
        gone = data.get('deleted_from_copy_sent') if sent else None
        return {r['slide']: r for r in slides}, gone

    def decision(self, slide, n, sent=True):
        r = self.report(sent)[0][slide]
        return next(it['decision'] for it in r['items'] if it['n'] == n)

    def test_a_save_with_no_edits_changes_nothing(self):
        slides, gone = self.report()
        self.assertEqual(gone, [])
        self.assertFalse(any(r['pending'] for r in slides.values()))
        self.assertEqual(self.decision(2, 1), 'no reply, the default: keep 50')
        self.assertEqual(self.decision(3, 1), 'kept')

    def test_skip_typed_at_the_end_of_the_item(self):
        self.edit(2, 'Change 50 to 51?', 'Change 50 to 51? SKIP 1')
        self.assertEqual(self.decision(2, 1), 'declined')
        self.assertEqual(self.decision(2, 1, sent=False), 'no reply, the default: keep 50')

    def test_reply_typed_on_the_if_no_reply_line(self):
        self.edit(2, 'will keep 50', 'will keep 50. Please change it to 51 on every slide')
        d = self.decision(2, 1)
        self.assertTrue(d.startswith('reply to read: 1: its "If no reply" line had text typed'), d)
        self.assertIn('"keep 50. Please change it to 51 on every slide"', d)
        with self.assertRaises(SystemExit):
            review_notes.clear(self.back, self.path('cleared.pptx'), False, self.sent)
        self.assertFalse(os.path.exists(self.path('cleared.pptx')))

    def test_unfinished_or_numeric_replies_on_a_line_hold_the_item(self):
        for typed, shows in ((' OK #', 'keep 50 OK #'), (' SKIP #', 'keep 50 SKIP #'),
                             ('.1', 'keep 50.1'), (' -2', 'keep 50 -2')):
            with self.subTest(typed=typed):
                Presentation(self.sent).save(self.back)
                self.edit(2, 'will keep 50', 'will keep 50' + typed)
                d = self.decision(2, 1)
                self.assertTrue(d.startswith('reply to read'), d)
                self.assertIn(f'now reads: "{shows}"', d)
                with self.assertRaises(SystemExit):
                    review_notes.clear(self.back, self.path('cleared.pptx'), False, self.sent)

    def test_a_reply_typed_on_a_line_is_not_part_of_the_action(self):
        self.edit(2, 'will change 50 to 51', 'will change 50 to 51 OK')
        self.assertEqual(self.decision(2, 1), 'approved: change 50 to 51')

    def test_an_edited_done_description_is_a_reply(self):
        self.edit(3, 'A parrot on a branch.', 'A green parrot on a branch, facing left.')
        d = self.decision(3, 1)
        self.assertIn('was edited in the notes and now reads', d)
        self.assertIn('A green parrot', d)
        self.assertEqual(self.decision(3, 1, sent=False), 'kept')

    def test_a_missing_block_is_listed(self):
        prs = Presentation(self.back)
        prs.slides[2].notes_slide.notes_text_frame.text = ''
        prs.save(self.back)
        for sent in (True, False):
            with self.subTest(sent=sent):
                r = self.report(sent)[0][3]
                self.assertTrue(r['pending'])
                self.assertIn('review block', r['unread'][0])
        with self.assertRaises(SystemExit):
            review_notes.clear(self.back, self.path('cleared.pptx'), False, self.sent)

    def test_moved_slides_keep_their_answers(self):
        self.edit(2, review_notes.REPLY_LINE, review_notes.REPLY_LINE + '\nOK 1')
        prs = Presentation(self.back)
        ids = prs.slides._sldIdLst
        ids.insert(0, ids[1])                            # Survey lab moved to the front
        prs.save(self.back)
        slides, _ = self.report()
        self.assertEqual(slides[1]['slide_in_copy_sent'], 2)
        self.assertEqual(self.decision(1, 1), 'approved: change 50 to 51')
        self.assertFalse(any(r['pending'] for r in slides.values()))

    def test_a_deleted_slide_is_listed(self):
        prs = Presentation(self.back)
        ids = prs.slides._sldIdLst
        prs.part.drop_rel(ids[2].rId); ids.remove(ids[2])
        prs.save(self.back)
        self.assertEqual(self.report()[1], [3])
        with self.assertRaises(SystemExit):
            review_notes.clear(self.back, self.path('cleared.pptx'), False, self.sent)

    def test_a_second_hand_back_waits_for_replies(self):
        self.edit(2, review_notes.REPLY_LINE, review_notes.REPLY_LINE + '\n1: use 51 everywhere')
        items = self.path('items2.json')
        with open(items, 'w') as fh:
            done = [{'tag': 'CONTENT', 'text': '50 changed to 51.'}]
            json.dump(dict(CFG, slides={'2': {'done': done}}), fh)
        with self.assertRaises(SystemExit) as stop:
            review_notes.write(self.back, items, self.path('second.pptx'), False, self.sent)
        self.assertIn('slide(s) 2', str(stop.exception.code))
        self.assertFalse(os.path.exists(self.path('second.pptx')))
        with contextlib.redirect_stdout(io.StringIO()):
            review_notes.write(self.back, items, self.path('second.pptx'), True, self.sent)
        self.assertTrue(os.path.exists(self.path('second.pptx')))


class EditedPromptTest(unittest.TestCase):
    '''An answer typed inside the reply line, or a *** line of ours deleted above another.'''
    BLOCK = review_notes.render(2, SPEC, CFG)

    def test_an_answer_inside_the_reply_line_holds_the_slide(self):
        line = review_notes.REPLY_LINE
        for now in ('--- reply below: SKIP 1 ---', line.replace('OK', 'SKIP 1', 1), line[:-4]):
            items, replies = review_notes.parse_block(self.BLOCK.replace(line, now), 'CLAUDE')
            self.assertEqual(len(replies), 1, now)
            decided = review_notes.decide(items, replies, 'CLAUDE', [])[0]
            self.assertNotIn(DEFAULT, [it['decision'] for it in decided])
        items, replies = review_notes.parse_block(self.BLOCK.replace(line, line + ' SKIP 1'),
                                                  'CLAUDE')
        self.assertEqual(replies, ['SKIP 1'])

    def test_a_second_divider_does_not_hide_the_loss_of_the_first(self):
        sent = self.BLOCK + '\n\n***\n\nKeep private\n***\nNext note'
        self.assertFalse(review_notes.boundary_lost(sent, sent))
        self.assertTrue(review_notes.boundary_lost(sent.replace('***\n\n', '', 1), sent))


    def test_nor_when_the_note_above_the_second_was_edited(self):
        sent = self.BLOCK + '\n\n***\n\nKeep private\n***\nNext note'
        edited = sent.replace('Keep private', 'Keep confidential')
        self.assertFalse(review_notes.boundary_lost(edited, sent))
        self.assertTrue(review_notes.boundary_lost(edited.replace('***\n\n', '', 1), sent))


if __name__ == '__main__':
    unittest.main()
