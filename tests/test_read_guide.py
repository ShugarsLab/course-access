'''Tests for read_guide.py: each part prints from the guide's own pages with every rule it promises,
without the steps by hand or the evidence lines, and short enough that a tool won't cut it off. They
fail if a heading it looks for is renamed, or a rule an assistant needs goes back into the steps by
hand, where it wouldn't be printed.

Run from the repository's top folder: python3 -m unittest discover tests'''
import os, re, subprocess, sys, unittest

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
LONGEST = 29000                 # characters; some tools cut output off at 30,000


def printed(part):
    done = subprocess.run([sys.executable, os.path.join(TOOLS, 'read_guide.py'), part],
                          capture_output=True, encoding='utf-8',
                          env={**os.environ, 'PYTHONIOENCODING': 'utf-8'})
    if done.returncode: raise AssertionError(done.stderr)
    return done.stdout


class ReadGuideTest(unittest.TestCase):
    def test_every_part_is_short_and_leaves_out_the_rest(self):
        for part in ('slides', 'figures', 'equations', 'spoken-readings', 'ship'):
            text = printed(part)
            self.assertLess(len(text), LONGEST, part)
            self.assertNotIn('**Evidence:**', text, part)
            self.assertNotIn('](', text, part)
            if part != 'ship': self.assertNotIn('**By hand', text, part)

    def test_the_rules_are_all_there(self):
        rules = lambda text: [int(n) for n in re.findall(r'^### [EF](\d+)\. ', text, re.M)]
        self.assertEqual(rules(printed('figures')), list(range(1, 20)))
        self.assertEqual(rules(printed('equations')), [1, 2, 4, 12, 13, 14, 15, 16, 18, 20])
        self.assertEqual(rules(printed('spoken-readings')), [7, 8, 9, 10, 11])
        self.assertEqual(rules(printed('ship')), [5, 6])

    def test_what_an_assistant_needs_is_not_only_in_the_steps_by_hand(self):
        text = printed('slides')
        for words in ('sentences and slide-level text stay out', 'holds a whole slide is dissolved',
                      'placed just off the slide', 'spans the column headers',
                      'With an AI assistant', 'Decks made by students'):
            self.assertIn(words, text)
        self.assertIn('Best for electronic distribution', printed('ship'))


if __name__ == '__main__':
    unittest.main()
