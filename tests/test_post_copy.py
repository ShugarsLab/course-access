'''Tests for post_copy.py: the copy of a deck to post as a PowerPoint file, with its animations and
transition removed, its groups of text with no description dissolved (a figure's group kept), its
objects given short names, its comments removed in both formats, and its speaker notes listed, or
removed when asked.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os, subprocess, sys, tempfile, unittest, zipfile
from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
import group

P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
# A build on one shape (spid), and a fade transition, as PowerPoint writes them.
TIMING = (f'<p:timing xmlns:p="{P}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" '
          'nodeType="tmRoot"><p:childTnLst><p:seq><p:cTn id="2" nodeType="mainSeq"><p:childTnLst>'
          '<p:par><p:cTn id="3" presetClass="entr"><p:childTnLst><p:set><p:cBhvr><p:cTn id="4"/>'
          '<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn>'
          '</p:par></p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
          '</p:timing>')
TRANSITION = f'<p:transition xmlns:p="{P}"><p:fade/></p:transition>'
MODERN_COMMENTS = 'http://schemas.microsoft.com/office/2018/10/relationships/comments'


def run(*args):
    '''Run post_copy.py; returns the CompletedProcess.'''
    return subprocess.run([sys.executable, os.path.join(TOOLS, 'post_copy.py'), *args],
                          capture_output=True, text=True)


def text_box(slide, text, x, y):
    '''A text box with one run of text; returns the shape.'''
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(3), Inches(1))
    box.text_frame.paragraphs[0].add_run().text = text
    return box


class PostCopyTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmp.cleanup()

    def path(self, name):
        return os.path.join(self.tmp.name, name)

    def deck(self, notes='', comments=None):
        '''One slide: a title; a callout (a filled box and its text, grouped, with a build); a
        figure (two shapes grouped, with a description); a fade transition. comments: 'legacy' or
        'modern' adds a comment in that format.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])                 # Title Only
        s.shapes.title.text = 'Predictive text'
        box = s.shapes.add_shape(1, Inches(1), Inches(2), Inches(4), Inches(1.5))
        label = text_box(s, 'Every time I see this string', 1.2, 2.2)
        callout = group.group_in(s, [box.shape_id, label.shape_id])[0]       # the group's id
        bar1 = s.shapes.add_shape(1, Inches(6), Inches(2), Inches(0.5), Inches(2))
        bar2 = s.shapes.add_shape(1, Inches(7), Inches(3), Inches(0.5), Inches(1))
        group.group_in(s, [bar1.shape_id, bar2.shape_id], alt='A bar chart with two bars.')
        el = s._element
        el.append(etree.fromstring(TRANSITION))
        el.append(etree.fromstring(TIMING.replace('{spid}', str(callout))))
        if notes: s.notes_slide.notes_text_frame.text = notes
        if comments:
            blob = (f'<p:cmLst xmlns:p="{P}"><p:cm authorId="0" idx="1"><p:pos x="10" y="10"/>'
                    '<p:text>Check this</p:text></p:cm></p:cmLst>').encode()
            part = Part(PackURI('/ppt/comments/comment1.xml'),
                        'application/vnd.openxmlformats-officedocument.presentationml.comments+xml',
                        prs.part.package, blob)
            rid = s.part.relate_to(part, RT.COMMENTS if comments == 'legacy' else MODERN_COMMENTS)
            if comments == 'modern':                    # the slide names its threaded comments
                el.append(etree.fromstring(
                    f'<p:extLst xmlns:p="{P}" xmlns:r="{R}">'
                    '<p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}">'
                    '<p188:commentRel xmlns:p188='
                    '"http://schemas.microsoft.com/office/powerpoint/2018/8/main" '
                    f'r:id="{rid}"/></p:ext></p:extLst>'))
        prs.save(self.path('deck.pptx'))
        return self.path('deck.pptx')

    def post(self, *args, **deck):
        '''Run the script on a new deck; returns (the CompletedProcess, the copy's first slide).'''
        out = self.path('deck_post.pptx')
        done = run(self.deck(**deck), *args)
        self.assertEqual(done.returncode, 0, done.stderr)
        return done, Presentation(out).slides[0]

    def test_animations_and_transition_removed(self):
        done, s = self.post()
        self.assertIsNone(s._element.find('{%s}timing' % P))
        self.assertIsNone(s._element.find('{%s}transition' % P))
        self.assertIn('animations removed on 1 slides, transitions on 1', done.stdout)

    def test_the_callout_is_dissolved_and_the_figure_kept(self):
        done, s = self.post()
        groups = [sh for sh in s.shapes if sh.shape_type == 6]          # MSO_SHAPE_TYPE.GROUP
        self.assertEqual(len(groups), 1)
        self.assertEqual(groups[0]._element.find('.//{%s}cNvPr' % P).get('descr'),
                         'A bar chart with two bars.')
        label = [sh for sh in s.shapes if sh.has_text_frame and 'Every time' in sh.text_frame.text]
        self.assertEqual(len(label), 1)
        self.assertEqual((label[0].left, label[0].top), (Inches(1.2), Inches(2.2)))
        self.assertIn('1 groups dissolved', done.stdout)
        self.assertIn('groups dissolved, by slide; check that none was a figure', done.stdout)
        self.assertRegex(done.stdout, r'\n  slide 1: \d+\n')
        self.assertIn('order.py check', done.stdout)

    def test_short_names(self):
        _, s = self.post()
        names = [sh.name for sh in s.shapes]
        self.assertEqual(names[0], 'Title')
        self.assertIn('Text 1', names)
        self.assertIn('Shape 1', names)
        self.assertIn('Group 1', names)

    def test_notes_listed_and_kept(self):
        done, s = self.post(notes='Ask the class first.')
        self.assertEqual(s.notes_slide.notes_text_frame.text, 'Ask the class first.')
        self.assertIn('speaker notes on slide(s) 1', done.stdout)

    def test_notes_dropped_when_asked(self):
        done, s = self.post('--drop-notes', notes='Ask the class first.')
        self.assertEqual(s.notes_slide.notes_text_frame.text, '')
        self.assertIn('speaker notes removed on slide(s) 1', done.stdout)

    def test_comments_removed_in_both_formats(self):
        for kind in ('legacy', 'modern'):
            with self.subTest(kind):
                out = self.path('deck_post.pptx')
                if os.path.exists(out): os.remove(out)
                done, s = self.post(comments=kind)
                self.assertIn('comments removed on slide(s) 1', done.stdout)
                with zipfile.ZipFile(out) as z:
                    self.assertFalse([n for n in z.namelist() if 'comment' in n.lower()])
                self.assertNotIn('commentRel', etree.tostring(s._element).decode())

    def test_refuses_to_overwrite(self):
        deck = self.deck()
        open(self.path('deck_post.pptx'), 'w').close()
        done = run(deck)
        self.assertNotEqual(done.returncode, 0)
        self.assertIn('exists; refusing to overwrite', done.stderr)


if __name__ == '__main__':
    unittest.main()
