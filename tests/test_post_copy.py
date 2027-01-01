'''Tests for post_copy.py: the copy of a deck to post as a PowerPoint file, with its animations and
transition removed, its groups of text with no description dissolved, each piece looking as it did
(a figure's group kept), its objects given short names, its comments removed in both formats, its
animated GIFs listed (not a GIF with one frame, or one on a slide that is dropped), its speaker
notes listed, or removed when asked with their pages, and its hidden slides kept or removed only
when asked, a removed one's title taken out of the file's properties too.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os, subprocess, sys, tempfile, unittest, zipfile
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
import group, ooxml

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

    def deck(self, notes='', comments=None, hidden=False, link=None, button=False):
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
        if link:                                        # a link in the notes, to an outside page
            run_ = s.notes_slide.notes_text_frame.paragraphs[0].add_run()
            run_.text = 'the data'
            run_.hyperlink.address = link
        if hidden:                                      # a second slide, hidden: an answer key
            key = prs.slides.add_slide(prs.slide_layouts[5])
            key.shapes.title.text = 'Answer key'
            key._element.set('show', '0')
            if button:                                  # a button on slide 1 that jumps to the key
                b = s.shapes.add_shape(1, Inches(8), Inches(6), Inches(1), Inches(0.5))
                b.text_frame.text = 'Answers'
                b.click_action.target_slide = key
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

    def test_a_box_on_its_side_in_a_stretched_group(self):
        '''A box turned 90 degrees, in a group stretched to twice its width and half its height:
        what looks like the box's width is its height, so that is what doubles.'''
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for turn in (0, 90, 270):
            with self.subTest(turn):
                box = s.shapes.add_shape(1, Inches(3), Inches(1), Inches(1), Inches(3))
                box.rotation = turn
                label = text_box(s, 'Broadcast', 3, 2)
                gid = group.group_in(s, [box.shape_id, label.shape_id])[0]
                grp = next(g for g in s.shapes if g.shape_id == int(gid))
                left, top, wide, high = grp.left, grp.top, grp.width, grp.height
                midx, midy = box.left + box.width / 2, box.top + box.height / 2
                grp.width, grp.height = wide * 2, high // 2              # its pieces are stretched
                group.ungroup_in(s, gid)
                size = (0.5, 6) if turn else (2, 1.5)                    # 1 by 3 inches before
                self.assertAlmostEqual(box.width, Inches(size[0]), delta=2)
                self.assertAlmostEqual(box.height, Inches(size[1]), delta=2)
                self.assertAlmostEqual(box.left + box.width / 2, left + (midx - left) * 2, delta=2)
                self.assertAlmostEqual(box.top + box.height / 2, top + (midy - top) / 2, delta=2)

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
        self.assertFalse(s.has_notes_slide)
        self.assertIn('speaker notes removed on slide(s) 1', done.stdout)

    def test_dropped_notes_leave_no_link_target(self):
        self.post('--drop-notes', notes='See ', link='https://example.org/key.csv')
        with zipfile.ZipFile(self.path('deck_post.pptx')) as z:
            self.assertFalse([n for n in z.namelist() if 'notesSlide' in n])
            self.assertFalse([n for n in z.namelist() if b'example.org' in z.read(n)])

    def test_notes_page_without_a_text_box(self):
        prs = Presentation(self.deck(notes='x'))
        page = prs.slides[0].notes_slide
        body = page.notes_placeholder
        body._element.getparent().remove(body._element)
        prs.save(self.path('deck.pptx'))
        done = run(self.path('deck.pptx'))
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertNotIn('speaker notes on slide', done.stdout)

    def test_hidden_slides_stop_the_copy_until_chosen(self):
        deck = self.deck(hidden=True)
        done = run(deck)
        self.assertNotEqual(done.returncode, 0)
        self.assertIn('hidden slide(s) 2', done.stderr)
        self.assertIn('--hidden keep or --hidden drop', done.stderr)
        self.assertFalse(os.path.exists(self.path('deck_post.pptx')))

    def test_hidden_slides_kept_when_asked(self):
        done = run(self.deck(hidden=True), '--hidden', 'keep')
        self.assertEqual(done.returncode, 0, done.stderr)
        prs = Presentation(self.path('deck_post.pptx'))
        self.assertEqual(len(prs.slides), 2)
        self.assertEqual(prs.slides[1]._element.get('show'), '0')
        self.assertIn('hidden slide(s) 2 kept', done.stdout)

    def test_hidden_slides_dropped_when_asked(self):
        done = run(self.deck(hidden=True, notes='Ask first.'), '--hidden', 'drop', '--drop-notes')
        self.assertEqual(done.returncode, 0, done.stderr)
        prs = Presentation(self.path('deck_post.pptx'))
        self.assertEqual(len(prs.slides), 1)
        self.assertEqual(prs.slides[0].shapes.title.text, 'Predictive text')
        self.assertIn('hidden slide(s) 2 removed', done.stdout)
        with zipfile.ZipFile(self.path('deck_post.pptx')) as z:
            self.assertFalse([n for n in z.namelist() if b'Answer key' in z.read(n)])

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

    def test_animated_gifs_listed(self):
        frames = [Image.new('RGB', (8, 8), color) for color in ('red', 'blue', 'green')]
        frames[0].save(self.path('moving.gif'), save_all=True, append_images=frames[1:])
        frames[0].save(self.path('still.gif'))
        for hidden, slides in (('keep', '1, 2'), ('drop', '1')):
            with self.subTest(hidden):
                prs = Presentation(self.deck(hidden=True))
                for slide in prs.slides:
                    slide.shapes.add_picture(self.path('still.gif'), Inches(1), Inches(5))
                    slide.shapes.add_picture(self.path('moving.gif'), Inches(3), Inches(5))
                prs.save(self.path('gifs.pptx'))
                out = self.path(f'{hidden}.pptx')
                done = run(self.path('gifs.pptx'), '-o', out, '--hidden', hidden)
                self.assertEqual(done.returncode, 0, done.stderr)
                self.assertIn(f'animated GIFs on slide(s) {slides}:', done.stdout)
                self.assertIn('  slide 1: Picture 2\n', done.stdout)
        self.assertNotIn('animated GIF', self.post()[0].stdout)

    def test_a_slide_moved_by_a_removed_one_has_both_numbers(self):
        frames = [Image.new('RGB', (8, 8), color) for color in ('red', 'blue')]
        frames[0].save(self.path('moving.gif'), save_all=True, append_images=frames[1:])
        prs = Presentation()
        for k in range(2):
            s = prs.slides.add_slide(prs.slide_layouts[5])
            s.notes_slide.notes_text_frame.text = 'A note'
            s.shapes.add_picture(self.path('moving.gif'), Inches(3), Inches(3))
            if k == 0:
                s._element.set('show', '0')
        prs.save(self.path('first.pptx'))
        for hidden, gif, notes in (
                ('drop', '  slide 2 (slide 1 in this copy): ', '2 (1 in this copy)'),
                ('keep', '  slide 2: ', '1, 2')):
            with self.subTest(hidden):
                out = self.path(hidden + '.pptx')
                done = run(self.path('first.pptx'), '-o', out, '--hidden', hidden)
                self.assertEqual(done.returncode, 0, done.stderr)
                self.assertIn(gif, done.stdout)
                self.assertIn(f'speaker notes on slide(s) {notes}:', done.stdout)

    def test_refuses_to_overwrite(self):
        deck = self.deck()
        open(self.path('deck_post.pptx'), 'w').close()
        done = run(deck)
        self.assertNotEqual(done.returncode, 0)
        self.assertIn('exists; refusing to overwrite', done.stderr)


    def with_stored_titles(self, first_hidden=False):
        '''Two slides, one of them hidden, with their titles stored in the file's properties as
        PowerPoint stores them, and a thumbnail (python-pptx's own template has one).'''
        prs = Presentation()
        for title in ('Welcome', 'Answer key: 73917'):
            prs.slides.add_slide(prs.slide_layouts[5]).shapes.title.text = title
        prs.slides[0 if first_hidden else 1]._element.set('show', '0')
        props = prs.part.package.part_related_by(RT.EXTENDED_PROPERTIES)
        ns = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'
        vt = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'
        props._blob = (
            f'<Properties xmlns="{ns}" xmlns:vt="{vt}"><Slides>2</Slides><Notes>0</Notes>'
            '<HiddenSlides>1</HiddenSlides><HeadingPairs><vt:vector size="2" baseType="variant">'
            '<vt:variant><vt:lpstr>Slide Titles</vt:lpstr></vt:variant><vt:variant><vt:i4>2</vt:i4>'
            '</vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="2" '
            'baseType="lpstr"><vt:lpstr>Welcome</vt:lpstr><vt:lpstr>Answer key: 73917</vt:lpstr>'
            '</vt:vector></TitlesOfParts></Properties>').encode()
        prs.save(self.path('stored.pptx'))
        return self.path('stored.pptx')

    def test_a_dropped_slides_title_is_nowhere_in_the_copy(self):
        r = run(self.with_stored_titles(), '-o', self.path('post.pptx'), '--hidden', 'drop')
        self.assertEqual(r.returncode, 0, r.stderr)
        with zipfile.ZipFile(self.path('post.pptx')) as z:
            holding = [n for n in z.namelist() if b'73917' in z.read(n)]
            app = z.read('docProps/app.xml').decode()
            self.assertIn('docProps/thumbnail.jpeg', z.namelist())       # of slide 1, which stays
        self.assertEqual(holding, [])
        self.assertIn('<Slides>1</Slides>', app)
        self.assertIn('<HiddenSlides>0</HiddenSlides>', app)
        self.assertEqual(len(Presentation(self.path('post.pptx')).slides), 1)

    def test_the_thumbnail_goes_with_a_dropped_first_slide(self):
        r = run(self.with_stored_titles(first_hidden=True), '-o', self.path('post.pptx'),
                '--hidden', 'drop')
        self.assertEqual(r.returncode, 0, r.stderr)
        with zipfile.ZipFile(self.path('post.pptx')) as z:
            self.assertFalse([n for n in z.namelist() if 'thumbnail' in n])

    def test_a_link_to_a_dropped_slide_is_taken_off(self):
        done = run(self.deck(hidden=True, button=True), '--hidden', 'drop')
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('slide 1: the link on', done.stdout)
        out = self.path('deck_post.pptx')
        with zipfile.ZipFile(out) as z:
            self.assertEqual([n for n in z.namelist() if n.startswith('ppt/slides/slide')
                              and n.endswith('.xml')], ['ppt/slides/slide1.xml'])
            self.assertFalse([n for n in z.namelist() if b'Answer key' in z.read(n)])
        prs = Presentation(out)
        s = prs.slides[0]
        self.assertFalse([e for e in s._element.iter() if e.tag.endswith('}hlinkClick')])
        self.assertFalse([r for r in s.part.rels.values() if r.reltype.endswith('/slide')])

    def test_a_link_to_a_kept_slide_stays(self):
        done = run(self.deck(hidden=True, button=True), '--hidden', 'keep')
        self.assertEqual(done.returncode, 0, done.stderr)
        s = Presentation(self.path('deck_post.pptx')).slides[0]
        self.assertTrue([e for e in s._element.iter() if e.tag.endswith('}hlinkClick')])

    def test_a_group_turned_off_stays_off(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        ids = [text_box(s, t, 1, y).shape_id for t, y in (('Secret answer', 1), ('42', 3))]
        gid = group.group_in(s, ids)[0]
        made = next(x for x in s.shapes if str(x.shape_id) == str(gid))
        made._element.nvGrpSpPr.cNvPr.set('hidden', '1')
        prs.save(self.path('off.pptx'))
        done = run(self.path('off.pptx'))
        self.assertIn('Selection Pane', done.stdout, done.stderr)
        after = Presentation(self.path('off_post.pptx')).slides[0]
        self.assertEqual([len(x.shapes) for x in after.shapes], [2])
        self.assertEqual(len(ooxml.unseen(after)), 1)
        group.ungroup_in(s, gid)                            # group.py keeps its pieces off, too
        self.assertEqual(len(ooxml.unseen(s)), 2)

    def test_what_the_class_did_not_see_is_listed(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[6])
        cover = s.shapes.add_shape(1, Inches(1), Inches(1), Inches(3), Inches(1))
        cover.name = 'Cover'
        s._element.append(etree.fromstring(
            TIMING.format(spid=cover.shape_id).replace('"entr"', '"exit"')))
        off = text_box(s, 'The answer', 1, 3)
        off.name = 'Answer'; off._element.nvSpPr.cNvPr.set('hidden', '1')
        data = CategoryChartData(); data.categories = ['a']; data.add_series('n', (1,))
        s.shapes.add_chart(XL_CHART_TYPE.PIE, 0, 0, Inches(2), Inches(2), data)
        prs.save(self.path('unseen.pptx'))
        done = run(self.path('unseen.pptx'))
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertRegex(done.stdout, r"now stay on it.*\n  slide 1: 'Cover' \(id \d+\)")
        self.assertRegex(done.stdout, r"Selection Pane.*\n  slide 1: 'Answer' \(id \d+\)")
        self.assertIn('charts that carry their workbook, on slide(s) 1', done.stdout)


if __name__ == '__main__':
    unittest.main()
