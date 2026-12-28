'''Tests for the scripts that look at a whole file at once: check_deck.py, which runs every check on a
deck, and companion_check.py, which looks at a finished Word companion. Also every script started in
Python's isolated mode, order.py's check for text read before what sits above it and its list of
text covered since an earlier copy, contrast.py's reading of a label wider than its shape and of a
slide number, and alt_audit.py's lists of real tables that have alt text or no header row, animated
GIFs, videos, picture bullets, text boxes filled with a picture, and descriptions that lead into the
next words.'''
import os, shutil, subprocess, sys, tempfile, unittest
from PIL import Image
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, HERE); sys.path.insert(0, TOOLS)
from decks import A, basics_deck, describe, mark_decorative

R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def run(script, *args, tools=TOOLS):
    return subprocess.run([sys.executable, os.path.join(tools, script), *args], capture_output=True, text=True)


class Files(unittest.TestCase):
    def setUp(self): self.tmp = tempfile.TemporaryDirectory()
    def tearDown(self): self.tmp.cleanup()
    def path(self, name): return os.path.join(self.tmp.name, name)


class CheckDeck(Files):
    CHECKS = ('alt_audit.py', 'triage.py', 'order.py check', 'contrast.py', 'equations.py',
              'file_check.py')

    def test_every_check_runs(self):
        done = run('check_deck.py', basics_deck(self.path('deck.pptx'), self.tmp.name))
        self.assertEqual(done.returncode, 0, done.stdout[-500:])
        for name in self.CHECKS: self.assertIn(f'##### {name}', done.stdout)
        self.assertIn('6 of 6 checks ran', done.stdout)

    def test_one_that_fails_does_not_stop_the_rest(self):
        tools = self.path('tools'); shutil.copytree(TOOLS, tools)
        with open(os.path.join(tools, 'triage.py'), 'w', encoding='utf-8') as fh: fh.write('raise ValueError("forced")\n')
        done = run('check_deck.py', basics_deck(self.path('deck.pptx'), self.tmp.name), tools=tools)
        self.assertEqual(done.returncode, 1)
        self.assertIn('Not proof', done.stdout)                           # the last check still ran
        self.assertIn('5 of 6 checks ran; stopped with an error: triage.py', done.stdout)

    def test_one_that_stops_with_a_message_is_not_counted(self):
        tools = self.path('tools'); shutil.copytree(TOOLS, tools)
        with open(os.path.join(tools, 'alt_audit.py'), 'w', encoding='utf-8') as fh:
            fh.write('import sys\nsys.exit("a package is missing")\n')  # status 1, no traceback
        done = run('check_deck.py', basics_deck(self.path('deck.pptx'), self.tmp.name), tools=tools)
        self.assertEqual(done.returncode, 1)
        self.assertIn('5 of 6 checks ran; stopped with an error: alt_audit.py', done.stdout)

    def test_a_contrast_failure_is_still_a_check_that_ran(self):
        tools = self.path('tools'); shutil.copytree(TOOLS, tools)
        with open(os.path.join(tools, 'contrast.py'), 'a', encoding='utf-8') as fh:
            fh.write('\nif __name__ == "__main__": sys.exit(1)\n')
        done = run('check_deck.py', basics_deck(self.path('deck.pptx'), self.tmp.name), tools=tools)
        self.assertEqual(done.returncode, 0, done.stdout[-500:])
        self.assertIn('6 of 6 checks ran', done.stdout)

    def test_a_missing_deck(self):
        done = run('check_deck.py', self.path('none.pptx'))
        self.assertNotIn('Traceback', done.stderr); self.assertIn('was not found', done.stderr)


class IsolatedMode(unittest.TestCase):
    def test_every_script_finds_the_others(self):
        isolated = [sys.executable, '-I', '-B']
        seen = subprocess.run([*isolated, '-c', 'import docx, pikepdf, pptx'], capture_output=True)
        if seen.returncode:
            self.skipTest('the packages are not visible in isolated mode (installed with --user)')
        for name in sorted(n for n in os.listdir(TOOLS) if n.endswith('.py')):
            with self.subTest(name):
                done = subprocess.run([*isolated, os.path.join(TOOLS, name), '--help'],
                                      capture_output=True, text=True)
                self.assertNotIn('ModuleNotFoundError', done.stderr)


class CompanionCheck(Files):
    def companion(self):
        out = self.path('c.docx')
        done = run('pptx2word.py', basics_deck(self.path('deck.pptx'), self.tmp.name), '-o', out, '--house-style', 'none')
        self.assertEqual(done.returncode, 0, done.stderr[-500:])
        return out

    def problems(self, change=None, style='none'):
        path = self.companion(); d = Document(path)
        for p in d.paragraphs:                                   # the basics deck's one real gap
            if '[No description]' in p.text: p.runs[0].text = 'Figure. A blue square.'
        if change: change(d)
        d.save(path)
        done = run('companion_check.py', path, '--house-style', style)
        self.assertNotIn('Traceback', done.stderr, done.stderr[-500:])
        return done

    def test_the_converters_own_output_passes(self):
        done = self.problems()
        self.assertEqual(done.returncode, 0, done.stdout); self.assertIn('nothing flagged', done.stdout)

    def test_what_hand_edits_can_leave(self):
        def para(d, text): return next(p for p in d.paragraphs if text in p.text)
        def center(d): para(d, 'The first idea').alignment = WD_ALIGN_PARAGRAPH.CENTER
        def right(d): d.tables[0].cell(1, 1).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        def blank(d): para(d, 'The first idea').insert_paragraph_before('')
        def line(d): para(d, 'The first idea').add_run().add_break()
        def skip(d): para(d, 'Slide 3').style = 'Heading 3'; para(d, 'Slide 2').style = 'Heading 1'
        def lost(d): p = para(d, 'Slide 3')._p; p.getparent().remove(p)
        def bare(d): d.add_heading('Slide 7: An extra', level=2)
        def minus(d): d.tables[0].cell(1, 1).paragraphs[0].runs[0].text = '-0.32'
        def sign(d): para(d, 'The first idea').add_run(' at p ≤ 0.05')
        def figure(d): para(d, 'blue square').runs[0].text = 'Figure. [No description]'
        def header(d): tr = d.tables[0].rows[0]._tr; tr.remove(tr.trPr)
        def off(d): d.tables[0].rows[0]._tr.find('.//' + qn('w:tblHeader')).set(qn('w:val'), '0')
        def back(d):
            p = para(d, 'Slide 3'); p.runs[0].text = p.text.replace('Slide 3', 'Slides 3 to 2')
        def typed(d): para(d, 'The first idea').add_run(' at p<=0.05')
        def title(d): d.core_properties.title = ''
        def math(d): para(d, 'The first idea')._p.append(OxmlElement('m:oMath'))
        def tracked(d): para(d, 'The first idea')._p.append(OxmlElement('w:ins'))
        def styled(d): para(d, 'The first idea').style = 'Quote'; d.styles['Quote'].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        def half(d): para(d, 'The first idea').add_run(' if z < negative 2')
        def letter(d): para(d, 'The first idea').add_run(' with n-1')
        def runs_in(d): para(d, 'The first idea').add_run(' ends here. and this runs on')
        def column(d): d.tables[0].cell(0, 1).paragraphs[0].runs[0].text = ''
        def merged(d): t = d.tables[0]; t.cell(1, 0).merge(t.cell(1, 1))
        def split(d):
            props = d.tables[0].rows[1]._tr.trPr; props.remove(props.find(qn('w:cantSplit')))
        def equation(d):                                          # Word centers one that doesn't say
            jc = d.settings.element.find('.//' + qn('m:defJc'))
            if jc is not None: jc.getparent().remove(jc)
            p = para(d, 'The first idea')._p
            for tag in ('m:oMathPara', 'm:oMath', 'm:r', 'm:t'): p.append(OxmlElement(tag)); p = p[-1]
            p.text = 'y=x'
        for change, said in ((center, 'not left aligned'), (right, 'not left aligned'), (blank, 'an empty paragraph'),
                             (line, 'a line break inside'), (skip, 'heading level skipped, 1 then 3'),
                             (lost, 'slide 4 comes after slide 2'), (bare, 'a heading with nothing under it'),
                             (minus, 'a negative number as typed'), (sign, 'a sign or range as typed'),
                             (figure, 'a figure with no description'), (header, 'no header row marked'),
                             (off, 'no header row marked'),
                             (back, 'a range of slides that runs backward'),
                             (typed, 'a sign or range as typed'), (title, 'no title'),
                             (math, 'an equation with nothing in it'),
                             (tracked, 'tracked changes left in'), (styled, 'not left aligned'),
                             (letter, 'a sign or range as typed'),
                             (runs_in, 'a sentence that runs into the next'),
                             (column, 'column 2 of a table has no header'),
                             (merged, 'a table with merged cells'),
                             (split, 'rows that can split over two pages, in 1 table:'),
                             (half, 'a sign or range as typed'), (equation, 'not left aligned')):
            with self.subTest(change=change.__name__):
                done = self.problems(change)
                self.assertEqual(done.returncode, 1, done.stdout); self.assertIn(said, done.stdout)

    def test_what_is_not_a_run_in(self):
        def fine(d):
            for text in (' vs. nothing', ' e.g. this one', ' ends. sigma is next',
                         ' ends. Then more'):
                next(p for p in d.paragraphs if 'The first idea' in p.text).add_run(text)
        self.assertNotIn('runs into', self.problems(fine).stdout)

    def test_a_file_it_cannot_read(self):
        path = self.path('c.docx')
        with open(path, 'w', encoding='utf-8') as fh: fh.write('not a Word file')
        for args, said in (((path,), 'not a Word file'),
                           ((path, '--house-style', self.path('none.md')), 'the house style was not found')):
            done = run('companion_check.py', *args)
            self.assertEqual(done.returncode, 1); self.assertIn(said, done.stderr)
            self.assertNotIn('Traceback', done.stderr)

    def test_quote_marks_follow_the_house_style(self):
        def quote(d): next(p for p in d.paragraphs if 'The first idea' in p.text).add_run(' “so to speak”')
        self.assertEqual(self.problems(quote).returncode, 0)
        style = self.path('style.md')
        with open(style, 'w', encoding='utf-8') as fh:
            fh.write('### Quote marks and colons\n- **My choice:** keep to a minimum; colons become commas\n')
        self.assertIn('quote marks:', self.problems(quote, style).stdout)


class TablesWithAltText(Files):
    def test_a_real_table_with_alt_text_is_listed(self):
        for alt, listed in (('A table of group means.', True), (None, False)):
            prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[5]); s.shapes.title.text = 'Means'
            t = s.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(4), Inches(1))
            if alt: describe(t, alt)
            prs.save(self.path('t.pptx'))
            out = run('alt_audit.py', self.path('t.pptx')).stdout
            self.assertEqual('REAL TABLES WITH ALT TEXT (1)' in out, listed, out)


class AnimatedGifs(Files):
    def test_only_the_one_that_moves_is_listed(self):
        frames = [Image.new('RGB', (8, 8), color) for color in ('red', 'blue')]
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[5])
        for name, more in (('still.gif', []), ('moving.gif', frames[1:])):
            frames[0].save(self.path(name), save_all=True, append_images=more)
            s.shapes.add_picture(self.path(name), Inches(1), Inches(3))
        prs.save(self.path('gifs.pptx'))
        out = run('alt_audit.py', self.path('gifs.pptx')).stdout
        self.assertIn('ANIMATED GIFS (1)', out)
        self.assertIn(f'id {s.shapes[2].shape_id}  ', out.split('ANIMATED GIFS')[1])


class PictureBullets(Files):
    def test_only_lines_with_their_own_picture_bullet(self):
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[5])
        Image.new('RGB', (8, 8), 'green').save(self.path('check.png'))
        _, rid = s.part.get_or_add_image_part(self.path('check.png'))
        frame = s.shapes.add_textbox(Inches(1), Inches(2), Inches(6), Inches(3)).text_frame
        frame.text = 'Mean\nMedian\nMode'
        bullet = (f'<a:pPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r='
                  f'"http://schemas.openxmlformats.org/officeDocument/2006/relationships" {{}}>{{}}'
                  f'</a:pPr>')
        picture = f'<a:buBlip><a:blip r:embed="{rid}"/></a:buBlip>'
        for para, props in zip(frame.paragraphs, (bullet.format('', '<a:buChar char="•"/>'),
                                                  bullet.format('', picture), None)):
            if props: para._p.insert(0, parse_xml(props))
        prs.save(self.path('b.pptx'))
        out = run('alt_audit.py', self.path('b.pptx')).stdout
        self.assertIn('PICTURE BULLETS (1)', out)
        self.assertIn("'Median'", out.split('PICTURE BULLETS')[1])
        self.assertNotIn("'Mean'", out.split('PICTURE BULLETS')[1])

    def test_one_in_a_table_cell(self):
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[5])
        Image.new('RGB', (8, 8), 'green').save(self.path('check.png'))
        _, rid = s.part.get_or_add_image_part(self.path('check.png'))
        size = Inches(1), Inches(2), Inches(6), Inches(1)
        table = s.shapes.add_table(2, 2, *size).table
        table.cell(1, 0).text = 'Median'
        table.cell(1, 0).text_frame.paragraphs[0]._p.insert(0, parse_xml(
            f'<a:pPr xmlns:a="{A}" xmlns:r="{R}"><a:buBlip><a:blip r:embed="{rid}"/></a:buBlip>'
            '</a:pPr>'))
        prs.save(self.path('t.pptx'))
        out = run('alt_audit.py', self.path('t.pptx')).stdout.split('PICTURE BULLETS (1)')[1]
        self.assertIn("table row 2, column 1  'Median'", out)


def add_video(folder, prs, slide):
    '''A stand-in for a video stored in the deck: PowerPoint would not play it, but it is saved the
    same way.'''
    clip, poster = os.path.join(folder, 'clip.mp4'), os.path.join(folder, 'poster.png')
    with open(clip, 'wb') as fh: fh.write(b'not a real video')
    Image.new('RGB', (8, 8), 'gray').save(poster)
    return slide.shapes.add_movie(clip, Inches(1), Inches(3), Inches(3), Inches(2), poster,
                                  'video/mp4')


class Videos(Files):
    def test_a_stored_video_is_listed_and_so_is_an_online_one(self):
        prs = Presentation()
        for url in ('', 'https://example.org/clip'):
            s = prs.slides.add_slide(prs.slide_layouts[5]); s.shapes.title.text = 'Clip'
            film = add_video(self.tmp.name, prs, s)
            if url:
                video = film._element.find('.//' + '{%s}videoFile' % A)
                rid = s.part.relate_to(url, RT.VIDEO, is_external=True)
                video.set('{%s}link' % R, rid)
        prs.save(self.path('v.pptx'))
        out = run('alt_audit.py', self.path('v.pptx')).stdout.split('VIDEOS (2)')[1]
        self.assertIn('stored in the deck', out); self.assertIn('https://example.org/clip', out)
        done = run('post_copy.py', self.path('v.pptx'))
        self.assertEqual(done.returncode, 0, done.stderr)
        self.assertIn('videos that aren\'t online, on slide(s) 1:', done.stdout)

    def test_a_link_to_a_file_is_not_stored_in_the_deck(self):
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[5])
        film = add_video(self.tmp.name, prs, s)
        rid = s.part.relate_to('file:///Users/me/clip.mp4', RT.VIDEO, is_external=True)
        film._element.find('.//' + '{%s}videoFile' % A).set('{%s}link' % R, rid)
        prs.save(self.path('v.pptx'))
        out = run('alt_audit.py', self.path('v.pptx')).stdout
        self.assertIn('a file outside the deck', out); self.assertNotIn('stored in the deck', out)
        self.assertNotIn('/Users/me', out)
        self.assertIn('a file outside the deck', run('post_copy.py', self.path('v.pptx')).stdout)


class WhatCheckAccessibilityLists(Files):
    def test_a_text_box_filled_with_a_picture(self):
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
        Image.new('RGB', (8, 8), 'red').save(self.path('red.png'))
        for _ in range(2):
            s.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text = 'Residual'
        _, rid = s.part.get_or_add_image_part(self.path('red.png'))
        pr = s.shapes[0]._element.spPr
        pr.replace(pr.find(qn('a:noFill')), parse_xml(
            f'<a:blipFill xmlns:a="{A}" xmlns:r="{R}"><a:blip r:embed="{rid}"/></a:blipFill>'))
        prs.save(self.path('t.pptx'))
        out = run('alt_audit.py', self.path('t.pptx')).stdout
        self.assertIn('text boxes filled with a picture or texture (1)', out)
        self.assertIn('should list 1 as missing alt text', out)

    def test_tables_with_no_header_row(self):
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
        frames = [s.shapes.add_table(2, 2, Inches(1), Inches(y), Inches(3), Inches(1))
                  for y in (1, 3, 5)]
        for f, top in zip(frames, ('Age', 'Vector', 'Backdrop')): f.table.cell(0, 0).text = top
        for f in frames[1:]: f.table.first_row = False
        mark_decorative(frames[2])
        prs.save(self.path('t.pptx'))
        out = run('alt_audit.py', self.path('t.pptx')).stdout.split('NO HEADER ROW (1)')[1]
        self.assertIn('Vector', out); self.assertNotIn('Backdrop', out)

    def test_a_description_is_read_with_the_words_after_it(self):
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
        for alt, text in (('x sub i means', 'Mean of x'), ('A bar chart of turnout.', 'Source')):
            describe(s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, *[Inches(1)] * 4), alt)
            s.shapes.add_textbox(*[Inches(1)] * 4).text = text
        prs.save(self.path('t.pptx'))
        out = run('alt_audit.py', self.path('t.pptx')).stdout
        out = out.split('LEAD INTO THE NEXT WORDS (1)')[1]
        self.assertIn('x sub i means / Mean of x', out); self.assertNotIn('bar chart', out)


class FieldContrast(Files):
    def test_a_slide_number_is_checked(self):
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
        p = s.shapes.add_textbox(*[Inches(1)] * 4).text_frame.paragraphs[0]._p
        p.append(parse_xml(f'<a:fld xmlns:a="{A}" id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" '
                           'type="slidenum"><a:rPr lang="en-US"><a:solidFill><a:srgbClr '
                           'val="DDDDDD"/></a:solidFill></a:rPr><a:t>13</a:t></a:fld>'))
        prs.save(self.path('f.pptx'))
        self.assertIn("'13'", run('contrast.py', self.path('f.pptx')).stdout)


class CoveredText(Files):
    def deck(self, name, *order, turned=False):
        '''A line of text, a picture partly over it, a filled box over it, an outline over it, and a
        picture clear of it, drawn in the order given.'''
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
        Image.new('RGB', (8, 8), 'red').save(self.path('red.png'))
        text = s.shapes.add_textbox(Inches(1), Inches(2), Inches(4), Inches(0.5))
        text.text_frame.text = 'What do you enjoy most about fall?'
        shapes = {'text': text,
                  'picture': s.shapes.add_picture(self.path('red.png'), Inches(1), Inches(1.5),
                                                  Inches(1.5), Inches(1.5)),
                  'clear': s.shapes.add_picture(self.path('red.png'), Inches(6), Inches(2))}
        for key, y in (('box', 2), ('outline', 2)):
            shapes[key] = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(y), Inches(3),
                                             Inches(0.6))
        shapes['outline'].fill.background()
        shapes['box'].fill.solid(); shapes['box'].fill.fore_color.rgb = RGBColor(0, 0, 200)
        if turned:              # an upright box drawn on its side: its own numbers miss the text
            box = shapes['box']
            box.left, box.top, box.width, box.height = (Inches(x) for x in (2.2, 0.8, 0.6, 3))
            box.rotation = 90
        ids = {key: shape.shape_id for key, shape in shapes.items()}
        for key in order: s.shapes._spTree.append(shapes[key]._element)
        prs.save(self.path(name))
        return ids

    def covered(self, before, after, **kw):
        self.deck('before.pptx', *before, **kw)
        ids = self.deck('after.pptx', *after, **kw)
        done = run('order.py', 'covered', self.path('before.pptx'), self.path('after.pptx'))
        return done.stdout, ids

    def test_only_what_covers_it_now(self):
        out, ids = self.covered(('picture', 'box', 'outline', 'clear', 'text'),
                                ('text', 'picture', 'box', 'outline', 'clear'))
        self.assertIn(f'picture {ids["picture"]} now covers', out)
        self.assertIn(f'shape {ids["box"]} now covers', out)
        self.assertEqual(out.count('now covers'), 2, out)
        self.assertIn("'What do you enjoy most about fall?'", out)

    def test_a_cover_in_both_copies_is_deliberate(self):
        out, _ = self.covered(('text', 'picture', 'box'), ('text', 'box', 'picture'))
        self.assertEqual(out, 'no text newly covered\n')

    def test_a_shape_on_its_side_is_placed_as_drawn(self):
        out, ids = self.covered(('box', 'text', 'picture'), ('text', 'box', 'picture'), turned=True)
        self.assertIn(f'shape {ids["box"]} now covers', out)
        self.assertEqual(out.count('now covers'), 1, out)

    def test_text_on_its_side_is_placed_as_drawn(self):
        '''A box turned a quarter turn: its words run down the slide, above and below its own
        numbers, and a rectangle over the upper part covers them.'''
        for name, over_first in (('before.pptx', True), ('after.pptx', False)):
            prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
            text = s.shapes.add_textbox(Inches(2), Inches(3), Inches(4), Inches(0.5))
            text.text_frame.text = 'What do you enjoy most about fall?'
            text.rotation = 90
            over = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.5), Inches(1.2), Inches(1),
                                      Inches(1.5))
            over.fill.solid()
            if over_first: s.shapes._spTree.append(text._element)
            prs.save(self.path(name))
        out = run('order.py', 'covered', self.path('before.pptx'), self.path('after.pptx')).stdout
        self.assertIn('now covers', out)

    def test_what_it_cannot_compare_is_named(self):
        self.deck('before.pptx', 'text')
        prs = Presentation(self.path('before.pptx'))
        prs.slides[0].shapes[0].rotation = 30
        for s in prs.slides[0].shapes:
            if s.has_text_frame and s.text_frame.text: s.rotation = 30
        prs.slides.add_slide(prs.slide_layouts[6]); prs.save(self.path('after.pptx'))
        out = run('order.py', 'covered', self.path('before.pptx'), self.path('after.pptx')).stdout
        self.assertIn('not checked: slide(s) 2, not in the earlier copy', out)
        self.assertIn('estimated only: slide(s) 1, with text at a slant', out)

    def test_it_needs_two_decks(self):
        self.deck('before.pptx', 'text')
        done = run('order.py', 'covered', self.path('before.pptx'))
        self.assertNotEqual(done.returncode, 0)
        self.assertIn('covered needs two decks', done.stderr)


class ReadingOrder(Files):
    def check(self, *boxes):
        '''boxes: (text, left, top) in reading order.'''
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[5]); s.shapes.title.text = 'Survey'
        for text, x, y in boxes:
            s.shapes.add_textbox(Inches(x), Inches(y), Inches(4), Inches(0.5)).text_frame.text = text
        prs.save(self.path('o.pptx'))
        return run('order.py', 'check', self.path('o.pptx')).stdout

    def test_answers_before_their_question(self):
        out = self.check(('Pumpkins', 1, 3), ('Leaves', 1, 4), ('What do you enjoy?', 1, 2))
        self.assertIn("'Pumpkins' is read before", out); self.assertIn('(1 more like it)', out)

    def test_columns_and_top_to_bottom_are_fine(self):
        self.assertIn('no reading-order problems', self.check(('A', 0.5, 2), ('B', 0.5, 4), ('C', 5, 2), ('D', 5, 4)))


class LabelWiderThanItsShape(Files):
    def fails(self, text, align=PP_ALIGN.CENTER):
        '''White text in a 4.5-inch box, centered over a dark circle 2 inches wide, on a white slide.'''
        import contrast
        prs = Presentation(); s = prs.slides.add_slide(prs.slide_layouts[6])
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(2.25), Inches(2), Inches(2), Inches(2))
        c.fill.solid(); c.fill.fore_color.rgb = RGBColor(0x80, 0, 0)
        box = s.shapes.add_textbox(Inches(1), Inches(2.7), Inches(4.5), Inches(0.6))
        p = box.text_frame.paragraphs[0]; p.alignment = align
        r = p.add_run(); r.text = text; r.font.size = Pt(24); r.font.color.rgb = RGBColor(255, 255, 255)
        prs.save(self.path('c.pptx'))
        return run('contrast.py', self.path('c.pptx')).stdout

    def test_a_short_label_inside_the_shape(self):
        self.assertIn('no contrast failures', self.fails('Thing'))

    def test_a_long_word_that_just_fits(self):
        '''Twelve letters, but narrow ones: measured by their count, they ran past the circle.'''
        self.assertIn('no contrast failures', self.fails('Organization'))

    def test_text_that_runs_past_the_shape_still_fails(self):
        self.assertIn('FAIL 1.00:1', self.fails('Many more things here'))
        self.assertIn('FAIL 1.00:1', self.fails('Thing', PP_ALIGN.LEFT))


if __name__ == '__main__':
    unittest.main()
