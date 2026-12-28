'''Tests for the picture sheet (tools/picture_sheet.py) on small decks built here.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/. The renders are PNGs made here, each slide a color of its own with a black mark where a
picture sits, so a crop from the wrong slide or the wrong place fails; LibreOffice isn't needed.'''
import json, os, re, shutil, stat, subprocess, sys, tempfile, unittest
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, TOOLS)
sys.path.insert(0, HERE)
import picture_sheet
from decks import describe, hide, mark_decorative

DPI = 100        # pixels per inch in the test renders: a 10 x 7.5 inch slide is 1000 x 750


def color(k):
    '''A color for page k (from 1), different for every page up to 12.'''
    return ((k * 37) % 256, (k * 91) % 256, 200)


def images(folder):
    red, blue = os.path.join(folder, 'red.png'), os.path.join(folder, 'blue.png')
    Image.new('RGB', (200, 100), 'red').save(red)
    Image.new('RGB', (100, 100), 'blue').save(blue)
    return red, blue


def small_deck(folder):
    '''Two slides on a 10 x 7.5 inch deck. Slide 1: a described picture at (1, 1), 2 x 1 inches;
    the same image again, decorative; a picture inside a group; a picture mostly off the slide.
    Slide 2, hidden: one undescribed picture.'''
    red, blue = images(folder)
    prs = Presentation()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    a = s1.shapes.add_picture(red, Inches(1), Inches(1), Inches(2), Inches(1))
    describe(a, 'A red rectangle')
    b = s1.shapes.add_picture(red, Inches(5), Inches(1), Inches(2), Inches(1))
    describe(b, None)
    mark_decorative(b)
    group = s1.shapes.add_group_shape()
    c = group.shapes.add_picture(blue, Inches(1), Inches(4), Inches(1), Inches(1))
    describe(c, 'A blue square')
    d = s1.shapes.add_picture(blue, Inches(9.5), Inches(6), Inches(2), Inches(2))
    describe(d, 'Mostly off the slide')
    s2 = prs.slides.add_slide(blank)
    e = s2.shapes.add_picture(blue, Inches(2), Inches(2), Inches(1), Inches(1))
    describe(e, None)
    hide(s2)
    path = os.path.join(folder, 'deck.pptx')
    prs.save(path)
    return path, (a.shape_id, b.shape_id, c.shape_id, d.shape_id, e.shape_id)


def pngs(folder, n, marks=(), name='Slide{}.png'):
    '''n renders, 1000 x 750: page k in color(k), with a black mark at each (page, box) given,
    the box in inches.'''
    out = os.path.join(folder, 'render')
    os.makedirs(out)
    for k in range(1, n + 1):
        im = Image.new('RGB', (10 * DPI, int(7.5 * DPI)), color(k))
        for page, (x0, y0, x1, y1) in marks:
            if page == k:
                ImageDraw.Draw(im).rectangle((x0 * DPI, y0 * DPI, x1 * DPI - 1, y1 * DPI - 1),
                                             fill='black')
        im.save(os.path.join(out, name.format(k)))
    return out


def middle(path):
    with Image.open(path) as im:
        return im.convert('RGB').getpixel((im.width // 2, im.height // 2))


class SmallDeckTest(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.deck, self.ids = small_deck(self.dir)

    def tearDown(self):
        shutil.rmtree(self.dir)

    def sheet(self, pages, marks=()):
        out = os.path.join(self.dir, 'sheet')
        render = pngs(self.dir, pages, marks) if pages else None
        meta, rows = picture_sheet.build(self.deck, out, render)
        return out, meta, {(r['slide'], r['shape_id']): r for r in rows}

    def test_one_row_per_placement(self):
        out, meta, rows = self.sheet(2)
        self.assertEqual(meta['pictures'], 5)
        a, b, c, d, e = self.ids
        self.assertEqual(rows[(1, a)]['description'], 'A red rectangle')
        self.assertTrue(rows[(1, b)]['decorative'])
        self.assertEqual(rows[(1, b)]['repeat_of'], {'slide': 1, 'shape_id': a})
        self.assertEqual(rows[(1, b)]['image'], rows[(1, a)]['image'])   # one file per image
        self.assertTrue(os.path.exists(os.path.join(out, 'index.html')))
        with open(os.path.join(out, 'pictures.json')) as f:
            self.assertEqual(len(json.load(f)['rows']), 5)

    def test_crop_at_the_picture(self):
        out, meta, rows = self.sheet(2, marks=[(1, (1, 1, 3, 2)), (1, (1, 4, 2, 5))])
        a, b, c, d, e = self.ids
        crop = os.path.join(out, rows[(1, a)]['crop'])
        with Image.open(crop) as im:
            self.assertEqual(im.size, (2 * DPI, DPI))
        self.assertEqual(middle(crop), (0, 0, 0))                          # the mark, so the place
        self.assertEqual(middle(os.path.join(out, rows[(1, c)]['crop'])), (0, 0, 0))   # in a group
        self.assertEqual(middle(os.path.join(out, rows[(1, b)]['crop'])), color(1))   # no mark

    def test_off_slide(self):
        out, meta, rows = self.sheet(2)
        d = self.ids[3]
        self.assertIn('partly off the slide: the crop shows the part on it', rows[(1, d)]['notes'])
        with Image.open(os.path.join(out, rows[(1, d)]['crop'])) as im:
            self.assertEqual(im.size, (DPI // 2, DPI * 3 // 2))

    def test_hidden_slide_left_out_of_render(self):
        out, meta, rows = self.sheet(1)      # a render without the hidden slide: one page
        a, e = self.ids[0], self.ids[4]
        self.assertIsNotNone(rows[(1, a)]['crop'])
        self.assertIsNone(rows[(2, e)]['crop'])
        self.assertTrue(rows[(2, e)]['hidden_slide'])
        self.assertIn("no crop: this slide isn't in the render", rows[(2, e)]['notes'])

    def test_page_count_that_fits_neither(self):
        out, meta, rows = self.sheet(3)
        self.assertTrue(meta['crops_from'].startswith('none: 3 pages'))
        self.assertTrue(all(r['crop'] is None for r in rows.values()))

    def test_no_render(self):
        found = picture_sheet.find_libreoffice
        picture_sheet.find_libreoffice = lambda: None
        try:
            out, meta, rows = self.sheet(0)
        finally:
            picture_sheet.find_libreoffice = found
        self.assertEqual(meta['crops_from'], 'none: no render given and LibreOffice not found')
        self.assertEqual(meta['both_views'], 0)
        self.assertTrue(all(r['image'] for r in rows.values()))     # the images still come through

    def test_renderer_that_fails(self):
        fake = os.path.join(self.dir, 'fake-soffice')
        with open(fake, 'w') as f:
            f.write('#!/bin/sh\necho "conversion failed" >&2\nexit 3\n')
        os.chmod(fake, os.stat(fake).st_mode | stat.S_IEXEC)
        found = picture_sheet.find_libreoffice
        picture_sheet.find_libreoffice = lambda: fake
        try:
            out, meta, rows = self.sheet(0)
        finally:
            picture_sheet.find_libreoffice = found
        self.assertTrue(meta['crops_from'].startswith('none: LibreOffice failed (exit 3)'))
        self.assertTrue(all(r['image'] for r in rows.values()))


class NumberedPngTest(unittest.TestCase):
    '''Twelve slides, slide 6 hidden, rendered as Slide1.png ... Slide11.png (visible slides only),
    which sort as text in the wrong order (Slide10 before Slide2).'''
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        red, blue = images(self.dir)
        prs = Presentation()
        self.ids = []
        for n in range(1, 13):
            s = prs.slides.add_slide(prs.slide_layouts[6])
            self.ids.append(s.shapes.add_picture(blue, Inches(4), Inches(3), Inches(1),
                                                 Inches(1)).shape_id)
            if n == 6:
                hide(s)
        self.deck = os.path.join(self.dir, 'deck.pptx')
        prs.save(self.deck)

    def tearDown(self):
        shutil.rmtree(self.dir)

    def test_pages_matched_by_number(self):
        render = pngs(self.dir, 11)
        meta, rows = picture_sheet.build(self.deck, os.path.join(self.dir, 'sheet'), render)
        crops = {r['slide']: r['crop'] for r in rows}
        out = os.path.join(self.dir, 'sheet')
        self.assertEqual(middle(os.path.join(out, crops[2])), color(2))     # not Slide10.png
        self.assertEqual(middle(os.path.join(out, crops[7])), color(6))     # after the hidden slide
        self.assertEqual(middle(os.path.join(out, crops[12])), color(11))
        self.assertIsNone(crops[6])

    def test_repeated_number_stops_the_crops(self):
        render = pngs(self.dir, 11)
        shutil.copy(os.path.join(render, 'Slide2.png'), os.path.join(render, 'Slide02.png'))
        meta, rows = picture_sheet.build(self.deck, os.path.join(self.dir, 'sheet'), render)
        self.assertTrue(meta['crops_from'].startswith('none: number 2 appears twice'))
        self.assertTrue(all(r['crop'] is None for r in rows))


class TurnedTest(unittest.TestCase):
    '''A picture turned 90 degrees, and one inside a rotated group, get no crop.'''
    def test_no_crop_when_turned(self):
        folder = tempfile.mkdtemp()
        try:
            red, blue = images(folder)
            prs = Presentation()
            s = prs.slides.add_slide(prs.slide_layouts[6])
            turned = s.shapes.add_picture(red, Inches(1), Inches(1), Inches(4), Inches(1.2))
            turned.rotation = 90
            group = s.shapes.add_group_shape()
            inner = group.shapes.add_picture(blue, Inches(6), Inches(4), Inches(1), Inches(1))
            group.rotation = 30
            plain = s.shapes.add_picture(blue, Inches(6), Inches(1), Inches(1), Inches(1))
            deck = os.path.join(folder, 'deck.pptx')
            prs.save(deck)
            meta, rows = picture_sheet.build(deck, os.path.join(folder, 'sheet'), pngs(folder, 1))
            rows = {r['shape_id']: r for r in rows}
            for sid in (turned.shape_id, inner.shape_id):
                self.assertIsNone(rows[sid]['crop'])
                self.assertTrue(any('rotated or flipped' in x for x in rows[sid]['notes']))
                self.assertIsNotNone(rows[sid]['image'])
            self.assertIsNotNone(rows[plain.shape_id]['crop'])
        finally:
            shutil.rmtree(folder)



class CantShow(unittest.TestCase):
    def test_the_reason_names_the_kind_of_file(self):
        cases = {b'II*\x00': 'a TIFF', b'MM\x00*': 'a TIFF', b'\xd7\xcd\xc6\x9a': 'a WMF drawing',
                 b'\x01\x00\x00\x00' + b'\x00' * 36 + b' EMF': 'an EMF drawing',
                 b'%PDF-1.4': 'a kind of file'}
        for start, kind in cases.items():
            with self.subTest(kind):
                self.assertIn(f'it is {kind}', picture_sheet.cant_show(start + b'\x00' * 60))


class OneFile(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = tmp.name
        see_through = os.path.join(self.dir, 'icon.png')
        Image.new('RGBA', (60, 40), (0, 114, 178, 128)).save(see_through)
        prs = Presentation()
        for _ in range(2):
            s = prs.slides.add_slide(prs.slide_layouts[6])
            s.shapes.add_picture(see_through, Inches(1), Inches(1))
        self.deck = os.path.join(self.dir, 'deck & <notes>.pptx')
        prs.save(self.deck)
        self.renders = os.path.join(self.dir, 'renders')
        os.makedirs(self.renders)
        for n in (1, 2):
            Image.new('RGB', (1600, 1200), 'white').save(os.path.join(self.renders, f'S{n}.png'))

    def run_it(self, *more):
        return subprocess.run([sys.executable, os.path.join(TOOLS, 'picture_sheet.py'), self.deck,
                               '--render', self.renders, *more], capture_output=True, text=True)

    def test_one_page_with_everything_in_it(self):
        out = os.path.join(self.dir, 'sheet.html')
        r = self.run_it('--one-file', '-o', out)
        self.assertEqual(r.returncode, 0, r.stderr)
        with open(out, encoding='utf-8') as fh: page = fh.read()
        for address in re.findall(r'(?:src|href)="([^"]*)"', page):
            self.assertRegex(address, r'^(?:data:image/jpeg;base64,|#)')
        for target in re.findall(r'href="#([^"]+)"', page):
            self.assertIn(f'id="{target}"', page)
        self.assertNotIn(self.dir, page)                # no path on the computer that made it
        # two whole slides, two crops, and the image itself once
        self.assertEqual(page.count('src="data:'), 5)
        self.assertIn('Shown above', page)
        self.assertEqual(page.count('<img'), len(re.findall(r'<img [^>]*alt="[^"]+"', page)))
        self.assertFalse(os.path.exists(os.path.join(self.dir, 'images')))

    def test_never_over_a_file_that_is_there(self):
        out = os.path.join(self.dir, 'sheet.html')
        with open(out, 'w', encoding='utf-8') as fh: fh.write('mine')
        self.assertNotEqual(self.run_it('--one-file', '-o', out).returncode, 0)
        with open(out, encoding='utf-8') as fh: self.assertEqual(fh.read(), 'mine')

    def test_the_folder_still_links_to_its_files(self):
        out = os.path.join(self.dir, 'sheet')
        self.assertEqual(self.run_it('-o', out).returncode, 0)
        with open(os.path.join(out, 'index.html'), encoding='utf-8') as fh: page = fh.read()
        self.assertNotIn('data:', page)
        for address in re.findall(r'src="([^"]*)"', page):
            self.assertTrue(os.path.exists(os.path.join(out, address)))

    def test_a_failed_render_leaves_no_path_in_the_page(self):
        found = picture_sheet.render
        picture_sheet.render = lambda *a: ([], f'none: LibreOffice failed (exit 3) {self.deck}')
        out = os.path.join(self.dir, 'sheet.html')
        try: meta, _ = picture_sheet.one_file(self.deck, out)
        finally: picture_sheet.render = found
        self.assertIn(self.dir, meta['crops_from'])         # still said to whoever runs it
        with open(out, encoding='utf-8') as fh: page = fh.read()
        self.assertNotIn(self.dir, page); self.assertIn('couldn&#x27;t be rendered', page)


if __name__ == '__main__':
    unittest.main()
