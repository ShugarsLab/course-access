'''Tests for pdf_audit.py --check on text inside a drawing the page embeds (a form XObject): flagged
when no tag holds it; fine when the drawing is placed in tagged or decorative content, when a tag
holds the whole drawing, or when a tag names the content inside it; and only noted when the file
doesn't say which of the page's tags, if any, the drawing's content belongs to.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os, sys, tempfile, unittest
import pikepdf

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from test_pdf_audit import run, tagged_pdf

FLAG = 'text outside every tag, which a screen reader skips: p1'
NOTE = 'note: text in an embedded drawing'
WORDS = b'BT /F1 12 Tf 72 400 Td (Lost answer) Tj ET'


class Drawings(unittest.TestCase):
    def check(self, content=WORDS, place=b'/Fx Do', tag=None):
        '''--check on a page with a tagged heading (id 0) and a drawing. content is the drawing's
        own stream, place the page's line that puts it there, and tag(pdf, form) what a new tag
        holds.'''
        with tempfile.TemporaryDirectory() as d:
            path = tagged_pdf(os.path.join(d, 'd.pdf'), [('H1', None, 'Turnout', None)])
            with pikepdf.open(path, allow_overwriting_input=True) as pdf:
                page = pdf.pages[0]
                form = pdf.make_stream(content)
                form.Type, form.Subtype = pikepdf.Name.XObject, pikepdf.Name.Form
                form.BBox = pikepdf.Array([0, 0, 612, 792])
                form.Resources = pikepdf.Dictionary(Font=page.Resources.Font)
                page.Resources.XObject = pikepdf.Dictionary(Fx=form)
                page.Contents = pdf.make_stream(page.Contents.read_bytes() + b'\n' + place)
                if tag:
                    doc = pdf.Root.StructTreeRoot.K[0]
                    doc.K.append(pdf.make_indirect(pikepdf.Dictionary(
                        Type=pikepdf.Name.StructElem, S=pikepdf.Name.P, P=doc, Pg=page.obj,
                        K=tag(pdf, form))))
                pdf.save(path)
            done = run('--check', path)
        self.assertNotIn('Traceback', done.stderr)
        return done

    def assertClean(self, done):
        self.assertEqual(done.returncode, 0, done.stdout)
        self.assertNotIn(NOTE, done.stdout)

    def test_text_no_tag_holds(self):
        done = self.check()
        self.assertEqual(done.returncode, 1); self.assertIn(FLAG, done.stdout)

    def test_a_drawing_with_no_text(self):
        self.assertClean(self.check(b'0 0 100 100 re f'))
        self.assertClean(self.check(b'BT /F1 12 Tf 72 400 Td ( ) Tj ET'))

    def test_placed_in_tagged_content(self):
        self.assertClean(self.check(place=b'/P <</MCID 1>> BDC /Fx Do EMC',
                                    tag=lambda pdf, form: 1))

    def test_placed_in_marked_content_that_no_tag_holds(self):
        self.assertIn(FLAG, self.check(place=b'/P <</MCID 9>> BDC /Fx Do EMC').stdout)

    def test_decoration(self):
        self.assertClean(self.check(place=b'/Artifact BMC /Fx Do EMC'))
        self.assertClean(self.check(b'/Artifact BMC ' + WORDS + b' EMC'))

    def test_a_tag_holds_the_whole_drawing(self):
        self.assertClean(self.check(tag=lambda pdf, form: pikepdf.Dictionary(
            Type=pikepdf.Name.OBJR, Obj=form)))

    def test_a_tag_names_the_content_inside(self):
        def tag(pdf, form):
            return pikepdf.Dictionary(Type=pikepdf.Name.MCR, MCID=0, Stm=form)
        inside = b'/P <</MCID 0>> BDC ' + WORDS + b' EMC'
        self.assertClean(self.check(inside, tag=tag))
        # The rest of the drawing's text still needs a tag, though the page has a tag with that id.
        more = inside + b' /P <</MCID 1>> BDC ' + WORDS + b' EMC'
        self.assertIn(FLAG, self.check(more, tag=tag).stdout)

    def test_the_file_does_not_say(self):
        done = self.check(b'/P <</MCID 0>> BDC ' + WORDS + b' EMC')
        self.assertEqual(done.returncode, 0, done.stdout)       # a note, not a problem
        self.assertIn(NOTE, done.stdout); self.assertIn(': p1 (', done.stdout)

    def two_pages(self, first, second):
        '''--check on one drawing, of two pieces of text (ids 0 and 1), placed on two pages. first
        and second are the ids tagged for each page.'''
        with tempfile.TemporaryDirectory() as d:
            path = tagged_pdf(os.path.join(d, 'd.pdf'), [('H1', None, 'Turnout', None)])
            with pikepdf.open(path, allow_overwriting_input=True) as pdf:
                page = pdf.pages[0]
                form = pdf.make_stream(b' '.join(b'/P <</MCID %d>> BDC ' % n + WORDS + b' EMC'
                                                 for n in (0, 1)))
                form.Type, form.Subtype = pikepdf.Name.XObject, pikepdf.Name.Form
                form.BBox = pikepdf.Array([0, 0, 612, 792])
                form.Resources = pikepdf.Dictionary(Font=page.Resources.Font)
                page.Resources.XObject = pikepdf.Dictionary(Fx=form)
                page.Contents = pdf.make_stream(page.Contents.read_bytes() + b'\n/Fx Do')
                pdf.add_blank_page()
                doc = pdf.Root.StructTreeRoot.K[0]
                for on, ids in zip(pdf.pages, (first, second)):
                    for n in ids:
                        doc.K.append(pdf.make_indirect(pikepdf.Dictionary(
                            Type=pikepdf.Name.StructElem, S=pikepdf.Name.P, P=doc, Pg=on.obj,
                            K=pikepdf.Dictionary(Type=pikepdf.Name.MCR, MCID=n, Stm=form))))
                pdf.pages[1].Resources = pikepdf.Dictionary(XObject=pikepdf.Dictionary(Fx=form))
                pdf.pages[1].Contents = pdf.make_stream(b'/Fx Do')
                pdf.save(path)
            done = run('--check', path)
        self.assertNotIn('Traceback', done.stderr)
        return done

    def test_one_drawing_on_two_pages_tagged_on_one(self):
        self.assertIn(': p2 (', self.two_pages((0, 1), ()).stdout)

    def test_one_drawing_on_two_pages_half_tagged_on_each(self):
        self.assertIn(': p1, p2 (', self.two_pages((0,), (1,)).stdout)
        self.assertNotIn(NOTE, self.two_pages((0, 1), (0, 1)).stdout)

    def test_a_drawing_that_holds_itself(self):
        def tag(pdf, form):
            form.Resources.XObject = pikepdf.Dictionary(Fx=form)
            return 9
        self.assertIn(FLAG, self.check(b'/Fx Do ' + WORDS, tag=tag).stdout)


if __name__ == '__main__':
    unittest.main()
