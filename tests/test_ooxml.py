'''Tests for the shared OOXML helpers (tools/ooxml.py).

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os, sys, unittest
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path.insert(0, HERE); sys.path.insert(0, TOOLS)
import ooxml
from pptx import Presentation
from decks import BETA0, equation_title
from ooxml import is_decorative

P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
ADEC = 'http://schemas.microsoft.com/office/drawing/2017/decorative'
URI = '{C183D7F6-B498-43B3-948B-1728B52AA6E4}'


def picture(flag=None):
    '''A p:pic with no decorative flag, one where PowerPoint writes it, one set to "0", or one
    written directly on the cNvPr.'''
    pic = etree.Element('{%s}pic' % P, nsmap={'p': P, 'a': A})
    nv = etree.SubElement(pic, '{%s}nvPicPr' % P)
    c = etree.SubElement(nv, '{%s}cNvPr' % P, id='2', name='Picture 1', descr='')
    if flag == 'extension':
        ext = etree.SubElement(etree.SubElement(c, '{%s}extLst' % A), '{%s}ext' % A, uri=URI)
        etree.SubElement(ext, '{%s}decorative' % ADEC, val='1')
    elif flag == 'misplaced':
        etree.SubElement(c, '{%s}decorative' % ADEC, val='1')
    elif flag == 'off':
        ext = etree.SubElement(etree.SubElement(c, '{%s}extLst' % A), '{%s}ext' % A, uri=URI)
        etree.SubElement(ext, '{%s}decorative' % ADEC, val='0')
    return pic


class DecorativeTest(unittest.TestCase):
    def test_no_flag(self):
        self.assertFalse(is_decorative(picture()))

    def test_flag_in_extension(self):
        self.assertTrue(is_decorative(picture('extension')))

    def test_flag_set_to_zero(self):
        self.assertFalse(is_decorative(picture('off')))

    def test_misplaced_flag_ignored(self):
        # An assistant wrote the flag directly on the cNvPr (December 2026); PowerPoint ignores it.
        self.assertFalse(is_decorative(picture('misplaced')))


class UnseenTest(unittest.TestCase):
    def test_objects_turned_off_in_the_selection_pane(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'The question'
        box = s.shapes.add_textbox(0, 0, 100, 100)
        box.name = 'Answer'; box.text_frame.text = '42'
        self.assertEqual(ooxml.unseen(s), [])
        ooxml.cnvpr(box._element).set('hidden', '1')
        self.assertEqual(ooxml.take_off_unseen(s), ['Answer'])
        self.assertEqual([x.text_frame.text for x in s.shapes], ['The question'])


class EquationInTheTitleTest(unittest.TestCase):
    def test_the_title_is_found_with_its_equation(self):
        prs = Presentation()
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'What is '
        equation_title(s, BETA0)
        self.assertIsNone(s.shapes.title)                   # python-pptx misses it
        self.assertEqual(ooxml.title_text(s), 'What is \u03b20')
        self.assertEqual(ooxml.title_text(s, lambda om: 'beta sub 0'), 'What is beta sub 0')


if __name__ == '__main__':
    unittest.main()
