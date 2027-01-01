'''Tests for drawings and handwriting made with PowerPoint's pen. A slide stores each one twice, as
strokes that only PowerPoint draws and as a picture of them for other programs, and the
description PowerPoint uses is on the strokes. The deck is built from the file format, not in
PowerPoint.

Run from the repository's top folder: python3 -m unittest discover tests
They need only the packages in tools/requirements.txt. Set COMPANION_TOOLS to test another copy
of tools/.'''
import os
import sys
import tempfile
import unittest

from lxml import etree
from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
TOOLS = os.environ.get('COMPANION_TOOLS') or os.path.join(os.path.dirname(HERE), 'tools')
sys.path[:0] = [TOOLS, HERE]
import alt_audit  # noqa: E402
import apply_edits  # noqa: E402
import file_check  # noqa: E402
import ooxml  # noqa: E402
from decks import png  # noqa: E402
from test_companion_listening import Deck  # noqa: E402

P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main'
PLACE = '<a:off x="914400" y="2743200"/><a:ext cx="1828800" cy="914400"/>'
INK = f'''<mc:AlternateContent xmlns:mc="{ooxml.NS['mc']}" xmlns:p="{ooxml.NS['p']}"
  xmlns:a="{ooxml.NS['a']}" xmlns:p14="{P14}"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <mc:Choice Requires="p14"><p:contentPart p14:bwMode="auto" r:id="%(rid)s">
    <p14:nvContentPartPr><p14:cNvPr id="44" name="Ink 3"%(said)s/><p14:cNvContentPartPr/><p14:nvPr/>
    </p14:nvContentPartPr><p14:xfrm>{PLACE}</p14:xfrm></p:contentPart></mc:Choice>
  <mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="44" name="Ink 3"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
    <p:blipFill><a:blip r:embed="%(rid)s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
    <p:spPr><a:xfrm>{PLACE}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
  </p:pic></mc:Fallback></mc:AlternateContent>'''
SAID = 'Handwritten: the slope is 4 over 2, or 2.'


class Ink(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = tmp.name

    def deck(self, said=''):
        d = Deck(); s = d.slide('Worked by hand'); d.box('Find the slope.')
        _, rid = s.part.get_or_add_image_part(png(os.path.join(self.dir, 'ink.png')))
        said = f' descr="{said}"' if said else ''
        s.shapes._spTree.append(etree.fromstring(INK % {'rid': rid, 'said': said}))
        self.path = os.path.join(self.dir, 'ink.pptx'); d.prs.save(self.path)
        return d

    def test_the_companion_reads_its_description(self):
        self.assertEqual(self.deck(SAID).convert().lines[1:],
                         ['Find the slope.', 'Figure. ' + SAID])

    def test_one_with_no_description_is_flagged(self):
        d = self.deck().convert()
        self.assertEqual(d.lines[1:], ['Find the slope.', 'Figure. [No description]'])
        self.assertIn('slide 1: figure with no description', d.report)
        self.assertEqual([x[2:4] for x in alt_audit.undescribed(self.path)], [('ink', '44')])

    def test_a_described_one_is_not_listed(self):
        self.deck(SAID)
        self.assertEqual(alt_audit.undescribed(self.path), [])

    def test_describing_one_writes_where_powerpoint_reads(self):
        self.deck()
        prs = Presentation(self.path)
        edit = {'do': 'describe', 'id': 44, 'text': SAID}
        _, wrong, _ = apply_edits.apply(prs, {'slides': {'1': [edit]}})
        self.assertEqual(wrong, [])
        both = [c for c in prs.slides[0].shapes._spTree.iter()
                if ooxml.local(c) == 'cNvPr' and c.get('id') == '44']
        self.assertEqual([c.get('descr') for c in both], [SAID, SAID])

    def test_a_build_on_one_is_not_damage(self):
        d = self.deck()
        d.s._element.append(etree.fromstring(
            f'<p:timing xmlns:p="{ooxml.NS["p"]}"><p:tnLst><p:par><p:cTn id="1"><p:childTnLst>'
            '<p:set><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="44"/></p:tgtEl></p:cBhvr></p:set>'
            '</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'))
        self.assertEqual(file_check.slide_problems(d.s._element), [])


if __name__ == '__main__':
    unittest.main()
