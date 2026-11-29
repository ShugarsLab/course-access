'''Small decks built with python-pptx for the converter's tests, so the tests need no course files.
Each writes a deck to path and returns path:

    basics_deck(path, image_dir)   seven slides: a title slide, bullets at two levels, four
                                   pictures (described, the file name as description, no
                                   description, marked decorative), a hidden slide, a table with
                                   a header row, code in a monospace font, numbers and a range in
                                   prose
    repeats_deck(path)             four slides: a sentence over two lines whose first half
                                   repeats (both halves kept), and a build that only adds a line
                                   (its repeat written once)
    math_deck(path)                equations as PowerPoint stores them: a short one and a longer
                                   one in table cells, and a short one in a sentence
    agenda_deck(path)              an agenda, two content slides, a second agenda with its
                                   section in bold, and an agenda slide with no list
    fill_in_deck(path)             two slides with the same title and table, the second filling
                                   in a cell the first left empty
    case_deck(path)                N on one slide and n on the next, each its own symbol'''
import struct, zlib
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt

A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
ADEC = 'http://schemas.microsoft.com/office/drawing/2017/decorative'
DECORATIVE_URI = '{C183D7F6-B498-43B3-948B-1728B52AA6E4}'

def png(path, w=8, h=8, rgb=(0, 114, 178)):
    '''A one-color PNG, written without an imaging library.'''
    def chunk(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data) & 0xffffffff)
    raw = b''.join(b'\x00' + bytes(rgb) * w for _ in range(h))
    data = (b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress(raw)) + chunk(b'IEND', b''))
    with open(path, 'wb') as fh: fh.write(data)
    return path

def describe(shape, text):
    '''Set a shape's description (alt text); None removes it. python-pptx gives every picture its
    file name as a description, as PowerPoint once did.'''
    cnv = shape._element.xpath('./*[1]/p:cNvPr')[0]
    if text is None: cnv.attrib.pop('descr', None)
    else: cnv.set('descr', text)

def mark_decorative(shape):
    '''PowerPoint's "Mark as decorative": an a16-style extension on the shape's cNvPr.'''
    cnv = shape._element.xpath('./*[1]/p:cNvPr')[0]
    ext_lst = etree.SubElement(cnv, '{http://schemas.openxmlformats.org/drawingml/2006/main}extLst')
    ext = etree.SubElement(ext_lst, '{http://schemas.openxmlformats.org/drawingml/2006/main}ext', uri=DECORATIVE_URI)
    etree.SubElement(ext, '{%s}decorative' % ADEC, val='1')

def hide(slide):
    slide._element.set('show', '0')

def basics_deck(path, image_dir):
    prs = Presentation()
    title_layout, content_layout, title_only = prs.slide_layouts[0], prs.slide_layouts[1], prs.slide_layouts[5]
    img = png(f'{image_dir}/block.png')

    s = prs.slides.add_slide(title_layout)                     # 1. title slide
    s.shapes.title.text = 'Week 1: A Test Deck'
    s.placeholders[1].text = 'Built for the converter tests'

    s = prs.slides.add_slide(content_layout)                   # 2. bullets at two levels
    s.shapes.title.text = 'Three ideas'
    body = s.placeholders[1].text_frame
    body.text = 'The first idea'
    for text, level in (('A detail of the first idea', 1), ('The second idea', 0), ('The third idea', 0)):
        p = body.add_paragraph(); p.text = text; p.level = level

    s = prs.slides.add_slide(title_only)                       # 3. figures
    s.shapes.title.text = 'Some figures'
    described = s.shapes.add_picture(img, Inches(1), Inches(2), Inches(3), Inches(3))
    describe(described, 'A bar chart of survey responses: most people chose the middle option.')
    s.shapes.add_picture(img, Inches(4.5), Inches(2), Inches(2), Inches(2))      # the file name as its description
    bare = s.shapes.add_picture(img, Inches(7), Inches(2), Inches(2), Inches(2))
    describe(bare, None)                                                          # no description at all
    deco = s.shapes.add_picture(img, Inches(8.5), Inches(6.5), Inches(1), Inches(1))
    mark_decorative(deco)

    s = prs.slides.add_slide(content_layout)                   # 4. hidden: skipped and not numbered
    s.shapes.title.text = 'A hidden slide'
    s.placeholders[1].text = 'This text should not appear.'
    hide(s)

    s = prs.slides.add_slide(title_only)                       # 5. a table with a header row
    s.shapes.title.text = 'A small table'
    tbl = s.shapes.add_table(3, 2, Inches(1), Inches(2), Inches(6), Inches(2)).table
    for r, row in enumerate((('Group', 'Mean'), ('Control', '4.2'), ('Treatment', '5.1'))):
        for c, text in enumerate(row): tbl.cell(r, c).text = text

    s = prs.slides.add_slide(title_only)                       # 6. code in a monospace font
    s.shapes.title.text = 'Some code'
    tb = s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1)).text_frame
    tb.text = 'x <- mean(y)'
    for r in tb.paragraphs[0].runs: r.font.name = 'Courier New'; r.font.size = Pt(24)

    s = prs.slides.add_slide(content_layout)                   # 7. numbers and signs in prose
    s.shapes.title.text = 'The sample'
    body = s.placeholders[1].text_frame
    body.text = 'The survey reached 36,803 people.'
    p = body.add_paragraph(); p.text = 'Ages ranged from 18–44.'
    prs.save(path)
    return path

def repeats_deck(path):
    prs = Presentation()
    title_only = prs.slide_layouts[5]
    def slide(title, lines):
        s = prs.slides.add_slide(title_only)
        s.shapes.title.text = title
        tf = s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(2)).text_frame
        tf.text = lines[0]
        for line in lines[1:]: tf.add_paragraph().text = line
    slide('Shrinkage', ['The estimate shrinks when', 'the sample is small'])
    slide('Shrinkage', ['The estimate shrinks when', 'the penalty is large'])   # first half repeats
    slide('A build', ['First point'])
    slide('A build', ['First point', 'Second point'])                           # only adds a line
    prs.save(path)
    return path

def inline_math(omath):
    '''An equation as PowerPoint stores one in text: the live equation in mc:Choice, a one-space
    run in mc:Fallback for programs that can't read it. omath: the m:oMath element's inner XML.'''
    return etree.fromstring(
        f'<mc:AlternateContent xmlns:mc="{MC}" xmlns:a="{A}" xmlns:a14="{A14}" xmlns:m="{M}">'
        f'<mc:Choice Requires="a14"><a14:m><m:oMath>{omath}</m:oMath></a14:m></mc:Choice>'
        f'<mc:Fallback><a:r><a:rPr lang="en-US"/><a:t> </a:t></a:r></mc:Fallback></mc:AlternateContent>')

BETA0 = '<m:sSub><m:e><m:r><m:t>β</m:t></m:r></m:e><m:sub><m:r><m:t>0</m:t></m:r></m:sub></m:sSub>'
LONGER = ('<m:r><m:t>y=</m:t></m:r>' + BETA0 + '<m:r><m:t>+</m:t></m:r><m:sSub><m:e><m:r><m:t>β</m:t></m:r></m:e>'
          '<m:sub><m:r><m:t>1</m:t></m:r></m:sub></m:sSub><m:r><m:t>x</m:t></m:r>')

def math_deck(path):
    prs = Presentation()
    title_only = prs.slide_layouts[5]
    s = prs.slides.add_slide(title_only)
    s.shapes.title.text = 'The model'
    tbl = s.shapes.add_table(3, 2, Inches(1), Inches(2), Inches(6), Inches(2)).table
    tbl.cell(0, 0).text = 'Term'; tbl.cell(0, 1).text = 'Estimate'
    tbl.cell(1, 0).text_frame.paragraphs[0]._p.append(inline_math(BETA0)); tbl.cell(1, 1).text = '2.1'
    tbl.cell(2, 0).text_frame.paragraphs[0]._p.append(inline_math(LONGER)); tbl.cell(2, 1).text = 'the model'
    s = prs.slides.add_slide(title_only)
    s.shapes.title.text = 'In a sentence'
    p = s.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1)).text_frame.paragraphs[0]
    p.add_run().text = 'The intercept '
    p._p.append(inline_math(BETA0))
    r = etree.SubElement(p._p, '{%s}r' % A); etree.SubElement(r, '{%s}t' % A).text = ' is the starting value.'
    prs.save(path)
    return path

def text_slide(prs, title, lines, bold=()):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = title
    body = s.placeholders[1].text_frame
    for k, line in enumerate(lines):
        p = body.paragraphs[0] if k == 0 else body.add_paragraph()
        p.text = line
        if line in bold:
            for r in p.runs: r.font.bold = True
    if not lines: body.text = ''
    return s

def agenda_deck(path):
    prs = Presentation()
    text_slide(prs, 'Agenda', ['Measurement', 'Analysis'])
    text_slide(prs, 'What we measure', ['Two scales'])
    text_slide(prs, 'Agenda', ['Measurement', 'Analysis'], bold=('Analysis',))
    text_slide(prs, 'How we analyze it', ['A regression'])
    text_slide(prs, 'Agenda', [])
    prs.save(path)
    return path

def fill_in_deck(path):
    prs = Presentation()
    for filled in (False, True):
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = 'Results'
        tbl = s.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(6), Inches(1.5)).table
        tbl.cell(0, 0).text = 'Group'; tbl.cell(0, 1).text = 'Mean'
        tbl.cell(1, 0).text = 'Control'
        if filled: tbl.cell(1, 1).text = '4.2'
    prs.save(path)
    return path

def case_deck(path):
    prs = Presentation()
    text_slide(prs, 'The population', ['N is the population size'])
    text_slide(prs, 'The sample', ['Draw n observations'])
    prs.save(path)
    return path
