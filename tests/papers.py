'''Builds the small tagged PDFs that the tests of the reading tools use, standing in for a journal
article after Acrobat's Autotag. No course or publisher's file is needed.'''
import pikepdf
from pikepdf import Array, Dictionary, Name


class Paper:
    '''A PDF put together a piece of text at a time. text() draws a line and returns its mark; tag()
    puts marks and other tags in a tag; save() writes the file.'''
    def __init__(self, pages=1, title='Turnout', lang='en-US', size=(612, 792)):
        self.pdf = pikepdf.new()
        for _ in range(pages): self.pdf.add_blank_page(page_size=size)
        font = lambda name: self.pdf.make_indirect(Dictionary(
            Type=Name.Font, Subtype=Name.Type1, BaseFont=Name('/' + name),
            Encoding=Name.WinAnsiEncoding))
        fonts = Dictionary(F1=font('Helvetica'), F2=font('Times-Bold'))
        for p in self.pdf.pages: p.Resources = Dictionary(Font=fonts, XObject=Dictionary())
        self.streams = [[] for _ in range(pages)]
        self.numbers = [0] * pages
        self.root = self.pdf.make_indirect(Dictionary(Type=Name.StructTreeRoot))
        self.doc = self.pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.Document,
                                                     P=self.root, K=Array([])))
        self.root.K = Array([self.doc])
        self.title, self.lang = title, lang

    def text(self, words, x=72, y=700, page=1, size=12, font='F1', sideways=False, marked=True):
        '''Draw a line of text. Sideways text reads up the page.'''
        turn = f'0 1 -1 0 {x} {y}' if sideways else f'1 0 0 1 {x} {y}'
        for a, b in (('\\', r'\\'), ('(', r'\('), (')', r'\)')): words = words.replace(a, b)
        draw = f'BT /{font} {size} Tf {turn} Tm ({words}) Tj ET'
        n = self.numbers[page - 1]
        if marked:
            draw = f'/P <</MCID {n}>> BDC {draw} EMC'
            self.numbers[page - 1] += 1
        self.streams[page - 1].append(draw)
        return (page, n)

    def tag(self, kind, *inside, up=None, alt=None, **more):
        '''A tag that holds marks, tags and links ({"to": address}). It goes at the end of the
        document; up=False leaves it out, to go inside another.'''
        x = self.pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name('/' + kind), P=self.doc))
        ks, page = [], None
        for k in inside:
            if isinstance(k, tuple):
                page = page or k[0]
                ks.append(k[1] if k[0] == page else Dictionary(
                    Type=Name.MCR, Pg=self.pdf.pages[k[0] - 1].obj, MCID=k[1]))
            elif isinstance(k, dict):
                link = self.pdf.make_indirect(Dictionary(
                    Type=Name.Annot, Subtype=Name.Link, Rect=Array([0, 0, 1, 1]),
                    A=Dictionary(S=Name.URI, URI=pikepdf.String(k['to']))))
                ks.append(Dictionary(Type=Name.OBJR, Obj=link))
            else: k.P = x; ks.append(k)
        if page: x.Pg = self.pdf.pages[page - 1].obj
        x.K = Array(ks)
        if alt is not None: x.Alt = pikepdf.String(alt)
        for name, value in more.items(): x[Name('/' + name)] = value
        if up is None: self.doc.K.append(x)
        return x

    def table(self, rows, x=72, y=600, page=1, wide=120, up=None):
        '''A table: rows of words, the first a header row. (words, columns) is one cell over
        several columns.'''
        made = []
        for i, row in enumerate(rows):
            cells, c = [], 0
            for cell in row:
                words, over = cell if isinstance(cell, tuple) else (cell, 1)
                a = Dictionary(O=Name.Table, ColSpan=over) if over > 1 else None
                cells.append(self.tag('TH' if i == 0 else 'TD',
                                      self.text(words, x + c * wide, y - 20 * i, page), up=False,
                                      **({'A': a} if a else {})))
                c += over
            made.append(self.tag('TR', *cells, up=False))
        return self.tag('Table', *made, up=up)

    def picture(self, page=1, box=(0, 0, 612, 792)):
        '''A gray picture, in no tag.'''
        im = self.pdf.make_stream(b'\x80', Type=Name.XObject, Subtype=Name.Image, Width=1, Height=1,
                                  ColorSpace=Name.DeviceGray, BitsPerComponent=8)
        self.pdf.pages[page - 1].Resources.XObject[Name.Im1] = im
        x0, y0, x1, y1 = box
        self.streams[page - 1].insert(
            0, f'/Artifact BMC q {x1 - x0} 0 0 {y1 - y0} {x0} {y0} cm /Im1 Do Q EMC')

    def save(self, path, tagged=True, **info):
        '''Write the file, with the index from marks to tags that a real one has.'''
        for i, p in enumerate(self.pdf.pages):
            p.Contents = self.pdf.make_stream('\n'.join(self.streams[i]).encode('cp1252'))
            p.StructParents = i
        if tagged:
            owner = {}
            def walk(x, page):
                if '/Pg' in x: page = [q.objgen for q in self.pdf.pages].index(x.Pg.objgen) + 1
                for k in x.get('/K', []):
                    if isinstance(k, int): owner[page, int(k)] = x
                    elif isinstance(k, Dictionary) and '/MCID' in k:
                        n = [q.objgen for q in self.pdf.pages].index(k.Pg.objgen) + 1
                        owner[n, int(k.MCID)] = x
                    elif isinstance(k, Dictionary) and '/S' in k: walk(k, page)
            walk(self.doc, None)
            nums = []
            for i, count in enumerate(self.numbers):
                nums += [i, self.pdf.make_indirect(Array(
                    [owner.get((i + 1, n)) for n in range(count)]))]
            self.root.ParentTree = self.pdf.make_indirect(Dictionary(Nums=Array(nums)))
            self.root.ParentTreeNextKey = len(self.numbers)
            self.pdf.Root.StructTreeRoot = self.root
            self.pdf.Root.MarkInfo = Dictionary(Marked=True)
        if self.lang: self.pdf.Root.Lang = pikepdf.String(self.lang)
        if self.title: self.pdf.docinfo['/Title'] = self.title
        for k, v in info.items(): self.pdf.docinfo['/' + k] = v
        self.pdf.Root.ViewerPreferences = Dictionary(DisplayDocTitle=True)
        self.pdf.save(path)
        return path
