#!/usr/bin/env python3
'''
picture_sheet.py -- show each picture as shown on its slide and on its own, beside its description.

A description written from a whole rendered slide can end up on the wrong picture, or describe the
typed text that sits over a background photo as if it were part of the photo. Checkers that only
ask whether alt text exists can't see either mistake. This script puts the evidence beside the
object: one row per placement of a picture (slide number and shape ID), with a crop of the rendered
slide at the picture's position, the picture's own image, its description and its decorative flag.
The image on its own shows what belongs to the picture; the crop and the whole slide show what
students see and what the picture does in the lesson. It is for writing descriptions and for
reviewing them, by an assistant or the instructor.

It writes a folder:
    index.html      one page, by slide, to look through in a browser
    pictures.json   the same rows, for an assistant
    slides/         each rendered slide (slide-01.png, ...)
    crops/          each placement as shown on its slide (s08-id368.png, ...)
    images/         each image file once, however often it is used (named by a short fingerprint)

With --one-file it writes a single page instead (deck_pictures.html), with the images inside it as
JPEGs, so it can be sent or put in a shared folder. An assistant that needs the images as files, or
pictures.json, uses the folder.

Usage:
    python3 picture_sheet.py deck.pptx [-o deck_pictures]
    python3 picture_sheet.py deck.pptx --one-file              # deck_pictures.html
    python3 picture_sheet.py deck.pptx --render deck.pdf       # a PDF exported from this deck
    python3 picture_sheet.py deck.pptx --render slide_pngs/    # one PNG per slide

Without --render, the slides are rendered with LibreOffice if it is installed. A PDF exported from
PowerPoint matches what students get most closely. PNGs are matched to slides by the last number in
each file name (Slide1.png ... Slide12.png), as PowerPoint names them. A render may leave out hidden
slides; pages are matched to the visible slides then, and the crops are left out if the page count
fits neither. Without any render, the sheet still shows each picture's own image and description,
and says why the crops are missing.

A row says when a picture is trimmed on the slide, partly off it, covered by its group's
description, a repeat of an earlier picture, or carries a decorative flag PowerPoint can't read.
A rotated or flipped picture, or one in a rotated or flipped group, gets no crop, since the boxes
are placed by offset and scale only; its own image and the whole slide still show. The crops show
each slide's final state, with every build step showing. Images are read straight from the deck,
so formats python-pptx won't open (TIFF from a Keynote export) still show; EMF, WMF and some TIFFs
don't, and the sheet says which.

Shape ids are the ones `alt_audit.py` and the other tools print, and the ones `decorate.py` takes;
pictures inside groups count. It reports; it doesn't change the deck. The output folder must not
exist yet, and the page needs the folders beside it: share the whole folder, or use --one-file.
'''
import argparse, base64, glob, hashlib, html, io, json, os, re, shutil, subprocess, sys, tempfile
from datetime import date
try:
    from pptx import Presentation
    from PIL import Image
except ImportError:
    sys.exit('picture_sheet.py needs python-pptx and Pillow: '
             'python3 -m pip install -r tools/requirements.txt')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ooxml
from alt_audit import covering_group

A = ooxml.A
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
WIDTH = 1600            # pixels across a rendered slide
IMAGE_MAX = 800         # longest side of an image written to images/
ONE_FILE_QUALITY = 80   # JPEG quality of the images inside a one-file sheet
OFF_SLIDE = 0.95        # note a picture when less than this share of it is on the slide
LIBREOFFICE = ('soffice', 'libreoffice', '/Applications/LibreOffice.app/Contents/MacOS/soffice',
               r'C:\Program Files\LibreOffice\program\soffice.exe',    # Windows' usual places
               r'C:\Program Files (x86)\LibreOffice\program\soffice.exe')


def find_libreoffice():
    '''The LibreOffice program, or None.'''
    for name in LIBREOFFICE:
        path = shutil.which(name) or (name if os.path.isfile(name) else None)
        if path:
            return path
    return None


def render_pdf_pages(pdf, out):
    '''Each page of a PDF as a PNG in out (page-001.png, ...), WIDTH pixels across, with
    pdfplumber or else poppler's pdftoppm; [] if neither is available.'''
    try:
        import pdfplumber
    except ImportError:
        pdfplumber = None
    if pdfplumber is not None:
        paths = []
        with pdfplumber.open(pdf) as doc:
            for i, page in enumerate(doc.pages, 1):
                path = os.path.join(out, f'page-{i:03d}.png')
                page.to_image(resolution=WIDTH * 72 / float(page.width)).original.save(path)
                paths.append(path)
        return paths
    if shutil.which('pdftoppm'):
        subprocess.run(['pdftoppm', '-png', '-scale-to-x', str(WIDTH), '-scale-to-y', '-1', pdf,
                        os.path.join(out, 'page')], check=True, capture_output=True, timeout=600)
        return sorted(glob.glob(os.path.join(out, 'page-*.png')))
    return []


def numbered_pngs(folder):
    '''The PNGs in a folder in slide order, by the last number in each name (Slide2.png before
    Slide10.png). ValueError if a name has no number, a number repeats, or numbers are missing.'''
    found = {}
    for name in os.listdir(folder):
        if not name.lower().endswith('.png'):
            continue
        digits = re.findall(r'\d+', name)
        if not digits:
            raise ValueError(f'{name} has no slide number in its name')
        n = int(digits[-1])
        if n in found:
            raise ValueError(f'number {n} appears twice ({found[n]}, {name})')
        found[n] = name
    order = sorted(found)
    if order and order != list(range(order[0], order[0] + len(order))):
        missing = sorted(set(range(order[0], order[-1] + 1)) - set(order))
        raise ValueError(f'numbers missing from the PNG names: {missing}')
    return [os.path.join(folder, found[n]) for n in order]


def render(deck, given, work):
    '''(paths, source): one PNG per page, from the given PDF or folder, or from LibreOffice.
    With no pages, source says why.'''
    if given and os.path.isdir(given):
        try:
            return numbered_pngs(given), f'the PNGs in {given}'
        except ValueError as err:
            return [], f'none: {err}'
    if given:
        paths = render_pdf_pages(given, work)
        return paths, (f'the PDF {given}' if paths else
                       'none: no pdfplumber or pdftoppm to read the PDF')
    office = find_libreoffice()
    if not office:
        return [], 'none: no render given and LibreOffice not found'
    try:
        subprocess.run([office, '--headless', '--convert-to', 'pdf', '--outdir', work, deck],
                       check=True, capture_output=True, timeout=600)
    except subprocess.CalledProcessError as err:
        last = (err.stderr or b'').decode(errors='replace').strip().splitlines()[-1:] or ['']
        return [], f'none: LibreOffice failed (exit {err.returncode}) {last[0]}'.rstrip()
    except (subprocess.SubprocessError, OSError) as err:
        return [], f'none: LibreOffice failed ({err.__class__.__name__})'
    pdf = os.path.join(work, os.path.splitext(os.path.basename(deck))[0] + '.pdf')
    if not os.path.exists(pdf):
        return [], 'none: LibreOffice ran but wrote no PDF'
    paths = render_pdf_pages(pdf, work)
    if not paths:
        return [], 'none: no pdfplumber or pdftoppm to read the LibreOffice PDF'
    return paths, 'a LibreOffice render (may differ slightly from PowerPoint)'


def page_for_slide(prs, pages):
    '''{slide number: page index from 0}, matching every slide or only the visible ones; None if
    the page count fits neither.'''
    slides = list(prs.slides)
    if pages == len(slides):
        return {n: n - 1 for n in range(1, len(slides) + 1)}
    visible = [n for n, s in enumerate(slides, 1) if not ooxml.is_hidden(s)]
    if pages == len(visible):
        return {n: k for k, n in enumerate(visible)}
    return None


def image_of(shape, slide):
    '''(image bytes, note): the picture's own image file, read from the deck's package (so formats
    python-pptx won't open, such as TIFF, still come through), or None with the reason.'''
    blip = shape._element.find('.//' + A + 'blip')
    if blip is None:
        return None, 'no image file'
    rid = blip.get(R + 'embed')
    if not rid:
        linked = blip.get(R + 'link')
        return None, 'a linked image, not stored in the deck' if linked else 'no image file'
    try:
        return slide.part.related_part(rid).blob, ''
    except KeyError:
        return None, 'its image file is missing from the deck'


def notes_for(shape, el, box, slide_box):
    '''Notes a reader of the sheet needs: a picture trimmed on the slide or partly off it, a
    group that covers it, a decorative flag PowerPoint can't read.'''
    notes = []
    src = el.find('.//' + A + 'srcRect')
    if src is not None and any(int(src.get(k, 0)) for k in ('l', 't', 'r', 'b')):
        notes.append('trimmed on the slide: the image on its own shows parts students don\'t see')
    if box is not None:
        x0, y0, x1, y1 = box
        area = max(x1 - x0, 0) * max(y1 - y0, 0)
        on = (max(min(x1, slide_box[0]) - max(x0, 0), 0)
              * max(min(y1, slide_box[1]) - max(y0, 0), 0))
        if area and on < OFF_SLIDE * area:
            notes.append('partly off the slide: the crop shows the part on it')
    group = covering_group(shape)
    if group is not None:
        if ooxml.is_decorative(group):
            notes.append('its group is marked decorative')
        else:
            g = ooxml.cnvpr(group)
            notes.append('covered by its group\'s description: "' + (g.get('descr') or '') + '"')
    c = ooxml.cnvpr(el)
    if c is not None and c.find(ooxml.DECORATIVE) is not None:
        notes.append('a decorative flag written where PowerPoint doesn\'t read it: '
                     'PowerPoint ignores it')
    return notes


def turned(el):
    '''Whether the picture, or a group around it, is rotated or flipped: the scripts place boxes
    by offset and scale only, so such a crop would be wrong.'''
    def turned_xfrm(xf):
        return xf is not None and (int(xf.get('rot', 0)) != 0 or xf.get('flipH') in ooxml.TRUE
                                   or xf.get('flipV') in ooxml.TRUE)
    if turned_xfrm(el.find('./' + ooxml.P + 'spPr/' + A + 'xfrm')):
        return True
    for anc in el.iterancestors():
        if ooxml.local(anc) == 'grpSp' and turned_xfrm(anc.find(ooxml.P + 'grpSpPr/' + A + 'xfrm')):
            return True
    return False


def save_image(blob, path):
    '''Write an image file as a PNG no larger than IMAGE_MAX; False if Pillow can't open it.'''
    try:
        im = Image.open(io.BytesIO(blob))
        im.load()
    except Exception:
        return False
    if im.mode not in ('RGB', 'RGBA'):
        im = im.convert('RGBA' if 'A' in im.mode or im.mode == 'P' else 'RGB')
    im.thumbnail((IMAGE_MAX, IMAGE_MAX))
    im.save(path)
    return True


def cant_show(blob):
    '''Why an image can't be shown on its own, from the first bytes of its file.'''
    if blob[:4] in (b'II*\x00', b'MM\x00*'):
        kind = 'a TIFF that Pillow can\'t open (16-bit color from Keynote is one kind)'
    elif blob[40:44] == b' EMF':
        kind = 'an EMF drawing'
    elif blob[:4] in (b'\xd7\xcd\xc6\x9a', b'\x01\x00\x09\x00'):
        kind = 'a WMF drawing'
    else:
        kind = 'a kind of file that Pillow can\'t open'
    return f'the image on its own can\'t be shown: it is {kind}. Look at it on its slide'


def build(deck, out, given=None):
    '''Write the sheet for deck into out. Returns (meta, rows): the facts at the top of the page,
    and one row per picture placement.'''
    prs = Presentation(deck)
    sw, sh = prs.slide_width, prs.slide_height
    os.makedirs(os.path.join(out, 'slides'))
    for sub in ('crops', 'images'):
        os.makedirs(os.path.join(out, sub))
    with tempfile.TemporaryDirectory() as work:
        pages, source = render(deck, given, work)
        mapping = page_for_slide(prs, len(pages)) if pages else None
        if pages and mapping is None:
            source = (f'none: {len(pages)} pages from {source}, but the deck has {len(prs.slides)} '
                      f'slides')
        rendered = {}
        if mapping:
            for n, k in mapping.items():
                path = os.path.join('slides', f'slide-{n:02d}.png')
                shutil.copy(pages[k], os.path.join(out, path))
                rendered[n] = path
    rows, written, first_use = [], set(), {}
    for n, slide in enumerate(prs.slides, 1):
        page = Image.open(os.path.join(out, rendered[n])) if n in rendered else None
        for shape in ooxml.walk(slide.shapes):
            el = shape._element
            if ooxml.local(el) != 'pic':
                continue
            c = ooxml.cnvpr(el)
            row = {'slide': n, 'shape_id': shape.shape_id, 'name': shape.name,
                   'hidden_slide': ooxml.is_hidden(slide),
                   'description': (c.get('descr') or '') if c is not None else '',
                   'decorative': ooxml.is_decorative(el), 'crop': None, 'image': None,
                   'slide_image': rendered.get(n), 'repeat_of': None, 'notes': []}
            own = ooxml.own_box(el)
            box = ooxml.to_slide(el, own) if own is not None else None
            row['notes'] = notes_for(shape, el, box, (sw, sh))
            # The image on its own, written once per image file.
            blob, why = image_of(shape, slide)
            if blob is not None:
                digest = hashlib.sha256(blob).hexdigest()[:10]
                path = os.path.join('images', digest + '.png')
                if digest not in written and save_image(blob, os.path.join(out, path)):
                    written.add(digest)
                if digest in written:
                    row['image'] = path
                else:
                    row['notes'].append(cant_show(blob))
                first = first_use.setdefault(digest, (n, shape.shape_id))
                if first != (n, shape.shape_id):
                    row['repeat_of'] = {'slide': first[0], 'shape_id': first[1]}
            else:
                row['notes'].append(why)
            # The crop of the rendered slide at the picture's position.
            if page is None:
                row['notes'].append('no crop: the slide wasn\'t rendered' if not rendered
                                    else 'no crop: this slide isn\'t in the render')
            elif box is None:
                row['notes'].append('no crop: it takes its position from the layout')
            elif turned(el):
                row['notes'].append('no crop: rotated or flipped, or in a rotated or flipped '
                                    'group; see the whole slide')
            else:
                x0, y0 = max(box[0], 0), max(box[1], 0)
                x1, y1 = min(box[2], sw), min(box[3], sh)
                if x1 <= x0 or y1 <= y0:
                    row['notes'].append('entirely off the slide: no crop')
                else:
                    fx, fy = page.width / sw, page.height / sh
                    left, top = int(x0 * fx), int(y0 * fy)
                    crop = page.crop((left, top, max(int(x1 * fx), left + 1),
                                      max(int(y1 * fy), top + 1)))
                    path = os.path.join('crops', f's{n:02d}-id{shape.shape_id}.png')
                    crop.save(os.path.join(out, path))
                    row['crop'] = path
            rows.append(row)
    with open(deck, 'rb') as f:
        sha = hashlib.sha256(f.read()).hexdigest()
    meta = {'deck': os.path.basename(deck), 'sha256': sha, 'made': date.today().isoformat(),
            'crops_from': source or 'none: no render given and LibreOffice not found',
            'both_views': sum(1 for r in rows if r['crop'] and r['image']),
            'slides': len(prs.slides), 'pictures': len(rows)}
    with open(os.path.join(out, 'pictures.json'), 'w', encoding='utf-8') as f:
        json.dump({**meta, 'rows': rows}, f, indent=1, ensure_ascii=False)
    with open(os.path.join(out, 'index.html'), 'w', encoding='utf-8') as f:
        f.write(page_html(meta, rows))
    return meta, rows


def inside(path):
    '''An image file as a data: address, to put it in the page itself: a JPEG, on white where it is
    see-through.'''
    with Image.open(path) as im:
        im = im.convert('RGBA')
        flat = Image.new('RGB', im.size, 'white')
        flat.paste(im, mask=im.getchannel('A'))
    buf = io.BytesIO()
    flat.save(buf, 'JPEG', quality=ONE_FILE_QUALITY)
    return 'data:image/jpeg;base64,' + base64.b64encode(buf.getvalue()).decode('ascii')


def to_share(source, given=None):
    '''Where the crops come from, for a page that may be sent on: a render's name without its path,
    and no message from LibreOffice, which can name files on this computer.'''
    if source.startswith('none: LibreOffice failed'):
        return 'none: the slides couldn\'t be rendered'
    return source.replace(given, os.path.basename(os.path.normpath(given))) if given else source


def one_file(deck, out, given=None):
    '''Write the sheet for deck as a single page, out. Returns (meta, rows), as build() does, with
    the full message about the render, for whoever runs this.'''
    with tempfile.TemporaryDirectory() as tmp:
        folder = os.path.join(tmp, 'sheet')
        meta, rows = build(deck, folder, given)
        shared = {**meta, 'crops_from': to_share(meta['crops_from'], given)}
        with open(out, 'w', encoding='utf-8') as f:
            f.write(page_html(shared, rows, folder))
    return meta, rows


def page_html(meta, rows, folder=None):
    '''The sheet as one page: a table per slide; each picture as shown, on its own, described. With
    folder, the images there go inside the page. An image used again isn't put in twice: the row
    points to the first. Following an image's link then shows it larger, in place.'''
    e = html.escape
    css = ('body{font-family:system-ui,sans-serif;margin:2em;max-width:72em}'
           'table{border-collapse:collapse;width:100%;margin-bottom:2em}'
           'th,td{border:1px solid #999;padding:.5em;vertical-align:top;text-align:left}'
           'td img{max-width:22em;max-height:16em}.missing{color:#a00}'
           'th[scope=row] small{font-weight:normal;overflow-wrap:anywhere}'
           '@media (max-width:900px){body{margin:1em}table,tbody,tr,th,td{display:block}'
           'thead{display:none}td img{max-width:100%}tr{margin-bottom:1em}}')
    if folder:
        css += ('td a:target img{max-width:none;max-height:none}summary{cursor:pointer}'
                'details img{max-width:100%}')
    placed = {}                             # an image's path: the id of its place in the page
    def picture(path, alt, key):
        if not folder:
            return f'<a href="{e(path)}"><img src="{e(path)}" alt="{alt}"></a>'
        if path in placed:
            return f'<a href="#{placed[path]}">Shown above</a>'
        placed[path] = key
        return (f'<a id="{key}" href="#{key}"><img src="{inside(os.path.join(folder, path))}" '
                f'alt="{alt}"></a>')
    out = ['<!DOCTYPE html>', '<html lang="en"><head><meta charset="utf-8">',
           '<meta name="viewport" content="width=device-width, initial-scale=1">',
           f'<title>Pictures in {e(meta["deck"])}</title>', f'<style>{css}</style></head><body>',
           f'<h1>Pictures in {e(meta["deck"])}</h1>',
           f'<p>{meta["pictures"]} pictures on {meta["slides"]} slides; {meta["both_views"]} with '
           f'both views. Made {meta["made"]} from {e(meta["deck"])} '
           f'(sha256 {meta["sha256"][:12]}…). Crops from {e(meta["crops_from"])}. '
           'For each picture: how it looks on the slide, its image on its own, and its current '
           'description. Review decisions go in the speaker notes or the chat, not here.</p>']
    by_slide = {}
    for r in rows:
        by_slide.setdefault(r['slide'], []).append(r)
    out.append('<nav><p>Slides: ' + ' '.join(f'<a href="#slide-{n}">{n}</a>' for n in by_slide)
               + '</p></nav>')
    for n, items in by_slide.items():
        hidden = ' (hidden)' if items[0]['hidden_slide'] else ''
        out.append(f'<h2 id="slide-{n}">Slide {n}{hidden}</h2>')
        if items[0]['slide_image'] and folder:
            whole = inside(os.path.join(folder, items[0]['slide_image']))
            out.append('<details><summary>The whole slide</summary>'
                       f'<img alt="Slide {n}" src="{whole}"></details>')
        elif items[0]['slide_image']:
            out.append(f'<p><a href="{e(items[0]["slide_image"])}">The whole slide</a></p>')
        out.append('<table><thead><tr><th scope="col">Picture</th><th scope="col">On the slide</th>'
                   '<th scope="col">The image on its own</th><th scope="col">Description</th>'
                   '</tr></thead><tbody>')
        for r in items:
            sid = f'slide {n}, picture {r["shape_id"]}'
            crop = (picture(r['crop'], f'Crop of {sid} as shown', f's{n}-{r["shape_id"]}-crop')
                    if r['crop'] else '<span class="missing">no crop</span>')
            image = (picture(r['image'], f'Image file of {sid}', f's{n}-{r["shape_id"]}-image')
                     if r['image'] else '<span class="missing">not shown</span>')
            if r['decorative']:
                desc = '<strong>Marked decorative</strong>'
                if r['description']:
                    desc += f' (description kept but not read: “{e(r["description"])}”)'
            elif r['description']:
                desc = f'“{e(r["description"])}”'
            else:
                desc = '<span class="missing">No description</span>'
            notes = list(r['notes'])
            if r['repeat_of']:
                notes.insert(0, f'same image as slide {r["repeat_of"]["slide"]}, '
                                f'picture {r["repeat_of"]["shape_id"]}')
            if notes:
                desc += '<ul>' + ''.join(f'<li>{e(x)}</li>' for x in notes) + '</ul>'
            out.append(f'<tr><th scope="row">ID {r["shape_id"]}<br>'
                       f'<small>{e(r["name"])}</small></th>'
                       f'<td>{crop}</td><td>{image}</td><td>{desc}</td></tr>')
        out.append('</tbody></table>')
    out.append('</body></html>')
    return '\n'.join(out) + '\n'


def main():
    ap = argparse.ArgumentParser(description='Every picture in a deck, as shown and on its own, '
                                             'beside its description.')
    ap.add_argument('deck')
    ap.add_argument('-o', '--out', help='output folder, or page with --one-file (default: '
                                        '<deck>_pictures beside the deck)')
    ap.add_argument('--render', help='a PDF exported from the deck, or a folder of slide PNGs')
    ap.add_argument('--one-file', action='store_true',
                    help='write one page with the images inside it, instead of a folder')
    args = ap.parse_args()
    out = args.out or (os.path.splitext(args.deck)[0] + '_pictures'
                       + ('.html' if args.one_file else ''))
    if os.path.exists(out):
        sys.exit(f'{out} already exists; choose another folder with -o')
    meta, rows = (one_file if args.one_file else build)(args.deck, out, args.render)
    print(f'{out}: {meta["pictures"]} pictures on {meta["slides"]} slides; '
          f'{meta["both_views"]} with both views; crops from {meta["crops_from"]}')
    if args.one_file:
        print(f'{os.path.getsize(out) / 1e6:.1f} MB; open it in a browser')
        return
    print(f'open {os.path.join(out, "index.html")} (keep the folder together: the page uses its '
          f'subfolders)')


if __name__ == '__main__':
    main()
