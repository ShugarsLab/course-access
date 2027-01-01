'''pptx2word.py -- turn a remediated .pptx into a text-only Word companion (.docx).

Usage: python3 pptx2word.py <deck.pptx> [-o out.docx] [--changes changes.csv]
                              [--house-style house-style.md | none]

The converter needs a remediated deck: it doesn't write descriptions or do any remediation of its
own. It turns the remediated deck into a text-only document made for a screen reader: a heading
for every slide, its text in reading order, each figure as its description, tables as real tables,
equations as live Word equations, and code marked where it begins and ends. Decorative objects,
speaker notes and repeats in a build are left out. Along the way it adjusts text for listening
(numbers, signs, short math, labels joined to their values), lists every change, and lists
anything to check by hand.

The Word companion is written under the deck's own name, <deck>.docx, beside the deck, and an
as-generated copy is saved to _snapshots/<deck>_generated.docx for comparison. If <deck>.docx
already exists, it is treated as the instructor's edited master and is NOT overwritten: only the
generated copy is written (compare the two with Word's Review > Compare). With -o, the companion
is written to that path instead, with no <deck>.docx and no generated copy; a file already there is
replaced, after a dated copy of it is saved in _snapshots/ beside it. Either way, the
report and the change list are saved beside the file written, as <name>_report.txt and
<name>_changes.csv.

Settings: the companion's format follows the course's house style (guide/house-style-template.md).
The converter reads the nearest house-style.md, beside the deck or in a folder above it, or the
file named with --house-style ("none" for the template's defaults), and prints what it read from
each entry. tools/README.md (Settings) lists each setting, the entry that sets it, and its
default. The settings are attributes of the Settings class (word_companion/settings.py), which
also holds the ones a house style doesn't cover, such as the fonts. A script can pass its own:
convert(deck, settings=Settings(BUILD_JOIN='same title')).

Where to look: this file only reads the command's options and reports its exit status. The
conversion itself happens in word_companion/; word_companion/__init__.py lists its modules and
maps the conversion flow.

Exit status:
    0   everything converted
    1   a mistake in what was asked, or a file that couldn't be written
    2   a mistake in the command's options
    3   the document written, but a slide, the section headings or a pass over the document
        couldn't be converted and was skipped'''
import argparse, os, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from word_companion.context import slide_label
from word_companion.convert import ConversionError, convert
from word_companion.settings import Settings, find_house_style, read_house_style

__all__ = ['convert', 'ConversionError', 'Settings', 'find_house_style', 'read_house_style', 'main']

def main():
    '''The command line; exits with the status described in the docstring above.'''
    ap = argparse.ArgumentParser(description='Turn a remediated .pptx into a text-only companion document (.docx).')
    ap.add_argument('deck', help='the remediated .pptx')
    ap.add_argument('-o', '--out', help='write the companion here instead of <deck>.docx; a file already there is replaced, '
                         'after a dated copy in _snapshots/')
    ap.add_argument('--changes', help='write the list of every number, sign, symbol and label rewritten to this CSV file '
                                      '(default: <name>_changes.csv beside the generated copy)')
    ap.add_argument('--house-style', default='auto', metavar='FILE',
                    help='a filled-in house style (default: the nearest house-style.md beside the deck or in a '
                         'folder above it; "none": the built-in values, the template\'s defaults)')
    args = ap.parse_args()
    try:
        skipped = convert(args.deck, args.out, args.changes, house_style=args.house_style)
    except ConversionError as e:
        print(f'pptx2word.py: {e}', file=sys.stderr); sys.exit(1)
    if skipped:
        what = [slide_label(x - 1) for x in skipped if isinstance(x, int)]   # PowerPoint's numbers
        what += [x for x in skipped if not isinstance(x, int)]
        print(f'pptx2word.py: skipped, because it could not be converted: {"; ".join(what)}; see the review list',
              file=sys.stderr)
        sys.exit(3)


if __name__ == '__main__':
    main()
