#!/usr/bin/env python3
'''
read_guide.py -- print a chapter of the guide for an AI assistant, without the parts it doesn't use.

The guide is written for people, who need the reasons, the steps by hand and the evidence. An
assistant that works on the files needs the rules. This prints them from the same pages, so there is
no second copy to keep up to date. It leaves out introductions, indexes, steps by hand, evidence
lines and open questions, and shortens links to their words. In ship, the steps stay, since most of
them are the instructor's to do in PowerPoint and the assistant has to give them.

Usage:
    python3 read_guide.py slides             # preparing a deck, the four stages, one-pass review
    python3 read_guide.py figures            # the rules for describing figures (F1 to F19)
    python3 read_guide.py equations          # the rules for equations on slides
    python3 read_guide.py spoken-readings    # writing an equation in words (E7 to E11)
    python3 read_guide.py ship               # exporting and checking the PDF, and what follows

Print one at a time: some tools cut off long output. To see why a rule is there, read the page.
'''
import argparse, os, re, sys

GUIDE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'guide')

# For each name, the sections to print: (page, heading, headings inside it to leave out). A heading
# is matched from its start, so a rule can be named by its number.
PARTS = {
    'slides': [('slides.md', 'Before you start', ['At the start of the semester']),
               ('slides.md', '1. Structure', []), ('slides.md', '2. Plan', []),
               ('slides.md', '3. Draft and review', []),
               ('slides.md', '4. Reading order and decorative', []),
               ('slides.md', 'Single-stage review', [])],
    'figures': [('figures.md', name, []) for name in (
        'What needs a description', 'How much to say', 'Builds and repetition', 'What to describe',
        'Symbols and notation', 'Voice', 'How to check and deliver alt text')],
    'equations': [('equations.md', 'What to do with each kind of equation', []),
                  ('equations.md', 'Live math first', []), ('equations.md', 'E4.', []),
                  ('equations.md', 'Equations inside figures and groups', []),
                  ('equations.md', 'Symbols inside sentences', []),
                  ('equations.md', 'E18.', []), ('equations.md', 'E20.', [])],
    'spoken-readings': [('equations.md', 'Writing a spoken reading', [])],
    'ship': [('slides.md', 'Ship', []), ('equations.md', 'E5.', []), ('equations.md', 'E6.', []),
             ('slides.md', 'After posting', [])],
}
BY_HAND = re.compile(r'\*\*By hand')
NEXT_PART = re.compile(r'\*\*(?:With|Editing|Evidence)|#')


def section(lines, name, page):
    '''The lines of the one section whose heading starts with a name, up to the next heading of its
    level or higher.'''
    heads = [(i, len(m[1])) for i, x in enumerate(lines)
             if (m := re.match(r'(#+) ', x)) and x[len(m[0]):].startswith(name)]
    if len(heads) != 1:
        sys.exit(f'read_guide.py: {page} has {len(heads)} headings that start "{name}", not 1. '
                 'Read the page instead')
    start, level = heads[0]
    end = next((i for i in range(start + 1, len(lines))
                if (m := re.match(r'(#+) ', lines[i])) and len(m[1]) <= level), len(lines))
    return start, end


def printed(name):
    '''
    Primary function: what a name prints.
    '''
    out = []
    for page, heading, skip in PARTS[name]:
        with open(os.path.join(GUIDE, page), encoding='utf-8') as fh: lines = fh.read().split('\n')
        start, end = section(lines, heading, page)
        leave = set()
        for inner in skip: leave |= set(range(*section(lines, inner, page)))
        by_hand = False
        for i in range(start, end):
            line = lines[i]
            if BY_HAND.match(line) and name != 'ship': by_hand = True
            elif by_hand and NEXT_PART.match(line): by_hand = False
            if by_hand or i in leave or re.match(r'\*\*Evidence:|<a id|---$', line): continue
            out.append(re.sub(r'\[([^\]]+)\]\([^)\s]+\)', r'\1', line))
        out.append('')
    return re.sub(r'\n{3,}', '\n\n', '\n'.join(out)).strip()


def main():
    ap = argparse.ArgumentParser(description='Print a chapter of the guide for an AI assistant, '
                                             'without the parts it doesn\'t use.')
    ap.add_argument('part', choices=list(PARTS))
    print(printed(ap.parse_args().part))


if __name__ == '__main__':
    main()
