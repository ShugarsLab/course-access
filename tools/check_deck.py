#!/usr/bin/env python3
'''
check_deck.py -- run every check on a deck, one after another.

Each check is its own script and can be run alone:

    alt_audit.py     descriptions, and what Check Accessibility will list as missing one
    triage.py        slides that need a structural fix first
    order.py check   reading order
    contrast.py      text contrast
    equations.py     equations, and the Formula tags to expect in the PDF
    file_check.py    what may make PowerPoint repair the deck, or stop it from saving

This runs them in that order and prints what each one says, unchanged. A check that stops with an
error doesn't stop the others. A last line says which checks ran and which didn't: it isn't a
verdict on the deck, so read what each check found. It reports; it changes nothing.

Usage:
    python3 check_deck.py lecture.pptx

Exit status: 0 if every check ran, 1 if one couldn't, whatever they found.
'''
import argparse, os, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
CHECKS = [['alt_audit.py'], ['triage.py'], ['order.py', 'check'], ['contrast.py'], ['equations.py'],
          ['file_check.py']]


def run(deck):
    '''Primary function: run each check on one deck and print its output. Returns the names of the
    checks that didn't finish.'''
    stopped = []
    for script, *mode in CHECKS:
        name = ' '.join([script] + mode)
        print(f'\n##### {name}', flush=True)
        r = subprocess.run([sys.executable, os.path.join(HERE, script), *mode, deck],
                           stdout=subprocess.PIPE, stderr=subprocess.STDOUT, encoding='utf-8',
                           errors='replace', env={**os.environ, 'PYTHONIOENCODING': 'utf-8'})
        print(r.stdout.rstrip())
        # contrast.py exits with 1 when it finds a failure. From any other check, or with an error
        # in Python, it means the check stopped: a missing package, for one
        finished = (0, 1) if script == 'contrast.py' else (0,)
        if r.returncode not in finished or 'Traceback (most recent call last)' in r.stdout:
            stopped.append(name)
    return stopped


def main():
    ap = argparse.ArgumentParser(description='Run every check on a deck, one after another.')
    ap.add_argument('deck', help='the .pptx to check; it is not changed')
    args = ap.parse_args()
    if not os.path.isfile(args.deck):
        sys.exit(f'check_deck.py: the deck was not found: {args.deck}')
    stopped = run(args.deck)
    ran = len(CHECKS) - len(stopped)
    trouble = f'; stopped with an error: {", ".join(stopped)}' if stopped else ''
    print(f'\n{ran} of {len(CHECKS)} checks ran{trouble}. Read what each one found above.')
    sys.exit(1 if stopped else 0)


if __name__ == '__main__':
    main()
