#!/usr/bin/env python3
'''
guard.py -- keep a script from writing over a deck that is open, or reading one not yet saved.

Conflicts can emerge when a person edits a deck in PowerPoint and a script (or an AI assistant
running one) edits the same file. This module helps avoid such conflicts for the scripts
that change a deck in place (`cells.py blank`, `group.py`, `decorate.py`).

  lock check   PowerPoint and Word write a lock file (~$name) beside a file they have open, and
               LibreOffice writes .~lock.name#. With one present, a read warns and a write refuses.
  ledger       After a script writes a deck, the ledger records its modification time 
               (`_working/.a11y_state.json` beside the deck). On a later read, an unchanged time 
               indicates that no newer version has been saved to that file;  any edits still open 
               in another program are not included.
  snapshot     before each write, a dated copy goes in `_snapshots/` beside the deck, so a write can
               always be undone.

From the command line, this script has two main functions:
    status     whether the deck is open, and whether it has been saved since the last script write
    snapshot   save a dated copy in _snapshots/

Usage:
    python3 guard.py status deck.pptx
    python3 guard.py snapshot deck.pptx

From another script, the main function is save(): `guard.save(prs, deck)` refuses while the deck is
open, snapshots it, saves, and records the write. report(), snapshot() and record_write() do the
same steps one by one.
'''

import argparse, contextlib, json, os, shutil, sys, time

# Where the ledger and the snapshots go, relative to the deck's folder.
LEDGER = os.path.join('_working', '.a11y_state.json')
SNAPDIR = '_snapshots'


def _ledger_path(deck):
    '''The ledger file for the deck's folder (one ledger records every deck in the folder).'''
    return os.path.join(os.path.dirname(os.path.abspath(deck)), LEDGER)


def lock_files(deck):
    '''The lock files present for deck: PowerPoint's and Word's (~$ plus the name, or plus the name
    without its first two characters, as Word does for long names) and LibreOffice's.'''
    d, n = os.path.split(os.path.abspath(deck))
    names = {'~$' + n, '~$' + n[2:], '.~lock.' + n + '#'}
    return sorted(os.path.join(d, x) for x in names if os.path.exists(os.path.join(d, x)))


def _load(deck):
    '''The ledger as {deck file name: {mtime_after_write, when}}, or {} if there is none yet.'''
    try:
        with open(_ledger_path(deck), encoding='utf-8') as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return {}


def status(deck):
    '''Whether deck is open somewhere, and whether it has been saved since a script last wrote it.'''
    state = _load(deck).get(os.path.basename(deck), {})
    mtime = os.path.getmtime(deck)
    last = state.get('mtime_after_write')
    locked = bool(lock_files(deck))
    return {
        'locked': locked,
        'mtime': mtime,
        'unchanged_since_last_write': last is not None and abs(mtime - last) < 1.0,
        'last_write': state.get('when'),
        'safe_to_write': not locked,
    }


def report(deck, intent='read'):
    '''Print a warning if there is one. Returns False only for a write to a deck that is open.'''
    st = status(deck)
    name = os.path.basename(deck)
    if st['locked']:
        print(f'!! {name} is open (a lock file is beside it).')
        if intent == 'write':
            print('   Not writing: the next save there would discard these changes.'
                  ' Save and close the file, then run this again.')
            print('   If it isn\'t open (a program closed without removing it), delete the lock file: '
                  + ', '.join(os.path.basename(x) for x in lock_files(deck)))
            return False
        print('   Reading it anyway; anything not yet saved there is not seen.')
        return True
    if st['unchanged_since_last_write'] and intent == 'read':
        print(f'   note: {name} has not been saved since the last script write ({st["last_write"]}).'
              ' Edits made since then are still unsaved.')
    return True


def snapshot(deck):
    '''Copy deck to _snapshots/<name>_<date-time><ext> beside it; returns the copy's path. A copy is
    never overwritten: a second snapshot in the same second (two scripts run back to back) gets
    -2, -3 and so on, so the copy of the deck as it was before the first write is kept.'''
    snaps = os.path.join(os.path.dirname(os.path.abspath(deck)), SNAPDIR)
    os.makedirs(snaps, exist_ok=True)
    stem, ext = os.path.splitext(os.path.basename(deck))
    base = f'{stem}_{time.strftime("%Y%m%d-%H%M%S")}'
    dest, k = os.path.join(snaps, base + ext), 1
    while os.path.exists(dest):
        k += 1
        dest = os.path.join(snaps, f'{base}-{k}{ext}')
    shutil.copy2(deck, dest)
    return dest


def record_write(deck):
    '''Note deck's modification time after a write, for the next status check.'''
    path = _ledger_path(deck)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    data = _load(deck)
    data[os.path.basename(deck)] = {'mtime_after_write': os.path.getmtime(deck),
                                    'when': time.strftime('%Y-%m-%d %H:%M:%S')}
    with open(path, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, indent=1)


@contextlib.contextmanager
def writing(deck):
    '''Around an in-place write: refuse if deck is open, snapshot it, record the write afterwards.'''
    if not report(deck, 'write'):
        raise SystemExit(1)
    yield snapshot(deck)
    record_write(deck)


def save(prs, deck, out=None):
    '''
    Primary function for other scripts: save a python-pptx Presentation safely.
    With out (another file), a new file is simply written; an existing one is treated like the deck
    (refused while open, snapshotted first). Without out, it writes deck in place under writing()
    (refuse if open, snapshot, save, record). Returns the snapshot's path, or None.
    '''
    if out and os.path.abspath(out) != os.path.abspath(deck):
        if not os.path.exists(out):
            prs.save(out)
            return None
        deck = out
    with writing(deck) as snap:
        prs.save(deck)
    return snap


def main():
    ap = argparse.ArgumentParser(description='Check whether a deck is open or unsaved; snapshot it.')
    ap.add_argument('mode', choices=['status', 'snapshot'])
    ap.add_argument('deck')
    a = ap.parse_args()
    if a.mode == 'snapshot':
        print('copied to', snapshot(a.deck))
        return
    st = status(a.deck)
    report(a.deck)
    print(f'{os.path.basename(a.deck)}: {"OPEN" if st["locked"] else "not open"}; last script write: '
          f'{st["last_write"] or "none recorded"}'
          + ('; not saved since' if st['unchanged_since_last_write'] else ''))
    sys.exit(1 if st['locked'] else 0)


if __name__ == '__main__':
    main()
