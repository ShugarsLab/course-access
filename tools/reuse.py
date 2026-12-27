#!/usr/bin/env python3
'''
reuse.py -- find the slides and pictures in a new deck that were already remediated in an earlier one.

A course reuses slides from week to week. Each one already remediated (described, grouped, marked
decorative, its table's headers set) can be copied over from the earlier deck rather than done
again (Before you start, in the slides chapter). This lists them, as a proposal to check. It
reports; it changes nothing.

This script has two main functions:
    match_slides     each slide of the new deck: reused, reused+edited, related or new, with the
                     slide it matches in the earlier deck as shipped
    match_pictures   each picture with no description that is the same image as a described (or
                     decorative) picture in an earlier deck, with that description

Usage:
    python3 reuse.py new.pptx --prior old_untouched.pptx old_shipped.pptx [--prior ...] [--csv out.csv]
    python3 reuse.py new.pptx --prior old_shipped.pptx

Give each earlier deck as two files when you have them: its untouched copy (as exported, before
any remediation) and the deck as shipped; with only the shipped deck, matching is less reliable.
Confirm every match on the slides themselves before acting on it: the shipped match is weakest on
builds (several shipped slides hold the same words) and on slides that are mostly one picture. A
description from another deck may carry over, or may need rewriting for its new slide.
'''
import argparse, csv, hashlib, os, re, sys
from difflib import SequenceMatcher
from pathlib import Path
from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import alt_audit
import ooxml

# XML namespaces, written in full before a tag (A + 't'). DrawingML (A): text runs (a:t).
# PresentationML (P): shape names, ids and descriptions (p:cNvPr).
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'


def words(t):
    '''The set of words in a slide's text, lowercased, for the containment test.'''
    t = re.sub(r'\b(\w) (\w)\b', r'\1\2', t)     # an export can split runs: 'i n' -> 'in'
    return set(re.findall(r"[\w’'%.,-]+", t.lower()))


def slides(path):
    '''One dict per slide, numbered from 1: its title, text, words, and how many shapes on it have
    a description (alts) or are marked decorative (dec).'''
    out = []
    for i, s in enumerate(Presentation(path).slides, 1):
        text = ' '.join(t.text for t in s._element.iter(A + 't') if t.text)
        title = s.shapes.title.text_frame.text.strip() if s.shapes.title is not None else ''
        cnv = list(s._element.iter(P + 'cNvPr'))
        out.append({'n': i, 'title': title, 'text': text, 'words': words(text),
                    'alts': sum(1 for c in cnv if (c.get('descr') or '').strip()),
                    'dec': sum(1 for c in cnv if ooxml.is_decorative(c))})
    return out


def ratio(a, b):
    '''How alike two slides' texts are, from 0 to 1 (difflib's ratio).'''
    return SequenceMatcher(None, a['text'], b['text']).ratio() if a['text'] or b['text'] else 0.0


def contain(a, b):
    '''The share of slide a's words that appear in slide b, from 0 to 1.'''
    return len(a['words'] & b['words']) / len(a['words']) if a['words'] else 0.0


def pictures(path):
    '''[(slide, shape id, image digest, description, decorative)] for every picture, in groups too.'''
    out = []
    for i, s in enumerate(Presentation(path).slides, 1):
        for sh in alt_audit.walk(s.shapes):
            if not alt_audit.is_picture(sh):
                continue
            try:
                digest = hashlib.md5(sh.image.blob).hexdigest()
            except Exception:
                continue                                  # a linked or unreadable picture
            c = sh._element._nvXxPr.cNvPr
            out.append((i, c.get('id'), digest, (c.get('descr') or '').strip(),
                        alt_audit.marked_decorative(sh)))
    return out


def match_slides(new, prior, threshold):
    '''
    Primary function for slides. prior is {deck name: (untouched slides, shipped slides)}, each from
    slides(). Returns one row per slide of the new deck (the CSV's columns).

    Each slide is matched against the untouched copies first, since they came out of the same
    export as the new deck, so export quirks cancel out; a match needs a text similarity of at
    least threshold. The match is then found in the shipped deck by its words: remediation mostly
    adds text (descriptions, a typed-out picture of text, a chart title), so all of a reused slide's
    words should appear in the shipped slide, and words that don't are listed as possible new edits.
    Statuses: reused (every word in the shipped slide), reused+edited (some words not), related (a
    lower match sharing its title with an earlier slide: a rewrite, or a slide that recurs, such as
    an agenda), or new.
    '''
    rows, offset = [], {}
    for s in new:
        r, name, o = max(((ratio(s, o), name, o) for name, (orig, _) in prior.items() for o in orig),
                         key=lambda x: x[0])
        row = {'new': s['n'], 'title': s['title'][:40], 'status': 'new', 'prior': '', 'orig': '',
               'orig_sim': round(r, 2), 'shipped': '', 'containment': '', 'new_words': '',
               'shipped_alts': '', 'shipped_decorative': ''}
        if r >= threshold:
            orig, shipped = prior[name]
            # Each shipped slide belongs to the untouched slide it came from; a build split during
            # remediation shows up as several shipped slides owned by one original.
            window = [t for t in shipped if abs(t['n'] - o['n']) <= 8] or shipped
            near = [q for q in orig if abs(q['n'] - o['n']) <= 12] or orig
            owner = {t['n']: max(near, key=lambda q: ratio(t, q) - abs(q['n'] - t['n']) / 1000)['n']
                     for t in window}
            # Containment first; among ties, the slide nearest where the previous match puts it.
            expected = o['n'] + offset.get(name, 0)
            top = max(window, key=lambda t: (round(contain(s, t), 2), -abs(t['n'] - expected), ratio(s, t)))
            offset[name] = top['n'] - o['n']
            cands = [t for t in window if owner[t['n']] == o['n']] if orig is not shipped else [top]
            if top not in cands:
                cands = [top]
            flat = re.sub(r'\s+', '', top['text'].lower())
            extra = sorted(w for w in s['words'] - top['words'] if re.sub(r'\s+', '', w) not in flat)
            row.update(prior=name, orig=o['n'],
                       shipped='-'.join(str(t['n']) for t in cands) if len(cands) > 1 else top['n'],
                       containment=round(contain(s, top), 2), new_words=' '.join(extra[:15]),
                       shipped_alts=sum(t['alts'] for t in cands),
                       shipped_decorative=sum(t['dec'] for t in cands),
                       status='reused' if not extra else 'reused+edited')
        elif r >= 0.35 and s['title'] and s['title'] == o['title']:
            row.update(status='related', prior=name, orig=o['n'])
        rows.append(row)
    return rows


def match_pictures(new_path, shipped_paths):
    '''Primary function for pictures, matched by their image files' contents. Pictures in the new deck with no real description that are the same image as a described or
    decorative picture in a shipped deck: [(slide, id, deck, slide there, description or None)].'''
    known = {}
    for name, path in shipped_paths.items():
        for n, sid, digest, descr, dec in pictures(path):
            if dec or alt_audit.classify(descr, '') == 'SUBSTANTIVE':
                known.setdefault(digest, (name, n, None if dec else descr))
    out = []
    for n, sid, digest, descr, dec in pictures(new_path):
        if dec or alt_audit.classify(descr, '') == 'SUBSTANTIVE' or digest not in known:
            continue
        out.append((n, sid) + known[digest])
    return out


def deck_names(paths):
    '''A name for each earlier deck, all different: its file name, with as many of the folders above
    it as it takes to tell two decks apart (2024/Week1 and 2025/Week1).'''
    parts = [Path(p).resolve().with_suffix('').parts for p in paths]
    names = []
    for k, own in enumerate(parts):
        others = [p for j, p in enumerate(parts) if j != k and p != own]
        n = next((n for n in range(1, len(own)) if all(p[-n:] != own[-n:] for p in others)),
                 len(own))
        names.append('/'.join(own[-n:]))
    return names


def main():
    ap = argparse.ArgumentParser(description='Find slides and pictures already remediated in an earlier deck.')
    ap.add_argument('deck', help='the new deck')
    ap.add_argument('--prior', nargs='+', action='append', required=True, metavar='DECK',
                    help='an earlier deck: its untouched copy and the shipped deck, or the shipped deck alone; repeat for each')
    ap.add_argument('--threshold', type=float, default=0.75, help='text similarity for a match (default 0.75)')
    ap.add_argument('--csv', help='also write one row per slide here')
    a = ap.parse_args()
    if a.csv:
        ooxml.check_output(a.csv, [a.deck] + [d for group in a.prior for d in group])
    prior, shipped_paths = {}, {}
    if any(len(files) > 2 for files in a.prior):
        ap.error('--prior takes one or two decks: the untouched copy and the shipped deck')
    for files, name in zip(a.prior, deck_names([files[-1] for files in a.prior])):
        shipped = slides(files[-1])
        prior[name] = (slides(files[0]) if len(files) == 2 else shipped, shipped)
        shipped_paths[name] = files[-1]

    new = slides(a.deck)
    if not new: sys.exit(f'reuse.py: no slides to compare in {a.deck}')
    for name, (orig, shipped) in prior.items():
        if not (orig and shipped):
            sys.exit(f'reuse.py: no slides to compare in {shipped_paths[name]} or its untouched copy')
    rows = match_slides(new, prior, a.threshold)
    for r in rows:
        if r['status'] in ('reused', 'reused+edited'):
            print(f"{r['new']:>3}  {r['status']:<14} {r['prior']} slide {r['orig']} ({r['orig_sim']:.2f}) -> shipped "
                  f"{r['shipped']}  alt {r['shipped_alts']} decorative {r['shipped_decorative']}"
                  + (f"  NEW WORDS: {r['new_words']}" if r['new_words'] else ''))
    rel = [f"{r['new']} (~{r['prior']} {r['orig']})" for r in rows if r['status'] == 'related']
    if rel:
        print('related: ' + ', '.join(rel))
    n = {k: sum(1 for r in rows if r['status'] == k) for k in ('reused', 'reused+edited', 'related', 'new')}
    print(f"\n{len(rows)} slides: {n['reused']} reused, {n['reused+edited']} reused with edits, "
          f"{n['related']} related, {n['new']} new")

    pics = match_pictures(a.deck, shipped_paths)
    if pics:
        print(f'\n{len(pics)} picture(s) without a description, already remediated elsewhere:')
        for n_, sid, name, there, descr in pics:
            print(f'  slide {n_:>3} picture {sid}: as in {name} slide {there}: '
                  + ('decorative' if descr is None else repr(descr[:90] + ('…' if len(descr) > 90 else ''))))
    if a.csv:
        with open(a.csv, 'w', newline='', encoding='utf-8') as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0]))
            w.writeheader()
            w.writerows(rows)
        print(f'\nwrote {a.csv}')


if __name__ == '__main__':
    main()
