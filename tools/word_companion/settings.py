'''settings.py -- the converter's settings (Settings), and reading them from a course's house
style (find_house_style, read_house_style).'''
import os, re

# --- the settings: one course's choices (tools/README.md, Settings, lists each; read_house_style below reads them)
class Settings:
    '''The converter's settings: a course's choices for the companion document. The built-in
    values are the house-style template's defaults (guide/house-style-template.md); a filled-in
    house style changes them (read_house_style, below). Read them as S.NAME. A script or plugin
    can pass its own: convert(deck, settings=Settings(BUILD_JOIN='same title')).'''
    # --- set from the house style (the entry each comes from in brackets)
    LANGUAGE = 'en-US'                  # the document's language tag [Spelling variety]
    REMOVE_QUOTES = False               # quote marks removed from prose [Quote marks and colons]
    COLONS_TO_COMMAS = False            # colons in sentences become commas, or are dropped at the end [same]
    NUMBER_RULE = 'off'                 # numbers of 1,000 or more [Large numbers]: 'off' (as typed),
                                        # 'digits' (36803) or 'words' (thirty six thousand eight hundred
                                        # three). With either of the last two, a round or approximate
                                        # number takes a word for its size (140 thousand, about 1.2 million)
    NUMBER_WORD_HYPHENS = False         # True: "forty-eight"; False: "forty eight" [same]
    CODE_MARKERS = ('Begin code block.', 'End code block.')   # [Code in the companion document]
    OUTPUT_TABLES = True                # table-like program output becomes a real Word table, R only so
                                        # far [Program output that is a table]
    SLIDE_HEADINGS = True               # a numbered heading on every slide; off: titles as headings only
                                        # where they change, without numbers [Slide numbers and headings]
    BUILD_RANGES = False                # True: a build shares one heading, "Slides 37 to 40" [same]
    BUILD_JOIN = 'all kept'             # with BUILD_RANGES, 'all kept': join a slide to the one before only if everything on
                                        # that one is still on it; 'same title': join every run of slides
                                        # with the same title (fewer headings, for listening straight
                                        # through). A student's preference [same]
    REPEATED_SENTENCES = False          # True: a sentence also on the slide before, under the same
                                        # title, is written again on a slide that isn't a build
    REPEATS_IN_FULL = False             # True: each slide is written as it stands, repeats too:
                                        # its text, tables (one built in steps at each step) and
                                        # figures, those marked decorative only because they repeat
                                        # the slide before too. No two slides then share a heading
                                        # [How close to the slides]
    FIGURE_PREFIX = 'Figure. '          # before each description [Figures in the companion document]
    SHORT_MATH = 'symbol or two'        # inline equations written as words: 'symbol or two', or 'single
                                        # symbol' (no operator or sign) [Short math and signs]
    SUPERSCRIPTS_AS_WORDS = True        # R2 -> R-squared, 10 to the power of 4, in prose [same]
    SUBSCRIPTS_AS_WORDS = True          # beta with subscript k -> beta sub k, in prose [same]
    TIMES_AS_WORD = True                # a × b -> a times b, in prose [same]
    SIGNS_AS_WORDS = True               # in sentences and tables: ranges with to (18 to 44), comparison
                                        # signs, plus or minus, the tilde, arrows and check marks as
                                        # words (34999 or less, 190 plus or minus 6.5, about 13%,
                                        # safety up, H1 supported) [same]
    NEGATIVES_AS_WORD = True            # in sentences and tables, -0.32 -> negative 0.32 [same]
    REAL_BULLETS = True                 # off: bullets become indented paragraphs [Lists and bullets]
    CODE_LANGUAGES = ()                 # the course's programming languages, as named ('R', 'Python'):
                                        # whose output can become a table, and the "In R:" label dropped
                                        # before code [Programming language]
    JOIN_LABELS = True                  # a short label in its own box just above or left of a sentence or
                                        # value is joined to it, on one line [Labels and values]
    TABLE_PALETTE = {}                  # fill (hex) -> what it marks; header, body and total fills aren't
                                        # flagged as color-coded cells [Table palette]

    # --- not in the house style: the course's materials and the document's look
    MONO = {'menlo', 'courier', 'courier new', 'consolas', 'monaco', 'source code pro',
            'andale mono', 'fira mono', 'fira code', 'sf mono', 'lucida console', 'dejavu sans mono'}
    MONO_RE = re.compile(r'mono|code|courier|consol', re.I)   # other monospace faces, by name (Roboto Mono, Cascadia Code)
    # Prose that looks like code: an assignment arrow, a pipe, a call to a common function, a package
    # load, a function definition. Text like this in a proportional font is flagged, since code is
    # recognized by its font.
    CODE_LIKE_RE = re.compile(r'<-|%>%|\|>|\b(?:library|require|source|function|def|print)\(|^\s*import\s+[\w.]+(?:\s+as\s+\w+)?\s*$|^\s*from\s+[\w.]+\s+import\b|'
                              r'\w\$\w|\b\w+\([^()]*\b(?:data|family|method)\s*=|\b\w+_\w+\([^()]*\)')
    AGENDA_RE = re.compile(r'^\s*(?:today.?s\s+(?:agenda|plan)|agenda|outline|roadmap|plan for today)\s*$', re.I)
    AGENDA_REPEAT_FMT = '{title}, as on slide {n}'   # a repeated agenda, as one line ...
    AGENDA_NEXT_FMT = '; next, {section}'           # ... naming the section it opens
    PART_RE = re.compile(r'^\s*part\s+(?:\d+|[ivx]+|one|two|three|four|five|six)\b', re.I)   # a deck's parts, without agendas
    NOTHING_NEW = 'Nothing new on this slide.'   # under a heading in a build that adds nothing
    SLIDE_HEADING_FMT = 'Slide {n}: {title}'
    BUILD_HEADING_FMT = 'Slides {first} to {last}: {title}'
    GRID_FLAG = True                    # flag text laid out in rows and columns (a table in all but name)
    GRID_TABLES = True                  # a schedule laid out in text boxes (row labels, two or more boxes
                                        # beside one of them) becomes a Word table (grid_table)
    VECTOR_WIDE_MAX = 8                 # a named vector up to this long is one row; longer, one row per name
    SHORT_MATH_CHARS = 6                # an inline equation this short, with no structure, is short math
    SOFT_BREAKS_AS_SPACES = True        # line breaks inside a prose paragraph become spaces
    JOIN_FRAGMENTS = True               # a sentence Keynote split over two paragraphs becomes one
    BODY_FONT, CODE_FONT, CODE_SIZE = 'Arial', 'Consolas', 10.5

    # the settings that take one of a fixed set of values
    CHOICES = {'NUMBER_RULE': ('digits', 'words', 'off'), 'BUILD_JOIN': ('all kept', 'same title'),
               'SHORT_MATH': ('symbol or two', 'single symbol')}

    def __init__(self, **changes):
        self.read_from = None           # the house-style file these came from, if any
        self.read_notes = []            # what was read from it, for the report
        self.read_flags = []            # what couldn't be read or isn't built, for the review list
        for k, v in changes.items():
            if not hasattr(Settings, k) or not k.isupper() or k == 'CHOICES': raise ValueError(f'no setting named {k}')
            if k in self.CHOICES and v not in self.CHOICES[k]:
                raise ValueError(f'{k} must be one of {", ".join(map(repr, self.CHOICES[k]))}, not {v!r}')
            setattr(self, k, v)

# ------------------------------------------------------------------ the house style
# The converter reads a filled-in copy of guide/house-style-template.md: its entries (### headings)
# and fields (- **My choice:** ...). Each entry's choice is matched against the wording of the
# template's options. "Default" takes the entry's Default field, read the same way, and "not
# applicable" keeps the built-in value. What was read is printed. A choice that can't be matched,
# or that the converter can't do yet, keeps the built-in value and is flagged in the review list.
HOUSE_STYLE_NAME = 'house-style.md'     # looked for beside the deck and in the folders above it

def find_house_style(deck):
    '''The nearest house-style.md: in the deck's folder, then each folder above it.'''
    d = os.path.dirname(os.path.abspath(deck))
    while True:
        p = os.path.join(d, HOUSE_STYLE_NAME)
        if os.path.isfile(p): return p
        up = os.path.dirname(d)
        if up == d: return None
        d = up

BEYOND = 'course decisions beyond the template'   # a section of the course's own choices: not read


def parse_house_style(text):
    '''{entry heading: {field name: text}}, fields as written (continuation lines included). Entries
    under "Course decisions beyond the template" are the course's own and are left out.'''
    entries, entry, field, section = {}, None, None, ''
    for line in text.split('\n'):
        if line.startswith('## '): section = line[3:].strip().lower()
        if line.startswith('### ') and section != BEYOND:
            entry = line[4:].strip(); entries[entry] = {}; field = None; continue
        if line.startswith(('## ', '# ', '### ')) or line.strip() == '---':
            entry = field = None; continue
        if entry is None: continue
        m = re.match(r'^- \*\*([^*]+?):\*\*\s*(.*)$', line)
        if m:
            field = m.group(1).strip(); entries[entry][field] = m.group(2).strip(); continue
        if field is not None and line.strip():
            entries[entry][field] += '\n' + line.strip()
    return entries

def _plain(t):
    '''A field's text without Markdown emphasis or code marks, on one line.'''
    return ' '.join(re.sub(r'[*`]|(?<!\w)_|_(?!\w)', '', t).split())

def _hs_language(t, set_):
    m = re.search(r'\b(american|british|canadian|australian|new zealand|irish|scottish|indian|south african)\b', t, re.I)
    tags = {'american': 'en-US', 'british': 'en-GB', 'canadian': 'en-CA', 'australian': 'en-AU', 'new zealand': 'en-NZ',
            'irish': 'en-IE', 'scottish': 'en-GB', 'indian': 'en-IN', 'south african': 'en-ZA'}
    if m: set_('LANGUAGE', tags[m.group(1).lower()]); return True
    tag = re.search(r'\b([a-z]{2,3}-[A-Z]{2})\b', t)
    if tag: set_('LANGUAGE', tag.group(1)); return True
    return bool(re.match(r'none\b', t, re.I))          # the template's default: no choice, built-in kept

def _companion_part(t):
    '''What an entry says about the companion: its text without the clauses that are only about new
    descriptions or alt text ("As typed; in new descriptions, avoid them").'''
    clauses = re.split(r'(?<=[.;])\s+', t)
    kept = [c for c in clauses if not re.search(r'\bdescriptions?\b|\balt text\b', c, re.I)
            or re.search(r'\bcompanion\b|\bWord\b', c)]
    return ' '.join(kept or clauses)

AS_TYPED = r'as typed|as (?:they|it) (?:are|is)\b|as on the slides?|unchanged|no change'

def _hs_quotes(t, set_):
    ok = False; t = _companion_part(t)
    kept = re.search(AS_TYPED + r'|\bkept\b|\bkeep (?:them|quote marks|both)\b(?! to)', t, re.I)
    fewer = re.search(r'minimum|minimi[sz]|avoid|(?<!not )(?<!n.t )(?<!never )\bremov'
                      r'|none in the companion|no quote', t, re.I)
    if fewer and not re.search(r'quote marks?[^.;]{0,30}as typed', t, re.I):
        set_('REMOVE_QUOTES', True); ok = True
    elif kept or re.search(r'\b(curly|straight)\b|\bmatch(es)? the surrounding', t, re.I):
        set_('REMOVE_QUOTES', False); ok = True
    if re.search(r'colons?\b[^.;]{0,60}\b(become|turn\w*|changed?)\b[^.;]{0,25}comma|colons?\b[^.;]{0,40}\bdropped|turn them into commas', t, re.I):
        set_('COLONS_TO_COMMAS', True); return ok
    if (re.search(r'\bkeep (the |them|colons)|colons (are |stay |remain )?kept'
                  r'|colons?[^.;]{0,30}as typed', t, re.I) or kept and not re.search(r'colon', t, re.I)):
        set_('COLONS_TO_COMMAS', False); return ok
    return False

def _hs_numbers(t, set_):
    t = _companion_part(t)
    if re.search(r'exact (whole )?numbers?\b[^.;]{0,30}\bin words|written out in words', t, re.I): set_('NUMBER_RULE', 'words')
    elif re.search(r'\b(without|no) (thousands )?commas|digits without', t, re.I): set_('NUMBER_RULE', 'digits')
    elif re.search(r'digits with commas|(leave|keep) (all )?numbers as|commas (stay|are kept)|'
                   + AS_TYPED, t, re.I): set_('NUMBER_RULE', 'off')
    else: return False
    if re.search(r'\b(twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety)-(one|two|three|four|five|six|seven|eight|nine)\b', t, re.I):
        set_('NUMBER_WORD_HYPHENS', True)
    return True

def _hs_code(t, set_, raw):
    m = re.search(r'\bBegin ([^.]{0,30}?)code block\.', raw, re.I)
    if m:
        lang = m.group(1)
        set_('CODE_MARKERS', (f'Begin {lang}code block.', f'End {lang}code block.')); return True
    if re.search(r'\bheading', t, re.I): return 'a heading for each code block is not built yet; spoken markers are used'
    return False

def _hs_output(t, set_):
    if re.search(r'\bboth\b', t, re.I):
        set_('OUTPUT_TABLES', True); return 'output both as code and as a table is not built yet; a table is made'
    if re.search(r'(keep|kept|stays?|left|leave)( it| them)? as code', t, re.I): set_('OUTPUT_TABLES', False); return True
    if re.search(r'real table|becomes? a table|as a table', t, re.I): set_('OUTPUT_TABLES', True); return True
    return False

def _hs_headings(t, set_):
    ok = False
    if re.search(r'only at section', t, re.I):
        set_('SLIDE_HEADINGS', False); ok = 'headings only at section breaks is not built yet; slide titles are headings where they change'
    elif re.search(r'only where the title changes|where the title changes|when the title changes', t, re.I):
        set_('SLIDE_HEADINGS', False); ok = True
    elif re.search(r'every slide|each slide|numbered heading', t, re.I):
        set_('SLIDE_HEADINGS', True); ok = True
    if re.search(r'whenever (the|a) title (repeats|is repeated)|every run of (slides with )?the same title|all slides with the same title', t, re.I):
        set_('BUILD_JOIN', 'same title')
        set_('BUILD_RANGES', True)
    elif re.search(r"never share|no ranges|builds? (included|too)"
                   r"|includ\w+ (each slide of |every slide of )?(a )?builds?"
                   r"|\b(each|every) (slide|step) (of|in) (a|the) build"
                   r"|builds?\b[^.;]{0,30}\bheadings? (for|on) (each|every)"
                   r"|builds?\b[^.;]{0,30}\b(its|their) own"
                   r"|(\bnot\b|n.t\b|\bnever\b)[^.;]{0,25}\b(share|join|combine|merge)\w*", t, re.I):
        set_('BUILD_RANGES', False)
    elif re.search(r'\bbuilds?\b[^.;]{0,60}\b(shares?|sharing|one heading|a range|ranges'
                   r'|joined|joins?|combined?|together)\b'
                   r'|\bshare one\b[^.;]{0,60}\bbuild|\bonly a build\b|keeps everything', t, re.I):
        set_('BUILD_RANGES', True); set_('BUILD_JOIN', 'all kept')
    elif re.search(r'\bbuild', t, re.I) and ok is True:
        return ('what it says about builds could not be read; each slide of a build keeps its '
                'own heading')
    return ok

def _hs_figures(t, set_, raw):
    if re.search(r'no marker|no lead word|without a marker|^none\b', t, re.I): set_('FIGURE_PREFIX', ''); return True
    m = re.search(r'(?<![\w])([A-Z][A-Za-z]*(?: [A-Za-z]+)?[.:])(?=[\s,]|$)', raw)
    if m: set_('FIGURE_PREFIX', m.group(1) + ' '); return True
    if re.search(r'\bheading', t, re.I): return 'a heading for each figure is not built yet; Figure. is used'
    return False

def _hs_notes(t, set_):
    if re.search(r'leave (them )?out|left out|not included|omit|^none\b|^no\b', t, re.I): return True
    if re.search(r'includ', t, re.I): return 'speaker notes in the companion are not built yet; they are left out'
    return False

def _hs_short_math(t, set_):
    ok = False
    if re.search(r'only single symbols?', t, re.I): set_('SHORT_MATH', 'single symbol'); ok = True
    elif re.search(r'symbol or two', t, re.I): set_('SHORT_MATH', 'symbol or two'); ok = True
    for clause in re.split(r'[;.](?:\s|$)', t):
        if not re.search(r'subscript|superscript|×|times sign', clause, re.I): continue
        if re.search(r'as on the slide|unchanged|as symbols', clause, re.I): v = False
        elif re.search(r'words|\bsub\b|written as', clause, re.I): v = True
        else: continue
        if re.search(r'subscript', clause, re.I): set_('SUBSCRIPTS_AS_WORDS', v)
        if re.search(r'superscript', clause, re.I): set_('SUPERSCRIPTS_AS_WORDS', v)
        if re.search(r'×|times sign|\btimes\b', clause, re.I): set_('TIMES_AS_WORD', v)
        ok = True
    flags = []
    if re.search(r'greek letters? typed as (ordinary )?text[^.;]{0,40}\bbecomes? words|greek letters?[^.;]{0,40}become words too', t, re.I):
        flags.append('Greek letters typed as text written as words')
    if re.search(r'(signs|ranges)[^.;]{0,40}as on the slide', t, re.I): set_('SIGNS_AS_WORDS', False); ok = True
    elif re.search(r'(comparison signs|ranges)[^.;]{0,80}\b(as words|with to)|\bwritten as words, and ranges|ranges (are )?written with to', t, re.I):
        set_('SIGNS_AS_WORDS', True); ok = True
    if re.search(r'negative numbers?[^.;]{0,40}as (typed|on the slide)', t, re.I): set_('NEGATIVES_AS_WORD', False); ok = True
    elif re.search(r'negative numbers?[^.;]{0,60}\bwords?\b', t, re.I): set_('NEGATIVES_AS_WORD', True); ok = True
    if flags: return ok and ('not built yet, so done by hand: ' + '; '.join(flags))
    return ok

def _hs_lists(t, set_):
    if re.search(r'real (bulleted )?lists|bulleted lists', t, re.I): set_('REAL_BULLETS', True); return True
    if re.search(r'plain paragraphs', t, re.I):
        set_('REAL_BULLETS', False); return 'plain paragraphs are not built; bullets are written as indented paragraphs'
    if re.search(r'\bindent', t, re.I): set_('REAL_BULLETS', False); return True
    return False

def _hs_labels(t, set_):
    if re.search(r'line breaks|keep|separate', t, re.I) and not re.search(r'\bjoin(ed)? them|labels joined', t, re.I):
        set_('JOIN_LABELS', False); return 'a symbol and its meaning are still joined with means (not a setting yet)'
    if re.search(r'\bjoin', t, re.I): set_('JOIN_LABELS', True); return True
    return False

def _hs_palette(t, set_, raw):
    pal = {}
    for line in raw.split('\n'):
        cells = [c.strip() for c in line.strip().strip('|').split('|')] if line.strip().startswith('|') else []
        hexes = [h.upper() for c in cells[1:] for h in re.findall(r'#([0-9A-Fa-f]{6})\b', c)]
        if cells and hexes and cells[0].lower() not in ('element', ''): pal[hexes[0]] = _plain(cells[0])
    if pal: set_('TABLE_PALETTE', pal); return True
    if '__' in raw: return 'not filled in (no fill colors given); color-coded cells are judged without it'
    return bool(re.match(r'none\b', t, re.I))

LANGUAGE_NAMES = ('Python', 'Stata', 'SAS', 'SPSS', 'Julia', 'MATLAB', 'JavaScript', 'SQL')

def _hs_programming(t, set_, raw):
    if re.match(r'(none|no code)\b', t, re.I): set_('CODE_LANGUAGES', ()); return True
    found = [m.group(0) for m in re.finditer(r'(?<![\w-])R(?![\w-])|\b(?:' + '|'.join(LANGUAGE_NAMES) + r')\b', raw, re.I)
             if m.group(0) == 'R' or m.group(0).lower() != 'r']
    names = []
    for f in found:
        canon = 'R' if f == 'R' else next(n for n in LANGUAGE_NAMES if n.lower() == f.lower())
        if canon not in names: names.append(canon)
    if names: set_('CODE_LANGUAGES', tuple(names)); return True
    return False

def _hs_reading(t, set_):
    if re.search(r'clearspeak', t, re.I):
        return 'short math is written in mathspeech.py\'s own conventions; ClearSpeak (with MathCAT) is planned after release 1.0'
    return True

def _hs_screen_reader(t, set_):
    if re.match(r'no\b', t, re.I): return 'the course expects no student using a screen reader; the companion entries may not apply'
    return True

# What "close to the slides" sets, in any of the entries that is left at its default. Negative
# numbers and short equations stay in words: a skipped minus sign changes a value.
CLOSE = {'REPEATS_IN_FULL': True, 'JOIN_LABELS': False, 'SIGNS_AS_WORDS': False,
         'SUPERSCRIPTS_AS_WORDS': False, 'SUBSCRIPTS_AS_WORDS': False, 'TIMES_AS_WORD': False}

def _hs_closeness(t, set_):
    t = re.sub(r'\([^)]*\)', '', t)     # the template explains each option in parentheses
    said = [name for name in ('close to the slides', 'balanced', 'reads on its own')
            if re.search(name, t, re.I)]
    if len(said) != 1: return False
    if said == ['close to the slides']:
        for k, v in CLOSE.items(): set_(k, v)
    if said == ['reads on its own']:
        set_('BUILD_RANGES', True); set_('BUILD_JOIN', 'same title')
        return 'connecting sentences are written by hand, and the instructor approves each'
    return True

# entry heading (lowercase) -> reader(text, set_[, raw]); the other entries guide descriptions and slide text
HOUSE_STYLE_ENTRIES = {
    'students who use a screen reader': _hs_screen_reader,
    'programming language': _hs_programming,
    'spelling variety': _hs_language,
    'quote marks and colons': _hs_quotes,
    'large numbers': _hs_numbers,
    'reading structure aloud': _hs_reading,
    'how close to the slides': _hs_closeness,
    'code in the companion document': _hs_code,
    'program output that is a table': _hs_output,
    'slide numbers and headings': _hs_headings,
    'figures in the companion document': _hs_figures,
    'speaker notes in the companion document': _hs_notes,
    "short math and signs in the companion's text": _hs_short_math,
    'lists and bullets': _hs_lists,
    'labels and values': _hs_labels,
    'table palette': _hs_palette,
}

HOUSE_STYLE_OTHER = {'course level', 'prior knowledge', 'preferred terms and synonyms to avoid',
                     'terms for disability and assistive technology', 'symbols, signs, and numbers',
                     'punctuation and notation in visible slide text', 'greek letters and other symbols in slide text',
                     'abbreviations and units', 'letter case', 'code shown on slides',
                     'plot colors', 'images from popular culture', 'posting the powerpoint'}

def read_house_style(path):
    '''A Settings from a filled-in house style. Its read_notes say what each entry set; its
    read_flags list choices that couldn't be read or aren't built (the built-in value is kept).
    "How close to the slides" sets several entries at once; one of those entries with a choice of
    its own, not its default, wins.'''
    st = Settings(); st.read_from = path
    with open(path, encoding='utf-8') as fh: entries = parse_house_style(fh.read())
    seen, together, chosen = set(), {}, {}        # what the closeness sets; what an entry chose
    for name, fields in entries.items():
        key = name.lower().replace('’', "'")
        seen.add(key)
        reader = HOUSE_STYLE_ENTRIES.get(key)
        if reader is None:
            if key not in HOUSE_STYLE_OTHER:
                st.read_flags.append(f'house style: entry "{name}" is not one of the template\'s; not read')
            continue
        raw = fields.get('My choice', fields.get('My course', ''))
        t = _plain(raw)
        how = ''
        if re.fullmatch(r'_*|\W*', t):
            st.read_flags.append(f'house style: "{name}" is not filled in; the default is used'); how = 'default (not filled in)'
        elif re.match(r'not applicable\b', t, re.I):      # with or without a reason after it
            st.read_notes.append(f'{name}: not applicable (built-in values kept)'); continue
        elif re.fullmatch(r'default\W*', t, re.I):
            how = 'default'
        if how:
            raw = fields.get('Default', ''); t = _plain(raw)
        sets = {}
        def set_(k, v): setattr(st, k, v); sets[k] = v
        args = (t, set_, raw) if reader in (_hs_code, _hs_figures, _hs_palette, _hs_programming) else (t, set_)
        got = reader(*args)
        if got is False and how != 'default' and re.match(r'default\b', t, re.I):
            raw = fields.get('Default', ''); t = _plain(raw); how = 'default'   # "default, ..." with more text
            got = reader(*((t, set_, raw) if reader in (_hs_code, _hs_figures, _hs_palette, _hs_programming) else (t, set_)))
        if got is not False and key == 'how close to the slides': together = sets
        elif got is not False and not how: chosen.update(sets)
        said = ', '.join(f'{k} = {v!r}' for k, v in sets.items()) or 'no converter setting'
        if got is False:
            for k in sets: setattr(st, k, getattr(Settings, k))   # nothing half-read is used
            sets.clear()
            shown = t if len(t) <= 60 else t[:60] + '…'
            st.read_flags.append(f'house style: "{name}" could not be read ("{shown}"); the built-in value is kept, so check the document')
            said = 'not read; built-in values kept'
        elif isinstance(got, str):
            st.read_flags.append(f'house style: "{name}": {got}')
        st.read_notes.append(f'{name}{" (" + how + ")" if how else ""}: {said}')
    # Last, whatever order the entries are in: the closeness, then an entry's own choice.
    for k, v in {**together, **chosen}.items(): setattr(st, k, v)
    kept = sorted(set(together) & set(chosen))
    if kept:
        st.read_notes.append('How close to the slides: set by their own entries instead: '
                             + ', '.join(f'{k} = {getattr(st, k)!r}' for k in kept))
    if together.get('BUILD_JOIN') == 'same title' == st.BUILD_JOIN and st.BUILD_RANGES:
        st.read_flags.append('house style: "How close to the slides": slides with the same title '
                             'share a heading')
    if st.REPEATS_IN_FULL and st.BUILD_RANGES:
        st.read_flags.append('house style: a build can\'t share one heading when every slide is '
                             'written in full; each slide keeps its own heading')
    for key in HOUSE_STYLE_ENTRIES:
        if key not in seen:
            st.read_flags.append(f'house style: no entry "{key}"; the built-in value is used')
    return st
