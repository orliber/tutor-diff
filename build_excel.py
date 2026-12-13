"""
Tutor Schedule Diff — build report
Usage: called with wb1 (דרוש תיקון), wb2 (ייצוא שיטס) already loaded and fixed.
All config is discovered dynamically from the files themselves.
"""

import difflib, re, math, unicodedata
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime, time as dt_time
from collections import defaultdict, Counter

# ═══════════════════════════════════════════════════════════════════════════════
# CONFIGURATION — edit these when new branches/tutors/subjects are added
# ═══════════════════════════════════════════════════════════════════════════════

# Known branch locations — extend when new branches appear
KNOWN_LOCATIONS = {
    'אלתרמן','תל מונד','גאולים','ניצני עוז','עמי אסף','עמיאסף',
    'ירקון','צורן','זום','צור יצחק','רופין','חגור','מתן','כפר יונה','שרונה','ניצני',
}

# Aliases → canonical name
LOCATION_NORMALIZE = {
    'שרונה':   'כפר יונה',
    'עמיאסף':  'עמי אסף',
    'ניצני':   'ניצני עוז',
}

# Colors per branch (from the example file col B)
BRANCH_COLORS = {
    'אלתרמן':'CCC8D3','תל מונד':'ACA9B5','גאולים':'8F8E99',
    'ניצני עוז':'919398','עמי אסף':'93A0A5','ירקון':'A5B2BA',
    'צורן':'B7C4CA','זום':'C3D6D3','צור יצחק':'D7E6DA',
    'רופין':'C5D1BD','חגור':'AEB9A3','מתן':'B9B79C',
    'כפר יונה':'CCCBAF','default':'F0EFEF',
}
BRANCHES_ORDER = [
    'אלתרמן','תל מונד','גאולים','ניצני עוז','עמי אסף',
    'ירקון','צורן','זום','צור יצחק','רופין','חגור','מתן','כפר יונה',
]

# Subject keywords in time-slot labels (used for per-slot subject detection)
SUBJECT_KEYWORDS = {
    'מתמטיקה': ['מתמטיקה', 'מתמטיק'],
    'אנגלית':  ['אנגלית', 'אנגל'],
}

# ── Student name cleaning ──────────────────────────────────────────────────────
# Hebrew grade letters — when found after a name, mark end of name
HEBREW_GRADES = {'א','ב','ג','ד','ה','ו','ז','ח','ט','י','יא','יב','יג'}
# Words that are definitively NOT part of a student name
# ⚠️ KNOWN LIMITATION: these words are stripped from every name (one exception: a
# first-name-like branch word that OPENS the cell — see FIRST_NAME_BRANCH_WORDS below;
# with POLICY['first_name_branch_word'] = 'drop' there is no exception).
# If a real student's first or last name happens to be identical to one of these
# words (e.g. a student legitimately named "גיל עוז" — "עוז" is a branch name here),
# clean_student_name will truncate it (→ "גיל"), or — worse — if the colliding word
# is the FIRST token of the name (e.g. a student named "עמי לוי"), the ENTIRE name
# is discarded (→ ''), silently dropping that student from both files' parsed data.
# There is no way to algorithmically tell "this word is a location/date note" from
# "this word is this specific kid's real name" from text alone — any such heuristic
# would just be a guess dressed up as a fix. This is applied IDENTICALLY to both
# darush and yitzua, so it never breaks MATCHING between the two files — the risk is
# purely a truncated/dropped display name, or (rare) an incorrect collision between
# two different real students who both end up reduced to the same truncated name.
# Remediation if this happens in practice: remove the specific colliding word from
# NOISE_WORDS below (see SKILL.md § "ניקוי שמות תלמידים" for the concrete example).
NOISE_WORDS = {
    'שדי','חמד','ויתרתי','עד','בגלל','בדיקה','רפואית','לה','על','חיסור',
    'בית','יצחק','שרונה','גאולים','ירקון','צורן','זום','רופין','חגור','מתן',
    'תל','מונד','אלתרמן','ניצני','עוז','עמי','אסף',
    'עולה','עולים',          # "… עולה לח": a note about next year's grade
    'השלמה','שיעור',         # "… השלמה", "שיעור השלמה ביום שלישי": a make-up lesson note
}

# The NOISE_WORDS that are also ordinary first names. At the START of a cell, followed
# by a real name word, such a word is the student's first name — not a branch note.
# (Mid-name the old rule still applies: 'גיל עוז' → 'גיל', identically in both files.)
FIRST_NAME_BRANCH_WORDS = {'יצחק', 'מתן', 'עוז', 'עמי', 'אסף'}

# Fallback tutor→subject map (used ONLY when no label exists in the slot)
# A tutor in BOTH sets will follow slot labels; if no label → 'מתמטיקה'
#
# ⚠️ These lists only decide the DEFAULT subject/sheet of a tutor. They are never a
# filter: a tutor who appears in the files but not here (new / unknown / former) is
# still compared in full and still appears in the report, with a visible notice.
MATH_TUTORS = {
    'אדיר','אלעד','דעאל','יניב','מיכאל','מיקה','נדב','ניצן',
    'עמית','קרן','אלכס','אביבית','ינון',
}  # נועה/נעה/גל teach English only — not here
ENG_TUTORS = {
    'גריפין','סיגל','סמרה','ענבר','קמיל','נועה','ניצן','גל','נעה','שיר','שירי',
}
# Tutors who no longer teach: first name → the subject they used to teach (None =
# unknown → DEFAULT_SUBJECT). They are NOT part of the active roster (not listed in
# the app, never shown as a "ללא פערים" row when absent from the files) — but if one
# of them still has lessons in either file, those lessons are compared like anyone
# else's and the report carries an explicit "tutor left but still appears" notice.
# A lesson registered for someone who left is exactly the kind of thing that must not
# slip through a payment report.
FORMER_TUTORS = {
    'נגה': 'אנגלית',
    'דקל': 'מתמטיקה',
    'איתן': None,
    'עמרי': 'מתמטיקה',
}
DEFAULT_SUBJECT = 'מתמטיקה'   # fallback when tutor not in either set

# Row-2 headers in ייצוא שיטס that are known NOT to be a tutor column. Anything not
# listed here that has students under a time marker is treated as a tutor's lesson
# (and reported if דרוש תיקון has no such lesson) — so the list stays deliberately tiny.
IGNORED_COLUMN_HEADERS = {'הערות', 'שעה', 'שעות'}

# ═══════════════════════════════════════════════════════════════════════════════
# DECISIONS — how the report words the cases that are a judgment call.
# Each one was put to the client on 13.12.2026 and is recorded, with the alternatives
# that were offered, in DECISIONS.md. Changing a value here switches the behaviour
# back (or to the other option) without touching the comparison code; every option
# listed is covered by a test in test_build_excel.py.
# ═══════════════════════════════════════════════════════════════════════════════
POLICY = {
    # The column header in the schedule says the lesson was cancelled ("חולה התבטל",
    # "בוטל"), the column holds no live student, and דרוש תיקון still lists lessons.
    #   'remove' → a gap: every student of those lessons is "להסיר"      (chosen)
    #   'check'  → "לא הושווה", worded "check and remove by hand"; no "להסיר" rows
    'cancelled_column': 'remove',
    # A tutor's column is empty on a date the schedule has already been filled past,
    # with no cancellation note, and דרוש תיקון lists lessons.
    #   'check'  → "לא הושווה": ask the tutor — fill the schedule if the lesson took
    #              place, remove it from the system if not                (chosen)
    #   'remove' → "חסר בשיבוץ": every student is "להסיר"
    #   'fill'   → "לא הושווה": "יש למלא את השיבוץ" (the wording before 13.12.2026)
    'empty_past_column': 'check',
    # Lessons in דרוש תיקון on dates after the last day anyone filled in the schedule.
    #   'group'  → one line at the top of the screen, hidden behind a button, not
    #              counted in "דורשים טיפול", not in the message to the tutor (chosen)
    #   'show'   → a card each, counted like any other open lesson
    # (Either way they are in the summary and in the Excel report.)
    'after_schedule': 'group',
    # A schedule column headed by two tutors ("עמית ואביבית - צור יצחק").
    #   'by_darush' → each lesson belongs to whichever of the two דרוש תיקון lists it
    #                 under; one listed under neither stays with the first name (chosen)
    #   'first'     → everything belongs to the first name in the header
    # (Either way the report carries a notice that the column is shared.)
    'shared_column': 'by_darush',
    # A student whose FIRST name is also a branch word ("אסף כהן", "מתן לוי", "יצחק …").
    # NOT a client decision — found in the real files while fixing QA item 6: about a
    # hundred such cells in every schedule were dropped without a word, so those
    # students were never compared. See DECISIONS.md.
    #   'keep' → a first-name-like branch word followed by a real name word is a
    #            student (a branch word alone, or followed by another note word, is
    #            still a note)                                              (chosen)
    #   'drop' → the rule before 13.12.2026: the whole cell is discarded
    'first_name_branch_word': 'keep',
}

# Font for tutors row (must match the template file)
MAIN_FONT = 'Calibri'
HEADER_COLOR = '1F2D3D'

# ═══════════════════════════════════════════════════════════════════════════════
# LOCATION EXTRACTION
# ═══════════════════════════════════════════════════════════════════════════════

def find_known_location(text):
    """Find the FIRST known location token in a text fragment.
    Returns canonical name or None. Always checks multi-word before single-word."""
    text = text.strip()
    for loc in sorted([l for l in KNOWN_LOCATIONS if ' ' in l], key=len, reverse=True):
        if loc in text:
            return LOCATION_NORMALIZE.get(loc, loc)
    for word in re.split(r'[\s\-/\+\?\!]+', text):
        w = word.strip()
        if w in KNOWN_LOCATIONS:
            return LOCATION_NORMALIZE.get(w, w)
    return None

def extract_location(raw):
    """Extract branch/location from a raw tutor+location string.
    Handles all known formats robustly. Returns None if no known location found.
    To extend: add new entries to KNOWN_LOCATIONS / LOCATION_NORMALIZE above."""
    raw = str(raw).strip()
    # Remove "X מחליפ(ה) את Y" prefix
    raw = re.sub(r'מחליפ[הת]?\s+את\s+[\u05d0-\u05ea\s]+', '', raw)
    # Remove parenthetical notes like "(במקום עמית)", "(שיעורי השלמה)"
    raw = re.sub(r'\([^)]*\)', '', raw).strip()

    # Strategy 1: split on newline, process first segment's dash parts
    segments = re.split(r'\n', raw)
    dash_parts = re.split(r'\s*-\s*|\s+-|-\s+', segments[0])
    if len(dash_parts) > 1:
        for part in dash_parts[1:]:
            loc = find_known_location(part)
            if loc: return loc

    # Strategy 2: remaining newline segments often contain location
    for seg in segments[1:]:
        loc = find_known_location(seg)
        if loc: return loc

    # Strategy 3: no dash — words after tutor first name
    words = raw.split()
    if len(words) >= 2:
        rest = [w for w in words[1:] if not (w.startswith('ו') and len(w) > 1 and w not in KNOWN_LOCATIONS)]
        loc = find_known_location(' '.join(rest))
        if loc: return loc

    return None

# ═══════════════════════════════════════════════════════════════════════════════
# PARSING UTILITIES
# ═══════════════════════════════════════════════════════════════════════════════

_DASHES = '\u2010\u2011\u2012\u2013\u2014\u2015\u2212\u05be'   # hyphens, dashes, minus, maqaf

def tidy(text):
    """Cell text without what nobody typed on purpose or can even see: direction marks
    and zero-width characters, vowel points, a no-break space or a line break in place
    of a space, a long dash in place of a hyphen, a full-width colon. Every reader of
    names, times and dates starts here, so that such a character never makes a student,
    a lesson time or a day look different from itself."""
    out = []
    for ch in str(text):
        cat = unicodedata.category(ch)
        if cat in ('Cf', 'Mn'): continue              # bidi / zero-width marks, niqqud
        if ch in _DASHES: ch = '-'
        elif ch == '\uff1a': ch = ':'
        elif ch == '\uff1b': ch = ';'
        elif cat[0] == 'Z' or cat == 'Cc': ch = ' '     # any space, tab, line break
        out.append(ch)
    return re.sub(r' +', ' ', ''.join(out)).strip()

def norm(n):
    if not n: return ''
    return re.sub(r'\s+', ' ', re.sub(r"['\u05f3\u2019\u05f4\"]", '', tidy(n))).strip()

def clean_student_name(raw):
    """Extract core student name, stripping grades, dates, notes, location suffixes.
    Examples:
      'עומר פילוס עד 10.5 (לבנתיים)' → 'עומר פילוס'
      'מורן אשר 21.1 ח הדר עם'        → 'מורן אשר'
      'שליו פרידלנדר-ח'               → 'שליו פרידלנדר'
    To extend: add noise words to NOISE_WORDS above."""
    if not raw: return ''
    s = tidy(raw)
    if s.startswith('='): return ''                     # a formula shown as text
    s = re.sub(r'^\d{1,2}\s*[.)\-]\s*(?=[^\d\s])', '', s)  # numbering: '1. דנה לוי', '2) …', '3 - …'
    s = s.replace('?', ' ')
    s = re.sub(r'\([^()]*\)|\[[^\[\]]*\]|\{[^{}]*\}', ' ', s)   # (notes) [notes] {notes}
    s = re.sub(r'["״׳]', '', s)                         # quotes, gershayim: י"א → יא (a grade)
    # A bracket that was opened and never closed: after a full name it starts a note;
    # anywhere else ('ד(נה לוי', 'עידן (שחר') it is a slip of the finger.
    m = re.search(r' [(\[{]', s)
    if m and len(s[:m.start()].split()) >= 2: s = s[:m.start()]
    s = re.sub(r'[()\[\]{}]', '', s)
    # Any other symbol: inside a word ('לו:י') it is dropped, elsewhere it is a gap.
    s = re.sub(r"(?<=[א-תA-Za-z])[^א-תA-Za-z0-9\s\-'.,/](?=[א-תA-Za-z])", '', s)
    s = re.sub(r"[^א-תA-Za-z0-9\s\-'.,]", ' ', s)
    s = re.sub(r'-([א-ת]{1,2})(?=\s|$)', r' \1', s)  # "פרידלנדר-ח" → "פרידלנדר ח"
    # 'דנה לוי - פרטי כפול': a dash with a space beside it, after a full name, starts a note.
    for m in re.finditer(r' -|- ', s):
        if len([w for w in s[:m.start()].split() if w.strip("'-,.")]) >= 2:
            s = s[:m.start()]
            break
    words = s.split()
    name_words = []
    def stops(w):
        return w in HEBREW_GRADES or bool(re.search(r'\d', w)) or w in NOISE_WORDS
    for i, word in enumerate(words):
        w = word.strip("'-,.")
        if not w: continue
        if (not name_words and w in FIRST_NAME_BRANCH_WORDS
                and POLICY['first_name_branch_word'] == 'keep'):
            nxt = next((x.strip("'-,.") for x in words[i + 1:] if x.strip("'-,.")), '')
            if nxt and not stops(nxt) and re.search(r'[א-תA-Za-z]{2,}', nxt):
                name_words.append(word)
                continue
        if not name_words and w == 'זום':
            # 'זום דנה לוי': HOW the student joins, written before the name. (After the
            # name, or alone, it is a note like any other branch word.)
            nxt = next((x.strip("'-,.") for x in words[i + 1:] if x.strip("'-,.")), '')
            if nxt and not stops(nxt) and re.search(r'[א-תA-Za-z]{2,}', nxt):
                continue
        if '-' in w:
            # 'לוי-השלמה': the name, a hyphen, and a note glued to it
            head, _, tail = w.partition('-')
            if head and stops(tail.strip("'-,.")):
                if not stops(head): name_words.append(head)
                break
        if w in HEBREW_GRADES: break
        if re.search(r'\d', w): break
        if w in NOISE_WORDS: break
        if (name_words and re.fullmatch(r'[A-Za-z]', w)
                and re.search(r'[א-ת]', name_words[0])):
            break                                       # 'דנה לוי v': a tick, not a name
        if len(w) > 12 and len(name_words) >= 2: break
        name_words.append(word.strip('-,.'))
    result = ' '.join(name_words).strip(" '-,.")
    return re.sub(r'\s+', ' ', result)


def is_time_marker(val):
    """Detect time-marker cells generically.
    Strategy: any cell containing HH:MM is treated as a time marker,
    provided it's short enough (≤25 chars) to not be a student name + note.
    Real student names never contain HH:MM patterns.
    Handles semicolons as time separators (e.g. '15;00' typed instead of '15:00').

    Examples that match:
      14:30:00, 14:30 - 16:00, 14:30 אנגלית, 13:30- רופין,
      צורן- 17:00, 13:30 - שיעור השלמה, 15:00 קבוצה ב', 14:00 תלמידי ה-ו, 15;00

    Examples that don't match:
      יהל בכורי, עמרי לבקוביץ (no HH:MM)"""
    if isinstance(val, dt_time): return True
    v = tidy(val).replace(';', ':')  # normalize semicolons (common typo)
    v = re.sub(r'(?<=\d) ?: ?(?=\d\d)', ':', v)     # '16 :00', '16: 00'
    if _dotted_time(v): return True
    # Pure time formats
    if re.match(r'^\d{1,2}:\d{2}(:\d{2})?(\s*[-–]\s*\d{1,2}:\d{2})?$', v): return True
    # Any cell with HH:MM + short annotation (subject, location, note, anything)
    if re.search(r'\d{1,2}:\d{2}', v) and len(v) <= 25:
        return True
    return False

def _dotted_time(v):
    """'16.00' / '13,30' typed for 16:00 / 13:30. Only on the quarter hours, which no
    date can be mistaken for ('10.05' stays the tenth of May)."""
    m = re.fullmatch(r'(\d{1,2})[.,](00|15|30|45)', str(v).strip())
    return m if m and int(m.group(1)) <= 23 else None

def xtime(val):
    """The lesson time in a cell, as 'HH:MM' ('' when there is none).
    An hour from 1 to 7 is the afternoon: lessons run from the morning to the evening,
    and '4:00' typed for 16:00 must not become a lesson of its own."""
    if isinstance(val, dt_time):
        h, mm = val.hour, val.minute
    else:
        v = tidy(val)
        m = re.search(r'(\d{1,2}) ?[;:] ?(\d{2})', v) or _dotted_time(v)
        if not m: return ''
        h, mm = int(m.group(1)), int(m.group(2))
        if h < 12 and re.search(r'(?i)(?<![a-z])p\.?m(?![a-z])', v): h += 12
    if 1 <= h <= 7: h += 12
    return f"{h:02d}:{mm:02d}"

def detect_subject_label(val):
    """Return subject name if val contains a subject keyword, else None."""
    v = str(val)
    for subj, keywords in SUBJECT_KEYWORDS.items():
        if any(k in v for k in keywords): return subj
    return None

def parse_date_flexible(s, year=None):
    """Parse date from many formats. Year-agnostic: infers from context or defaults to current year."""
    return parse_date(s, year or datetime.now().year)

_inferred_year = datetime.now().year  # last-resort fallback only — compare() resolves the year itself

def infer_year_from_workbook(wb):
    """The most common year written in the workbook's first rows — or None when no
    cell there carries a year (the caller then looks elsewhere: the file name, the
    other workbook, and only last the computer's clock)."""
    years = []
    for sn in wb.sheetnames:
        ws = wb[sn]
        for row in ws.iter_rows(min_row=1, max_row=3, values_only=True):
            for val in row:
                if val:
                    # A cell formatted as an Excel Date (not typed as free text) comes
                    # back from openpyxl as a real datetime — str(val) then renders as
                    # ISO "2026-05-10 00:00:00", which the '.'/'/' -anchored regex below
                    # never matches, silently excluding it from year inference.
                    if isinstance(val, datetime):
                        years.append(val.year); continue
                    m = re.search(r'[./](\d{4})(?!\d)', str(val))
                    if m: years.append(int(m.group(1)))
    if years:
        return Counter(years).most_common(1)[0][0]
    return None

_WEEKDAY_RE = re.compile(r'(?<![א-ת])(?:ראשון|שני|שלישי|רביעי|חמישי|שישי|שבת)(?![א-ת])')

def is_day_header(v):
    """A cell of row 1 of the schedule that opens a day: a real date, text with 'יום',
    a weekday's name beside a date ('ראשון 10.05'), or nothing but a date."""
    if isinstance(v, datetime): return True
    if not v: return False
    s = tidy(v)
    if 'יום' in s: return True
    if _WEEKDAY_RE.search(s) and parse_date(s) is not None: return True
    return bool(re.fullmatch(r'[(\s]*\d{1,2} ?[./,\-] ?\d{1,2}(?: ?[./,\-] ?\d{2,4})?[).*\s]*', s))

def _safe_date(y, m, d):
    try: return datetime(y, m, d)
    except ValueError: return None

def parse_date(s, year=None, anchor=None):
    """A date out of a header cell.

    Understands 10.05.2026, 10/05/2026, 1/1/26, 10.05 and 25/02 (also inside text such
    as "יום ד' 25/02"), and real Excel dates.

    A date written WITHOUT a year gets the year that puts it closest to `anchor` (the
    middle of the period being checked) — so a schedule whose headers say only
    "יום א 28.12" / "יום ה 01.01" is read correctly on both sides of New Year, whatever
    the date on the computer is. Without an anchor it gets `year`.
    Returns None for anything that is not a real calendar date."""
    # A date-formatted Excel cell (as opposed to a free-text "10.05.2026" cell) is
    # handed to us by openpyxl as an actual datetime object, not a string. Without this
    # check, str(s) renders as ISO "2026-05-10 00:00:00" (dashes, year-first), which
    # never matches either regex below — the whole date-block would be silently
    # skipped as unparseable, discarding all of its tutors/sessions/students with no
    # error and no visible symptom other than a suspiciously-empty report.
    if isinstance(s, datetime):
        return datetime(s.year, s.month, s.day)
    s = tidy(s)
    s = re.sub(r'(?<=\d) ?([./,]) ?(?=\d)', r'\1', s)          # '10 .05. 2026'
    m = re.search(r'(?<!\d)(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)', s)   # 2026-05-10 typed as text
    if m: return _safe_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    # With a year, a dash or a comma between the parts is a date too — but the same
    # mark both times, so that '10.05-12.05' is never read as the year 2012.
    m = re.search(r'(?<!\d)(\d{1,2})([./,\-])(\d{1,2})\2(\d{4})(?!\d)', s)
    if m: return _safe_date(int(m.group(4)), int(m.group(3)), int(m.group(1)))
    m = re.search(r'(?<!\d)(\d{1,2})([./,\-])(\d{1,2})\2(\d{2})(?!\d)', s)
    if m: return _safe_date(2000 + int(m.group(4)), int(m.group(3)), int(m.group(1)))
    m = re.search(r'(?<![\d./])(\d{1,2})[./](\d{1,2})(?![\d])', s)
    if m:
        day, month = int(m.group(1)), int(m.group(2))
        if anchor is not None:
            options = [d for d in (_safe_date(anchor.year + k, month, day) for k in (-1, 0, 1)) if d]
            return min(options, key=lambda d: abs((d - anchor).days)) if options else None
        return _safe_date(year or _inferred_year, month, day)
    return None

def names_match(a, b):
    """Fuzzy name matching. Uses SequenceMatcher — never character-set overlap."""
    def clean(n):
        n = re.sub(r"[^א-תA-Za-z0-9\s]", '', tidy(n))   # no mark of any kind takes part
        n = re.sub(r'\s+[חטיכזאבדה]\d*$', '', n.strip())
        return re.sub(r'\s+', ' ', n).strip()
    ac, bc = clean(a), clean(b)
    if not ac or not bc: return False
    if ac == bc: return True
    an, bn = ac.replace(' ', ''), bc.replace(' ', '')
    if an == bn: return True
    aw, bw = ac.split(), bc.split()
    if len(aw) >= 2 and sorted(aw) == sorted(bw): return True     # 'לוי דנה' is 'דנה לוי'
    # Same first name → lower threshold (handles last-name typos)
    if aw and bw and aw[0] == bw[0]:
        return difflib.SequenceMatcher(None, an, bn).ratio() >= 0.70
    return difflib.SequenceMatcher(None, an, bn).ratio() >= 0.85

def tutor_canon(raw):
    """Extract canonical first name from raw tutor+location string."""
    m = re.search(r'מחליפ[הת]?\s+את\s+([א-ת]+)', str(raw))
    if m: return m.group(1)
    first = re.split(r'[-–\n]', str(raw))[0].strip()
    first = re.sub(r'\s+ו[א-ת]+.*', '', first).strip()
    return first.split()[0] if first.split() else first

def header_tutor_names(raw, known_firsts=()):
    """The tutors a schedule column header names, as first names, in header order.

      'עמית - מתן'                 → ['עמית']
      'עמית ואביבית - צור יצחק'    → ['עמית', 'אביבית']   (a column shared by two tutors)
      'ניצן וענבר צור יצחק'        → ['ניצן', 'ענבר']
      'דנה מחליפה את יניב - צורן'  → ['יניב']             (as tutor_canon always did)

    A second name counts only when it is a tutor we know (in דרוש תיקון or on the
    roster): "עמית ותיקים" is one tutor and a note, not two tutors."""
    first = tutor_canon(raw)
    if not first:
        return []
    names = [first]
    if re.search(r'מחליפ[הת]?\s+את', str(raw)):
        return names
    head = re.split(r'[-–\n]', str(raw))[0].split()
    for w in head[1:]:
        if len(w) > 2 and w.startswith('ו') and w[1:] in known_firsts and w[1:] not in names:
            names.append(w[1:])
        else:
            break
    return names

def header_surname_hint(raw, first):
    """What follows the first name in the header, when it can be a surname or its
    initial: 'נועה צדוק - עמי אסף' → 'צדוק', 'נועה צ. - זום' → 'צ', 'נועה - זום' → ''."""
    head = re.split(r'[-–\n]', str(raw))[0].split()
    if len(head) < 2 or head[0] != first:
        return ''
    w = head[1].strip(".'\"׳״,")
    if not w or w in KNOWN_LOCATIONS or find_known_location(' '.join(head[1:3])) == ' '.join(head[1:3]):
        return ''
    return w if re.fullmatch(r'[א-ת]+', w) else ''

# Words in a schedule column header that say the lesson did not take place.
_CANCEL_RE = re.compile(r'התבטל|בוטל|מבוטל|חולה|לא\s+יתקיימ|לא\s+מתקיימ')

def header_cancelled(raw):
    return bool(_CANCEL_RE.search(str(raw or '')))

# The whole phrase is consumed — including the feminine "נכנסת" and a trailing
# "למערכת"/"במערכת" — because the student's name is taken to be the LONGEST piece left
# after removing it: a leftover "ת למערכת" is longer than a short name such as "מאיה כץ"
# and used to be reported as the student.
_NOT_IN_SYS_RE = re.compile(
    r'לא\s+(?:נכנס(?:ה|ת)?|מתעדכנ?ן?(?:ת)?|הצלחתי\s+להכניס)(?:\s+(?:אות[וה]\s+)?[לב]?מערכת)?',
    re.UNICODE,
)

def bad_time_hint(val):
    """A bare number typed where a lesson time belongs (1203, 1630, '1500') → the time
    it most likely stands for ('12:03'); '' for anything else. Such a cell is not a
    time marker (no ':'), and used to be skipped without a word — so the students
    under it were attached to the previous lesson, or to none."""
    if isinstance(val, bool):
        return ''
    if isinstance(val, float):
        if val != int(val): return ''
        n = int(val)
    elif isinstance(val, int):
        n = val
    else:
        s = str(val).strip()
        if not re.fullmatch(r'\d{3,4}', s): return ''
        n = int(s)
    hh, mm = divmod(n, 100)
    if 6 <= hh <= 23 and mm < 60:
        return f'{hh:02d}:{mm:02d}'
    return ''

def name_from_long_cell(raw):
    """The student's name out of a cell that is a name followed by a long note
    ('דנה לוי - לא הגיעה כי …', 'דנה לוי (ט) רשומה בשעה אחרת …'). Only used for a cell
    the tutor coloured as attendance: the colour says it is a student, the length says
    most of it is a note. '' when no name can be told apart."""
    head = re.split(r'\s[-–]\s|[\n(,:]', str(raw).strip(), maxsplit=1)[0]
    name = clean_student_name(head)
    words = name.split()
    if len(words) > 4 or len(name) > 30:
        name = ' '.join(words[:2])
    return name

def stray_tail(st):
    """The end of the notice about a cell that was not read as a student."""
    if st.get('marked'):
        return ('התא מסומן בצבע של נוכחות, אך לא נמצא בו שם תלמיד. '
                'לא נכלל בהשוואה — יש לבדוק ידנית.')
    return 'לא נקרא כשם תלמיד ולא נכלל בהשוואה.'

def stray_text(raw, name):
    """True when a cell in a student row cannot be a student's name: fewer than two
    letters ('a', 'א'), two characters with no Hebrew in them ('ab'), or a symbol or
    two on their own ('.', '--'). `name` is the cell after clean_student_name().
    Two-letter Hebrew names (גל, טל, שי, חן) and Latin-script names (Emma) are names;
    a cell that cleans to nothing because it is a note ('זום', 'ט כפר יונה', '5.1') is
    not stray either — that is ordinary, and reporting it would bury the report."""
    if name:
        letters = re.findall(r'[A-Za-zא-ת]', name)
        if len(letters) < 2: return True
        return len(name) <= 2 and not re.search(r'[א-ת]', name)
    raw = str(raw).strip()
    if re.fullmatch(r'[A-Za-zא-ת]', raw): return True           # one letter on its own
    return 0 < len(raw) <= 3 and not re.search(r'[A-Za-zא-ת0-9?]', raw)

def parse_column(ws, col, start_row, first_time='', first_subject=None, strip_sys_note=False):
    """Read one tutor column. Returns a dict:

      slots       {time: {'students': {name: attendance}, 'subject': str|None}} — the
                  lessons that have a time cell above them
      blocks      students with NO usable time above them, in the order found — each
                  {'students', 'kind', 'hint', 'row', 'subject'}:
                    kind 'head'     names before the first time cell of the column
                    kind 'badtime'  names under a number typed instead of a time
                                    ('hint' = the time that number looks like)
      gap_groups  [{'time', 'names'}] — names inside a lesson that come after two or
                  more blank rows. They stay in `slots`; the caller may decide they are
                  really a separate lesson whose time cell is missing.
      bad_times   [{'cell', 'value', 'hint'}] — the numbers typed instead of a time
      stray       [{'cell', 'value'}] — cells in a student row that cannot be a name
                  (a single character, two Latin letters, a lone symbol). They are in
                  no lesson; the caller reports them so nothing is dropped in silence.

    strip_sys_note=True: used for yitzua — strip 'לא נכנס למערכת' notes and treat as
    regular students."""
    current_t = first_time
    current_s = first_subject
    slots, blocks, gap_groups, bad_times, stray = {}, [], [], [], []
    block = None      # the open no-time block, if we are in one
    group = None      # the open gap group, if we are in one
    last_row = None   # row of the previous non-empty cell

    def put(name, value, row):
        nonlocal block, group
        if not current_t:
            if block is None:
                block = {'students': {}, 'kind': 'head', 'hint': '', 'row': row, 'subject': current_s}
                blocks.append(block)
            block['students'][name] = value
            return
        if current_t not in slots:
            slots[current_t] = {'students': {}, 'subject': current_s}
        elif (group is None and last_row is not None and row - last_row > 2
              and slots[current_t]['students']):
            group = {'time': current_t, 'names': []}
            gap_groups.append(group)
        if group is not None and name not in group['names']:
            group['names'].append(name)
        slots[current_t]['students'][name] = value

    for row in range(start_row, ws.max_row + 1):
        cell = ws.cell(row, col)
        if cell.value is None: continue
        val = cell.value
        vs = str(val).strip()
        if not vs: continue
        try:
            if is_time_marker(val):
                t = xtime(val)
                if t:
                    current_t = t
                    block = group = None
                    lbl = detect_subject_label(vs)
                    if lbl: current_s = lbl  # subject propagates to subsequent rows
                continue
            hint = bad_time_hint(val)
            if hint:
                shown = str(int(val)) if isinstance(val, float) else vs
                bad_times.append({'cell': cell.coordinate, 'value': shown, 'hint': hint})
                current_t = ''
                group = None
                block = {'students': {}, 'kind': 'badtime', 'hint': hint, 'row': row,
                         'subject': current_s}
                blocks.append(block)
                continue
            # "לא נכנס/ה למערכת" / "לא הצלחתי להכניס" etc. — checked BEFORE the
            # length gate below: a real name plus this note easily runs past 50
            # chars (e.g. full name + a short explanation), and this note is
            # meaningful signal that must reach the report as a 'להזין למערכת'
            # warning, not noise the length gate is meant to filter out. Name
            # can appear before OR after the note, so scan all split segments.
            if _NOT_IN_SYS_RE.search(vs):
                parts = _NOT_IN_SYS_RE.split(vs)
                # The note is very often written in brackets ("דנה לוי (לא נכנסת למערכת)");
                # splitting on the phrase leaves a dangling "(" glued to the name.
                extracted = max((clean_student_name(re.sub(r'[()\[\]]', ' ', p)) for p in parts),
                                key=len, default='')
                # A genuine name is short; if the longest cleaned segment is
                # still long after the split, the cell is more likely a
                # paragraph of unrelated notes that happens to contain this
                # phrase — treat it as unparseable noise instead of risking a
                # bogus "student" entry in the report.
                if extracted and len(extracted) <= 50 and (current_t or block is not None):
                    # yitzua: ignore the note, treat as a regular student so the normal
                    # comparison can report them as 'להוסיף' if missing from darush.
                    # darush: flag explicitly so the diff shows 'להזין למערכת'.
                    put(extracted, cell_attendance(cell) if strip_sys_note else 'לא מתעדכן', row)
                continue
            struck = bool(cell.font and getattr(cell.font, 'strike', False))
            marked = cell_attendance(cell) in ('הגיע', 'לא הגיע')
            if len(vs) > 50:
                # A long cell is a note — unless the tutor coloured it as attendance:
                # then it is a student with a note after the name, and dropping it
                # would hide a student (and make the lesson look like one to remove).
                if not marked or struck:
                    continue
                name = name_from_long_cell(vs)
            else:
                name = clean_student_name(vs)
            # Skip: strikethrough text — student notified absence in advance
            if struck:
                continue
            if stray_text(vs, name):
                # not a name, and not `last_row` either: a stray dot between two names
                # must not turn the names after it into a "group after blank rows"
                stray.append({'cell': cell.coordinate, 'value': vs})
                continue
            if not name:  # empty after cleaning
                if marked:
                    # coloured as attendance, yet no name in it: say so, never drop it
                    stray.append({'cell': cell.coordinate, 'marked': True,
                                  'value': vs if len(vs) <= 40 else vs[:40] + '…'})
                continue
            put(name, cell_attendance(cell), row)
        finally:
            last_row = row
    return {'slots': slots, 'blocks': blocks, 'gap_groups': gap_groups, 'bad_times': bad_times,
            'stray': stray}

def parse_slots(ws, col, start_row, first_time='', first_subject=None, strip_sys_note=False,
                orphans=None):
    """Parse a column into time slots. Returns {time: {'students': {name: attendance},
    'subject': str|None}} — the `slots` part of parse_column().
    orphans: optional list — names that have no time marker above them (so they cannot
    be attached to a lesson by time) are appended to it instead of vanishing without a
    trace."""
    pc = parse_column(ws, col, start_row, first_time, first_subject, strip_sys_note)
    if orphans is not None:
        for b in pc['blocks']:
            orphans.extend(n for n in b['students'] if not is_junk(n))
    return pc['slots']

def is_junk(name):
    """Filter out non-student values that slipped into student rows."""
    if not name: return True
    if re.match(r'^=', name): return True                               # Excel formula
    if re.match(r'^\d{1,2}:\d{2}', name): return True                  # time value
    if re.search(r'\d{1,2}:\d{2}', name) and len(name) < 15: return True
    # Location names that appear without context
    locs = set(KNOWN_LOCATIONS) | set(LOCATION_NORMALIZE.keys())
    return name.strip() in locs

# ── Attendance status ──────────────────────────────────────────────────────────
GREEN_RGBS = {'FF00FF00','FFB6D7A8','FFD9EAD3','FF9AC47A','FF64FF00'}
RED_RGBS   = {'FFFF0000','FFEE0000','FFEA9999','FFF4CCCC'}

def _rgb_triplet(rgb):
    """'FFB6D7A8' / 'B6D7A8' → (182, 215, 168). None if it is not a hex colour (e.g. a
    theme/indexed colour, which openpyxl exposes as a non-string object)."""
    if not isinstance(rgb, str):
        return None
    h = rgb.strip().lstrip('#').upper()
    if len(h) == 8: h = h[2:]            # drop alpha — Excel ignores it for fills
    if len(h) != 6 or re.search(r'[^0-9A-F]', h):
        return None
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)

def get_attendance(rgb):
    """Convert cell RGB → attendance status.
    Green  → הגיע | Red → לא הגיע | Anything else → לא סומן (needs marking)

    The exact sets above are checked first; any other shade is classified by HUE, so a
    tutor who picks a different green/red from the palette (Google Sheets alone has ~7
    of each) is still read correctly instead of being reported as "not marked".
    White, grey, black, yellow, orange, blue… all stay 'לא סומן'."""
    r = str(rgb).upper() if rgb else '00000000'
    if r in GREEN_RGBS: return 'הגיע'
    if r in RED_RGBS:   return 'לא הגיע'
    trip = _rgb_triplet(rgb)
    if trip is None:
        return 'לא סומן'
    R, G, B = trip
    mx, mn = max(trip), min(trip)
    if mx < 50 or mx == mn:              # black / pure grey / white — no colour at all
        return 'לא סומן'
    if (mx - mn) / mx < 0.08:            # barely tinted — treat as uncoloured
        return 'לא סומן'
    if mx == R:   hue = (60 * ((G - B) / (mx - mn))) % 360
    elif mx == G: hue = 60 * ((B - R) / (mx - mn)) + 120
    else:         hue = 60 * ((R - G) / (mx - mn)) + 240
    if 70 <= hue <= 170: return 'הגיע'
    if hue <= 15 or hue >= 340: return 'לא הגיע'
    return 'לא סומן'   # yellow, orange, blue, purple, or any other colour

def cell_attendance(cell):
    """Attendance status of a student cell, from its fill colour."""
    try:
        fill = cell.fill
        rgb = fill.fgColor.rgb if fill is not None and fill.fgColor is not None else None
    except Exception:
        rgb = None
    return get_attendance(rgb)

def tutor_status(tutor_first):
    """'active' (on the current roster) | 'former' (left) | 'unknown' (never listed)."""
    tutor_first = tutor_first.split()[0] if tutor_first and tutor_first.split() else tutor_first
    if tutor_first in MATH_TUTORS or tutor_first in ENG_TUTORS: return 'active'
    if tutor_first in FORMER_TUTORS: return 'former'
    return 'unknown'

def tutor_subject(tutor_first, slot_lbl):
    """Determine subject. Slot label always wins over fallback map."""
    if slot_lbl: return slot_lbl
    # two tutors who share a first name are keyed by their full name — the roster is not
    tutor_first = tutor_first.split()[0] if tutor_first and tutor_first.split() else tutor_first
    if tutor_first in ENG_TUTORS and tutor_first not in MATH_TUTORS: return 'אנגלית'
    if tutor_first in MATH_TUTORS and tutor_first not in ENG_TUTORS: return 'מתמטיקה'
    if tutor_first not in MATH_TUTORS and FORMER_TUTORS.get(tutor_first):
        return FORMER_TUTORS[tutor_first]
    return DEFAULT_SUBJECT

def _time_to_min(t):
    """Convert 'HH:MM' string to total minutes. Returns -9999 on error."""
    try: h, m = str(t).split(':')[:2]; return int(h) * 60 + int(m)
    except: return -9999

# ═══════════════════════════════════════════════════════════════════════════════
# ROW HEIGHT CALCULATION
# ═══════════════════════════════════════════════════════════════════════════════

def note_row_height(text, chars_per_line=58, line_pt=14, pad=8):
    lines = max(1, math.ceil(len(str(text)) / chars_per_line))
    return lines * line_pt + pad

def tutors_row_height(text, chars_per_line=40, line_pt=50, pad=12):
    lines = max(1, math.ceil(len(str(text)) / chars_per_line))
    return lines * line_pt + pad

def _fit_font(text, col_units, max_lines, char_ratio=0.7, px_per_unit=7.2):
    """Largest font size (pt) where text fits within max_lines in the column.
    Uses char_ratio=0.7 calibrated for Calibri Bold Hebrew."""
    col_px = col_units * px_per_unit
    for size in range(22, 7, -1):
        chars_per_line = max(1, int(col_px / (size * char_ratio)))
        if math.ceil(len(text) / chars_per_line) <= max_lines:
            return size
    return 8

def _cell_height(text, col_units, font_size, char_ratio=0.7, px_per_unit=7.2):
    col_px = col_units * px_per_unit
    chars_per_line = max(1, int(col_px / (font_size * char_ratio)))
    lines = math.ceil(len(text) / chars_per_line)
    return int(lines * font_size * 1.6 + 10)

def calc_header_font_size(subject_text, tutors_text):
    """Return (subject_font_size, tutors_font_size, row_height_pt).
    Subject cell (col B, 14 units) must fit in exactly 1 line.
    Tutors cell (col D:G, 96 units) can wrap to max 3 lines."""
    sz_b  = _fit_font(subject_text, col_units=14, max_lines=1)
    sz_dg = _fit_font(tutors_text,  col_units=96, max_lines=3)
    h_b   = _cell_height(subject_text, 14, sz_b)
    h_dg  = _cell_height(tutors_text,  96, sz_dg)
    row_h = max(h_b, h_dg) + 8
    return sz_b, sz_dg, int(row_h)

# ═══════════════════════════════════════════════════════════════════════════════
# MAIN COMPARISON FUNCTION
# ═══════════════════════════════════════════════════════════════════════════════

# Gap types that can appear in a diff's 'type' field.
GAP_ADD        = 'להוסיף'         # student in ייצוא שיטס, missing from דרוש תיקון
GAP_REMOVE     = 'להסיר'          # student in דרוש תיקון, missing from ייצוא שיטס
GAP_MARK_RED   = 'לסמן באדום'     # absent in ייצוא שיטס, marked present in דרוש תיקון
GAP_MARK_GREEN = 'לסמן בירוק'     # present in ייצוא שיטס, marked absent in דרוש תיקון
GAP_UNMARKED   = 'לסמן נוכחות'    # in both files, but the tutor never marked attendance
GAP_NOT_IN_SYS = 'לא מתעדכן'      # דרוש תיקון note: student could not be entered
ALL_GAP_TYPES  = (GAP_ADD, GAP_REMOVE, GAP_MARK_RED, GAP_MARK_GREEN, GAP_UNMARKED, GAP_NOT_IN_SYS)


class ComparisonResult:
    """Everything one comparison run found.

    differences             per-student gaps (see ALL_GAP_TYPES)
    tutor_full_map          first name → display name, for EVERY tutor that has anything
                            to show (tutors from דרוש תיקון + tutors that exist only in
                            ייצוא שיטס)
    date_range_str          'DD.MM.YYYY — DD.MM.YYYY'
    empty_sessions          lessons in דרוש תיקון that could not be compared:
                              kind='empty'    the tutor's ייצוא שיטס column is empty
                              kind='no_sheet' ייצוא שיטס has no column at all for that date
    missing_darush_sessions lessons that exist only in ייצוא שיטס (with their students)
    notices                 things a human must look at that are not a single lesson:
                            former / unknown tutors in the files, unreadable headers,
                            names with no lesson time, …
    sessions                THE LEDGER: one record for every lesson found in either file
                            inside the checked period — also the ones with nothing to
                            fix. Each has a status:
                              'match'        in both files, nothing to fix
                              'gaps'         in both files, with student/attendance gaps
                              'only_yitzua'  only in ייצוא שיטס
                              'only_darush'  only in דרוש תיקון
                              'not_compared' in דרוש תיקון, ייצוא column empty / no column
                              'ignored'      a time slot holding only debris (no lesson)
                            and, for lessons in both files, HOW they were paired
                            ('exact' / 'fuzzy_time' / 'fuzzy_tutor') and the full roster
                            with each student's state on both sides.
    accounting              lesson counts per file and per status, and 'balanced': every
                            lesson of each file is in exactly one status. Computed from
                            two independent sources (the parsed files vs. the ledger), so
                            it is a real check that no lesson fell between the cracks.
    """
    __slots__ = ('differences', 'tutor_full_map', 'date_range_str',
                 'empty_sessions', 'missing_darush_sessions', 'notices',
                 'sessions', 'accounting')

    def __init__(self, differences, tutor_full_map, date_range_str,
                 empty_sessions, missing_darush_sessions, notices,
                 sessions=None, accounting=None):
        self.differences = differences
        self.tutor_full_map = tutor_full_map
        self.date_range_str = date_range_str
        self.empty_sessions = empty_sessions
        self.missing_darush_sessions = missing_darush_sessions
        self.notices = notices
        self.sessions = sessions if sessions is not None else []
        self.accounting = accounting if accounting is not None else {}

    def as_tuple(self):
        return (self.differences, self.tutor_full_map, self.date_range_str,
                self.empty_sessions, self.missing_darush_sessions)


def date_range_from_filename(path):
    """The system names a דרוש תיקון export '…-2026-05-01-to-2026-05-31….xlsx'. Returns
    (start, end) datetimes when the name carries such a range, else None. Used as the
    comparison window, so a lesson that exists only in ייצוא שיטס on a day that has no
    column at all in דרוש תיקון is still inside the checked period."""
    m = re.search(r'(\d{4})-(\d{2})-(\d{2})-to-(\d{4})-(\d{2})-(\d{2})', str(path))
    if not m:
        return None
    try:
        a = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        b = datetime(int(m.group(4)), int(m.group(5)), int(m.group(6)))
    except ValueError:
        return None
    return (a, b) if a <= b else (b, a)


def warning_kind(item):
    """The kind of an empty_sessions / missing_darush_sessions entry (tolerates entries
    built before 'kind' existed):
      'missing_darush'    a lesson that exists only in ייצוא שיטס
      'empty'             דרוש תיקון lessons of a tutor whose column is empty that day
      'no_sheet'          …on a date ייצוא שיטס has no column for
      'after_schedule'    …on a date after the last day filled in the schedule
      'timeless'          …of a tutor whose column holds names with no lesson time
      'ambiguous'         …of one of two tutors who share a first name
      'cancelled'         …cancelled per the column header (POLICY 'check' only)
      'timeless_names'    names in ייצוא שיטס with no lesson time, not placeable
      'ambiguous_yitzua'  a ייצוא שיטס lesson that could belong to either namesake"""
    if item.get('kind'):
        return item['kind']
    return 'empty' if 'count' in item else 'missing_darush'


def folded_away(item):
    """True for a not-compared entry that the screens fold into one summary line instead
    of listing it (today: lessons after the last filled day, by POLICY). The Excel
    report and the accounting still carry every one of them."""
    return POLICY['after_schedule'] == 'group' and warning_kind(item) == 'after_schedule'


def format_student_attendance(name, attendance):
    """'דני לוי 🟢' / 'דני לוי 🔴' / 'דני לוי ⬜יש לסמן'."""
    icon = {'הגיע': '🟢', 'לא הגיע': '🔴', 'לא סומן': '⬜'}.get(attendance, '')
    if attendance == 'לא סומן':
        return f"{name} {icon}יש לסמן"
    return f"{name} {icon}" if icon else name


def _ddmm(d):
    return d.strftime('%d.%m') if d else ''


def warning_text(item):
    """The one-line Hebrew description of an empty_sessions / missing_darush_sessions
    entry — shared by the Excel report and the app so the two can never disagree."""
    kind = warning_kind(item)
    students = item.get('students') or {}
    who = ' | תלמידים: ' + ', '.join(
        format_student_attendance(n, a) for n, a in students.items()) if students else ''
    if kind == 'missing_darush':
        return f"שיעור חסר בדרוש תיקון — שיעור של {item['time']} קיים בייצוא שיטס בלבד" + who
    if kind == 'timeless_names':
        return ("שמות ללא שעת שיעור בייצוא שיטס — לא ניתן לשייך אותם לשיעור ולכן לא נבדקו. "
                "יש להוסיף שעה בשיבוץ." + who)
    if kind == 'ambiguous_yitzua':
        return (f"שיעור של {item['time']} בייצוא שיטס תחת הכותרת '{item.get('header') or item['canon']}' — "
                f"בדרוש תיקון יש יותר ממתרגל/ת אחד/ת בשם {item['canon']} ולא ברור למי הוא שייך, "
                f"ולכן לא הושווה. יש לכתוב שם משפחה בכותרת העמודה." + who)
    cnt = item['count']
    word = 'שיעור' if cnt == 1 else 'שיעורים'
    nc = 'לא הושווה' if cnt == 1 else 'לא הושוו'
    times = ', '.join(item.get('times') or [])
    tail = f" (שעות: {times})" if times else ''
    if kind == 'no_sheet':
        return (f"אין עמודה בייצוא שיטס לתאריך זה — {cnt} {word} בדרוש תיקון"
                f"{tail} {nc}. יש לבדוק.")
    if kind == 'after_schedule':
        until = item.get('filled_until')
        upto = f" (מולא עד {_ddmm(until)})" if until else ''
        return f"השיבוץ עוד לא מולא לתאריך הזה{upto} — {cnt} {word} בדרוש תיקון{tail} טרם {nc[3:]}."
    if kind == 'timeless':
        return (f"בעמודה בייצוא שיטס יש שמות ללא שעת שיעור — {cnt} {word} בדרוש תיקון{tail} "
                f"{nc}. לבדוק: השעה חסרה בשיבוץ.")
    if kind == 'ambiguous':
        first = item['tutor'].split()[0]
        return (f"בדרוש תיקון יש יותר ממתרגל/ת אחד/ת בשם {first} והכותרת בשיבוץ לא מבדילה "
                f"ביניהם — {cnt} {word}{tail} {nc}. יש לכתוב שם משפחה בכותרת העמודה.")
    if kind == 'cancelled':
        return (f"לפי כותרת העמודה בשיבוץ ('{item.get('header') or ''}') השיעור בוטל — {cnt} {word} "
                f"בדרוש תיקון{tail}. יש לבדוק ולהסיר ידנית.")
    if POLICY['empty_past_column'] == 'fill':
        return f"ייצוא שיטס ריק — יש {cnt} {word} בדרוש תיקון. יש למלא בייצוא."
    return (f"העמודה בייצוא שיטס ריקה — {cnt} {word} בדרוש תיקון{tail} {nc}. לבדוק עם המתרגל: "
            f"אם השיעור התקיים — למלא בשיבוץ; אם לא — להסיר מהמערכת.")


def session_explain(sx):
    """One or two Hebrew sentences for a ledger lesson that is not a plain roster
    comparison: what was found and what has to be done. '' for 'match' / 'gaps'."""
    status, reason = sx['status'], sx.get('reason')
    header = sx.get('header') or ''
    until = sx.get('filled_until')
    if status == 'only_yitzua':
        return 'השיעור מופיע בשיבוץ ואינו קיים בדרוש תיקון. יש לפתוח אותו במערכת עם התלמידים האלה.'
    if status == 'only_darush':
        if reason == 'cancelled':
            return (f'לפי כותרת העמודה בשיבוץ ("{header}") השיעור בוטל, אבל הוא עדיין רשום '
                    f'בדרוש תיקון. יש להסיר אותו מהמערכת.')
        if reason == 'empty':
            return ('העמודה של המתרגל בשיבוץ ריקה ביום הזה, והשיעור רשום בדרוש תיקון. '
                    'יש להסיר אותו מהמערכת.')
        return 'השיעור רשום בדרוש תיקון ואינו מופיע בשיבוץ. אם לא התקיים, יש להסיר אותו מהמערכת.'
    if status != 'not_compared':
        return ''
    if reason == 'cancelled':
        return (f'לפי כותרת העמודה בשיבוץ ("{header}") השיעור בוטל, אבל הוא עדיין רשום '
                f'בדרוש תיקון. יש לבדוק ולהסיר אותו ידנית.')
    if reason == 'timeless':
        if sx.get('in_yitzua'):
            return ('השמות האלה כתובים בשיבוץ בלי שעת שיעור, ולכן לא ניתן לשייך אותם לשיעור. '
                    'יש להוסיף שעה בשיבוץ.')
        return ('בעמודה של המתרגל בשיבוץ יש ביום הזה שמות ללא שעת שיעור, ולכן לא ניתן לדעת אם '
                'השיעור הזה ביניהם. לבדוק: השעה חסרה בשיבוץ.')
    if reason == 'ambiguous':
        first = sx['tutor'].split()[0]
        return (f'בדרוש תיקון יש יותר ממתרגל/ת אחד/ת בשם {first}, והכותרת בשיבוץ לא מבדילה ביניהם, '
                f'ולכן השיעור לא הושווה. יש לכתוב שם משפחה בכותרת העמודה בשיבוץ.')
    if reason == 'after_schedule':
        if until:
            return (f'השיבוץ מולא עד {_ddmm(until)}, והשיעור הזה אחרי התאריך הזה. '
                    f'עדיין אין מול מה להשוות.')
        return 'בשיבוץ לא מולא אף שיעור בתקופה שנבדקה, ולכן אין מול מה להשוות.'
    if reason == 'no_sheet':
        return 'בשיבוץ אין עמודה לתאריך הזה, ולכן השיעור לא הושווה. יש לבדוק אם חסר גיליון.'
    if POLICY['empty_past_column'] == 'fill':
        return ('העמודה של המתרגל בשיבוץ ריקה ביום הזה, ולכן אין מול מה להשוות. '
                'יש למלא את השיבוץ.')
    upto = f', אף שהשיבוץ כבר מולא עד {_ddmm(until)}' if until else ''
    return (f'העמודה של המתרגל בשיבוץ ריקה ביום הזה{upto}. יש לבדוק עם המתרגל: '
            f'אם השיעור התקיים, למלא אותו בשיבוץ; אם לא, להסיר אותו מהמערכת.')


def workbook_kind(wb):
    """What a workbook looks like, by its first row(s):
      'report'  a gap report this tool produced
      'yitzua'  the tutors' schedule (a day header: "יום ראשון 03.05")
      'darush'  the system export (dates in row 1)
      None      none of these"""
    saw_date = False
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=1, max_col=80, values_only=True):
            for v in row:
                if v is None: continue
                s = str(v)
                if 'דוח פערים' in s: return 'report'
                if 'יום' in s or _WEEKDAY_RE.search(s): return 'yitzua'
                if isinstance(v, datetime) or parse_date(s) is not None: saw_date = True
    return 'darush' if saw_date else None


def input_problem(wb1, wb2, result=None):
    """Why these two workbooks cannot give a meaningful report — a Hebrew message for
    the user — or None when they can.

    Without `result`: what is visible in the files themselves (the wrong kind of file
    in one of the two places). With the result of compare(): also the cases in which
    nothing was actually compared. A report that says "everything matches" because
    zero lessons were read is the most dangerous thing this tool can produce, so every
    front end must call this and refuse to show a report when it returns a message."""
    k1, k2 = workbook_kind(wb1), workbook_kind(wb2)
    if k1 == 'report':
        return ('הקובץ שנבחר כ"דרוש תיקון" הוא דוח פערים שהכלי הזה הפיק, ולא קובץ דרוש תיקון. '
                'יש לבחור את הקובץ שיוצא מהמערכת (תוכנית כיתה).')
    if k2 == 'report':
        return ('הקובץ שנבחר כ"שיבוץ" הוא דוח פערים שהכלי הזה הפיק, ולא קובץ השיבוץ של '
                'המתרגלים. יש לבחור את קובץ השיבוץ.')
    if k1 == 'yitzua' and k2 == 'yitzua':
        return 'שני הקבצים שנבחרו הם קבצי שיבוץ. יש לבחור גם קובץ דרוש תיקון.'
    if k1 == 'darush' and k2 == 'darush':
        return 'שני הקבצים שנבחרו הם קבצי דרוש תיקון. יש לבחור גם קובץ שיבוץ.'
    if result is None:
        return None
    acc = result.accounting
    if not acc.get('darush_lessons'):
        return ('בקובץ שנבחר כ"דרוש תיקון" לא נמצא אף שיעור (תאריך בשורה 1, שם מתרגל בשורה 2, '
                'ומתחתיהם שעות ותלמידים). יש לוודא שנבחר הקובץ שיוצא מהמערכת.')
    if not acc.get('yitzua_lessons'):
        def he(iso):
            return datetime.strptime(iso, '%Y-%m-%d').strftime('%d.%m.%Y')
        win = acc.get('window')
        period = f" ({he(win[0])} עד {he(win[1])})" if win else ''
        if acc.get('schedule_first'):
            have = (f" בקובץ השיבוץ יש שיעורים בתאריכים {he(acc['schedule_first'])} עד "
                    f"{he(acc['schedule_last'])}.")
        else:
            have = ' בקובץ השיבוץ לא נמצאו תלמידים באף תאריך.'
        return (f'בקובץ השיבוץ לא נמצא אף שיעור בתקופה שנבדקה{period}.{have} '
                f'יש לוודא שנבחרו קובץ שיבוץ וקובץ דרוש תיקון של אותה תקופה.')
    return None


def run_comparison(wb1, wb2, date_range=None):
    """Run full comparison.
    Returns (differences, tutor_full_map, date_range_str, empty_sessions, missing_darush_sessions).
    Thin wrapper around compare() — use compare() to also get the notices."""
    return compare(wb1, wb2, date_range).as_tuple()


def _name_hits(y_names, d_names):
    """How many of y_names are the same student as one of d_names (each used once) —
    the same rules the roster comparison uses: names_match, then a lone first name
    against the only full name that starts with it."""
    used, hits = set(), 0
    for yn in y_names:
        for dn in d_names:
            if dn not in used and names_match(yn, dn):
                used.add(dn); hits += 1
                break
        else:
            if len(yn.split()) == 1:
                c = [dn for dn in d_names if dn not in used and dn.split() and dn.split()[0] == yn]
                if len(c) == 1:
                    used.add(c[0]); hits += 1
    return hits


def compare(wb1, wb2, date_range=None):
    """Compare דרוש תיקון (wb1) with ייצוא שיטס (wb2). Returns a ComparisonResult.

    date_range: optional (start, end) — the period being checked (the app's date filter,
    or the range in the דרוש תיקון file name). It only ever WIDENS the comparison window
    beyond the first/last date found in דרוש תיקון; filtering the result down to a range
    is the caller's job.

    The invariant this function is built around — because the report drives tutor pay:
      every lesson that is in one file and not in the other ends up in exactly one of
      differences / empty_sessions / missing_darush_sessions. Nothing is dropped quietly;
      whatever cannot be compared is reported as such — and a lesson is only ever
      reported as "להסיר" when the schedule positively shows it is not there.
    """
    # The year for dates written without one. דרוש תיקון is exported by the system with
    # full dates, so it is the authority; then the period the caller passed (the range in
    # the file name); then the schedule; and only last the computer's clock.
    # Local — never written to the module-level global, safe under concurrent Worker threads
    year = infer_year_from_workbook(wb1)
    if year is None and date_range and date_range[0]:
        year = date_range[0].year
    if year is None:
        year = infer_year_from_workbook(wb2)
    if year is None:
        year = datetime.now().year
    print(f"Inferred year: {year}")

    notices = []
    def notice(kind, text, level='warn', tutor=None, canon=None):
        notices.append({'kind': kind, 'level': level, 'text': text,
                        'tutor': tutor, 'canon': canon})

    ws1 = wb1.active

    # ── Parse דרוש תיקון ──
    date_cols = {}
    for col in range(1, ws1.max_column + 1):
        v = ws1.cell(1, col).value
        if v: date_cols[col] = v

    darush = {}
    darush_subject = {}   # key -> subject label found IN darush itself (may be absent)
    tutor_full_map = {}
    all_darush_dates = []
    date_list = sorted(date_cols.keys())

    # Two DIFFERENT tutors sharing a first name ("נועה צדוק", "נועה קדמי"). The file is
    # exported by the system, so nobody can rename them there, and refusing to produce a
    # report (the old behaviour) blocked a whole month. Instead each of them is keyed by
    # the FULL name everywhere; everyone else keeps the first name as the key.
    fulls_by_first = defaultdict(list)
    for col in range(date_list[0] if date_list else 1, ws1.max_column + 1):
        tf = norm(ws1.cell(2, col).value)
        if tf and tf not in fulls_by_first[tf.split()[0]]:
            fulls_by_first[tf.split()[0]].append(tf)
    namesakes = {f: v for f, v in fulls_by_first.items() if len(v) > 1}

    for i, sc in enumerate(date_list):
        ec = date_list[i+1] if i+1 < len(date_list) else ws1.max_column + 1
        date_obj = parse_date(date_cols[sc], year)
        if not date_obj:
            # An unreadable date header used to drop its whole block (every tutor and
            # lesson under it) without a word. Still not comparable — but say so.
            if any(norm(ws1.cell(2, c).value) for c in range(sc, ec)):
                notice('data', f"דרוש תיקון: כותרת התאריך '{str(date_cols[sc]).strip()}' "
                               f"(עמודה {get_column_letter(sc)}) לא זוהתה כתאריך — "
                               f"השיעורים שתחתיה לא נבדקו.")
            continue
        all_darush_dates.append(date_obj)
        for col in range(sc, ec):
            tv = ws1.cell(2, col).value
            if not tv: continue
            tf = norm(tv)
            # A cell containing only whitespace (e.g. "   ") is truthy and passes the
            # `not tv` check above, but norm() collapses it down to '' — tf.split()[0]
            # would then crash with IndexError on an empty list. The yitzua side already
            # guards against this correctly (it strips before checking); mirror that here.
            if not tf: continue
            t1 = tf if tf.split()[0] in namesakes else tf.split()[0]
            tutor_full_map[t1] = tf
            r4 = ws1.cell(4, col).value
            ft = xtime(r4) if r4 else ''
            fsubj = detect_subject_label(str(r4)) if r4 else None
            pc = parse_column(ws1, col, 5, ft, fsubj)
            for t, sd in pc['slots'].items():
                key = (date_obj, t1, t)
                if key not in darush: darush[key] = {}
                darush[key].update(sd['students'])  # {name: attendance}
                if sd.get('subject') and not darush_subject.get(key):
                    darush_subject[key] = sd['subject']
            for st in pc['stray']:
                notice('data', f"דרוש תיקון: תוכן לא מזוהה בעמודה של {tf} בתאריך "
                               f"{date_obj.strftime('%d.%m.%Y')} (תא {st['cell']}): "
                               f"'{st['value']}' — {stray_tail(st)}",
                       tutor=tf, canon=t1)
            orphans = [n for b in pc['blocks'] for n in b['students'] if not is_junk(n)]
            if orphans:
                notice('data', f"דרוש תיקון: בעמודה של {tf} בתאריך "
                               f"{date_obj.strftime('%d.%m.%Y')} יש שמות ללא שעת שיעור — "
                               f"לא נבדקו: {', '.join(orphans)}.", tutor=tf, canon=t1)

    for first, fulls in sorted(namesakes.items()):
        notice('same_first_name',
               f"בדרוש תיקון יש {len(fulls)} מתרגלים בשם {first}: {' ו-'.join(fulls)}. "
               f"עמודה בשיבוץ שכותרתה כוללת גם שם משפחה (או את האות הראשונה שלו, למשל "
               f"'{first} {fulls[0].split()[1][0] if len(fulls[0].split()) > 1 else ''}') משויכת לפיו; "
               f"עמודה שכתוב בה רק '{first}' משויכת לפי השיעור שרשום בדרוש תיקון באותה שעה, "
               f"ואם אי אפשר להכריע — השיעור מסומן 'לא הושווה'.", level='info')

    # Only the active sheet of דרוש תיקון is compared. If another sheet also looks like
    # a schedule, its lessons are NOT in this report — the user has to know that.
    for other in wb1.worksheets:
        if other is ws1: continue
        if any(parse_date(c.value, year) for c in next(other.iter_rows(min_row=1, max_row=1), ())
               if c.value):
            notice('data', f"דרוש תיקון: הגיליון '{other.title}' נראה גם הוא כתוכנית שיעורים "
                           f"אך לא נבדק — נבדק רק הגיליון '{ws1.title}'.")

    def first_of(canon):
        return canon.split()[0]
    def n_real(sts):
        return sum(1 for n in sts if not is_junk(n))

    # Tutors that are definitely a specific person: everyone in דרוש תיקון + the active
    # roster. Frozen here, BEFORE tutors that exist only in ייצוא שיטס are registered.
    known_canons = set(tutor_full_map) | MATH_TUTORS | ENG_TUTORS
    known_firsts = ({first_of(c) for c in tutor_full_map} | MATH_TUTORS | ENG_TUTORS
                    | set(FORMER_TUTORS))

    # ── Comparison window ──
    # ייצוא שיטס usually holds many more weeks than the דרוש תיקון export, so its
    # lessons are only relevant inside the checked period: from the first to the last
    # date of דרוש תיקון, widened by an explicit date_range when the caller has one.
    # (The old rule was "only dates on which דרוש תיקון has at least one lesson", which
    # silently discarded every ייצוא-only lesson on a day דרוש תיקון had nothing for.)
    span = list(all_darush_dates)
    if date_range and date_range[0] and date_range[1]:
        span += [datetime(date_range[0].year, date_range[0].month, date_range[0].day),
                 datetime(date_range[1].year, date_range[1].month, date_range[1].day)]
    win_lo, win_hi = (min(span), max(span)) if span else (None, None)
    def in_window(d):
        return win_lo is not None and win_lo <= d <= win_hi
    # A schedule header such as "יום א 28.12" carries no year: it gets the year that
    # puts it closest to the middle of the checked period.
    anchor = win_lo + (win_hi - win_lo) / 2 if span else None

    def lesson_near(date_obj, canon, t, tolerance):
        """דרוש תיקון lessons of canon on that date within `tolerance` minutes of t."""
        tm = _time_to_min(t)
        return [k for k in darush if k[0] == date_obj and k[1] == canon
                and tm >= 0 and abs(_time_to_min(k[2]) - tm) <= tolerance]

    def header_candidates(raw, names):
        """(candidates, fallback) for a column header: the tutors (as keys of
        tutor_full_map / darush) the column can belong to, and the one a lesson goes to
        when דרוש תיקון does not decide — None when the header cannot tell two
        same-named tutors apart."""
        cands, fallback = [], None
        for i, first in enumerate(names):
            if first in namesakes:
                hint = header_surname_hint(raw, first) if i == 0 else ''
                hit = [f for f in namesakes[first]
                       if hint and ' '.join(f.split()[1:]).startswith(hint)]
                opts = hit if len(hit) == 1 else list(namesakes[first])
            else:
                opts = [first]
            cands += [o for o in opts if o not in cands]
            if i == 0 and len(opts) == 1:
                fallback = opts[0]
            if i == 0 and POLICY['shared_column'] == 'first':
                break
        return cands, fallback

    def pick_canon(date_obj, t, students, cands, fallback):
        """Whose lesson is this, in a column that more than one tutor can own? The one
        דרוש תיקון lists a lesson for at that hour (exactly, else within 30 minutes);
        if more than one does, the one whose roster shares the most students."""
        if len(cands) == 1:
            return cands[0]
        for tolerance in (0, 30):
            pool = [c for c in cands if lesson_near(date_obj, c, t, tolerance)]
            if len(pool) == 1:
                return pool[0]
            if len(pool) > 1:
                score = {c: max(_name_hits(list(students), list(darush[k]))
                                for k in lesson_near(date_obj, c, t, tolerance)) for c in pool}
                top = max(score.values())
                best = [c for c in pool if score[c] == top]
                if top > 0 and len(best) == 1:
                    return best[0]
                return fallback if fallback in pool else (pool[0] if fallback else None)
        return fallback

    # ── Parse ייצוא שיטס ──
    columns = []                 # every tutor column inside the window
    yitzua_sheet_dates = set()   # all dates covered by any yitzua sheet header
    yitzua_canons_seen = set()   # tutors named in a column header inside the window
    named_dates = []             # every date (window or not) on which some column holds a name
    marked_dates = []            # dates in the window on which some student's attendance is marked
    for sn in wb2.sheetnames:
        ws = wb2[sn]
        day_cols = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(1, c).value
            # a day header is normally text ("יום א 02.08") — but a header typed as a
            # real date reaches us as a datetime, and used to be taken for no header at
            # all, which filed that day's columns under the PREVIOUS day.
            if is_day_header(v):
                day_cols[c] = v
        day_dates = {c: parse_date(v, year, anchor) for c, v in day_cols.items()}
        bad_headers = {c for c, d in day_dates.items() if d is None}
        yitzua_sheet_dates.update(d for d in day_dates.values() if d)
        for col in range(1, ws.max_column + 1):
            raw = str(ws.cell(2, col).value or '').strip()
            if not raw: continue
            names = header_tutor_names(raw, known_firsts)
            if not names or names[0] in IGNORED_COLUMN_HEADERS: continue
            loc = extract_location(raw)
            hc = max((c for c in day_cols if c <= col), default=None)
            date_obj = day_dates.get(hc)
            dl = str(day_cols[hc]).strip() if hc else ''
            if not date_obj:
                if hc in bad_headers:
                    bad_headers.discard(hc)   # one notice per unreadable header
                    notice('data', f"ייצוא שיטס: בגיליון '{sn}' כותרת היום '{dl}' "
                                   f"אינה כוללת תאריך מזוהה — העמודות שתחתיה לא נבדקו.")
                continue
            if not in_window(date_obj):
                # outside the checked period — only remember whether the schedule holds
                # anything there (it is what lets us say "this file covers other dates")
                if any(ws.cell(r, col).value not in (None, '')
                       and not is_time_marker(ws.cell(r, col).value)
                       for r in range(4, ws.max_row + 1)):
                    named_dates.append(date_obj)
                continue
            r3 = ws.cell(3, col).value
            start = 4
            if r3 and isinstance(r3, str) and re.search(r'[א-ת]{2,}', r3) and not re.search(r'\d+:\d+', r3):
                ft = ''; fs = detect_subject_label(r3)
                # Row 3 normally holds the first time. Text there that is not a subject
                # is usually a note — but it can also be the first student of a group
                # whose time cell is missing (then more names follow right under it).
                if not fs:
                    start = 3
            else:
                ft = xtime(r3) if r3 else ''
                fs = detect_subject_label(str(r3)) if r3 else None
            pc = parse_column(ws, col, start, ft, fs, strip_sys_note=True)
            if start == 3 and pc['blocks'] and pc['blocks'][0]['row'] == 3 \
                    and len(pc['blocks'][0]['students']) == 1:
                pc['blocks'].pop(0)       # alone above a time cell: a note, as before
            cands, fallback = header_candidates(raw, names)
            yitzua_canons_seen.update(names)
            yitzua_canons_seen.update(cands)
            live = (any(sd['students'] for sd in pc['slots'].values())
                    or any(b['students'] for b in pc['blocks']))
            if live:
                named_dates.append(date_obj)
            if any(a in ('הגיע', 'לא הגיע')
                   for part in list(pc['slots'].values()) + pc['blocks']
                   for a in part['students'].values()):
                marked_dates.append(date_obj)
            columns.append({'sheet': sn, 'col': col, 'raw': raw, 'date': date_obj, 'names': names,
                            'cands': cands, 'fallback': fallback, 'loc': loc, 'live': live,
                            'shared': names if len(names) > 1 else None,
                            'pc': pc, 'lesson_at': {}, 'lessons': []})

    # "The last day filled in the schedule": the last day inside the window on which a
    # tutor MARKED ATTENDANCE for at least one student. A lesson in דרוש תיקון after that
    # day has simply not been reached yet ("the schedule is filled as the month goes"),
    # which is a different thing from an empty column in the middle of a filled week.
    # Names alone do not count: tutors type next week's regular students in advance, and
    # one such column would make every other column of that future day look "empty on a
    # day that has passed". Only when nothing at all is marked do names decide.
    filled = marked_dates or [d for d in named_dates if in_window(d)]
    filled_until = max(filled) if filled else None

    def other_tutors(lesson_canon, col):
        """Display names of the other tutors in a shared column's header."""
        if not col['shared']:
            return None
        out = []
        for first in col['shared']:
            if first == first_of(lesson_canon):
                continue
            full = [c for c in col['cands'] if first_of(c) == first]
            out.append(tutor_full_map.get(full[0], full[0]) if len(full) == 1 else first)
        return out or None

    def new_lesson(col, canon, t, students, subject_lbl, **extra):
        c = canon if canon is not None else col['names'][0]
        sy = {'date': col['date'], 'canon': c, 'tutor': tutor_full_map.get(c, c), 'time': t,
              'students': dict(students), 'subject': tutor_subject(c, subject_lbl),
              'location': col['loc'], 'ambiguous': canon is None, 'header': col['raw'],
              'shared_with': other_tutors(c, col), 'rkey': None, 'how': None,
              'time_missing': False}
        sy.update(extra)
        return sy

    yitzua = []
    for col in columns:
        for t, sd in col['pc']['slots'].items():
            if not sd['students']:
                continue
            canon = pick_canon(col['date'], t, sd['students'], col['cands'], col['fallback'])
            sy = new_lesson(col, canon, t, sd['students'], sd['subject'])
            col['lesson_at'][t] = sy
            yitzua.append(sy)

    # ── Merge yitzua sessions that share the same (date, canon, time) ──
    # Mirrors the darush-side merge above (darush[key].update(...)). Without this, if
    # the same tutor has two columns for the same date+time (e.g. two parallel groups),
    # each would be diffed independently against the FULL darush roster below, producing
    # false 'להסיר' gaps for students who are actually present in the sibling column.
    _merged, _order = {}, []
    for sy in yitzua:
        mkey = (sy['date'], sy['canon'], sy['time'], sy['ambiguous'])
        if mkey not in _merged:
            _merged[mkey] = sy
            _order.append(mkey)
        else:
            into = _merged[mkey]
            into['students'].update(sy['students'])
            if not into.get('location') and sy.get('location'):
                into['location'] = sy['location']
            for col in columns:          # the slot of the absorbed column now lives here
                for t, x in col['lesson_at'].items():
                    if x is sy: col['lesson_at'][t] = into
    yitzua = [_merged[k] for k in _order]
    parsed_yitzua_lessons = len(yitzua)

    # ── Compare ──
    # Resolved in passes so that an exact (date, canon, time) match for one yitzua
    # session can never be "stolen" by a looser match computed for a different session:
    #   Pass 1  — claim every exact match first (unambiguous, highest priority).
    #   Pass 1b — students with no usable time above them: pair the block with the
    #             lesson of that tutor and day whose roster they are.
    #   Pass 2  — for whatever remains, try fuzzy tutor-name (same exact time) then fuzzy
    #             time (±30 min, same canon), only against darush keys NOT already
    #             claimed by an earlier pass or by an earlier session in this pass.
    #   Pass 3  — do the actual student-roster diffing, in original yitzua order (keeps
    #             output order stable/deterministic).
    differences = []
    missing_darush_sessions = []
    empty_sessions = []
    processed_darush_keys = set()
    sessions = []                          # the ledger — see ComparisonResult

    def ledger(status, date, canon, tutor, time, subject, location, students,
               match=None, darush_time=None, reason=None, side=None, header=None,
               shared_with=None):
        """side: for 'ignored' / 'not_compared' — which file the lesson was read from."""
        if status == 'ignored' and reason is None:
            reason = side
        in_y = status in ('match', 'gaps', 'only_yitzua') or side == 'yitzua'
        in_d = status in ('match', 'gaps', 'only_darush') or side == 'darush'
        sessions.append({'status': status, 'date': date, 'canon': canon, 'tutor': tutor,
                         'time': time, 'darush_time': darush_time, 'subject': subject,
                         'location': location, 'match': match, 'reason': reason,
                         'in_yitzua': in_y, 'in_darush': in_d, 'header': header,
                         'shared_with': shared_with, 'filled_until': filled_until,
                         'students': students})
        return sessions[-1]

    def roster_one_side(sts, side):
        """Ledger roster of a lesson that exists in one file only."""
        return [{'name': n, 'darush_name': n if side == 'darush' else None,
                 'in_yitzua': side == 'yitzua', 'in_darush': side == 'darush',
                 'attendance': a if side == 'yitzua' else None,
                 'darush_attendance': a if side == 'darush' else None,
                 'name_match': None, 'gap': None}
                for n, a in sts.items() if not is_junk(n)]

    for sy in yitzua:
        key = (sy['date'], sy['canon'], sy['time'])
        if not sy['ambiguous'] and key in darush:
            processed_darush_keys.add(key)
            sy['rkey'], sy['how'] = key, 'exact'

    # ── Pass 1b: students with no usable time above them ──
    unplaced_days = set()     # (date, canon): names with no time that fit no lesson
    extra_yitzua_lessons = 0  # lessons that did not come from a time slot of their own
    def where(col, cell=None):
        tail = f", תא {cell}" if cell else f", עמודה {get_column_letter(col['col'])}"
        return f"גיליון '{col['sheet']}'{tail}"
    def col_tutor(col):
        c = col['fallback'] or col['names'][0]
        return tutor_full_map.get(c, c)

    for col in columns:
        pc = col['pc']
        real_tutor = any(c in known_canons for c in col['cands'])
        for bt in pc['bad_times']:
            notice('data', f"ייצוא שיטס: בעמודה של {col_tutor(col)} בתאריך "
                           f"{col['date'].strftime('%d.%m.%Y')} ({where(col, bt['cell'])}) כתוב המספר "
                           f"{bt['value']} במקום שעת שיעור — נראה כמו שעה שהוקלדה בלי נקודתיים "
                           f"({bt['hint']}). יש לתקן את השעה בשיבוץ.",
                   tutor=col_tutor(col), canon=col['fallback'])
        for st in pc['stray']:
            notice('data', f"ייצוא שיטס: תוכן לא מזוהה בעמודה של {col_tutor(col)} בתאריך "
                           f"{col['date'].strftime('%d.%m.%Y')} ({where(col, st['cell'])}): "
                           f"'{st['value']}' — {stray_tail(st)}",
                   tutor=col_tutor(col), canon=col['fallback'])
        for blk in pc['blocks']:
            sts = {n: a for n, a in blk['students'].items() if not is_junk(n)}
            # Names above the first time marker only matter in a column that clearly
            # belongs to a real tutor (otherwise every free-text side column would
            # produce a lesson).
            if not sts or not real_tutor:
                continue
            names_s = ', '.join(sts)
            head = (f"ייצוא שיטס: בעמודה של {col_tutor(col)} בתאריך "
                    f"{col['date'].strftime('%d.%m.%Y')} ({where(col)}) יש שמות ללא שעת שיעור")
            scored = []
            for key in darush:
                if key[0] != col['date'] or key[1] not in col['cands'] or key in processed_darush_keys:
                    continue
                hits = _name_hits(list(sts), list(darush[key]))
                if hits and hits * 2 >= min(len(sts), n_real(darush[key])):
                    scored.append((hits, key))
            top = max((h for h, _ in scored), default=0)
            winners = [k for h, k in scored if h == top]
            if len(winners) > 1 and blk['hint']:
                winners = [k for k in winners if k[2] == blk['hint']] or winners
            if len(winners) == 1:
                key = winners[0]
                sy = new_lesson(col, key[1], key[2], blk['students'], blk['subject'] or darush_subject.get(key),
                                rkey=key, how='by_names', time_missing=True)
                processed_darush_keys.add(key)
                yitzua.append(sy); extra_yitzua_lessons += 1
                notice('data', f"{head}: {names_s}. הם הותאמו לפי שמות התלמידים לשיעור של "
                               f"{key[2]} שרשום בדרוש תיקון. יש להוסיף את השעה בשיבוץ.",
                       tutor=sy['tutor'], canon=key[1])
                continue
            if blk['hint']:
                # no roster to go by — but the mistyped number does say when it was
                canon = pick_canon(col['date'], blk['hint'], sts, col['cands'], col['fallback'])
                sy = new_lesson(col, canon, blk['hint'], blk['students'], blk['subject'])
                key = (sy['date'], sy['canon'], sy['time'])
                if not sy['ambiguous'] and key in darush and key not in processed_darush_keys:
                    processed_darush_keys.add(key)
                    sy['rkey'], sy['how'] = key, 'exact'
                yitzua.append(sy); extra_yitzua_lessons += 1
                continue
            # Cannot be placed. It stays visible as an item of its own, and — the part
            # that matters for pay — the tutor's lessons in דרוש תיקון that day can no
            # longer be called "missing from the schedule": they may well be these names.
            canon = col['fallback'] if col['fallback'] is not None else col['names'][0]
            tutor_full_map.setdefault(canon, canon)
            for c in col['cands']:
                unplaced_days.add((col['date'], c))
            extra_yitzua_lessons += 1
            ledger('not_compared', col['date'], canon, tutor_full_map[canon], '',
                   tutor_subject(canon, blk['subject']), col['loc'], roster_one_side(sts, 'yitzua'),
                   reason='timeless', side='yitzua', header=col['raw'],
                   shared_with=other_tutors(canon, col))
            empty_sessions.append({'kind': 'timeless_names', 'date': col['date'], 'canon': canon,
                                   'tutor': tutor_full_map[canon],
                                   'subject': tutor_subject(canon, blk['subject']),
                                   'location': col['loc'], 'students': sts, 'count': 1})
            notice('data', f"{head} — לא נבדקו: {names_s}. לא ניתן לשייך אותם לשיעור; "
                           f"יש להוסיף שעה בשיבוץ.", tutor=tutor_full_map[canon], canon=canon)

        # Names that sit inside a lesson but after two or more blank rows: when they are
        # exactly the roster of ANOTHER lesson of that tutor that day — one that nothing
        # else in the schedule accounts for — the time cell above them is what is
        # missing. (Without the blank rows it is one merged class, and both gaps stay.)
        for g in pc['gap_groups']:
            sy = col['lesson_at'].get(g['time'])
            if sy is None or sy['ambiguous']:
                continue
            own = list(darush.get(sy['rkey'], {})) if sy['rkey'] else []
            names = [n for n in g['names'] if n in sy['students'] and not is_junk(n)
                     and not _name_hits([n], own)]
            if len(names) < 2 or len(names) >= len(sy['students']):
                continue
            scored = []
            for key in darush:
                if key[0] != sy['date'] or key[1] != sy['canon'] or key in processed_darush_keys:
                    continue
                hits = _name_hits(names, list(darush[key]))
                if hits >= 2 and hits * 5 >= 3 * n_real(darush[key]) and hits * 5 >= 3 * len(names):
                    scored.append((hits, key))
            top = max((h for h, _ in scored), default=0)
            winners = [k for h, k in scored if h == top]
            if len(winners) != 1:
                continue
            key = winners[0]
            moved = {n: sy['students'].pop(n) for n in names}
            new = new_lesson(col, key[1], key[2], moved, darush_subject.get(key),
                             rkey=key, how='by_names', time_missing=True)
            new['subject'] = sy['subject'] if not darush_subject.get(key) else new['subject']
            processed_darush_keys.add(key)
            yitzua.append(new); extra_yitzua_lessons += 1
            notice('data', f"ייצוא שיטס: בעמודה של {sy['tutor']} בתאריך "
                           f"{sy['date'].strftime('%d.%m.%Y')} ({where(col)}) השמות {', '.join(names)} "
                           f"כתובים אחרי שורות ריקות, בלי שעת שיעור מעליהם (תחת השיעור של "
                           f"{g['time']}). לפי דרוש תיקון הם בשיעור של {key[2]}, והושוו מולו. "
                           f"יש להוסיף את השעה בשיבוץ.", tutor=sy['tutor'], canon=sy['canon'])

    # ── Pass 2: fuzzy ──
    ambiguous_days = set()   # (date, first name): a lesson there could not be told apart
    for sy in yitzua:
        if sy['rkey'] is not None:
            continue
        students = {n: a for n, a in sy['students'].items() if not is_junk(n)}
        if sy['ambiguous']:
            # Two tutors share this first name and neither the header nor דרוש תיקון
            # says whose lesson this is. Not compared — and not guessed.
            first = sy['canon']
            if not students:
                ledger('ignored', sy['date'], first, first, sy['time'], sy['subject'],
                       sy['location'], [], side='yitzua')
                continue
            ambiguous_days.add((sy['date'], first))
            tutor_full_map.setdefault(first, first)
            ledger('not_compared', sy['date'], first, first, sy['time'], sy['subject'],
                   sy['location'], roster_one_side(students, 'yitzua'), reason='ambiguous',
                   side='yitzua', header=sy['header'], shared_with=sy['shared_with'])
            empty_sessions.append({'kind': 'ambiguous_yitzua', 'date': sy['date'], 'canon': first,
                                   'tutor': first, 'subject': sy['subject'],
                                   'location': sy['location'], 'time': sy['time'],
                                   'students': students, 'header': sy['header'], 'count': 1})
            continue
        # Try exact time + fuzzy tutor name (typo tolerance), excluding already-claimed keys.
        # ONLY for a ייצוא name that is not itself a known tutor: 'שיר' is a substring of
        # 'שירי', and both are real, different people — without this guard a lesson of
        # שיר that is missing from דרוש תיקון would be compared against (and attributed
        # to) שירי's lesson at the same hour, corrupting both tutors' gaps.
        alts = {}
        how = 'fuzzy_tutor'
        if sy['canon'] not in known_canons:
            alts = {k: v for k, v in darush.items()
                    if k not in processed_darush_keys and
                    k[0] == sy['date'] and k[2] == sy['time'] and
                    (sy['canon'] in k[1] or k[1] in sy['canon'])}
        # If this substring match hits sessions belonging to MORE THAN ONE distinct
        # tutor (e.g. canon 'דן' substring-matching both 'דן' and 'עדן'), the match is
        # ambiguous — don't guess which one is correct; fall through instead.
        if len({k[1] for k in alts}) > 1:
            alts = {}
        if not alts:
            how = 'fuzzy_time'
            # Try fuzzy time (±30 min) + exact canon; pick closest match
            sy_min = _time_to_min(sy['time'])
            alts = {k: v for k, v in darush.items()
                    if k not in processed_darush_keys and
                    k[0] == sy['date'] and k[1] == sy['canon'] and
                    sy_min >= 0 and 0 < abs(_time_to_min(k[2]) - sy_min) <= 30}
        if not alts:
            # The lesson exists in ייצוא שיטס and nowhere in דרוש תיקון. ALWAYS reported —
            # whether or not this tutor has any other lesson in דרוש תיקון that day, or
            # at all. (This used to be reported only when the tutor had another lesson
            # in דרוש תיקון on the same date; otherwise the lesson vanished. That is how
            # a new tutor's lesson that was never entered into the system went unseen.)
            if not students:
                # nothing but formula/location debris under that time — no lesson
                ledger('ignored', sy['date'], sy['canon'], sy['tutor'], sy['time'],
                       sy['subject'], sy['location'], [], side='yitzua')
                continue
            tutor_full_map.setdefault(sy['canon'], sy['canon'])
            ledger('only_yitzua', sy['date'], sy['canon'], tutor_full_map[sy['canon']],
                   sy['time'], sy['subject'], sy['location'],
                   roster_one_side(students, 'yitzua'), header=sy['header'],
                   shared_with=sy['shared_with'])
            missing_darush_sessions.append({
                'kind': 'missing_darush',
                'date': sy['date'], 'canon': sy['canon'],
                'tutor': tutor_full_map[sy['canon']], 'time': sy['time'],
                'subject': sy['subject'], 'location': sy['location'],
                'students': students,
            })
            continue
        key = min(alts, key=lambda k: abs(_time_to_min(k[2]) - _time_to_min(sy['time'])))
        processed_darush_keys.add(key)
        sy['rkey'], sy['how'] = key, how

    # ── Pass 3: the rosters ──
    for sy in yitzua:
        key = sy['rkey']
        if key is None:
            continue
        # Use the RESOLVED darush tutor's full name, not sy['tutor'] (computed at
        # parse time from yitzua's own raw canon). The two differ exactly when this
        # session was matched via the fuzzy tutor-name substring fallback (Pass 2) —
        # e.g. yitzua canon "דקל" resolving to darush tutor "דקלה כהן": sy['tutor'] was
        # set to tutor_full_map.get('דקל', 'דקל') == 'דקל' (a raw substring, absent from
        # tutor_full_map), while build_report groups/renders rows strictly by
        # `all_tutors_full = sorted(set(tutor_full_map.values()))`. Without this fix,
        # every diff from such a session is silently missing from the Excel output —
        # the raw canon 'דקל' never matches any tutor row, so the diffs are dropped.
        tutor_disp = tutor_full_map.get(key[1], sy['tutor'])
        d_sts = darush[key]
        y_sts = sy['students']

        # When the lesson was paired by the ±30 min tolerance, the two files disagree on
        # the hour. Keep דרוש תיקון's hour on every gap so the report can say so, rather
        # than leave the reader hunting for a "16:20" lesson that the system calls 16:00.
        darush_time = key[2] if key[2] != sy['time'] else None
        roster = []      # ledger roster of this lesson
        n_before = len(differences)

        def add_diff(gap_type, student, attendance=None):
            d = {'tutor': tutor_disp, 'date': sy['date'], 'time': sy['time'],
                 'type': gap_type, 'student': student,
                 'attendance': attendance,
                 'subject': sy['subject'], 'location': sy['location']}
            if darush_time:
                d['darush_time'] = darush_time
            if sy['time_missing']:
                d['lesson_note'] = 'השעה חסרה בשיבוץ; הותאם לפי שמות התלמידים'
            differences.append(d)
            return gap_type

        def attendance_gap(yn, dn):
            """A student who is in BOTH files can still be a gap, on attendance alone."""
            y_att, d_att = y_sts[yn], d_sts.get(dn)
            if y_att == 'לא הגיע' and d_att == 'הגיע':
                # Student absent in yitzua but marked present in darush → needs correction
                return add_diff(GAP_MARK_RED, dn)
            elif y_att == 'הגיע' and d_att == 'לא הגיע':
                # The mirror image: attended per the tutor, absent per the system
                return add_diff(GAP_MARK_GREEN, dn)
            elif y_att == 'לא סומן' and not is_junk(yn):
                # The tutor never marked this student at all. Previously this was only
                # ever shown next to students that also had to be ADDED — so a tutor
                # whose roster matched perfectly but who marked no attendance came out
                # as "ללא פערים".
                return add_diff(GAP_UNMARKED, yn, 'לא סומן')
            return None

        def paired(yn, dn, how):
            gap = attendance_gap(yn, dn)
            if not is_junk(yn):
                roster.append({'name': yn, 'darush_name': dn, 'in_yitzua': True, 'in_darush': True,
                               'attendance': y_sts[yn], 'darush_attendance': d_sts.get(dn),
                               'name_match': how, 'gap': gap})

        md, my = set(), set()
        for yn in y_sts:
            for dn in d_sts:
                if dn in md: continue
                if names_match(yn, dn):
                    md.add(dn); my.add(yn)
                    paired(yn, dn, 'exact' if norm(yn) == norm(dn) else 'fuzzy')
                    break
        # Targeted fallback (business decision): a yitzua student named by first name
        # only (e.g. "דנה") vs a full name in darush ("דנה לוי") never clears
        # names_match's 0.70 same-first-word threshold (ratio ~0.67 for this pair), so
        # without this it's reported as two separate diffs. Only apply when the yitzua
        # name is a single word AND exactly one remaining darush candidate in THIS slot
        # starts with that word — if zero or 2+ candidates qualify, stay unmatched (the
        # safe default: reported as separate 'להוסיף'/'להסיר'). Runs only AFTER the
        # exact/fuzzy pass above so it never preempts a better match.
        for yn in y_sts:
            if yn in my: continue
            if len(yn.split()) != 1: continue
            cands = [dn for dn in d_sts if dn not in md and dn.split() and dn.split()[0] == yn]
            if len(cands) == 1:
                dn = cands[0]
                md.add(dn); my.add(yn)
                paired(yn, dn, 'first_name')
        for yn in y_sts:
            if yn not in my and not is_junk(yn):
                gap = add_diff(GAP_ADD, yn, y_sts[yn])
                roster.append({'name': yn, 'darush_name': None, 'in_yitzua': True, 'in_darush': False,
                               'attendance': y_sts[yn], 'darush_attendance': None,
                               'name_match': None, 'gap': gap})
        for dn in d_sts:
            if dn not in md and not is_junk(dn):
                gap = add_diff(GAP_NOT_IN_SYS if d_sts[dn] == 'לא מתעדכן' else GAP_REMOVE, dn)
                roster.append({'name': dn, 'darush_name': dn, 'in_yitzua': False, 'in_darush': True,
                               'attendance': None, 'darush_attendance': d_sts[dn],
                               'name_match': None, 'gap': gap})
        ledger('gaps' if len(differences) > n_before else 'match',
               sy['date'], key[1], tutor_disp, sy['time'], sy['subject'], sy['location'],
               roster, match=sy['how'], darush_time=darush_time, header=sy['header'],
               shared_with=sy['shared_with'])

    # ── What each tutor's columns looked like on each day ──
    col_days = {}    # (date, canon) → {'live', 'loc', 'cancel' (the header text) , 'header'}
    for col in columns:
        for c in col['cands']:
            st = col_days.setdefault((col['date'], c), {'live': False, 'empty': False,
                                                         'loc': None, 'cancel': None, 'header': None})
            if col['live']:
                st['live'] = True
            else:
                st['empty'] = True
                st['loc'] = st['loc'] or col['loc']
                st['header'] = st['header'] or col['raw']
                if header_cancelled(col['raw']):
                    st['cancel'] = st['cancel'] or col['raw']
        if col['live'] and col['fallback'] is None:
            # a header that cannot tell two same-named tutors apart
            ambiguous_days.add((col['date'], col['names'][0]))

    # ── Sessions in darush but absent from yitzua ──
    # A lesson is reported as "להסיר" only when the schedule positively shows it is not
    # there. Everything else is "not compared", with the reason:
    #   'cancelled'      the column header says so (→ "להסיר", or 'check' by POLICY)
    #   'timeless'       the tutor's column holds names with no time that fit no lesson
    #   'ambiguous'      two tutors share the first name and the header does not say who
    #   'after_schedule' the date is after the last day anyone filled in the schedule,
    #                    and this tutor has written nothing for it yet
    #   'empty'          the tutor's column is empty on a day the schedule is filled past
    #   'no_sheet'       the schedule has no column at all for that date
    day_items = {}   # (kind, date, canon, subject) → entry of empty_sessions
    def day_item(kind, date_obj, canon, subj, t, st=None):
        e = day_items.get((kind, date_obj, canon, subj))
        if e is None:
            e = {'kind': kind, 'date': date_obj, 'canon': canon,
                 'tutor': tutor_full_map.get(canon, canon), 'subject': subj,
                 'location': (st or {}).get('loc'), 'count': 0, 'times': [],
                 'header': (st or {}).get('cancel') or (st or {}).get('header'),
                 'filled_until': filled_until}
            day_items[(kind, date_obj, canon, subj)] = e
            empty_sessions.append(e)
        e['count'] += 1
        e['times'] = sorted(e['times'] + [t], key=_time_to_min)

    for key in darush:
        if key in processed_darush_keys:
            continue
        date_obj, canon, t = key
        d_sts = darush[key]
        full = tutor_full_map.get(canon, canon)
        # Use darush's OWN subject label when the slot has one — critical for tutors who
        # teach BOTH subjects (e.g. those in both MATH_TUTORS and ENG_TUTORS): without
        # this, tutor_subject(canon, None) always falls back to DEFAULT_SUBJECT
        # ('מתמטיקה') for them, so a session that never appeared in yitzua at all (this
        # branch) would get silently misfiled onto the wrong sheet if it was actually
        # English. There's no yitzua data at all for this branch, so darush_subject is
        # the only available signal beyond the tutor→subject fallback map.
        subj = tutor_subject(canon, darush_subject.get(key))
        roster = roster_one_side(d_sts, 'darush')
        if not roster:
            ledger('ignored', date_obj, canon, full, t, subj, None, [], side='darush')
            continue
        st = col_days.get((date_obj, canon), {})
        cancelled = bool(st.get('cancel')) and not st.get('live')
        after = filled_until is None or date_obj > filled_until

        def remove_all(reason):
            note = None
            if reason == 'cancelled':
                note = f"השיעור בוטל לפי כותרת העמודה בשיבוץ ('{st['cancel']}') אך רשום בדרוש תיקון"
            elif reason == 'empty':
                note = 'העמודה של המתרגל בשיבוץ ריקה ביום הזה'
            for r in roster:
                dn = r['name']
                r['gap'] = GAP_NOT_IN_SYS if d_sts[dn] == 'לא מתעדכן' else GAP_REMOVE
                d = {'tutor': full, 'date': date_obj, 'time': t, 'type': r['gap'],
                     'student': dn, 'attendance': None, 'subject': subj,
                     'location': st.get('loc') if reason else None}
                if note:
                    d['lesson_note'] = note
                differences.append(d)
            ledger('only_darush', date_obj, canon, full, t, subj,
                   st.get('loc') if reason else None, roster, reason=reason,
                   header=st.get('cancel') or st.get('header'))

        def skip(reason):
            ledger('not_compared', date_obj, canon, full, t, subj, st.get('loc'), roster,
                   reason=reason, side='darush', header=st.get('cancel') or st.get('header'))
            day_item(reason, date_obj, canon, subj, t, st)

        if cancelled:
            remove_all('cancelled') if POLICY['cancelled_column'] == 'remove' else skip('cancelled')
        elif (date_obj, canon) in unplaced_days:
            skip('timeless')
        elif first_of(canon) in namesakes and (date_obj, first_of(canon)) in ambiguous_days:
            skip('ambiguous')
        elif after and not st.get('live'):
            # Only while the tutor has written nothing for that day. Once their column
            # holds lessons for it, the schedule does cover the day for them, and a
            # lesson of theirs that is missing from it is a gap like on any other day.
            skip('after_schedule')
        elif st.get('empty'):
            remove_all('empty') if POLICY['empty_past_column'] == 'remove' else skip('empty')
        elif date_obj not in yitzua_sheet_dates:
            # ייצוא שיטס has no column for this date at all (a week whose sheet is
            # missing, or a single day the sheet skips). Listing every student as
            # 'להסיר' would be wrong and would flood the report — but saying nothing
            # (the old behaviour) hides real lessons.
            skip('no_sheet')
        else:
            remove_all(None)

    by_reason = Counter(sx['reason'] for sx in sessions
                        if sx['status'] == 'not_compared' and sx['in_darush'])
    if by_reason['no_sheet']:
        dates = sorted({sx['date'] for sx in sessions if sx['reason'] == 'no_sheet'})
        notice('data', "ייצוא שיטס: אין עמודות לתאריכים שקיימים בדרוש תיקון — "
                       + ', '.join(d.strftime('%d.%m.%Y') for d in dates)
                       + f". {by_reason['no_sheet']} שיעורים לא הושוו "
                         "(מסומנים בדוח אצל כל מתרגל).")
    if by_reason['after_schedule']:
        n = by_reason['after_schedule']
        if filled_until is not None:
            notice('after_schedule',
                   f"{n} שיעורים בדרוש תיקון בתאריכים שהשיבוץ עוד לא מכסה (אחרי "
                   f"{filled_until.strftime('%d.%m.%Y')}, היום האחרון שסומנה בו נוכחות בשיבוץ) "
                   f"לא הושוו.",
                   level='info')
        else:
            notice('after_schedule',
                   f"{n} שיעורים בדרוש תיקון לא הושוו: בשיבוץ לא מולא אף שיעור בתקופה שנבדקה.",
                   level='info')
    darush_real = sum(1 for sx in sessions if sx['in_darush'] and sx['status'] != 'ignored')
    not_compared_d = sum(by_reason.values())
    if darush_real and not_compared_d * 2 > darush_real:
        until = (f" היום האחרון שסומנה בו נוכחות בשיבוץ הוא {filled_until.strftime('%d.%m.%Y')}."
                 if filled_until is not None else " בשיבוץ לא מולא אף שיעור בתקופה שנבדקה.")
        notice('coverage',
               f"קובץ השיבוץ מכסה רק חלק מהתקופה: {not_compared_d} מתוך {darush_real} השיעורים "
               f"בדרוש תיקון לא הושוו.{until} אם התקופה כבר הסתיימה, ייתכן שנבחר קובץ שיבוץ ישן — "
               f"כדאי לוודא שזה הקובץ העדכני.")

    # ── Columns shared by two tutors ──
    for col in columns:
        if not col['shared']:
            continue
        day = col['date']
        per = Counter(sx['canon'] for sx in sessions
                      if sx['date'] == day and sx['header'] == col['raw'] and sx['in_yitzua'])
        parts = []
        for first in col['shared']:
            mine = [c for c in col['cands'] if first_of(c) == first] or [first]
            n = sum(per[c] for c in mine)
            in_darush = any(k[0] == day and k[1] in mine for k in darush)
            name = tutor_full_map.get(mine[0], first) if len(mine) == 1 else first
            parts.append((name, n, in_darush))
        text = (f"ייצוא שיטס: העמודה '{col['raw']}' בתאריך {day.strftime('%d.%m.%Y')} משותפת ל"
                + ' ול'.join(p[0] for p in parts) + ". ")
        if POLICY['shared_column'] == 'first':
            text += f"כל השיעורים שבה שויכו ל{parts[0][0]}, הראשון/ה בכותרת."
        else:
            text += ("השיעורים שויכו לפי מי שרשום עליהם בדרוש תיקון: "
                     + ', '.join(f"{p[0]} — {p[1]}" for p in parts) + ".")
        missing = [p[0] for p in parts if not p[2]]
        if missing:
            text += (f" ל{' ול'.join(missing)} אין אף שיעור בדרוש תיקון ביום הזה — "
                     f"אם לימד/ה, השיעור חסר במערכת.")
        target = next((c for c in col['cands'] if tutor_full_map.get(c) in missing), None)
        notice('shared_column', text, tutor=tutor_full_map.get(target) if target else None,
               canon=target)

    # ── Roster notices ──
    darush_lessons = Counter(k[1] for k in darush)
    yitzua_session_count = Counter(sx['canon'] for sx in sessions if sx['in_yitzua'])
    for canon in sorted(tutor_full_map):
        status = tutor_status(canon)
        if status == 'active':
            continue
        full = tutor_full_map[canon]
        where_l = []
        if darush_lessons[canon]:
            where_l.append(f"{darush_lessons[canon]} שיעורים בדרוש תיקון")
        if yitzua_session_count[canon]:
            where_l.append(f"{yitzua_session_count[canon]} שיעורים בייצוא שיטס")
        where_s = ' ו-'.join(where_l) if where_l else 'ללא שיעורים'
        if status == 'former':
            notice('former_tutor',
                   f"{full} הוסר/ה מרשימת המתרגלים אך עדיין מופיע/ה בקבצים ({where_s}). "
                   f"השיעורים נבדקו ומופיעים בדוח — יש לוודא שהם אכן צריכים להיות רשומים.",
                   tutor=full, canon=canon)
        else:
            notice('unknown_tutor',
                   f"{full} אינו/ה ברשימת המתרגלים ({where_s}). השיעורים נבדקו; המקצוע נקבע "
                   f"לפי תווית השיעור או כברירת מחדל ({tutor_subject(canon, None)}). "
                   f"יש להוסיף את השם לרשימת המתרגלים.",
                   tutor=full, canon=canon)
    if win_lo is not None:
        seen = {first_of(c) for c in tutor_full_map} | {first_of(c) for c in yitzua_canons_seen}
        absent = sorted((MATH_TUTORS | ENG_TUTORS) - seen)
        if absent:
            notice('absent_tutors',
                   "מתרגלים ברשימה שלא נמצאו באף אחד מהקבצים בתקופה שנבדקה: "
                   + ', '.join(absent) + ". אם מישהו מהם לימד — ייתכן שהשם נכתב אחרת בקבצים.",
                   level='info')

    # ── A student who was simply moved ──
    # 'להסיר' from one lesson and 'להוסיף' to another on the same day is, far more
    # often than not, one student who changed group — not two unrelated gaps. Link the
    # two (only when the pairing is unambiguous) so the report can say where they went.
    adds_by_date, rems_by_date = defaultdict(list), defaultdict(list)
    for d in differences:
        if d['type'] == GAP_ADD: adds_by_date[d['date']].append(d)
        elif d['type'] == GAP_REMOVE: rems_by_date[d['date']].append(d)
    # A name that is exactly the same wins over one that is only similar: "מאיה גפן"
    # removed at one tutor and added at another hour is a move even if, the same day,
    # another tutor had a different מאיה removed (names_match is deliberately loose
    # on same-first-name pairs, so it saw two candidates and linked nothing).
    def same_student(pool, d):
        near = [x for x in pool if names_match(x['student'], d['student'])]
        exact = [x for x in near if norm(x['student']) == norm(d['student'])]
        return exact or near
    for date_obj, rems in rems_by_date.items():
        for r in rems:
            cands = same_student([a for a in adds_by_date.get(date_obj, [])
                                  if (a['tutor'], a['time']) != (r['tutor'], r['time'])], r)
            if len(cands) != 1: continue
            a = cands[0]
            back = same_student([x for x in rems
                                 if (x['tutor'], x['time']) != (a['tutor'], a['time'])], a)
            if len(back) != 1 or back[0] is not r: continue
            r['moved_to'] = {'tutor': a['tutor'], 'time': a['time']}
            a['moved_from'] = {'tutor': r['tutor'], 'time': r['time']}

    # ── A student the schedule lists twice with one tutor on one day ──
    # Usually a copy-paste slip (the student is in one of the two lessons). Both entries
    # stay in the report as they are — this only says they may be the same slip.
    twice = defaultdict(lambda: {'times': [], 'new': False, 'name': None})
    for sx in sessions:
        if sx['status'] not in ('match', 'gaps', 'only_yitzua'): continue
        for st in sx['students']:
            if not st.get('in_yitzua'): continue
            t = twice[(sx['date'], sx['tutor'], norm(st['name']))]
            t['name'] = t['name'] or st['name']
            if sx['time'] not in t['times']: t['times'].append(sx['time'])
            t['new'] = t['new'] or not st.get('in_darush')
    for (date_obj, tutor, _), t in sorted(twice.items(), key=lambda kv: (kv[0][0], kv[0][1], kv[0][2])):
        if len(t['times']) < 2 or not t['new']: continue
        times = sorted(t['times'], key=_time_to_min)
        notice('data', f"{t['name']} מופיע/ה פעמיים בשיבוץ של {tutor} בתאריך "
                       f"{date_obj.strftime('%d.%m.%Y')} ({' ו-'.join(times)}), ולא בכל השיעורים "
                       f"האלה בדרוש תיקון. יש לבדוק אם זו כפילות בשיבוץ או שני שיעורים אמיתיים.",
               level='info', tutor=tutor)

    # ── Accounting: every lesson of each file is in exactly one status ──
    by_status = Counter(sx['status'] for sx in sessions)
    in_both = by_status['match'] + by_status['gaps']
    ign_y = sum(1 for sx in sessions if sx['status'] == 'ignored' and sx['in_yitzua'])
    ign_d = sum(1 for sx in sessions if sx['status'] == 'ignored' and sx['in_darush'])
    nc_y = sum(1 for sx in sessions if sx['status'] == 'not_compared' and sx['in_yitzua'])
    nc_d = sum(1 for sx in sessions if sx['status'] == 'not_compared' and sx['in_darush'])
    accounting = {
        'darush_lessons': len(darush),          # counted from the parsed files…
        # …for the schedule: its time slots + the groups of names that have no time
        # slot of their own (each is a lesson somebody wrote down)
        'yitzua_lessons': parsed_yitzua_lessons + extra_yitzua_lessons,
        'match': by_status['match'],            # …and from the ledger
        'gaps': by_status['gaps'],
        'only_yitzua': by_status['only_yitzua'],
        'only_darush': by_status['only_darush'],
        'not_compared': by_status['not_compared'],
        'not_compared_darush': nc_d, 'not_compared_yitzua': nc_y,
        'ignored_yitzua': ign_y, 'ignored_darush': ign_d,
        'fuzzy_time': sum(1 for sx in sessions if sx['match'] == 'fuzzy_time'),
        'fuzzy_tutor': sum(1 for sx in sessions if sx['match'] == 'fuzzy_tutor'),
        'by_names': sum(1 for sx in sessions if sx['match'] == 'by_names'),
        'reasons': {r: n for r, n in sorted(Counter(
            sx['reason'] for sx in sessions if sx['status'] == 'not_compared').items())},
        'after_schedule': by_reason['after_schedule'],
        'filled_until': filled_until.strftime('%Y-%m-%d') if filled_until else None,
        'schedule_first': min(named_dates).strftime('%Y-%m-%d') if named_dates else None,
        'schedule_last': max(named_dates).strftime('%Y-%m-%d') if named_dates else None,
        'window': ([win_lo.strftime('%Y-%m-%d'), win_hi.strftime('%Y-%m-%d')]
                   if win_lo is not None else None),
    }
    accounting['balanced'] = (
        accounting['darush_lessons'] == in_both + by_status['only_darush'] + nc_d + ign_d
        and accounting['yitzua_lessons'] == in_both + by_status['only_yitzua'] + nc_y + ign_y
        and by_status['only_yitzua'] == len(missing_darush_sessions)
    )
    if not accounting['balanced']:
        notice('accounting',
               'בדיקת המאזן נכשלה: מספר השיעורים שנקראו מהקבצים אינו שווה למספר השיעורים '
               'שקיבלו סטטוס בדוח. ייתכן ששיעור לא נבדק — יש לפנות למפתח עם שני הקבצים.')

    # ── Date range ──
    all_dates = [d['date'] for d in differences if d['date']]
    all_dates += [x['date'] for x in empty_sessions] + [x['date'] for x in missing_darush_sessions]
    if not all_dates: all_dates = all_darush_dates
    # Both sources can be empty simultaneously — a darush file with zero parseable
    # dated columns (blank file, or every header malformed/unparseable) produces zero
    # diffs AND zero all_darush_dates, regardless of wb2's contents. min()/max() on an
    # empty sequence would raise ValueError and crash the whole run; fall back to a
    # placeholder string instead of a hard crash — there is no real date range to show.
    if not all_dates:
        date_range_str = 'אין נתונים'
    else:
        date_from = min(all_dates).strftime('%d.%m.%Y')
        date_to   = max(all_dates).strftime('%d.%m.%Y')
        date_range_str = f"{date_from} — {date_to}"

    return ComparisonResult(differences, tutor_full_map, date_range_str,
                            empty_sessions, missing_darush_sessions, notices,
                            sessions, accounting)

# ═══════════════════════════════════════════════════════════════════════════════
# EXCEL BUILDER
# ═══════════════════════════════════════════════════════════════════════════════

REPORT_SUBJECTS = ('מתמטיקה', 'אנגלית')


def report_subject(subject):
    """The sheet an item belongs on. Anything that is not one of the report's sheets
    (should never happen — but a gap must never be dropped for lack of a sheet) goes to
    the default subject's sheet."""
    return subject if subject in REPORT_SUBJECTS else DEFAULT_SUBJECT


def build_note(ds):
    """The 'הערות' text for one lesson's diffs. Every gap type has a part here; an
    unrecognised type is still printed (never skipped)."""
    by = defaultdict(list)
    for d in ds: by[d['type']].append(d)
    parts = []
    def moved(d, key, word):
        m = d.get(key)
        if not m: return ''
        who = '' if m['tutor'] == d['tutor'] else f" אצל {m['tutor'].split()[0]}"
        return f" ({word} של {m['time']}{who})"
    if by[GAP_ADD]:
        parts.append('להוסיף את: ' + ', '.join(
            format_student_attendance(d['student'], d.get('attendance')) + moved(d, 'moved_from', 'עבר/ה מהשיעור')
            for d in by[GAP_ADD]))
    if by[GAP_REMOVE]:
        parts.append('להסיר את: ' + ', '.join(
            d['student'] + moved(d, 'moved_to', 'עבר/ה לשיעור') for d in by[GAP_REMOVE]))
    if by[GAP_MARK_RED]:
        parts.append('יש לסמן באדום: ' + ', '.join('🔴 ' + d['student'] for d in by[GAP_MARK_RED]))
    if by[GAP_MARK_GREEN]:
        parts.append('יש לסמן בירוק: ' + ', '.join('🟢 ' + d['student'] for d in by[GAP_MARK_GREEN]))
    if by[GAP_UNMARKED]:
        parts.append('לא סומנה נוכחות: ' + ', '.join('⬜ ' + d['student'] for d in by[GAP_UNMARKED]))
    if by[GAP_NOT_IN_SYS]:
        parts.append('להזין למערכת: ' + ', '.join('⚠️ ' + d['student'] for d in by[GAP_NOT_IN_SYS]))
    for t in by:
        if t not in ALL_GAP_TYPES:
            parts.append(f'{t}: ' + ', '.join(d['student'] for d in by[t]))
    return ' | '.join(parts)


def build_report(differences, tutor_full_map, date_range_str, output_path,
                 empty_sessions=None, missing_darush_sessions=None, notices=None):
    """Write the Excel report. Returns a dict with the number of items written per
    category. Raises RuntimeError if any gap handed in was NOT written to a sheet —
    a report that silently omits a gap is worse than no report."""
    empty_sessions = list(empty_sessions or [])
    missing_darush_sessions = list(missing_darush_sessions or [])
    notices = list(notices or [])

    def sfill(h): return PatternFill(fill_type='solid', fgColor=h)
    def fnt(bold=False, color='222222', size=10, italic=False):
        return Font(name='Arial', bold=bold, color=color, size=size, italic=italic)
    thin = Side(style='thin', color='C0C0C0')
    THIN = Border(left=thin, right=thin, top=thin, bottom=thin)
    def align(h='right', wrap=True):
        return Alignment(horizontal=h, vertical='center', wrap_text=wrap, readingOrder=2)

    def branch_fill(loc):
        h = 'FF' + BRANCH_COLORS.get(loc, BRANCH_COLORS['default'])
        return sfill(h)

    WARN_FILL = sfill('FFFFD54F')
    MISS_FILL = sfill('FFEF9A9A')
    NOTICE_FILL = sfill('FFFFE0B2')

    # ── Which tutors go on which sheet ──
    # Roster first (so a tutor with nothing to report still gets a "ללא פערים" row on
    # their own subject's sheet) — then, ALWAYS, every tutor that has an item on that
    # sheet. The second part is what guarantees no gap is lost: sheets used to list
    # tutors by roster only, so an English-labelled lesson of a tutor who was not on the
    # English roster (a new tutor, a substitute) was filtered into the English sheet's
    # data and then never drawn, because that sheet had no row for the tutor.
    all_tutors_full = set(tutor_full_map.values())
    # The name printed for a tutor: the first name — unless two tutors share it, in
    # which case each is printed in full (two rows both saying "נועה" are useless).
    _firsts = Counter(t.split()[0] for t in all_tutors_full if t.split())
    def short_name(tutor):
        first = tutor.split()[0] if tutor.split() else tutor
        return tutor if _firsts[first] > 1 and len(tutor.split()) > 1 else first
    by_subject = {s: {'diffs': [], 'empty': defaultdict(list), 'missing': defaultdict(list),
                      'tutors': set()} for s in REPORT_SUBJECTS}
    for d in differences:
        b = by_subject[report_subject(d['subject'])]
        b['diffs'].append(d); b['tutors'].add(d['tutor'])
    for es in empty_sessions:
        b = by_subject[report_subject(es['subject'])]
        b['empty'][es['tutor']].append(es); b['tutors'].add(es['tutor'])
    for mds in missing_darush_sessions:
        b = by_subject[report_subject(mds['subject'])]
        b['missing'][mds['tutor']].append(mds); b['tutors'].add(mds['tutor'])
    for t in all_tutors_full:
        first = t.split()[0]
        if first in MATH_TUTORS: by_subject['מתמטיקה']['tutors'].add(t)
        if first in ENG_TUTORS:  by_subject['אנגלית']['tutors'].add(t)
        if first not in MATH_TUTORS and first not in ENG_TUTORS:
            # not on the active roster (new / unknown / former): their default sheet
            by_subject[report_subject(tutor_subject(first, None))]['tutors'].add(t)

    tutor_notices = defaultdict(list)
    general_notices = []
    for n in notices:
        if n.get('tutor') and n['tutor'] in all_tutors_full:
            tutor_notices[n['tutor']].append(n)
        else:
            general_notices.append(n)

    written = {'diffs': 0, 'empty_sessions': 0, 'missing_darush_sessions': 0}
    notices_written = set()

    def make_sheet(wb, title, bucket):
        sheet_diffs, tutors = bucket['diffs'], sorted(bucket['tutors'])
        esm, mdsm = bucket['empty'], bucket['missing']
        ws = wb.create_sheet(title=title)
        ws.sheet_view.rightToLeft = True
        for col, w in zip(range(1, 8), [3, 14, 3, 16, 56, 10, 14]):
            ws.column_dimensions[get_column_letter(col)].width = w

        # Row 1: date range title
        ws.row_dimensions[1].height = 32
        c = ws.cell(1, 2, f'דוח פערים — {title} | {date_range_str}')
        c.font = Font(name=MAIN_FONT, bold=True, size=20, color='FFFFFF')
        c.fill = sfill('FF1A3C5E')
        c.alignment = align('right', False)
        ws.merge_cells('B1:G1')

        # Row 2: subject + tutors (felix007, auto-size to prevent overflow, wrap)
        shorts = sorted(short_name(t) for t in tutors)
        tutors_text = 'מדריכים שנבדקו: ' + ', '.join(shorts) + '.'
        sz_b, sz_dg, row2_h = calc_header_font_size(title, tutors_text)
        ws.row_dimensions[2].height = row2_h

        c = ws.cell(2, 2, title)
        c.font = Font(name=MAIN_FONT, bold=True, size=sz_b, color=HEADER_COLOR)
        c.fill = sfill('FFF5F5F5')
        # shrink_to_fit forces Excel to auto-reduce font size until text fits in B2 — no overflow ever
        c.alignment = Alignment(horizontal='center', vertical='center',
                                wrap_text=False, shrink_to_fit=True, readingOrder=2)

        c = ws.cell(2, 4, tutors_text)
        c.font = Font(name=MAIN_FONT, bold=True, size=sz_dg, color=HEADER_COLOR)
        c.fill = sfill('FFF5F5F5')
        c.alignment = Alignment(horizontal='right', vertical='center', wrap_text=True, readingOrder=2)
        ws.merge_cells('D2:G2')

        # Row 3: column headers
        ws.row_dimensions[3].height = 20
        for col, txt in [(4, 'סניף'), (5, 'הערות'), (6, 'תאריך'), (7, 'שם')]:
            c = ws.cell(3, col, txt)
            c.font = fnt(True, '1A3C5E', 10)
            c.fill = sfill('FFE8EEF4')
            c.alignment = align('center', False)
            c.border = THIN

        # A long list that is scrolled and printed: the title and the column headers
        # stay in view, and a printout is one page wide with the headers on every page.
        ws.freeze_panes = 'A4'
        ws.print_title_rows = '1:3'
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

        td = defaultdict(list)
        for d in sheet_diffs: td[d['tutor']].append(d)

        state = {'row': 4}

        def write_row(loc_text, note_text, date_text, name_text, fill, color=None, height=None):
            """One table row (cols D–G). color=None → the regular gap-row fonts."""
            row = state['row']
            ws.row_dimensions[row].height = height or note_row_height(note_text)
            c = ws.cell(row, 4, loc_text)
            c.fill = fill; c.border = THIN
            c.alignment = align('center', False)
            c.font = fnt(bold=True, color=color or '333333', size=9)

            c = ws.cell(row, 5, note_text)
            c.fill = fill; c.border = THIN
            c.alignment = Alignment(horizontal='right', vertical='center', wrap_text=True, readingOrder=2)
            c.font = fnt(bold=bool(color), color=color or '222222', size=10)

            c = ws.cell(row, 6, date_text)
            c.fill = fill; c.border = THIN
            c.alignment = align('center', False)
            c.font = fnt(True, color) if color else fnt(True)

            c = ws.cell(row, 7, name_text)
            c.font = fnt(True, '1A3C5E') if name_text else fnt()
            c.fill = fill; c.border = THIN
            c.alignment = align('right', False)
            state['row'] += 1

        data_start = 4
        for ti, tutor in enumerate(sorted(tutors, key=lambda x: x.split()[0])):
            diffs = td.get(tutor, [])
            by_dt = defaultdict(list)
            for d in diffs: by_dt[(d['date'], d['time'])].append(d)
            es_list  = sorted(esm.get(tutor, []),  key=lambda x: x['date'])
            mds_list = sorted(mdsm.get(tutor, []), key=lambda x: (x['date'], x['time']))
            tn_list  = tutor_notices.get(tutor, [])
            alt = sfill('FFF7FBFF') if ti % 2 == 0 else sfill('FFFFFFFF')
            first = tutor.split()[0]

            if not by_dt and not es_list and not mds_list and not tn_list:
                row = state['row']
                ws.row_dimensions[row].height = 18
                for col, (txt, ah) in [(4, ('~', 'center')), (5, ('ללא פערים', 'right')), (6, ('~', 'center'))]:
                    c = ws.cell(row, col, txt)
                    c.font = fnt(color='AAAAAA', italic=True); c.fill = alt; c.border = THIN
                    c.alignment = align(ah, False)
                c = ws.cell(row, 7, short_name(tutor))
                c.font = fnt(True, '1A3C5E'); c.fill = alt; c.border = THIN
                c.alignment = align('right', False)
                state['row'] += 1
                continue

            name_pending = [short_name(tutor)]
            def name():
                return name_pending.pop() if name_pending else ''

            for n in tn_list:
                write_row('⚠️', n['text'], '~', name(), NOTICE_FILL, color='8A4B00')
                notices_written.add(id(n))

            for (date, t), ds in sorted(by_dt.items()):
                dt_other = next((d['darush_time'] for d in ds if d.get('darush_time')), None)
                when = (t or 'ללא שעה') + (f" (בדרוש תיקון: {dt_other})" if dt_other else '')
                why = next((d['lesson_note'] for d in ds if d.get('lesson_note')), None)
                note_text = f"בשיעור של {when} - " + (f"{why} — " if why else '') + build_note(ds)
                loc = next((d['location'] for d in ds if d['location']), None)
                write_row(loc or '—', note_text, date.strftime('%d.%m'), name(), branch_fill(loc))
                written['diffs'] += len(ds)

            for mds in mds_list:
                write_row(mds['location'] or '—', warning_text(mds), mds['date'].strftime('%d.%m'),
                          name(), MISS_FILL, color='B71C1C')
                written['missing_darush_sessions'] += 1

            for es in es_list:
                write_row(es['location'] or '—', warning_text(es), es['date'].strftime('%d.%m'),
                          name(), WARN_FILL, color='5D4037')
                written['empty_sessions'] += 1

        # General notices (not tied to one tutor on this sheet) — under the table
        for n in general_notices:
            info = n.get('level') == 'info'
            write_row('כללי ℹ️' if info else 'כללי ⚠️', n['text'], '~', '',
                      NOTICE_FILL, color='555555' if info else '8A4B00')
            notices_written.add(id(n))

        row = state['row']
        row += 2
        c = ws.cell(row, 4, 'פערים קודמים שטרם נסגרו')
        c.font = fnt(True, '888888', 9, True); c.fill = sfill('FFF5F5F5')
        ws.merge_cells(f'D{row}:G{row}')

        # The colour key of the branches. It used to run down column B from the first
        # data row, so every row of the table had some branch's name beside it — "אלתרמן"
        # next to a lesson in צור יצחק. It is a legend of the colours in column D, and now
        # looks like one: under the table, with a title, never beside a data row.
        row += 2
        c = ws.cell(row, 4, 'מקרא: צבע השורה לפי סניף')
        c.font = fnt(True, '888888', 9); c.alignment = align('center', False)
        for branch in BRANCHES_ORDER:
            row += 1
            c = ws.cell(row, 4, branch)
            c.fill = branch_fill(branch); c.font = fnt(True, '333333', 9)
            c.alignment = align('center', False); c.border = THIN
            ws.row_dimensions[row].height = 18

    wb = Workbook(); wb.remove(wb.active)
    for subj in REPORT_SUBJECTS:
        make_sheet(wb, subj, by_subject[subj])

    # ── Coverage check: everything handed in must have been written ──
    expected = {'diffs': len(differences), 'empty_sessions': len(empty_sessions),
                'missing_darush_sessions': len(missing_darush_sessions)}
    if written != expected or len(notices_written) != len(notices):
        raise RuntimeError(
            'שגיאה פנימית בבניית הדוח: לא כל הפערים נכתבו לדוח '
            f'(נכתבו {written}, {len(notices_written)} התראות; '
            f'צפוי {expected}, {len(notices)} התראות). הדוח לא נשמר.')

    wb.save(output_path)
    math_n = len(by_subject['מתמטיקה']['diffs']); eng_n = len(by_subject['אנגלית']['diffs'])
    print(f"Saved: {output_path}")
    print(f"Math: {math_n} | English: {eng_n} | Range: {date_range_str}")
    written['notices'] = len(notices_written)
    return written


# ═══════════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ═══════════════════════════════════════════════════════════════════════════════

def fix_xlsx(src, dst):
    """Fix malformed hex RGB values in xl/styles.xml (e.g. rgb="FF#RRGGBB" → rgb="FFRRGGBB")."""
    import zipfile as _zf
    with _zf.ZipFile(src, 'r') as z:
        data = {name: z.read(name) for name in z.namelist()}
    if 'xl/styles.xml' in data:
        content = data['xl/styles.xml'].decode('utf-8')
        content = re.sub(r'rgb="FF#([0-9A-Fa-f]{6})"', r'rgb="FF\1"', content)
        data['xl/styles.xml'] = content.encode('utf-8')
    with _zf.ZipFile(dst, 'w', _zf.ZIP_DEFLATED) as z:
        for name, c in data.items():
            z.writestr(name, c)


if __name__ == '__main__':
    from openpyxl import load_workbook
    fix_xlsx('/mnt/user-data/uploads/תוכנית-כיתה-2026-05-01-to-2026-05-31__1_.xlsx', '/tmp/d.xlsx')
    fix_xlsx('/mnt/user-data/uploads/שיבוץ_תלמידים_לשיעורים_-_לב_השרון__23_.xlsx', '/tmp/y.xlsx')
    wb1 = load_workbook('/tmp/d.xlsx')
    wb2 = load_workbook('/tmp/y.xlsx')
    res = compare(wb1, wb2)
    diffs, tfm, drange, empty_sessions, missing_darush = res.as_tuple()

    # Filter to requested date range: 01/05/2026 — 29/05/2026
    from datetime import datetime
    start = datetime(2026, 5, 1)
    end   = datetime(2026, 5, 29)
    diffs           = [d for d in diffs           if start <= d['date'] <= end]
    empty_sessions  = [e for e in empty_sessions  if start <= e['date'] <= end]
    missing_darush  = [m for m in missing_darush  if start <= m['date'] <= end]
    drange = f"{start.strftime('%d.%m.%Y')} — {end.strftime('%d.%m.%Y')}"
    print(f"Total: {len(diffs)} | {Counter(d['type'] for d in diffs)}")
    build_report(diffs, tfm, drange, '/mnt/user-data/outputs/דוח_פערים_מתרגלים.xlsx',
                 empty_sessions, missing_darush, res.notices)
