"""
Tutor Schedule Diff — build report
Usage: called with wb1 (דרוש תיקון), wb2 (ייצוא שיטס) already loaded and fixed.
All config is discovered dynamically from the files themselves.
"""

import difflib, re, math
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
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
# ⚠️ KNOWN LIMITATION: these words are stripped from EVERY name, unconditionally.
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
}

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

def norm(n):
    if not n: return ''
    return re.sub(r'\s+', ' ', re.sub(r"['\u05f3\u2019\u05f4\"]", '', str(n))).strip()

def clean_student_name(raw):
    """Extract core student name, stripping grades, dates, notes, location suffixes.
    Examples:
      'עומר פילוס עד 10.5 (לבנתיים)' → 'עומר פילוס'
      'מורן אשר 21.1 ח הדר עם'        → 'מורן אשר'
      'שליו פרידלנדר-ח'               → 'שליו פרידלנדר'
    To extend: add noise words to NOISE_WORDS above."""
    if not raw: return ''
    s = str(raw).strip()
    s = s.replace('?', '').strip()
    s = re.sub(r'\([^)]*\)', '', s).strip()           # remove (notes)
    s = re.sub(r'[״׳]', '', s).strip()                  # remove Hebrew geresh
    s = re.sub(r'-([א-ת]{1,2})(?=\s|$)', r' \1', s)  # "פרידלנדר-ח" → "פרידלנדר ח"
    words = s.split()
    name_words = []
    for word in words:
        w = word.strip("'-,.")
        if not w: continue
        if w in HEBREW_GRADES: break
        if re.search(r'\d', w): break
        if w in NOISE_WORDS: break
        if len(w) > 12 and len(name_words) >= 2: break
        name_words.append(word)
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
    v = str(val).strip().replace(';', ':')  # normalize semicolons (common typo)
    # Pure time formats
    if re.match(r'^\d{1,2}:\d{2}(:\d{2})?(\s*[-–]\s*\d{1,2}:\d{2})?$', v): return True
    # Any cell with HH:MM + short annotation (subject, location, note, anything)
    if re.search(r'\d{1,2}:\d{2}', v) and len(v) <= 25:
        return True
    return False

def xtime(val):
    if isinstance(val, dt_time): return f"{val.hour:02d}:{val.minute:02d}"
    m = re.search(r'(\d{1,2})[;:](\d{2})', str(val))
    return f"{int(m.group(1)):02d}:{m.group(2)}" if m else ''

def detect_subject_label(val):
    """Return subject name if val contains a subject keyword, else None."""
    v = str(val)
    for subj, keywords in SUBJECT_KEYWORDS.items():
        if any(k in v for k in keywords): return subj
    return None

def parse_date_flexible(s, year=None):
    """Parse date from many formats. Year-agnostic: infers from context or defaults to current year."""
    s = str(s).strip()
    # Full date: 10/05/2026 or 10.05.2026
    m = re.search(r'(\d{1,2})[./](\d{1,2})[./](\d{4})', s)
    if m: return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    # Short date: 10.05 — caller must supply the year
    m = re.search(r'(\d{1,2})\.(\d{1,2})', s)
    if m:
        day, month = int(m.group(1)), int(m.group(2))
        yr = year or datetime.now().year
        return datetime(yr, month, day)
    return None

_inferred_year = datetime.now().year  # read-only fallback; run_comparison uses a local copy

def infer_year_from_workbook(wb):
    """Find the most common year in the workbook's dates to avoid hardcoding 2026."""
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
                    m = re.search(r'[./](\d{4})', str(val))
                    if m: years.append(int(m.group(1)))
    if years:
        return Counter(years).most_common(1)[0][0]
    return datetime.now().year

def parse_date(s, year=None):
    # A date-formatted Excel cell (as opposed to a free-text "10.05.2026" cell) is
    # handed to us by openpyxl as an actual datetime object, not a string. Without this
    # check, str(s) renders as ISO "2026-05-10 00:00:00" (dashes, year-first), which
    # never matches either regex below — the whole date-block would be silently
    # skipped as unparseable, discarding all of its tutors/sessions/students with no
    # error and no visible symptom other than a suspiciously-empty report.
    if isinstance(s, datetime):
        return datetime(s.year, s.month, s.day)
    s = str(s).strip()
    m = re.search(r'(\d{1,2})[./](\d{1,2})[./](\d{4})', s)
    if m: return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    m = re.search(r'(\d{1,2})\.(\d{1,2})', s)
    if m:
        yr = year or _inferred_year
        return datetime(yr, int(m.group(2)), int(m.group(1)))
    return None

def names_match(a, b):
    """Fuzzy name matching. Uses SequenceMatcher — never character-set overlap."""
    def clean(n):
        n = re.sub(r"['\u05f3\u2019\u05f4\"\-\(\)\[\]]", '', str(n))
        n = re.sub(r'\s+[חטיכזאבדה]\d*$', '', n.strip())
        return re.sub(r'\s+', ' ', n).strip()
    ac, bc = clean(a), clean(b)
    if not ac or not bc: return False
    if ac == bc: return True
    an, bn = ac.replace(' ', ''), bc.replace(' ', '')
    if an == bn: return True
    aw, bw = ac.split(), bc.split()
    # Same first name → lower threshold (handles last-name typos)
    if aw and bw and aw[0] == bw[0]:
        return difflib.SequenceMatcher(None, an, bn).ratio() >= 0.70
    return difflib.SequenceMatcher(None, an, bn).ratio() >= 0.85

def tutor_canon(raw):
    """Extract canonical first name from raw tutor+location string."""
    m = re.search(r'מחליפ[הת]?\s+את\s+([\u05d0-\u05ea]+)', str(raw))
    if m: return m.group(1)
    first = re.split(r'[-–\n]', str(raw))[0].strip()
    first = re.sub(r'\s+ו[\u05d0-\u05ea]+.*', '', first).strip()
    return first.split()[0] if first.split() else first

# The whole phrase is consumed — including the feminine "נכנסת" and a trailing
# "למערכת"/"במערכת" — because the student's name is taken to be the LONGEST piece left
# after removing it: a leftover "ת למערכת" is longer than a short name such as "מאיה כץ"
# and used to be reported as the student.
_NOT_IN_SYS_RE = re.compile(
    r'לא\s+(?:נכנס(?:ה|ת)?|מתעדכנ?ן?(?:ת)?|הצלחתי\s+להכניס)(?:\s+(?:אות[וה]\s+)?[לב]?מערכת)?',
    re.UNICODE,
)

def parse_slots(ws, col, start_row, first_time='', first_subject=None, strip_sys_note=False,
                orphans=None):
    """Parse a column into time slots. Returns {time: {'students': set, 'subject': str|None}}.
    strip_sys_note=True: used for yitzua — strip 'לא נכנס למערכת' notes and treat as regular students.
    orphans: optional list — names that appear BEFORE any time marker (so they cannot be
    attached to a lesson) are appended to it instead of vanishing without a trace; the
    caller turns them into a visible notice."""
    current_t = first_time
    current_s = first_subject
    slots = {}
    for row in range(start_row, ws.max_row + 1):
        cell = ws.cell(row, col)
        if cell.value is None: continue
        val = cell.value
        vs = str(val).strip()
        if not vs: continue
        if is_time_marker(val):
            t = xtime(val)
            if t:
                current_t = t
                lbl = detect_subject_label(vs)
                if lbl: current_s = lbl  # subject propagates to subsequent rows
        else:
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
                if extracted and len(extracted) <= 50 and current_t:
                    if current_t not in slots:
                        slots[current_t] = {'students': {}, 'subject': current_s}
                    if strip_sys_note:
                        # yitzua: ignore the note, treat as a regular student so the
                        # normal comparison can report them as 'להוסיף' if missing from darush
                        slots[current_t]['students'][extracted] = cell_attendance(cell)
                    else:
                        # darush: flag explicitly so the diff shows 'להזין למערכת'
                        slots[current_t]['students'][extracted] = 'לא מתעדכן'
                continue
            if len(vs) > 50: continue
            name = clean_student_name(vs)
            # Skip: strikethrough text — student notified absence in advance
            if cell.font and getattr(cell.font, 'strike', False):
                continue
            if not name:  # empty after cleaning
                continue
            if not current_t:  # no time marker seen yet in this column
                if orphans is not None and not is_junk(name):
                    orphans.append(name)
                continue
            if current_t not in slots:
                slots[current_t] = {'students': {}, 'subject': current_s}
            slots[current_t]['students'][name] = cell_attendance(cell)
    return slots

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
    if tutor_first in MATH_TUTORS or tutor_first in ENG_TUTORS: return 'active'
    if tutor_first in FORMER_TUTORS: return 'former'
    return 'unknown'

def tutor_subject(tutor_first, slot_lbl):
    """Determine subject. Slot label always wins over fallback map."""
    if slot_lbl: return slot_lbl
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
    """'empty' | 'no_sheet' | 'missing_darush' for an empty_sessions /
    missing_darush_sessions entry (tolerates entries built before 'kind' existed)."""
    if item.get('kind'):
        return item['kind']
    return 'empty' if 'count' in item else 'missing_darush'


def format_student_attendance(name, attendance):
    """'דני לוי 🟢' / 'דני לוי 🔴' / 'דני לוי ⬜יש לסמן'."""
    icon = {'הגיע': '🟢', 'לא הגיע': '🔴', 'לא סומן': '⬜'}.get(attendance, '')
    if attendance == 'לא סומן':
        return f"{name} {icon}יש לסמן"
    return f"{name} {icon}" if icon else name


def warning_text(item):
    """The one-line Hebrew description of an empty_sessions / missing_darush_sessions
    entry — shared by the Excel report and the app so the two can never disagree."""
    kind = warning_kind(item)
    if kind == 'missing_darush':
        text = f"שיעור חסר בדרוש תיקון — שיעור של {item['time']} קיים בייצוא שיטס בלבד"
        students = item.get('students') or {}
        if students:
            text += ' | תלמידים: ' + ', '.join(
                format_student_attendance(n, a) for n, a in students.items())
        return text
    cnt = item['count']
    word = 'שיעור' if cnt == 1 else 'שיעורים'
    if kind == 'no_sheet':
        times = ', '.join(item.get('times') or [])
        tail = f" (שעות: {times})" if times else ''
        return (f"אין עמודה בייצוא שיטס לתאריך זה — {cnt} {word} בדרוש תיקון"
                f"{tail} לא הושוו. יש לבדוק.")
    return f"ייצוא שיטס ריק — יש {cnt} {word} בדרוש תיקון. יש למלא בייצוא."


def run_comparison(wb1, wb2, date_range=None):
    """Run full comparison.
    Returns (differences, tutor_full_map, date_range_str, empty_sessions, missing_darush_sessions).
    Thin wrapper around compare() — use compare() to also get the notices.
    Raises ValueError if the darush file has two different tutors sharing one first name
    (see the tutor_full_map collision check below) — callers should surface this to the user."""
    return compare(wb1, wb2, date_range).as_tuple()


def compare(wb1, wb2, date_range=None):
    """Compare דרוש תיקון (wb1) with ייצוא שיטס (wb2). Returns a ComparisonResult.

    date_range: optional (start, end) — the period being checked (the app's date filter,
    or the range in the דרוש תיקון file name). It only ever WIDENS the comparison window
    beyond the first/last date found in דרוש תיקון; filtering the result down to a range
    is the caller's job.

    The invariant this function is built around — because the report drives tutor pay:
      every lesson that is in one file and not in the other ends up in exactly one of
      differences / empty_sessions / missing_darush_sessions. Nothing is dropped quietly;
      whatever cannot be compared is reported as such.
    """
    # Local — never written to the module-level global, safe under concurrent Worker threads
    year = infer_year_from_workbook(wb1) or infer_year_from_workbook(wb2) or datetime.now().year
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
            t1 = tf.split()[0]
            # Two DIFFERENT tutors sharing the same first name would otherwise silently
            # merge into one tutor_full_map entry (and their sessions/students would be
            # keyed identically downstream, corrupting both). Fail loudly instead — this
            # is cheap to detect here and safe: app.py's Worker already surfaces any
            # exception raised by run_comparison to the user via its error UI.
            if t1 in tutor_full_map and tutor_full_map[t1] != tf:
                raise ValueError(
                    f"שני מתרגלים שונים בקובץ 'דרוש תיקון' חולקים את אותו שם פרטי: "
                    f"'{tutor_full_map[t1]}' ו-'{tf}'. "
                    f"יש לשנות את אחד השמות בקובץ כך שיהיה ניתן להבחין ביניהם."
                )
            tutor_full_map[t1] = tf
            r4 = ws1.cell(4, col).value
            ft = xtime(r4) if r4 else ''
            fsubj = detect_subject_label(str(r4)) if r4 else None
            orphans = []
            for t, sd in parse_slots(ws1, col, 5, ft, fsubj, orphans=orphans).items():
                key = (date_obj, t1, t)
                if key not in darush: darush[key] = {}
                darush[key].update(sd['students'])  # {name: attendance}
                if sd.get('subject') and not darush_subject.get(key):
                    darush_subject[key] = sd['subject']
            if orphans:
                notice('data', f"דרוש תיקון: בעמודה של {tf} בתאריך "
                               f"{date_obj.strftime('%d.%m.%Y')} יש שמות ללא שעת שיעור — "
                               f"לא נבדקו: {', '.join(orphans)}.", tutor=tf, canon=t1)

    # Only the active sheet of דרוש תיקון is compared. If another sheet also looks like
    # a schedule, its lessons are NOT in this report — the user has to know that.
    for other in wb1.worksheets:
        if other is ws1: continue
        if any(parse_date(c.value, year) for c in next(other.iter_rows(min_row=1, max_row=1), ())
               if c.value):
            notice('data', f"דרוש תיקון: הגיליון '{other.title}' נראה גם הוא כתוכנית שיעורים "
                           f"אך לא נבדק — נבדק רק הגיליון '{ws1.title}'.")

    darush_tutor_dates = set((k[0], k[1]) for k in darush)
    darush_session_count = Counter((k[0], k[1]) for k in darush)
    # Tutors that are definitely a specific person: everyone in דרוש תיקון + the active
    # roster. Frozen here, BEFORE tutors that exist only in ייצוא שיטס are registered.
    known_canons = set(tutor_full_map) | MATH_TUTORS | ENG_TUTORS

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

    # ── Parse ייצוא שיטס ──
    yitzua = []
    empty_sessions = []
    empty_seen = set()   # (date, canon) already reported — a tutor can span several
                          # columns for the same date; report the empty-day warning once
    yitzua_sheet_dates = set()   # all dates covered by any yitzua sheet header
    yitzua_canons_seen = set()   # tutors with a column inside the window
    for sn in wb2.sheetnames:
        ws = wb2[sn]
        day_cols = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(1, c).value
            if v and 'יום' in str(v): day_cols[c] = str(v)
        bad_headers = set()
        for c, v in day_cols.items():
            d = parse_date(v, year)
            if d: yitzua_sheet_dates.add(d)
            else: bad_headers.add(c)
        for col in range(1, ws.max_column + 1):
            raw = str(ws.cell(2, col).value or '').strip()
            if not raw: continue
            canon = tutor_canon(raw)
            if not canon or canon in IGNORED_COLUMN_HEADERS: continue
            loc = extract_location(raw)
            hc, dl = next(((c, v) for c, v in sorted(day_cols.items(), reverse=True) if col >= c),
                          (None, ''))
            date_obj = parse_date(dl, year)
            if not date_obj:
                if hc in bad_headers:
                    bad_headers.discard(hc)   # one notice per unreadable header
                    notice('data', f"ייצוא שיטס: בגיליון '{sn}' כותרת היום '{dl.strip()}' "
                                   f"אינה כוללת תאריך מזוהה — העמודות שתחתיה לא נבדקו.")
                continue
            if not in_window(date_obj): continue
            yitzua_canons_seen.add(canon)
            r3 = ws.cell(3, col).value
            if r3 and isinstance(r3, str) and re.search(r'[א-ת]{2,}', r3) and not re.search(r'\d+:\d+', r3):
                ft = ''; fs = detect_subject_label(r3)
            else:
                ft = xtime(r3) if r3 else ''
                fs = detect_subject_label(str(r3)) if r3 else None
            col_had_students = False
            orphans = []
            for t, sd in parse_slots(ws, col, 4, ft, fs, strip_sys_note=True,
                                     orphans=orphans).items():
                if sd['students']:
                    col_had_students = True
                    subj = tutor_subject(canon, sd['subject'])
                    full = tutor_full_map.get(canon, canon)
                    yitzua.append({'date': date_obj, 'canon': canon, 'tutor': full,
                                   'time': t, 'students': sd['students'],
                                   'subject': subj, 'location': loc})
            # Names above the first time marker can't be tied to a lesson. Only worth a
            # notice for a column that clearly belongs to a real tutor (otherwise every
            # free-text side column would produce one).
            if orphans and canon in known_canons:
                notice('data', f"ייצוא שיטס: בעמודה של {tutor_full_map.get(canon, canon)} בתאריך "
                               f"{date_obj.strftime('%d.%m.%Y')} יש שמות ללא שעת שיעור — "
                               f"לא נבדקו: {', '.join(orphans)}.",
                       tutor=tutor_full_map.get(canon), canon=canon)
            if not col_had_students and (date_obj, canon) in darush_tutor_dates:
                # A tutor can have several columns for the same date (e.g. several
                # groups); if more than one of them is empty, report the warning once
                # per (date, canon) — the count already aggregates ALL darush sessions
                # for that day, so a second identical row would just be a duplicate.
                if (date_obj, canon) not in empty_seen:
                    empty_seen.add((date_obj, canon))
                    full = tutor_full_map.get(canon, canon)
                    empty_sessions.append({'kind': 'empty',
                                           'date': date_obj, 'canon': canon, 'tutor': full,
                                           'subject': tutor_subject(canon, None), 'location': loc,
                                           'count': darush_session_count[(date_obj, canon)]})

    # ── Merge yitzua sessions that share the same (date, canon, time) ──
    # Mirrors the darush-side merge above (darush[key].update(...)). Without this, if
    # the same tutor has two columns for the same date+time (e.g. two parallel groups),
    # each would be diffed independently against the FULL darush roster below, producing
    # false 'להסיר' gaps for students who are actually present in the sibling column.
    _yitzua_merged = {}
    _yitzua_order = []
    for sy in yitzua:
        mkey = (sy['date'], sy['canon'], sy['time'])
        if mkey not in _yitzua_merged:
            merged = dict(sy)
            merged['students'] = dict(sy['students'])
            _yitzua_merged[mkey] = merged
            _yitzua_order.append(mkey)
        else:
            _yitzua_merged[mkey]['students'].update(sy['students'])
            if not _yitzua_merged[mkey].get('location') and sy.get('location'):
                _yitzua_merged[mkey]['location'] = sy['location']
    yitzua = [_yitzua_merged[k] for k in _yitzua_order]
    yitzua_session_count = Counter(sy['canon'] for sy in yitzua)

    # ── Compare ──
    # Resolved in TWO passes so that an exact (date, canon, time) match for one yitzua
    # session can never be "stolen" by a fuzzy match computed for a different session:
    #   Pass 1 — claim every exact match first (unambiguous, highest priority).
    #   Pass 2 — for whatever remains, try fuzzy tutor-name (same exact time) then fuzzy
    #            time (±30 min, same canon), only against darush keys NOT already
    #            claimed by pass 1 or by an earlier session in this pass.
    #   Pass 3 — do the actual student-roster diffing, in original yitzua order (keeps
    #            output order stable/deterministic).
    differences = []
    missing_darush_sessions = []
    processed_darush_keys = set()
    resolved_key = [None] * len(yitzua)
    resolved_how = [None] * len(yitzua)    # 'exact' | 'fuzzy_tutor' | 'fuzzy_time'
    sessions = []                          # the ledger — see ComparisonResult

    def ledger(status, date, canon, tutor, time, subject, location, students,
               match=None, darush_time=None, reason=None):
        sessions.append({'status': status, 'date': date, 'canon': canon, 'tutor': tutor,
                         'time': time, 'darush_time': darush_time, 'subject': subject,
                         'location': location, 'match': match, 'reason': reason,
                         'in_yitzua': status in ('match', 'gaps', 'only_yitzua') or reason == 'yitzua',
                         'in_darush': status in ('match', 'gaps', 'only_darush', 'not_compared')
                                      or reason == 'darush',
                         'students': students})

    def roster_one_side(sts, side):
        """Ledger roster of a lesson that exists in one file only."""
        return [{'name': n, 'darush_name': n if side == 'darush' else None,
                 'in_yitzua': side == 'yitzua', 'in_darush': side == 'darush',
                 'attendance': a if side == 'yitzua' else None,
                 'darush_attendance': a if side == 'darush' else None,
                 'name_match': None, 'gap': None}
                for n, a in sts.items() if not is_junk(n)]

    for i, sy in enumerate(yitzua):
        key = (sy['date'], sy['canon'], sy['time'])
        if key in darush:
            processed_darush_keys.add(key)
            resolved_key[i] = key
            resolved_how[i] = 'exact'

    for i, sy in enumerate(yitzua):
        if resolved_key[i] is not None:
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
            students = {n: a for n, a in sy['students'].items() if not is_junk(n)}
            if not students:
                # nothing but formula/location debris under that time — no lesson
                ledger('ignored', sy['date'], sy['canon'], sy['tutor'], sy['time'],
                       sy['subject'], sy['location'], [], reason='yitzua')
                continue
            tutor_full_map.setdefault(sy['canon'], sy['canon'])
            ledger('only_yitzua', sy['date'], sy['canon'], tutor_full_map[sy['canon']],
                   sy['time'], sy['subject'], sy['location'],
                   roster_one_side(students, 'yitzua'))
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
        resolved_key[i] = key
        resolved_how[i] = how

    for i, sy in enumerate(yitzua):
        key = resolved_key[i]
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
               roster, match=resolved_how[i], darush_time=darush_time)

    # ── Sessions in darush but absent from yitzua ──
    #   • the tutor's yitzua column for that day is empty  → already in empty_sessions
    #   • yitzua has no column at all for that date         → 'no_sheet' entry (below)
    #   • otherwise                                         → all students are "להסיר"
    empty_covered = set((es['date'], es['canon']) for es in empty_sessions)
    no_sheet = {}   # (date, canon, subject) -> [times]
    for key in darush:
        if key in processed_darush_keys:
            continue
        date_obj, canon, t = key
        d_sts = darush[key]
        full = tutor_full_map.get(canon, canon)
        if (date_obj, canon) in empty_covered:
            ledger('not_compared', date_obj, canon, full, t,
                   tutor_subject(canon, darush_subject.get(key)), None,
                   roster_one_side(d_sts, 'darush'), reason='empty')
            continue
        # Use darush's OWN subject label when the slot has one — critical for tutors who
        # teach BOTH subjects (e.g. those in both MATH_TUTORS and ENG_TUTORS): without
        # this, tutor_subject(canon, None) always falls back to DEFAULT_SUBJECT
        # ('מתמטיקה') for them, so a session that never appeared in yitzua at all (this
        # branch) would get silently misfiled onto the wrong sheet if it was actually
        # English. There's no yitzua data at all for this branch, so darush_subject is
        # the only available signal beyond the tutor→subject fallback map.
        subj = tutor_subject(canon, darush_subject.get(key))
        if date_obj not in yitzua_sheet_dates:
            # ייצוא שיטס has no column for this date at all (a week whose sheet is
            # missing, or a single day the sheet skips). Listing every student as
            # 'להסיר' would be wrong and would flood the report — but saying nothing
            # (the old behaviour) hides real lessons. One warning per tutor per date.
            if any(not is_junk(dn) for dn in d_sts):
                no_sheet.setdefault((date_obj, canon, subj), []).append(t)
                ledger('not_compared', date_obj, canon, full, t, subj, None,
                       roster_one_side(d_sts, 'darush'), reason='no_sheet')
            else:
                ledger('ignored', date_obj, canon, full, t, subj, None, [], reason='darush')
            continue
        roster = roster_one_side(d_sts, 'darush')
        if not roster:
            ledger('ignored', date_obj, canon, full, t, subj, None, [], reason='darush')
            continue
        for st in roster:
            dn = st['name']
            st['gap'] = GAP_NOT_IN_SYS if d_sts[dn] == 'לא מתעדכן' else GAP_REMOVE
            differences.append({'tutor': full, 'date': date_obj, 'time': t,
                                 'type': st['gap'],
                                 'student': dn, 'attendance': None,
                                 'subject': subj, 'location': None})
        ledger('only_darush', date_obj, canon, full, t, subj, None, roster)
    for (date_obj, canon, subj), times in no_sheet.items():
        empty_sessions.append({'kind': 'no_sheet', 'date': date_obj, 'canon': canon,
                               'tutor': tutor_full_map.get(canon, canon),
                               'subject': subj, 'location': None,
                               'count': len(times),
                               'times': sorted(times, key=_time_to_min)})
    if no_sheet:
        dates = sorted({k[0] for k in no_sheet})
        notice('data', "ייצוא שיטס: אין עמודות לתאריכים שקיימים בדרוש תיקון — "
                       + ', '.join(d.strftime('%d.%m.%Y') for d in dates)
                       + f". {sum(len(v) for v in no_sheet.values())} שיעורים לא הושוו "
                         "(מסומנים בדוח אצל כל מתרגל).")

    # ── Roster notices ──
    darush_lessons = Counter(k[1] for k in darush)
    for canon in sorted(tutor_full_map):
        status = tutor_status(canon)
        if status == 'active':
            continue
        full = tutor_full_map[canon]
        where = []
        if darush_lessons[canon]:
            where.append(f"{darush_lessons[canon]} שיעורים בדרוש תיקון")
        if yitzua_session_count[canon]:
            where.append(f"{yitzua_session_count[canon]} שיעורים בייצוא שיטס")
        where_s = ' ו-'.join(where) if where else 'ללא שיעורים'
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
        absent = sorted((MATH_TUTORS | ENG_TUTORS) - set(tutor_full_map) - yitzua_canons_seen)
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
    for date_obj, rems in rems_by_date.items():
        for r in rems:
            cands = [a for a in adds_by_date.get(date_obj, [])
                     if (a['tutor'], a['time']) != (r['tutor'], r['time'])
                     and names_match(a['student'], r['student'])]
            if len(cands) != 1: continue
            a = cands[0]
            back = [x for x in rems if (x['tutor'], x['time']) != (a['tutor'], a['time'])
                    and names_match(a['student'], x['student'])]
            if len(back) != 1: continue
            r['moved_to'] = {'tutor': a['tutor'], 'time': a['time']}
            a['moved_from'] = {'tutor': r['tutor'], 'time': r['time']}

    # ── Accounting: every lesson of each file is in exactly one status ──
    by_status = Counter(sx['status'] for sx in sessions)
    in_both = by_status['match'] + by_status['gaps']
    ign_y = sum(1 for sx in sessions if sx['status'] == 'ignored' and sx['reason'] == 'yitzua')
    ign_d = sum(1 for sx in sessions if sx['status'] == 'ignored' and sx['reason'] == 'darush')
    accounting = {
        'darush_lessons': len(darush),          # counted from the parsed files…
        'yitzua_lessons': len(yitzua),
        'match': by_status['match'],            # …and from the ledger
        'gaps': by_status['gaps'],
        'only_yitzua': by_status['only_yitzua'],
        'only_darush': by_status['only_darush'],
        'not_compared': by_status['not_compared'],
        'ignored_yitzua': ign_y, 'ignored_darush': ign_d,
        'fuzzy_time': sum(1 for sx in sessions if sx['match'] == 'fuzzy_time'),
        'fuzzy_tutor': sum(1 for sx in sessions if sx['match'] == 'fuzzy_tutor'),
    }
    accounting['balanced'] = (
        accounting['darush_lessons'] == in_both + by_status['only_darush']
                                        + by_status['not_compared'] + ign_d
        and accounting['yitzua_lessons'] == in_both + by_status['only_yitzua'] + ign_y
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
        shorts = sorted(t.split()[0] for t in tutors)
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
                c = ws.cell(row, 7, first)
                c.font = fnt(True, '1A3C5E'); c.fill = alt; c.border = THIN
                c.alignment = align('right', False)
                state['row'] += 1
                continue

            name_pending = [first]
            def name():
                return name_pending.pop() if name_pending else ''

            for n in tn_list:
                write_row('⚠️', n['text'], '~', name(), NOTICE_FILL, color='8A4B00')
                notices_written.add(id(n))

            for (date, t), ds in sorted(by_dt.items()):
                dt_other = next((d['darush_time'] for d in ds if d.get('darush_time')), None)
                when = (t or 'ללא שעה') + (f" (בדרוש תיקון: {dt_other})" if dt_other else '')
                note_text = f"בשיעור של {when} - {build_note(ds)}"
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
        # Branch sidebar col B
        for bi, branch in enumerate(BRANCHES_ORDER):
            r = data_start + bi
            if r >= row: break
            bc = 'FF' + BRANCH_COLORS.get(branch, BRANCH_COLORS['default'])
            c = ws.cell(r, 2, branch)
            c.fill = sfill(bc); c.font = fnt(True, 'FFFFFF', 9)
            c.alignment = align('center', False); c.border = THIN
            ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, 18)

        row += 2
        c = ws.cell(row, 4, 'פערים קודמים שטרם נסגרו')
        c.font = fnt(True, '888888', 9, True); c.fill = sfill('FFF5F5F5')
        ws.merge_cells(f'D{row}:G{row}')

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
