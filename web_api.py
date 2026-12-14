"""
The bridge between build_excel.py and a user interface that is NOT PyQt.

Everything here takes plain bytes / dicts in and returns plain JSON-able dicts / bytes
out, so the very same comparison code that test_build_excel.py covers can be driven
from a browser (web/index.html runs this file inside Pyodide), from a script, or from
any other front end — without a second implementation of the logic to keep in sync.

    result = analyze(darush_bytes, yitzua_bytes, darush_name='…-2026-05-01-to-2026-05-31.xlsx')
    xlsx   = report_xlsx()                       # the Excel report of the last analyze()
    xlsx   = report_xlsx('2026-05-01', '2026-05-15')   # …limited to a date range

Pure stdlib + openpyxl. No PyQt, no file system.
"""

import io
import json
import re
from collections import Counter, defaultdict
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font

import build_excel as be

WEEKDAYS = ['שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת', 'ראשון']   # datetime.weekday()

# The roster exactly as shipped in build_excel.py — what "reset" goes back to.
_DEFAULT_ROSTER = {
    'math': sorted(be.MATH_TUTORS),
    'eng': sorted(be.ENG_TUTORS),
    'former': dict(be.FORMER_TUTORS),
}

_last = {'result': None, 'id': 0}
# what report_xlsx answers when the page asks for a report that is no longer the last one
STALE_REPORT = 'STALE_REPORT'


class UserError(ValueError):
    """A problem with the files the user picked, phrased for the user (Hebrew)."""


# ═══════════════════════════════════════════════════════════════════════════════
# Roster
# ═══════════════════════════════════════════════════════════════════════════════

def get_roster():
    return {'math': sorted(be.MATH_TUTORS), 'eng': sorted(be.ENG_TUTORS),
            'former': dict(be.FORMER_TUTORS)}


def default_roster():
    return json.loads(json.dumps(_DEFAULT_ROSTER))


def set_roster(roster):
    """Replace the active roster (in place — every module that imported the sets from
    build_excel keeps seeing the current one). roster: {'math': [...], 'eng': [...],
    'former': {name: subject-or-None}}. A name can't be both active and former: being
    listed as active wins."""
    def names(xs):
        return {n for n in (be.norm(x).split()[0] if be.norm(x).split() else '' for x in (xs or [])) if n}
    math, eng = names(roster.get('math')), names(roster.get('eng'))
    former_in = roster.get('former') or {}
    if not isinstance(former_in, dict):
        former_in = {n: None for n in former_in}
    former = {}
    for raw, subj in former_in.items():
        n = be.norm(raw).split()[0] if be.norm(raw).split() else ''
        if n and n not in math and n not in eng:
            former[n] = subj if subj in be.REPORT_SUBJECTS else None
    be.MATH_TUTORS.clear(); be.MATH_TUTORS.update(math)
    be.ENG_TUTORS.clear();  be.ENG_TUTORS.update(eng)
    be.FORMER_TUTORS.clear(); be.FORMER_TUTORS.update(former)
    return get_roster()


def reset_roster():
    return set_roster(default_roster())


def get_roster_json():
    """The roster in force — for the settings screen, which must not show the one frozen
    inside a saved report."""
    return json.dumps(get_roster(), ensure_ascii=False)


def set_roster_json(text):
    """set_roster() for a caller that can only hand over a JSON string (the browser)."""
    return json.dumps(set_roster(json.loads(text)), ensure_ascii=False)


# ═══════════════════════════════════════════════════════════════════════════════
# Files
# ═══════════════════════════════════════════════════════════════════════════════

def detect_file_type(data):
    """'darush' | 'yitzua' | None — by looking at row 1, like the desktop app does.
    Lets the UI accept the two files in any order / dropped together."""
    try:
        wb = load_workbook(io.BytesIO(_fixed(data)), read_only=True, data_only=True)
    except Exception:
        return None
    try:
        for sn in wb.sheetnames:
            first_row = next(wb[sn].iter_rows(min_row=1, max_row=1, values_only=True), ())
            vals = [v for v in first_row[:60] if v is not None]
            if any('יום' in str(v) for v in vals):
                return 'yitzua'
            if any(isinstance(v, datetime) or re.search(r'\d{1,2}[./]\d{1,2}', str(v)) for v in vals):
                return 'darush'
    except Exception:
        return None
    finally:
        wb.close()
    return None


def _fixed(data):
    """fix_xlsx (malformed colour values in styles.xml) — in memory."""
    src, dst = io.BytesIO(bytes(data)), io.BytesIO()
    be.fix_xlsx(src, dst)
    return dst.getvalue()


def _load(data, label):
    try:
        return load_workbook(io.BytesIO(_fixed(data)))
    except Exception:
        raise UserError(f'הקובץ "{label}" פגום או שאינו קובץ Excel תקין (xlsx). '
                        'יש לוודא שהקובץ יוצא כ-xlsx ולנסות שוב.')


def _validate(wb1, wb2):
    ws1 = wb1.active
    if ws1 is None or ws1.max_row < 3:
        raise UserError('הקובץ "דרוש תיקון" נראה ריק. יש לוודא שנבחר הקובץ הנכון.')
    has_dates = any(
        isinstance(ws1.cell(1, c).value, datetime) or
        (ws1.cell(1, c).value and re.search(r'\d{1,2}[./]\d{1,2}', str(ws1.cell(1, c).value)))
        for c in range(1, ws1.max_column + 1))
    if not has_dates:
        raise UserError('הקובץ "דרוש תיקון" לא נראה כתוכנית שיעורים: '
                        'שורה 1 צריכה להכיל תאריכים (למשל 01.05.2026).')
    has_yom = any('יום' in str(wb2[sn].cell(1, c).value or '')
                  for sn in wb2.sheetnames
                  for c in range(1, wb2[sn].max_column + 1))
    if not has_yom:
        raise UserError('הקובץ "שיבוץ" לא נראה כייצוא תקין: '
                        'שורה 1 צריכה להכיל "יום ראשון", "יום שני" וכו\'.')


def _parse_iso(s):
    if not s:
        return None
    if isinstance(s, datetime):
        return datetime(s.year, s.month, s.day)
    return datetime.strptime(str(s)[:10], '%Y-%m-%d')


# ═══════════════════════════════════════════════════════════════════════════════
# Analyze
# ═══════════════════════════════════════════════════════════════════════════════

def analyze(darush_bytes, yitzua_bytes, darush_name='', date_from=None, date_to=None):
    """Compare the two files. Returns the JSON-able result (see to_json) and remembers it
    for report_xlsx(). Raises UserError for anything the user can fix by picking other
    files, ValueError for the two-tutors-one-first-name collision."""
    wb1 = _load(darush_bytes, 'דרוש תיקון')
    wb2 = _load(yitzua_bytes, 'שיבוץ')
    # The wrong kind of file in one of the two places (an old gap report, two schedule
    # files…) gets its own message before the generic structure checks.
    problem = be.input_problem(wb1, wb2)
    if problem:
        raise UserError(problem)
    _validate(wb1, wb2)
    lo, hi = _parse_iso(date_from), _parse_iso(date_to)
    window = (lo, hi) if lo and hi else be.date_range_from_filename(darush_name)
    result = be.compare(wb1, wb2, window)
    # …and a comparison in which no lesson was read from one of the files is not a
    # report: "everything matches" must never be the answer to "nothing was compared".
    problem = be.input_problem(wb1, wb2, result)
    if problem:
        raise UserError(problem)
    _last['result'] = result
    _last['id'] += 1
    out = to_json(result, window)
    # The local app serves every tab from one process: a page names the report it shows
    # when it asks for the Excel, so one tab can never download another tab's report.
    out['report_id'] = _last['id']
    return out


def analyze_json(darush_bytes, yitzua_bytes, darush_name='', date_from=None, date_to=None):
    """analyze() as a JSON string with the error folded in — the shape a JS caller wants:
    {'ok': True, 'result': {...}} or {'ok': False, 'error': 'message for the user'}."""
    try:
        return json.dumps({'ok': True, 'result': analyze(darush_bytes, yitzua_bytes, darush_name,
                                                          date_from, date_to)}, ensure_ascii=False)
    except (UserError, ValueError) as exc:
        return json.dumps({'ok': False, 'error': str(exc)}, ensure_ascii=False)


def _iso(d):
    return d.strftime('%Y-%m-%d')


def to_json(result, window=None):
    """ComparisonResult → a plain dict a UI can render with no further logic:

    sessions    the ledger, each lesson with its roster, status, how it was paired and
                the ready-made Hebrew text of what has to be done. 'explain' is the
                sentence for a lesson that is not a plain roster comparison; 'hidden'
                marks the lessons the page folds away by default (after the last day
                filled in the schedule — POLICY['after_schedule'])
    tutors      one line per tutor: lessons per file, per status, gaps per type
    totals      gap counts per type + lessons that exist in one file only
    accounting  lesson counts and the 'balanced' check
    notices     roster / data notices
    """
    diffs_by_lesson = defaultdict(list)
    for d in result.differences:
        diffs_by_lesson[(d['date'], d['tutor'], d['time'])].append(d)
    missing_by_lesson = {(m['date'], m['tutor'], m['time']): m for m in result.missing_darush_sessions}
    group_after = be.POLICY['after_schedule'] == 'group'

    sessions, seen_ids = [], Counter()
    for i, sx in enumerate(sorted(result.sessions,
                                  key=lambda x: (x['date'], be._time_to_min(x['time']), x['tutor']))):
        if sx['status'] == 'ignored':
            continue
        key = (sx['date'], sx['tutor'], sx['time'])
        ds = diffs_by_lesson.get(key, [])
        moves = {}
        for d in ds:
            m = d.get('moved_to') or d.get('moved_from')
            if m:
                moves[(d['type'], d['student'])] = {
                    'direction': 'to' if d.get('moved_to') else 'from',
                    'tutor': m['tutor'], 'time': m['time']}
        students = []
        for st in sx['students']:
            gap_name = st['darush_name'] if st['gap'] in (be.GAP_MARK_RED, be.GAP_MARK_GREEN) else st['name']
            row = dict(st)
            row['move'] = moves.get((st['gap'], gap_name))
            students.append(row)
        if sx['status'] == 'only_yitzua':
            text = be.warning_text(missing_by_lesson[key]) if key in missing_by_lesson else ''
        elif sx['status'] == 'not_compared':
            text = be.session_explain(sx)
        elif ds:
            text = be.build_note(ds)
        else:
            text = ''
        # The id is what the UI stores "handled" ticks under, so it must be stable between
        # runs and unique: two lessons can share date+tutor+time only across subjects.
        sid = f"{_iso(sx['date'])}|{sx['canon']}|{sx['time']}"
        seen_ids[sid] += 1
        if seen_ids[sid] > 1:
            sid = f"{sid}|{sx['subject']}|{seen_ids[sid]}"
        sessions.append({
            'id': sid,
            'date': _iso(sx['date']), 'day': sx['date'].strftime('%d.%m'),
            'weekday': WEEKDAYS[sx['date'].weekday()],
            'canon': sx['canon'], 'tutor': sx['tutor'], 'time': sx['time'],
            'darush_time': sx['darush_time'], 'subject': sx['subject'],
            'location': sx['location'], 'status': sx['status'], 'match': sx['match'],
            'reason': sx['reason'], 'students': students,
            'gap_count': sum(1 for st in students if st['gap']), 'text': text,
            'explain': be.session_explain(sx),
            'in_yitzua': sx['in_yitzua'], 'in_darush': sx['in_darush'],
            'shared_with': sx.get('shared_with'), 'header': sx.get('header'),
            'hidden': group_after and sx['reason'] == 'after_schedule',
            # a student was paired by a similar (not the same) spelling — worth a look
            'verify': bool(sx.get('verify')),
        })

    # ── per tutor ──
    tutors = {}
    def tutor_row(canon, full):
        if full not in tutors:
            tutors[full] = {
                'tutor': full, 'canon': full.split()[0] if full.split() else canon,
                'status': be.tutor_status(full.split()[0] if full.split() else canon),
                'default_subject': be.tutor_subject(full.split()[0] if full.split() else canon, None),
                'subjects': [], 'yitzua_lessons': 0, 'darush_lessons': 0,
                'match': 0, 'gaps': 0, 'only_yitzua': 0, 'only_darush': 0, 'not_compared': 0,
                'after_schedule': 0, 'gap_types': {}, 'open_items': 0,
            }
        return tutors[full]
    for canon, full in result.tutor_full_map.items():
        tutor_row(canon, full)
    for sx in sessions:
        t = tutor_row(sx['canon'], sx['tutor'])
        if sx['subject'] not in t['subjects']:
            t['subjects'].append(sx['subject'])
        if sx['in_yitzua']:
            t['yitzua_lessons'] += 1
        if sx['in_darush']:
            t['darush_lessons'] += 1
        t[sx['status']] += 1
        if sx['reason'] == 'after_schedule':
            t['after_schedule'] += 1
        if sx['status'] != 'match' and not sx['hidden']:
            t['open_items'] += 1
        for st in sx['students']:
            if st['gap']:
                t['gap_types'][st['gap']] = t['gap_types'].get(st['gap'], 0) + 1
    for t in tutors.values():
        if not t['subjects']:
            t['subjects'] = [t['default_subject']]

    totals = Counter(d['type'] for d in result.differences)
    dates = [sx['date'] for sx in result.sessions]
    period = None
    if window and window[0] and window[1]:
        period = {'from': _iso(window[0]), 'to': _iso(window[1])}
    elif dates:
        period = {'from': _iso(min(dates)), 'to': _iso(max(dates))}
    return {
        'drange': result.date_range_str,
        'period': period,
        'sessions': sessions,
        'tutors': sorted(tutors.values(), key=lambda t: t['canon']),
        'totals': {
            'gaps': {t: totals.get(t, 0) for t in be.ALL_GAP_TYPES},
            'only_yitzua': len(result.missing_darush_sessions),
            'only_darush': sum(1 for sx in sessions if sx['status'] == 'only_darush'),
            # 'not_compared' = the ones a person has to look at; the lessons that are
            # only waiting for the schedule to be filled are counted apart
            'not_compared': sum(1 for sx in sessions
                                if sx['status'] == 'not_compared' and not sx['hidden']),
            'after_schedule': sum(1 for sx in sessions if sx['reason'] == 'after_schedule'),
            'open_lessons': sum(1 for sx in sessions if sx['status'] != 'match' and not sx['hidden']),
            'verify': sum(1 for sx in sessions if sx['verify']),
        },
        'filled_until': result.accounting.get('filled_until'),
        'policy': dict(be.POLICY),
        'accounting': dict(result.accounting),
        'notices': [dict(n) for n in result.notices],
        'roster': get_roster(),
        'branches': sorted({sx['location'] for sx in sessions if sx['location']}),
    }


# ═══════════════════════════════════════════════════════════════════════════════
# Excel report
# ═══════════════════════════════════════════════════════════════════════════════

def report_xlsx(date_from=None, date_to=None, report_id=None):
    """The Excel report (bytes) of the last analyze(), optionally limited to a date
    range — the same filtering the desktop app applies. `report_id`: the id the page got
    with the report it shows; when it is not the last analysis (another tab made one
    since), the answer is STALE_REPORT and the page analyses its own files again."""
    result = _last['result']
    if result is None:
        raise UserError('אין תוצאות — יש להריץ השוואה קודם.')
    if report_id is not None and int(report_id) != _last['id']:
        raise UserError(STALE_REPORT)
    diffs, tfm, drange, empty, missing = result.as_tuple()
    lo, hi = _parse_iso(date_from), _parse_iso(date_to)
    if lo and hi:
        diffs   = [d for d in diffs   if lo <= d['date'] <= hi]
        empty   = [e for e in empty   if lo <= e['date'] <= hi]
        missing = [m for m in missing if lo <= m['date'] <= hi]
        drange = f"{lo.strftime('%d.%m.%Y')} — {hi.strftime('%d.%m.%Y')}"
    out = io.BytesIO()
    be.build_report(diffs, tfm, drange, out, empty, missing, result.notices)
    return out.getvalue()


def report_filename(date_from=None, date_to=None):
    """'דוח_פערים_01.05-31.05.xlsx' — from the range, else from the result's own range."""
    lo, hi = _parse_iso(date_from), _parse_iso(date_to)
    if lo and hi:
        return f"דוח_פערים_{lo.strftime('%d.%m')}-{hi.strftime('%d.%m')}.xlsx"
    result = _last['result']
    parts = (result.date_range_str if result else '').split(' — ')
    if len(parts) == 2 and all(re.match(r'^\d{2}\.\d{2}\.\d{4}$', p) for p in parts):
        return f"דוח_פערים_{parts[0][:5]}-{parts[1][:5]}.xlsx"
    return 'דוח_פערים.xlsx'


# ═══════════════════════════════════════════════════════════════════════════════
# Demo data — a small made-up week that contains one of everything, so the app can
# show what it does before any real file is loaded. Runs through the real pipeline.
# ═══════════════════════════════════════════════════════════════════════════════

_G, _R = 'FF00FF00', 'FFFF0000'


def _put(ws, col, row, rows, default_fill=None):
    for item in rows:
        if item[0] == 'T':
            ws.cell(row, col, item[1])
        else:
            c = ws.cell(row, col, item[1])
            fill = item[2] if len(item) > 2 else default_fill
            if fill:
                c.fill = PatternFill(fill_type='solid', fgColor=fill)
            if len(item) > 3 and item[3]:
                c.font = Font(strike=True)
        row += 1


def demo_files():
    """(darush_bytes, yitzua_bytes, darush_name) — invented names, no real people.
    Thursday 07.05 is in דרוש תיקון only: the schedule is filled up to Wednesday."""
    darush = [
        ('03.05.2026', 'יניב כהן', [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש'), ('S', 'רון בכר'),
                                   ('T', '17:30'), ('S', 'טל אור'), ('S', 'גיא מור'), ('S', 'עומר חן')]),
        (None, 'אביבית לוי', [('T', '15:00'), ('S', 'מאיה כץ'), ('S', 'עידו ברק'), ('S', 'הדס נחום', _G)]),
        (None, 'שירי דגן', [('T', '16:00 אנגלית'), ('S', 'יעל גבע'), ('S', 'ליה רז'), ('S', 'אלה שגיא')]),
        (None, 'נגה פז', [('T', '18:00'), ('S', 'אורי כץ'), ('S', 'מיקה רום')]),
        ('04.05.2026', 'יניב כהן', [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש'),
                                   ('T', '18:00'), ('S', 'איתי שלום'), ('S', 'רוני בר')]),
        (None, 'גל שחר', [('T', '17:00'), ('S', 'בר סבן'), ('S', 'נוי פז'), ('S', 'שני מור')]),
        (None, 'סיגל אור', [('T', '15:00'), ('S', 'תמר אזולאי'), ('S', 'אביב נוי'),
                           ('T', '16:30'), ('S', 'ירדן טל')]),
        ('05.05.2026', 'אדיר כהן', [('T', '14:00'), ('S', 'שקד מלכה'), ('S', 'זיו קליין'), ('S', 'עדי רז')]),
        (None, 'ינון שדה', [('T', '15:30'), ('S', 'לביא גל'), ('S', 'תום ארד')]),
        (None, 'ניצן בר', [('T', '16:00 אנגלית'), ('S', 'גילי שמר'), ('S', 'אופיר דן')]),
        ('06.05.2026', 'אביבית לוי', [('T', '15:00'), ('S', 'מאיה כץ'), ('S', 'הדס נחום'), ('S', 'חנן ביטון')]),
        (None, 'שיר אלון', [('T', '17:00'), ('S', 'צליל ורדי'), ('S', 'פזית שושן')]),
        (None, 'סיגל אור', [('T', '15:00'), ('S', 'תמר אזולאי'), ('S', 'אביב נוי')]),
        ('07.05.2026', 'יניב כהן', [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש'), ('S', 'רון בכר')]),
        (None, 'אדיר כהן', [('T', '14:00'), ('S', 'שקד מלכה'), ('S', 'זיו קליין')]),
    ]
    yitzua = [
        ('יום ראשון 03.05.2026', 'יניב - צורן', [('T', '16:00'), ('S', 'דני לוי', None), ('S', 'נועה שמש', None),
                                                 ('S', 'רון בכר', None),
                                                 ('T', '17:30'), ('S', 'טל אור'), ('S', 'גיא מור'), ('S', 'עומר חן', _R)]),
        (None, 'אביבית - ירקון', [('T', '15:00'), ('S', 'מאיה כץ'), ('S', 'הדס נחום', _R), ('S', 'חנן ביטון', None)]),
        (None, 'שירי - זום', [('T', '16:00 אנגלית'), ('S', 'יעל גבע'), ('S', 'ליה רז'), ('S', 'אלה שגיא')]),
        (None, 'נגה - זום', [('T', '18:00'), ('S', 'אורי כץ'), ('S', 'מיקה רום')]),
        (None, 'ינון - גאולים', [('T', '17:00'), ('S', 'סהר אלמוג'), ('S', 'קורל טנא', None), ('S', 'נדב שי')]),
        ('יום שני 04.05.2026', 'יניב - צורן', [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש'), ('S', 'רוני בר'),
                                              ('T', '18:00'), ('S', 'איתי שלום')]),
        (None, 'גל - אלתרמן', [('T', '17:20'), ('S', 'בר סבן'), ('S', 'נוי פז'), ('S', 'שני מור'), ('S', 'פלג רון')]),
        (None, 'סיגל - תל מונד', [('T', '15:00'), ('T', '16:30')]),
        (None, 'שיר - זום', [('T', '19:00'), ('S', 'צליל ורדי'), ('S', 'עלמה בן')]),
        # a column two tutors share — every lesson goes to whoever דרוש תיקון lists it under
        ('יום שלישי 05.05.2026', 'אדיר ואלעד - כפר יונה', [('T', '14:00'), ('S', 'שקד מלכה'), ('S', 'זיו קליין'), ('S', 'עדי רז')]),
        (None, 'ינון - גאולים', [('T', '15:30'), ('S', 'לביא גל'), ('S', 'תום ארד')]),
        (None, 'ניצן - רופין', [('T', '16:00 אנגלית'), ('S', 'גילי שמר'), ('S', 'אופיר דן', None, True)]),
        # the time cell is missing — the lesson is found by its students
        ('יום רביעי 06.05.2026', 'אביבית - ירקון', [('S', 'מאיה כץ'), ('S', 'הדס נחום'), ('S', 'חנן ביטון')]),
        # cancelled per the header, still registered in the system
        (None, 'סיגל - תל מונד חולה התבטל', [('T', '15:00'), ('S', 'תמר אזולאי', None, True), ('S', 'אביב נוי', None, True)]),
        (None, 'שיר - זום', [('T', '17:00'), ('S', 'צליל ורדי'), ('S', 'פזית שושן', None)]),
        (None, 'רותם - חגור', [('T', '16:00'), ('S', 'יהלי פרי'), ('S', 'אגם דור')]),
    ]
    wb1 = Workbook(); ws1 = wb1.active
    for col, (date, tutor, rows) in enumerate(darush, start=1):
        if date: ws1.cell(1, col, date)
        ws1.cell(2, col, tutor)
        _put(ws1, col, 5, rows)
    wb2 = Workbook(); ws2 = wb2.active; ws2.title = 'שבוע 3-7.5'
    for col, (header, tutor, rows) in enumerate(yitzua, start=1):
        if header: ws2.cell(1, col, header)
        ws2.cell(2, col, tutor)
        _put(ws2, col, 4, rows, default_fill=_G)
    b1, b2 = io.BytesIO(), io.BytesIO()
    wb1.save(b1); wb2.save(b2)
    return b1.getvalue(), b2.getvalue(), 'תוכנית-כיתה-2026-05-03-to-2026-05-07.xlsx'


def demo_result(date_from=None, date_to=None):
    d, y, name = demo_files()
    return analyze(d, y, name, date_from, date_to)


def demo_json(date_from=None, date_to=None):
    """demo_result() in the {'ok': …} envelope of analyze_json()."""
    return json.dumps({'ok': True, 'result': demo_result(date_from, date_to)}, ensure_ascii=False)


if __name__ == '__main__':
    import sys
    if len(sys.argv) == 2 and sys.argv[1] == '--demo-json':
        print(json.dumps(demo_result(), ensure_ascii=False, indent=1))
    else:
        print('usage: python3 web_api.py --demo-json   (writes the demo result to stdout)')
