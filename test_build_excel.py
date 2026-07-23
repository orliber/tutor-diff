"""
Permanent regression suite for build_excel.py (run_comparison / clean_student_name /
names_match / etc). Pure stdlib unittest — no pytest, no new dependencies (see
requirements.txt: PyQt6 + openpyxl only).

Run with:  python3 -m unittest test_build_excel.py -v
"""

import unittest
from datetime import datetime, time as dt_time

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font

import build_excel as be

GREEN = 'FF00FF00'
RED = 'FFFF0000'


# ═══════════════════════════════════════════════════════════════════════════════
# Synthetic-workbook builders
# ═══════════════════════════════════════════════════════════════════════════════
#
# דרוש תיקון (wb1) layout: single active sheet.
#   row 1: date string, set ONLY on the first column of a date-block (subsequent
#          columns for the same date are left blank — real column range is
#          [this col, next dated col) ).
#   row 2: tutor full name (mandatory per populated column)
#   row 4: optional — initial time/subject seed for the column
#   row 5+: time markers and student cells
#
# ייצוא שיטס (wb2) layout: one sheet per week.
#   row 1: day-header cells containing 'יום' + a date, set on the first column of
#          each day-block (applies to all columns until the next day header).
#   row 2: raw "tutor + location" string (mandatory per populated column)
#   row 3: optional — initial time/subject seed for the column
#   row 4+: time markers and student cells
#
# A "row program" is a list of tuples:
#   ('T', time_value)                         -> a time-marker cell
#   ('S', name, fill_rgb_or_None, strike_bool) -> a student cell

def _apply_rows(ws, col, start_row, rows):
    row = start_row
    for item in rows:
        kind = item[0]
        if kind == 'T':
            ws.cell(row, col, item[1])
        elif kind == 'S':
            name = item[1]
            fill = item[2] if len(item) > 2 else None
            strike = item[3] if len(item) > 3 else False
            c = ws.cell(row, col, name)
            if fill:
                c.fill = PatternFill(fill_type='solid', fgColor=fill)
            if strike:
                c.font = Font(strike=True)
        else:
            raise ValueError(f'unknown row kind {kind!r}')
        row += 1


def make_darush_wb(columns):
    """columns: list of dicts {date (str|None), tutor (str), row4 (optional), rows}"""
    wb = Workbook()
    ws = wb.active
    col = 1
    for spec in columns:
        if spec.get('date') is not None:
            ws.cell(1, col, spec['date'])
        ws.cell(2, col, spec['tutor'])
        if spec.get('row4') is not None:
            ws.cell(4, col, spec['row4'])
        _apply_rows(ws, col, 5, spec.get('rows', []))
        col += 1
    return wb


def make_yitzua_wb(sheets):
    """sheets: list of dicts {name, columns: [{day_header, tutor_loc, row3, rows}]}"""
    wb = Workbook()
    wb.remove(wb.active)
    for sheet in sheets:
        ws = wb.create_sheet(sheet['name'])
        col = 1
        for cspec in sheet['columns']:
            if cspec.get('day_header') is not None:
                ws.cell(1, col, cspec['day_header'])
            ws.cell(2, col, cspec['tutor_loc'])
            if cspec.get('row3') is not None:
                ws.cell(3, col, cspec['row3'])
            _apply_rows(ws, col, 4, cspec.get('rows', []))
            col += 1
    return wb


def by_type(diffs, t):
    return [d for d in diffs if d['type'] == t]


# ═══════════════════════════════════════════════════════════════════════════════
# Basic matching: exact sessions, add/remove, attendance
# ═══════════════════════════════════════════════════════════════════════════════

class TestBasicMatching(unittest.TestCase):
    def test_exact_match_no_diffs(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])
        self.assertEqual(empty, [])
        self.assertEqual(missing, [])
        self.assertEqual(tfm['יניב'], 'יניב כהן')

    def test_add_student_present_only_in_yitzua(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'תמר אזולאי')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        adds = by_type(diffs, 'להוסיף')
        self.assertEqual(len(adds), 1)
        self.assertEqual(adds[0]['student'], 'תמר אזולאי')

    def test_remove_student_present_only_in_darush(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        rems = by_type(diffs, 'להסיר')
        self.assertEqual(len(rems), 1)
        self.assertEqual(rems[0]['student'], 'עידו ברק')

    def test_attendance_mismatch_flags_mark_red(self):
        # darush marked the student green (present) but yitzua marks them red (absent)
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN)]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי', RED)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        marks = by_type(diffs, 'לסמן באדום')
        self.assertEqual(len(marks), 1)
        self.assertEqual(marks[0]['student'], 'דני לוי')

    def test_strikethrough_student_excluded_from_yitzua(self):
        # strikethrough = advance notice of absence -> not a real addition
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'רון בכר', None, True)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(by_type(diffs, 'להוסיף'), [])


# ═══════════════════════════════════════════════════════════════════════════════
# Fuzzy matching: time tolerance, substring tutor names, ambiguity guard
# ═══════════════════════════════════════════════════════════════════════════════

class TestFuzzyMatching(unittest.TestCase):
    def test_fuzzy_time_within_30_minutes_matches(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:20'), ('S', 'דני לוי')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])

    def test_fuzzy_time_beyond_30_minutes_is_missing_darush_session(self):
        # 45 min apart -> too far for the ±30 min fuzzy match. The darush 16:00 session
        # has no yitzua counterpart in range, so it correctly surfaces as its own gap
        # ('להסיר', via the "sessions only in darush" step), while the yitzua 16:45
        # session (which never matched anything) is reported as missing_darush_sessions.
        # Both are correct and expected simultaneously — they are two distinct sessions.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:45'), ('S', 'דני לוי')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        rems = by_type(diffs, 'להסיר')
        self.assertEqual([d['student'] for d in rems], ['דני לוי'])
        self.assertEqual(len(missing), 1)
        self.assertEqual(missing[0]['time'], '16:45')

    def test_fuzzy_tutor_name_substring_match(self):
        # darush tutor "דקלה כהן" (t1="דקלה"), yitzua raw canon "דקל" (substring of "דקלה")
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'דקלה כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'דקל - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])

    def test_ambiguous_substring_tutor_match_does_not_guess(self):
        # Two different darush tutors ("דנה כהן","דניאל לוי") both scheduled at the exact
        # same date+time; yitzua's canon "דנ" is a substring of BOTH first names, so the
        # match is genuinely ambiguous. Must NOT silently pick one — must leave the
        # session unresolved, letting both darush sessions surface as gaps ("להסיר").
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'דנה כהן',
             'rows': [('T', '16:00'), ('S', 'שיר אבני')]},
            {'tutor': 'דניאל לוי',
             'rows': [('T', '16:00'), ('S', 'רון פלד')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'דנ - זום',
             'rows': [('T', '16:00'), ('S', 'שיר אבני')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        rems = by_type(diffs, 'להסיר')
        self.assertEqual({d['student'] for d in rems}, {'שיר אבני', 'רון פלד'})
        self.assertEqual(by_type(diffs, 'להוסיף'), [])
        self.assertEqual(missing, [])

    def test_slot_theft_prevented_across_two_yitzua_sessions(self):
        # Darush has ONE "יניב" session at 16:00 with {A,B}. Yitzua has two DIFFERENT
        # columns for "יניב" that date: one at 16:05 (same roster {A,B} — should claim
        # 16:00), and a genuinely separate one at 16:25 with a DIFFERENT roster {C,D}
        # that has no darush counterpart at all. The 16:25 session must NOT "steal" the
        # already-claimed 16:00 slot and must not generate false add/remove diffs.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'אורי כץ'), ('S', 'בר סבן')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:05'), ('S', 'אורי כץ'), ('S', 'בר סבן')]},
            {'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:25'), ('S', 'גיא מור'), ('S', 'דור אלון')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])   # no false 'להסיר'/'להוסיף' from the stolen slot
        self.assertEqual(len(missing), 1)
        self.assertIn(missing[0]['time'], ('16:05', '16:25'))


# ═══════════════════════════════════════════════════════════════════════════════
# Split-session merge (yitzua side) and empty_sessions dedup
# ═══════════════════════════════════════════════════════════════════════════════

class TestMergeAndDedup(unittest.TestCase):
    def test_yitzua_split_columns_same_slot_are_merged(self):
        # darush has ONE session with both A and B; yitzua splits it across two columns
        # (A in one, B in the other) at the exact same date+time. Must be merged before
        # comparison, not diffed independently.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'אורי כץ'), ('S', 'בר סבן')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'אורי כץ')]},
            {'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'בר סבן')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])

    def test_duplicate_week_sheets_same_session_merge_cleanly(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'אורי כץ'), ('S', 'בר סבן')]},
        ])
        wb2 = make_yitzua_wb([
            {'name': 'עותק1', 'columns': [
                {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
                 'rows': [('T', '16:00'), ('S', 'אורי כץ')]},
            ]},
            {'name': 'עותק2', 'columns': [
                {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
                 'rows': [('T', '16:00'), ('S', 'בר סבן')]},
            ]},
        ])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])

    def test_empty_sessions_deduped_per_tutor_per_date(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'רות אבן',
             'rows': [('T', '16:00'), ('S', 'אבי כרמל')]},
            {'tutor': 'רות אבן',
             'rows': [('T', '17:00'), ('S', 'בר זהבי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'רות - זום', 'rows': []},
            {'tutor_loc': 'רות - זום', 'rows': []},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(len(empty), 1)
        self.assertEqual(empty[0]['count'], 2)


# ═══════════════════════════════════════════════════════════════════════════════
# Sessions only in darush / uncovered weeks / empty yitzua columns
# ═══════════════════════════════════════════════════════════════════════════════

class TestDarushOnlyAndCoverage(unittest.TestCase):
    def test_darush_session_absent_from_yitzua_all_students_removed(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        # yitzua sheet exists and covers the date, but has NO column at all for יניב
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'רות - זום',
             'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        rems = by_type(diffs, 'להסיר')
        self.assertEqual([d['student'] for d in rems], ['דני לוי'])

    def test_uncovered_week_is_skipped_entirely(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([])   # no yitzua sheets at all for this date
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])

    def test_darush_subject_used_when_session_missing_from_yitzua_entirely(self):
        # "דקל" is in BOTH MATH_TUTORS and ENG_TUTORS -> tutor_subject(canon, None)
        # would default to מתמטיקה. darush's own slot label ("אנגלית") must win when
        # the session never shows up in yitzua at all (Step 2).
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'דקל אבני',
             'rows': [('T', '16:00 אנגלית'), ('S', 'אורי לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            # a different tutor's column, just so the sheet covers the date
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'רות - זום',
             'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        rems = by_type(diffs, 'להסיר')
        self.assertEqual(len(rems), 1)
        self.assertEqual(rems[0]['student'], 'אורי לוי')
        self.assertEqual(rems[0]['subject'], 'אנגלית')


# ═══════════════════════════════════════════════════════════════════════════════
# 'לא נכנס/ה למערכת' / 'לא מתעדכן' handling
# ═══════════════════════════════════════════════════════════════════════════════

class TestNotInSystem(unittest.TestCase):
    def test_darush_not_in_system_student_reported_as_gap_type(self):
        # yitzua needs a real (matching) student too, so the column isn't seen as
        # entirely empty (which would route it to empty_sessions instead).
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'מיכל דגן'), ('S', 'עומר לוי לא נכנס למערכת')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'מיכל דגן')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        not_sys = by_type(diffs, 'לא מתעדכן')
        self.assertEqual(len(not_sys), 1)
        self.assertEqual(not_sys[0]['student'], 'עומר לוי')

    def test_yitzua_not_in_system_student_treated_as_regular_gap(self):
        # darush needs a real matching student too, so the (date, tutor, time) key
        # actually exists in darush for the exact-match branch to engage.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'מיכל דגן')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'מיכל דגן'), ('S', 'עומר לוי לא נכנס למערכת')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        adds = by_type(diffs, 'להוסיף')
        self.assertEqual(len(adds), 1)
        self.assertEqual(adds[0]['student'], 'עומר לוי')

    def test_long_combined_name_and_note_is_not_silently_dropped(self):
        # Real reported gap: parse_slots' len(vs) > 50 noise filter used to run
        # BEFORE the not-in-system check, so a cell combining a student's name
        # with an explanatory note — easily over 50 chars together, even
        # though it's a completely ordinary "name + short note" cell — was
        # silently discarded before ever reaching the not-in-system handling.
        # The student's status never reached the report at all: no gap, no
        # warning, nothing. Fixed by checking the not-in-system pattern first.
        cell_text = ('עומר לוי כהן ישראלי - התלמיד לא נכנס למערכת '
                     'בגלל תקלה טכנית בבית הספר')
        self.assertGreater(len(cell_text), 50, 'fixture must exercise the >50 branch')
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'מיכל דגן'), ('S', cell_text)]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'מיכל דגן')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        not_sys = by_type(diffs, 'לא מתעדכן')
        self.assertEqual(len(not_sys), 1,
                          'the not-in-system note must still reach the report, not vanish silently')
        self.assertIn('עומר', not_sys[0]['student'])


# ═══════════════════════════════════════════════════════════════════════════════
# Decision #1 — collision between two tutors sharing a first name
# ═══════════════════════════════════════════════════════════════════════════════

class TestTutorCollision(unittest.TestCase):
    def test_two_different_tutors_same_first_name_raises(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'דקל כהן',
             'rows': [('T', '16:00'), ('S', 'אבי כרמל')]},
            {'tutor': 'דקל לוי',
             'rows': [('T', '17:00'), ('S', 'בר זהבי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'דקל - זום', 'rows': [('T', '16:00')]},
        ]}])
        with self.assertRaises(ValueError) as ctx:
            be.run_comparison(wb1, wb2)
        msg = str(ctx.exception)
        self.assertIn('דקל כהן', msg)
        self.assertIn('דקל לוי', msg)

    def test_same_tutor_repeated_across_dates_does_not_raise(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'דקל לוי',
             'rows': [('T', '16:00'), ('S', 'אבי כרמל')]},
            {'date': '11.05.2026', 'tutor': 'דקל לוי',
             'rows': [('T', '16:00'), ('S', 'בר זהבי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'דקל - זום',
             'rows': [('T', '16:00'), ('S', 'אבי כרמל')]},
        ]}])
        diffs, tfm, *_ = be.run_comparison(wb1, wb2)   # should not raise
        self.assertEqual(tfm['דקל'], 'דקל לוי')


# ═══════════════════════════════════════════════════════════════════════════════
# Decision #2 — single-word yitzua name vs full name in darush
# ═══════════════════════════════════════════════════════════════════════════════

class TestSingleWordNameFallback(unittest.TestCase):
    def test_unique_single_word_name_matches_full_darush_name(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דנה לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דנה')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])

    def test_ambiguous_single_word_name_stays_unmatched(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דנה לוי'), ('S', 'דנה כהן')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דנה')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        adds = by_type(diffs, 'להוסיף')
        rems = by_type(diffs, 'להסיר')
        self.assertEqual([d['student'] for d in adds], ['דנה'])
        self.assertEqual({d['student'] for d in rems}, {'דנה לוי', 'דנה כהן'})


# ═══════════════════════════════════════════════════════════════════════════════
# clean_student_name / names_match unit-level behavior
# ═══════════════════════════════════════════════════════════════════════════════

class TestNameCleaning(unittest.TestCase):
    def test_strips_note_and_date(self):
        self.assertEqual(be.clean_student_name('עומר פילוס עד 10.5 (לבנתיים)'), 'עומר פילוס')

    def test_strips_date_grade_location(self):
        self.assertEqual(be.clean_student_name('מורן אשר 21.1 ח הדר עם'), 'מורן אשר')

    def test_strips_attached_grade(self):
        self.assertEqual(be.clean_student_name('שליו פרידלנדר-ח'), 'שליו פרידלנדר')

    def test_strips_question_mark(self):
        self.assertEqual(be.clean_student_name('שחר דוידוב?'), 'שחר דוידוב')

    def test_strips_parenthetical_note(self):
        self.assertEqual(be.clean_student_name('יעל קורדובר (לא נכנסת למערכת)'), 'יעל קורדובר')

    def test_noise_word_mid_name_truncates(self):
        # Decision #3: documented, accepted limitation — NOT a bug to fix.
        self.assertEqual(be.clean_student_name('גיל עוז'), 'גיל')

    def test_noise_word_as_first_token_empties_name(self):
        # Decision #3: worst-case manifestation of the same tradeoff — the whole name
        # can vanish if the noise word is the FIRST token. Documented, not fixed.
        self.assertEqual(be.clean_student_name('עמי לוי'), '')

    def test_names_match_same_first_name_typo_tolerant(self):
        self.assertTrue(be.names_match('ארבל לוי', 'ארבל לואי'))

    def test_names_match_different_names_rejected(self):
        self.assertFalse(be.names_match('דני לוי', 'תמר אזולאי'))

    def test_names_match_geresh_stripped(self):
        self.assertTrue(be.names_match("ד'ורי כהן", 'דורי כהן'))


# ═══════════════════════════════════════════════════════════════════════════════
# Time-marker detection (generic + dt_time objects)
# ═══════════════════════════════════════════════════════════════════════════════

class TestTimeMarkers(unittest.TestCase):
    def test_dt_time_object_is_time_marker(self):
        self.assertTrue(be.is_time_marker(dt_time(16, 30)))
        self.assertEqual(be.xtime(dt_time(16, 30)), '16:30')

    def test_annotated_time_string_is_time_marker(self):
        self.assertTrue(be.is_time_marker('13:30 - שיעור השלמה'))

    def test_plain_student_name_is_not_time_marker(self):
        self.assertFalse(be.is_time_marker('יהל בכורי'))

    def test_dt_time_object_as_actual_cell_value(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', dt_time(16, 0)), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', dt_time(16, 0)), ('S', 'דני לוי')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])


# ═══════════════════════════════════════════════════════════════════════════════
# Year inference / Dec→Jan boundary
# ═══════════════════════════════════════════════════════════════════════════════

class TestYearHandling(unittest.TestCase):
    def test_single_year_file_regression(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, tfm, drange, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])
        self.assertIn('2026', drange)

    def test_december_january_boundary_uses_correct_year_per_date(self):
        # Full DD.MM.YYYY headers on both sides -> each date carries its own explicit
        # year via parse_date's first regex, regardless of the single globally-inferred
        # 'year' fallback used only for short (no-year) dates.
        wb1 = make_darush_wb([
            {'date': '29.12.2025', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': '05.01.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'תמר אזולאי')]},
        ])
        wb2 = make_yitzua_wb([
            {'name': 'שבוע_דצמבר', 'columns': [
                {'day_header': 'יום שני 29.12.2025', 'tutor_loc': 'יניב - גאולים',
                 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            ]},
            {'name': 'שבוע_ינואר', 'columns': [
                {'day_header': 'יום שני 05.01.2026', 'tutor_loc': 'יניב - גאולים',
                 'rows': [('T', '16:00'), ('S', 'תמר אזולאי')]},
            ]},
        ])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])
        years_seen = set()
        # No diffs is the main assertion (proves both sessions matched correctly across
        # the year boundary); also sanity-check the underlying darush dates directly.
        for cell_date in (be.parse_date('29.12.2025'), be.parse_date('05.01.2026')):
            years_seen.add(cell_date.year)
        self.assertEqual(years_seen, {2025, 2026})


# ═══════════════════════════════════════════════════════════════════════════════
# Stress / perf sanity: a realistically large synthetic workbook
# ═══════════════════════════════════════════════════════════════════════════════

class TestStress(unittest.TestCase):
    def test_large_workbook_completes_and_has_no_duplicate_diffs(self):
        import time as _time

        n_tutors = 40
        n_dates = 5
        n_students = 3   # per tutor per date

        # Student names must be digit-free — clean_student_name() treats any word
        # containing a digit as the start of a date/grade note and truncates there.
        # Tutor names are NOT run through clean_student_name, so digits are fine there.
        FIRST_NAMES = ['דני', 'נועה', 'עידו', 'תמר', 'אורי', 'מאיה',
                       'רון', 'שירה', 'גיא', 'ליה', 'יובל', 'נטע']
        LAST_NAMES = ['לוי', 'כהן', 'ברק', 'אזולאי', 'דגן', 'שני',
                      'פלד', 'גל', 'נבון', 'ארז', 'שגיא', 'טל']

        def student_name(ti, di, si):
            idx = (ti * 97 + di * 13 + si * 3) % (len(FIRST_NAMES) * len(LAST_NAMES))
            first = FIRST_NAMES[idx % len(FIRST_NAMES)]
            last = LAST_NAMES[(idx // len(FIRST_NAMES)) % len(LAST_NAMES)]
            return f'{first} {last}'

        dates = [f'{10+d:02d}.05.2026' for d in range(n_dates)]
        expected_adds = 0
        expected_rems = 0

        # date set on the FIRST tutor-column of each date-block, in column order
        darush_cols = []
        yitzua_sheet_cols = []
        for di, date in enumerate(dates):
            for ti in range(n_tutors):
                tutor_full = f'מורה{ti:03d} כהן'
                students = [student_name(ti, di, si) for si in range(n_students)]
                d_rows = [('T', '16:00')] + [('S', s) for s in students]
                darush_cols.append({
                    'date': date if ti == 0 else None,
                    'tutor': tutor_full,
                    'rows': d_rows,
                })

                # every 7th tutor: one student missing from yitzua (-> 'להסיר'),
                # plus one extra student only in yitzua (-> 'להוסיף')
                y_students = list(students)
                if ti % 7 == 0:
                    y_students = y_students[:-1]
                    y_students.append('תוספת חדש')
                    expected_rems += 1
                    expected_adds += 1
                y_rows = [('T', '16:00')] + [('S', s) for s in y_students]
                yitzua_sheet_cols.append({
                    'day_header': f'יום ראשון {date}' if ti == 0 else None,
                    'tutor_loc': f"מורה{ti:03d} - זום",
                    'rows': y_rows,
                })

        wb1 = make_darush_wb(darush_cols)
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': yitzua_sheet_cols}])

        started = _time.time()
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        elapsed = _time.time() - started

        self.assertLess(elapsed, 30, 'run_comparison took unreasonably long on a stress workbook')

        adds = by_type(diffs, 'להוסיף')
        rems = by_type(diffs, 'להסיר')
        self.assertEqual(len(adds), expected_adds)
        self.assertEqual(len(rems), expected_rems)

        # internal consistency: no duplicate diff entries
        seen = set()
        for d in diffs:
            key = (d['tutor'], d['date'], d['time'], d['type'], d['student'])
            self.assertNotIn(key, seen, f'duplicate diff detected: {key}')
            seen.add(key)


# ═══════════════════════════════════════════════════════════════════════════════
# Third fresh-eyes pass — empty / malformed inputs that used to crash run_comparison
# ═══════════════════════════════════════════════════════════════════════════════

class TestEmptyAndMalformedInputs(unittest.TestCase):
    def test_completely_empty_workbooks_do_not_crash(self):
        # wb1: brand-new workbook, zero data rows anywhere. wb2: zero sheets at all.
        # Previously: differences==[] AND all_darush_dates==[] simultaneously ->
        # min()/max() on an empty list raised ValueError and crashed the whole run.
        wb1 = Workbook()
        wb2 = Workbook()
        wb2.remove(wb2.active)
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])
        self.assertEqual(tfm, {})
        self.assertEqual(empty, [])
        self.assertEqual(missing, [])
        self.assertEqual(drange, 'אין נתונים')

    def test_all_darush_headers_unparseable_falls_back_gracefully(self):
        # Every date-header cell in darush is garbage text -> zero dated columns get
        # parsed at all, so all_darush_dates is empty too. Must not crash even though
        # wb2 has perfectly valid data (which never gets compared, since there is no
        # darush date to anchor it to).
        wb1 = make_darush_wb([
            {'date': 'TBD', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])
        self.assertEqual(tfm, {})
        self.assertEqual(drange, 'אין נתונים')

    def test_darush_date_header_as_native_datetime_object(self):
        # A cell genuinely formatted as an Excel Date (not typed as free text) comes
        # back from openpyxl as an actual datetime.datetime object, not a string like
        # "10.05.2026". str(datetime(...)) renders as ISO "2026-05-10 00:00:00", which
        # never matches parse_date's '.'/'/'-anchored regexes -> the ENTIRE date-block
        # (tutor, sessions, students) used to vanish silently, with no error at all.
        wb1 = make_darush_wb([
            {'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
        ])
        wb1.active.cell(1, 1, datetime(2026, 5, 10))   # real date object, not text
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(tfm, {'יניב': 'יניב כהן'})
        rems = by_type(diffs, 'להסיר')
        self.assertEqual([d['student'] for d in rems], ['עידו ברק'])
        self.assertIn('2026', drange)

    def test_yitzua_row3_seed_as_native_time_object(self):
        # Same underlying idea as above, but for the yitzua per-column time/subject
        # seed cell (row 3): a real dt_time object rather than a "16:00" string.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - זום',
             'row3': dt_time(16, 0), 'rows': [('S', 'דני לוי')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])

    def test_whitespace_only_tutor_cell_does_not_crash(self):
        # A darush tutor cell containing only spaces (looks blank in Excel, e.g. a
        # stray keystroke) is truthy and passed the old `if not tv: continue` guard,
        # but norm() collapses it to '' and tf.split()[0] raised IndexError. The
        # yitzua side already strips before checking truthiness and was never at risk.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': '   ',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)   # must not raise
        self.assertEqual(tfm, {})
        self.assertEqual(diffs, [])

    def test_build_report_on_fully_empty_comparison_does_not_crash(self):
        # End-to-end: the 'אין נתונים' fallback must flow all the way through the
        # Excel builder too, not just run_comparison's return value.
        import os, tempfile
        out_path = os.path.join(tempfile.mkdtemp(), 'out.xlsx')
        be.build_report([], {}, 'אין נתונים', out_path, [], [])
        self.assertTrue(os.path.exists(out_path))


# ═══════════════════════════════════════════════════════════════════════════════
# Fuzzy tutor-name substring match — diff attribution to the RESOLVED darush tutor
# ═══════════════════════════════════════════════════════════════════════════════

class TestFuzzyTutorNameAttribution(unittest.TestCase):
    # Root cause: sy['tutor'] is computed once at yitzua-parse time from yitzua's OWN
    # raw canon (e.g. "דקל"), before Pass 2 resolves which darush tutor it actually
    # matches (e.g. "דקלה" via the substring fallback). build_report groups/renders
    # rows strictly by tutor_full_map's full names, so any diff still carrying the raw,
    # unresolved canon as its 'tutor' value was silently absent from the whole report.

    def test_diff_tutor_field_uses_resolved_full_name_not_raw_canon(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'דקלה כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'דקל - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'תמר אזולאי')]},
        ]}])
        diffs, tfm, *_ = be.run_comparison(wb1, wb2)
        adds = by_type(diffs, 'להוסיף')
        self.assertEqual(len(adds), 1)
        self.assertEqual(adds[0]['tutor'], 'דקלה כהן')
        # The bug's actual symptom: the diff's tutor must be a value build_report can
        # actually find a row for — i.e. a member of tutor_full_map's own values.
        self.assertIn(adds[0]['tutor'], set(tfm.values()))

    def test_diff_tutor_field_correct_for_remove_type_too(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'דקלה כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'דקל - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, tfm, *_ = be.run_comparison(wb1, wb2)
        rems = by_type(diffs, 'להסיר')
        self.assertEqual(len(rems), 1)
        self.assertEqual(rems[0]['tutor'], 'דקלה כהן')

    def test_diff_tutor_field_correct_for_mark_red_type_too(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'דקלה כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN)]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'דקל - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי', RED)]},
        ]}])
        diffs, tfm, *_ = be.run_comparison(wb1, wb2)
        marks = by_type(diffs, 'לסמן באדום')
        self.assertEqual(len(marks), 1)
        self.assertEqual(marks[0]['tutor'], 'דקלה כהן')

    def test_fuzzy_time_match_tutor_field_was_already_correct(self):
        # Sanity check that the fix didn't change behavior for the OTHER fuzzy path
        # (±30 min fuzzy time with an EXACT canon match), which was never buggy since
        # sy['canon'] there always equals the resolved darush key's canon exactly.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - זום',
             'rows': [('T', '16:20'), ('S', 'דני לוי')]},
        ]}])
        diffs, tfm, *_ = be.run_comparison(wb1, wb2)
        rems = by_type(diffs, 'להסיר')
        self.assertEqual(rems[0]['tutor'], 'יניב כהן')


# ═══════════════════════════════════════════════════════════════════════════════
# extract_location / find_known_location — SKILL.md documents these but the test
# suite had ZERO coverage of them before this pass.
# ═══════════════════════════════════════════════════════════════════════════════

class TestLocationExtraction(unittest.TestCase):
    def test_realistic_tutor_dash_location_plus_note(self):
        # The realistic real-file shape: "tutor - location note", which is what
        # extract_location's docstring/design actually targets.
        self.assertEqual(be.extract_location('יניב - ירקון התבטל מחלה'), 'ירקון')

    def test_location_only_text_with_no_tutor_name_is_not_guessed(self):
        # SKILL.md's own worked example text ("ירקון התבטל מחלה", no dash, no tutor
        # name at all) currently returns None, NOT 'ירקון': Strategy 3 always treats
        # the FIRST word as "the tutor's name" and skips it when searching for a
        # location — by design, since 'מתן' is both a real branch AND a plausible
        # real tutor first name, and blindly checking word[0] would misattribute a
        # tutor's own name as a branch in that case. Documented here as the actual,
        # deliberately-conservative behavior (see SKILL.md correction in this pass).
        self.assertIsNone(be.extract_location('ירקון התבטל מחלה'))

    def test_dash_glued_location_with_non_location_second_word(self):
        self.assertIsNone(be.extract_location('זום-סמרה'))   # סמرה is a name, not a branch

    def test_multiline_multiple_locations_first_one_wins(self):
        self.assertEqual(be.extract_location('אדיר\nתל מונד +\n ניצני עוז'), 'תל מונד')

    def test_substitute_teacher_prefix_location_extracted_from_remainder(self):
        self.assertEqual(be.extract_location('דנה מחליפה את יניב - גאולים'), 'גאולים')

    def test_location_alias_normalization(self):
        self.assertEqual(be.extract_location('יניב - שרונה'), 'כפר יונה')
        self.assertEqual(be.extract_location('יניב - עמיאסף'), 'עמי אסף')
        self.assertEqual(be.extract_location('יניב - ניצני'), 'ניצני עוז')

    def test_multiword_location_preferred_over_single_word_prefix_collision(self):
        # "צור יצחק" must win as a whole, not get confused with "צורן" (different
        # branch) or truncated down to just "צור".
        self.assertEqual(be.extract_location('יניב - צור יצחק'), 'צור יצחק')
        self.assertEqual(be.extract_location('יניב - צורן'), 'צורן')


# ═══════════════════════════════════════════════════════════════════════════════
# tutor_canon "מחליפ/ה את X" (substitute teacher) — end-to-end, previously untested
# ═══════════════════════════════════════════════════════════════════════════════

class TestSubstituteTeacherCanon(unittest.TestCase):
    def test_substitute_session_attributed_to_original_tutor_not_the_substitute(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'דנה מחליפה את יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, tfm, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])
        # Only the ORIGINAL tutor ('יניב') should exist anywhere — the substitute
        # ('דנה') never gets her own tutor_full_map entry or report row, by design
        # (darush tracks students by original-tutor slot regardless of who subs in).
        self.assertEqual(tfm, {'יניב': 'יניב כהן'})


# ═══════════════════════════════════════════════════════════════════════════════
# is_junk — SKILL.md documents the '=counta(...)' formula example but it had zero
# direct or end-to-end test coverage before this pass.
# ═══════════════════════════════════════════════════════════════════════════════

class TestIsJunk(unittest.TestCase):
    def test_formula_artifact_is_junk(self):
        self.assertTrue(be.is_junk('=COUNTA(B2:B10)'))

    def test_bare_time_value_is_junk(self):
        self.assertTrue(be.is_junk('16:00'))

    def test_bare_location_name_is_junk(self):
        self.assertTrue(be.is_junk('זום'))

    def test_real_student_name_is_not_junk(self):
        self.assertFalse(be.is_junk('דני לוי'))

    def test_empty_and_none_are_junk(self):
        self.assertTrue(be.is_junk(''))
        self.assertTrue(be.is_junk(None))

    def test_formula_artifact_in_yitzua_produces_no_diff_end_to_end(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', '=COUNTA(B2:B10)')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])


# ═══════════════════════════════════════════════════════════════════════════════
# Attendance-merge determinism: duplicate students within one column / across
# merged yitzua columns for the same actual session
# ═══════════════════════════════════════════════════════════════════════════════

class TestDuplicateStudentsAndMergeDeterminism(unittest.TestCase):
    def test_duplicate_student_within_same_darush_column_last_row_wins(self):
        # Same student typed twice in ONE darush column (data-entry mistake), with
        # different attendance colors. Must not crash; the later row deterministically
        # wins (plain dict semantics), consistent with row processing order.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN), ('S', 'דני לוי', RED)]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי', RED)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)   # must not raise
        # darush's last (red) attendance matches yitzua's red -> no 'לסמן באדום'
        self.assertEqual(diffs, [])

    def test_yitzua_merged_columns_conflicting_attendance_last_column_wins(self):
        # Same student in TWO yitzua columns that merge into the same (date, canon,
        # time) session, with conflicting attendance colors. Documents the current
        # deterministic (column-processing-order) resolution — not a crash, not a
        # random result.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN)]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN)]},
            {'tutor_loc': 'יניב - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי', RED)]},   # same session, later column
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        marks = by_type(diffs, 'לסמן באדום')
        self.assertEqual(len(marks), 1)   # the later (red) column's status won the merge

    def test_yitzua_merge_backfills_location_from_later_column(self):
        # First column of the merge has no location info at all; the second (merged
        # into the same session) does. The merged session's location must not be lost.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'אורי כץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב',   # no dash/location
             'rows': [('T', '16:00'), ('S', 'אורי כץ')]},
            {'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'תמר אזולאי')]},   # extra student forces a diff
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        adds = by_type(diffs, 'להוסיף')
        self.assertEqual(len(adds), 1)
        self.assertEqual(adds[0]['location'], 'גאולים')


# ═══════════════════════════════════════════════════════════════════════════════
# Combinations of already-fixed features that neither prior pass tested together
# ═══════════════════════════════════════════════════════════════════════════════

class TestFeatureCombinations(unittest.TestCase):
    def test_single_yitzua_sheet_spanning_year_boundary(self):
        # The existing year-boundary regression test uses TWO separate week-sheets
        # (one per year). Here both dates live in day-header columns of the SAME
        # sheet, which exercises the (date, canon, time) keying and year-inference
        # dedup logic together within a single sheet's day_cols dict.
        wb1 = make_darush_wb([
            {'date': '29.12.2025', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': '05.01.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'תמר אזולאי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע_חוצה', 'columns': [
            {'day_header': 'יום שני 29.12.2025', 'tutor_loc': 'יניב - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': 'יום שני 05.01.2026', 'tutor_loc': 'יניב - זום',
             'rows': [('T', '16:00'), ('S', 'תמר אזולאי')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])
        self.assertIn('2025', drange)
        self.assertIn('2026', drange)

    def test_empty_session_and_missing_darush_session_coexist_for_same_tutor_day(self):
        # Same tutor, same date: one yitzua column is genuinely empty (-> reported in
        # empty_sessions) while a SEPARATE column at a different time has real
        # students darush has no session for at all (-> missing_darush_sessions).
        # Neither must suppress or interfere with the other.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'רות אבן',
             'rows': [('T', '16:00'), ('S', 'אבי כרמל')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'רות - זום',
             'rows': [('T', '16:00')]},   # empty column, same time as darush
            {'tutor_loc': 'רות - זום',
             'rows': [('T', '19:00'), ('S', 'בר זהבי')]},   # different time, no darush counterpart
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])
        self.assertEqual(len(empty), 1)
        self.assertEqual(empty[0]['canon'], 'רות')
        self.assertEqual(len(missing), 1)
        self.assertEqual(missing[0]['time'], '19:00')

    def test_single_character_tutor_first_name_end_to_end(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'א לוי',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'א - זום',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, tfm, *_ = be.run_comparison(wb1, wb2)   # must not raise
        self.assertEqual(diffs, [])
        self.assertEqual(tfm, {'א': 'א לוי'})


# ═══════════════════════════════════════════════════════════════════════════════
# Stress test #2: forces the O(darush) fuzzy-matching fallback branch to actually
# execute at scale. The original stress test's yitzua times always exactly match
# darush's, so Pass 1 (exact match) claims every session and the fuzzy code in Pass
# 2 (which scans the whole darush dict per unresolved session) never runs at all —
# this is the realistic worst case for that branch's performance.
# ═══════════════════════════════════════════════════════════════════════════════

class TestStressFuzzyPath(unittest.TestCase):
    def test_large_workbook_with_all_sessions_forced_through_fuzzy_time_match(self):
        import time as _time

        n_tutors = 80
        n_dates = 6
        n_students = 3

        FIRST_NAMES = ['דני', 'נועה', 'עידו', 'תמר', 'אורי', 'מאיה']
        LAST_NAMES = ['לוי', 'כהן', 'ברק', 'אזולאי', 'דגן', 'שני']

        def student_name(ti, di, si):
            idx = (ti * 97 + di * 13 + si * 3) % (len(FIRST_NAMES) * len(LAST_NAMES))
            first = FIRST_NAMES[idx % len(FIRST_NAMES)]
            last = LAST_NAMES[(idx // len(FIRST_NAMES)) % len(LAST_NAMES)]
            return f'{first} {last}'

        dates = [f'{10+d:02d}.05.2026' for d in range(n_dates)]
        darush_cols = []
        yitzua_cols = []
        for di, date in enumerate(dates):
            for ti in range(n_tutors):
                tutor_full = f'מורה{ti:03d} כהן'
                students = [student_name(ti, di, si) for si in range(n_students)]
                darush_cols.append({
                    'date': date if ti == 0 else None,
                    'tutor': tutor_full,
                    'rows': [('T', '16:00')] + [('S', s) for s in students],
                })
                # yitzua time is offset by 15 min -> exact-match (Pass 1) always
                # fails, forcing EVERY session through the fuzzy-time O(darush) scan.
                yitzua_cols.append({
                    'day_header': f'יום ראשון {date}' if ti == 0 else None,
                    'tutor_loc': f'מורה{ti:03d} - זום',
                    'rows': [('T', '16:15')] + [('S', s) for s in students],
                })

        wb1 = make_darush_wb(darush_cols)
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': yitzua_cols}])

        started = _time.time()
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        elapsed = _time.time() - started

        self.assertLess(elapsed, 30,
                         'fuzzy-time fallback path took unreasonably long at scale')
        self.assertEqual(diffs, [])   # rosters match exactly, only the time is fuzzy
        self.assertEqual(missing, [])
        self.assertEqual(len(tfm), n_tutors)


if __name__ == '__main__':
    unittest.main()
