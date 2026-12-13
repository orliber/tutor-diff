"""
Permanent regression suite for build_excel.py (run_comparison / clean_student_name /
names_match / etc). Pure stdlib unittest — no pytest, no new dependencies (see
requirements.txt: PyQt6 + openpyxl only).

Run with:  python3 -m unittest test_build_excel.py -v
"""

import os
import random
import tempfile
import unittest
from datetime import datetime, time as dt_time

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.styles.colors import Color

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

def _apply_rows(ws, col, start_row, rows, default_fill=None):
    """default_fill: the fill for a student whose row is the short ('S', name) form,
    i.e. a test that simply doesn't care about that student's attendance. An explicit
    third element — including an explicit None (= the tutor did not mark) — always wins."""
    row = start_row
    for item in rows:
        kind = item[0]
        if kind == 'T':
            ws.cell(row, col, item[1])
        elif kind == 'S':
            name = item[1]
            fill = item[2] if len(item) > 2 else default_fill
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
    """sheets: list of dicts {name, columns: [{day_header, tutor_loc, row3, rows}]}

    A student written in the short form ('S', name) is filled GREEN here — "the tutor
    marked attendance" is the normal state of ייצוא שיטס, and an unmarked student is a
    reported gap ('לסמן נוכחות') in its own right. Tests about rosters / matching would
    otherwise all drown in attendance gaps. To build an UNMARKED student, say so
    explicitly: ('S', name, None)."""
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
            _apply_rows(ws, col, 4, cspec.get('rows', []), default_fill=GREEN)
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
        # ...and the ייצוא lesson itself is not swallowed either: it matched nobody, so
        # it is reported as a lesson that exists only in ייצוא שיטס, under its own
        # (unrecognised) tutor name. Every lesson lands somewhere in the report.
        self.assertEqual([(m['canon'], m['time']) for m in missing], [('דנ', '16:00')])
        self.assertEqual(set(missing[0]['students']), {'שיר אבני'})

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
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        # No per-student 'להסיר' flood for a week ייצוא שיטס simply doesn't have...
        self.assertEqual(diffs, [])
        # ...but the lesson is not ignored either: one "no column for this date"
        # warning per tutor per date (see TestLessonOnlyInDarush for the details).
        self.assertEqual([(e['kind'], e['canon'], e['count']) for e in empty],
                         [('no_sheet', 'יניב', 1)])

    def test_darush_subject_used_when_session_missing_from_yitzua_entirely(self):
        # "דקל" is in MATH_TUTORS only -> tutor_subject(canon, None) would default
        # to מתמטיקה. darush's own slot label ("אנגלית") must win regardless, when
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

# ═══════════════════════════════════════════════════════════════════════════════
# ═══════════════════════════════════════════════════════════════════════════════
#
#   PAYMENT-CRITICAL COVERAGE
#
#   The report decides what tutors are paid for, so the rule these classes pin down
#   is: NOTHING IS DROPPED QUIETLY. Every lesson that is in one file and not in the
#   other, every unmarked attendance, every tutor that is new / unknown / has left —
#   ends up in the comparison result AND on a row of the Excel report.
#
#   Layout of this part:
#     TestAttendance              attendance not marked / marked differently
#     TestLessonOnlyInYitzua      lesson in the tutors' schedule, missing from דרוש תיקון
#     TestLessonOnlyInDarush      lesson in דרוש תיקון, missing from the schedule
#     TestRoster                  who is on the roster, new tutors, tutors who left
#     TestNewTutorsBasicChecks    every basic check, run for each new tutor
#     TestFormerTutors            tutors who left: gone from the roster, never hidden
#     TestNotices                 things that can't be compared are reported as such
#     TestReportCoverage          every gap really is written to the Excel file
#     TestNothingIsDroppedRandomized   the invariant, over many random schedules
#
# ═══════════════════════════════════════════════════════════════════════════════
# ═══════════════════════════════════════════════════════════════════════════════

YELLOW = 'FFFFFF00'
WHITE = 'FFFFFFFF'
D1, D2, D3 = '10.05.2026', '11.05.2026', '12.05.2026'
H1, H2, H3 = 'יום ראשון 10.05.2026', 'יום שני 11.05.2026', 'יום שלישי 12.05.2026'
DT1, DT2, DT3 = datetime(2026, 5, 10), datetime(2026, 5, 11), datetime(2026, 5, 12)


def read_report(path):
    """Read a generated report back: {sheet title: [row dicts]} for the table rows.
    'tutor' is carried down from the first row of each tutor's block (the report only
    prints the name once per block)."""
    wb = load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        rows, tutor = [], None
        for r in range(4, ws.max_row + 1):
            note = ws.cell(r, 5).value
            if note is None:
                continue
            name = ws.cell(r, 7).value
            if name:
                tutor = name
            loc = ws.cell(r, 4).value
            general = str(loc or '').startswith('כללי')   # a notice not tied to one tutor
            rows.append({'tutor': tutor, 'note': note, 'date': ws.cell(r, 6).value,
                         'loc': loc, 'general': general})
        out[ws.title] = rows
        out[ws.title + ':header'] = ws.cell(2, 4).value or ''
    return out


def run_and_report(testcase, wb1, wb2, date_range=None):
    """compare() + build_report() into a temp file; returns (result, report rows, counts)."""
    res = be.compare(wb1, wb2, date_range)
    testcase.assertTrue(res.accounting['balanced'], res.accounting)
    fd, path = tempfile.mkstemp(suffix='.xlsx')
    os.close(fd)
    testcase.addCleanup(lambda: os.path.exists(path) and os.remove(path))
    counts = be.build_report(res.differences, res.tutor_full_map, res.date_range_str, path,
                             res.empty_sessions, res.missing_darush_sessions, res.notices)
    return res, read_report(path), counts


def rows_of(report, sheet, tutor_first):
    return [r for r in report[sheet] if r['tutor'] == tutor_first and not r['general']]


def notes_of(report, sheet, tutor_first):
    return ' ## '.join(r['note'] for r in rows_of(report, sheet, tutor_first))


def sig(diffs):
    """Order-independent signature of a diff list."""
    return sorted((d['tutor'], d['date'], d['time'], d['type'], d['student']) for d in diffs)


# ═══════════════════════════════════════════════════════════════════════════════
# Attendance
# ═══════════════════════════════════════════════════════════════════════════════

class TestAttendance(unittest.TestCase):
    def test_tutor_who_marked_nothing_is_reported_even_when_roster_matches(self):
        # THE reported bug: יניב's lesson is identical in both files (nobody to add or
        # remove), but he never marked attendance. The old tool only showed "not
        # marked" next to students that also had to be ADDED, so this came out as
        # "ללא פערים" — the gap was invisible.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי', None), ('S', 'נועה שמש', None)]},
        ]}])
        res, report, counts = run_and_report(self, wb1, wb2)
        unmarked = by_type(res.differences, 'לסמן נוכחות')
        self.assertEqual({d['student'] for d in unmarked}, {'דני לוי', 'נועה שמש'})
        self.assertTrue(all(d['attendance'] == 'לא סומן' for d in unmarked))
        self.assertTrue(all(d['tutor'] == 'יניב כהן' for d in unmarked))
        self.assertEqual(len(res.differences), 2)   # and nothing else
        note = notes_of(report, 'מתמטיקה', 'יניב')
        self.assertIn('לא סומנה נוכחות', note)
        self.assertIn('דני לוי', note)
        self.assertIn('נועה שמש', note)
        self.assertNotIn('ללא פערים', note)
        self.assertEqual(counts['diffs'], 2)

    def test_only_the_unmarked_students_of_a_lesson_are_reported(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN), ('S', 'נועה שמש', RED),
                      ('S', 'רון בכר', None)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual([(d['type'], d['student']) for d in diffs],
                         [('לסמן נוכחות', 'רון בכר')])

    def test_marked_green_or_red_is_not_an_unmarked_gap(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN), ('S', 'נועה שמש', RED)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])

    def test_yellow_and_white_fills_count_as_not_marked(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי', YELLOW), ('S', 'נועה שמש', WHITE)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual({d['student'] for d in by_type(diffs, 'לסמן נוכחות')},
                         {'דני לוי', 'נועה שמש'})

    def test_unmarked_student_matched_by_fuzzy_name_is_reported(self):
        # the student is matched through the typo-tolerant path — still unmarked
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לבקוביץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לבקוביץ׳', None)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual([d['type'] for d in diffs], ['לסמן נוכחות'])

    def test_unmarked_student_matched_by_first_name_only_is_reported(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דנה לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דנה', None)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual([d['type'] for d in diffs], ['לסמן נוכחות'])

    def test_unmarked_lesson_matched_by_fuzzy_time_is_reported(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:20'), ('S', 'דני לוי', None)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual([(d['type'], d['student']) for d in diffs],
                         [('לסמן נוכחות', 'דני לוי')])

    def test_strikethrough_student_is_not_an_unmarked_gap(self):
        # struck-through = gave advance notice; there is nothing to mark
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN), ('S', 'רון בכר', None, True)]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(diffs, [])

    def test_student_to_add_keeps_its_unmarked_status(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'תמר אזולאי', None)]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        adds = by_type(res.differences, 'להוסיף')
        self.assertEqual([(d['student'], d['attendance']) for d in adds],
                         [('תמר אזולאי', 'לא סומן')])
        self.assertIn('תמר אזולאי ⬜יש לסמן', notes_of(report, 'מתמטיקה', 'יניב'))

    def test_absent_in_schedule_but_present_in_system_is_mark_red(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN)]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי', RED)]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual([(d['type'], d['student']) for d in res.differences],
                         [('לסמן באדום', 'דני לוי')])
        self.assertIn('יש לסמן באדום: 🔴 דני לוי', notes_of(report, 'מתמטיקה', 'יניב'))

    def test_present_in_schedule_but_absent_in_system_is_mark_green(self):
        # the mirror image of 'לסמן באדום' — it used not to be checked at all
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי', RED)]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN)]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual([(d['type'], d['student']) for d in res.differences],
                         [('לסמן בירוק', 'דני לוי')])
        self.assertIn('יש לסמן בירוק: 🟢 דני לוי', notes_of(report, 'מתמטיקה', 'יניב'))

    def test_same_attendance_in_both_files_is_not_a_gap(self):
        for fill in (GREEN, RED):
            with self.subTest(fill=fill):
                wb1 = make_darush_wb([
                    {'date': D1, 'tutor': 'יניב כהן',
                     'rows': [('T', '16:00'), ('S', 'דני לוי', fill)]},
                ])
                wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
                    {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
                     'rows': [('T', '16:00'), ('S', 'דני לוי', fill)]},
                ]}])
                diffs, *_ = be.run_comparison(wb1, wb2)
                self.assertEqual(diffs, [])

    def test_get_attendance_known_palette_shades(self):
        # every green / red of the Google Sheets palette, with and without alpha
        greens = ['00FF00', 'D9EAD3', 'B6D7A8', '93C47D', '6AA84F', '38761D', '274E13',
                  '9AC47A', '64FF00', '00B050', '92D050', 'C6EFCE']
        reds = ['FF0000', 'F4CCCC', 'EA9999', 'E06666', 'CC0000', '990000', '660000',
                'EE0000', 'E6B8AF', 'DD7E6B', 'CC4125', 'FFC7CE']
        for h in greens:
            for rgb in ('FF' + h, '00' + h, h, ('FF' + h).lower()):
                self.assertEqual(be.get_attendance(rgb), 'הגיע', rgb)
        for h in reds:
            for rgb in ('FF' + h, '00' + h, h, ('FF' + h).lower()):
                self.assertEqual(be.get_attendance(rgb), 'לא הגיע', rgb)

    def test_get_attendance_everything_else_is_not_marked(self):
        not_marked = [None, '', '00000000', 'FFFFFFFF', 'FF000000', 'FFFFFF00', 'FFFFF2CC',
                      'FFFF9900', 'FFFCE5CD', 'FF0000FF', 'FFCFE2F3', 'FF9900FF', 'FFD9D9D9',
                      'FFF3F3F3', 'FFEFEFEF', 'not-a-colour', 'FFGGHHII']
        for rgb in not_marked:
            self.assertEqual(be.get_attendance(rgb), 'לא סומן', rgb)

    def test_theme_colour_fill_does_not_crash_and_counts_as_not_marked(self):
        # A cell coloured from Excel's THEME palette has no RGB string at all in
        # openpyxl (fgColor.rgb is an error object) — must not crash the whole run.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי', None)]},
        ]}])
        wb2['שבוע1'].cell(5, 1).fill = PatternFill(fill_type='solid', fgColor=Color(theme=9))
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual([d['type'] for d in diffs], ['לסמן נוכחות'])

    def test_lesson_only_in_schedule_lists_students_with_their_attendance(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'),
                      ('T', '19:00'), ('S', 'אורי כץ', GREEN), ('S', 'בר סבן', RED),
                      ('S', 'גיא מור', None)]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(len(res.missing_darush_sessions), 1)
        self.assertEqual(res.missing_darush_sessions[0]['students'],
                         {'אורי כץ': 'הגיע', 'בר סבן': 'לא הגיע', 'גיא מור': 'לא סומן'})
        note = notes_of(report, 'מתמטיקה', 'יניב')
        self.assertIn('אורי כץ 🟢', note)
        self.assertIn('בר סבן 🔴', note)
        self.assertIn('גיא מור ⬜יש לסמן', note)


# ═══════════════════════════════════════════════════════════════════════════════
# A lesson in the tutors' schedule (ייצוא שיטס) that is missing from דרוש תיקון
# ═══════════════════════════════════════════════════════════════════════════════

class TestLessonOnlyInYitzua(unittest.TestCase):
    def _missing_keys(self, missing):
        return sorted((m['canon'], m['date'], m['time']) for m in missing)

    def test_tutor_has_another_lesson_that_day_in_darush(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '18:00'), ('S', 'מאיה כץ')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(self._missing_keys(res.missing_darush_sessions), [('ינון', DT1, '18:00')])
        self.assertIn('שיעור של 18:00', notes_of(report, 'מתמטיקה', 'ינון'))

    def test_tutor_has_no_lesson_at_all_that_day_in_darush(self):
        # THE reported bug (ינון, last month): the tutor exists in דרוש תיקון on OTHER
        # days, but on this day has nothing there — and one lesson in the schedule.
        # The old code only reported such a lesson when the tutor had another lesson
        # in דרוש תיקון on the SAME day; otherwise it hit a bare `continue`.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': D2, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': H2, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'tutor_loc': 'ינון - צורן',
             'rows': [('T', '17:00'), ('S', 'מאיה כץ'), ('S', 'עידו ברק')]},
        ]}])
        res, report, counts = run_and_report(self, wb1, wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual(self._missing_keys(res.missing_darush_sessions), [('ינון', DT2, '17:00')])
        m = res.missing_darush_sessions[0]
        self.assertEqual(m['tutor'], 'ינון לוי')
        self.assertEqual(m['subject'], 'מתמטיקה')
        self.assertEqual(m['location'], 'צורן')
        self.assertEqual(set(m['students']), {'מאיה כץ', 'עידו ברק'})
        rows = rows_of(report, 'מתמטיקה', 'ינון')
        self.assertEqual(len(rows), 1)
        self.assertIn('שיעור חסר בדרוש תיקון', rows[0]['note'])
        self.assertIn('17:00', rows[0]['note'])
        self.assertIn('מאיה כץ', rows[0]['note'])
        self.assertEqual(rows[0]['date'], '11.05')
        self.assertEqual(counts['missing_darush_sessions'], 1)

    def test_tutor_does_not_exist_in_darush_at_all(self):
        # A tutor whose lessons were never entered into the system: no column for them
        # anywhere in דרוש תיקון. Used to be invisible — no gap AND no row in the report.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'tutor_loc': 'ינון - צורן', 'rows': [('T', '17:00'), ('S', 'מאיה כץ')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(self._missing_keys(res.missing_darush_sessions), [('ינון', DT1, '17:00')])
        self.assertIn('ינון', res.tutor_full_map)
        self.assertIn('ינון', report['מתמטיקה:header'])
        rows = rows_of(report, 'מתמטיקה', 'ינון')
        self.assertEqual(len(rows), 1)
        self.assertIn('שיעור חסר בדרוש תיקון', rows[0]['note'])

    def test_day_with_no_darush_column_at_all_inside_the_checked_period(self):
        # דרוש תיקון has lessons on the 10th and the 12th, nothing on the 11th. A lesson
        # in the schedule on the 11th is inside the checked period and must be reported.
        # The old code skipped every ייצוא column whose date had no דרוש תיקון lesson.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'date': D3, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'day_header': H2, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'day_header': H3, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual(self._missing_keys(res.missing_darush_sessions), [('יניב', DT2, '16:00')])
        self.assertIn('11.05', [r['date'] for r in rows_of(report, 'מתמטיקה', 'יניב')])

    def test_lesson_outside_the_darush_period_is_another_week_not_a_gap(self):
        # ייצוא שיטס holds many weeks; דרוש תיקון covers 10–11.05 only. A lesson on the
        # 12th is not part of what is being checked.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'date': D2, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'day_header': H2, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'day_header': H3, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual((diffs, empty, missing), ([], [], []))

    def test_explicit_date_range_widens_the_checked_period(self):
        # ...unless the caller says the checked period is longer (the app's date filter,
        # or the range in the דרוש תיקון file name): then the 12th IS checked.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'day_header': H3, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ]}])
        *_, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(missing, [])
        *_, missing = be.run_comparison(wb1, wb2, (datetime(2026, 5, 1), datetime(2026, 5, 31)))
        self.assertEqual(self._missing_keys(missing), [('יניב', DT3, '16:00')])

    def test_date_range_from_filename(self):
        f = be.date_range_from_filename
        self.assertEqual(f('תוכנית-כיתה-2026-05-01-to-2026-05-31__1_.xlsx'),
                         (datetime(2026, 5, 1), datetime(2026, 5, 31)))
        self.assertEqual(f('/a/b/x-2025-12-28-to-2026-01-03.xlsx'),
                         (datetime(2025, 12, 28), datetime(2026, 1, 3)))
        self.assertIsNone(f('דרוש תיקון.xlsx'))
        self.assertIsNone(f('x-2026-13-01-to-2026-05-31.xlsx'))   # not a real date

    def test_every_lesson_of_a_fully_missing_day_is_reported_separately(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'date': D2, 'tutor': 'סיגל לוי', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'day_header': H2, 'tutor_loc': 'סיגל - זום', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
            {'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '14:00'), ('S', 'אורי כץ'), ('T', '15:30'), ('S', 'בר סבן'),
                      ('T', '17:00'), ('S', 'גיא מור')]},
        ]}])
        *_, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(self._missing_keys(missing),
                         [('יניב', DT2, '14:00'), ('יניב', DT2, '15:30'), ('יניב', DT2, '17:00')])

    def test_similar_tutor_names_are_never_mixed_up(self):
        # 'שיר' is a substring of 'שירי' — two different (new, English) tutors. שיר has a
        # 16:00 lesson in the schedule that is missing from דרוש תיקון; שירי has a 16:00
        # lesson in דרוש תיקון that is missing from the schedule. The typo-tolerant
        # tutor-name fallback used to pair them up: שיר's students were diffed against
        # שירי's roster and everything was attributed to שירי.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'שירי לוי', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
            {'tutor': 'שיר כהן', 'rows': [('T', '18:00'), ('S', 'גיא מור')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'שיר - זום',
             'rows': [('T', '16:00'), ('S', 'אורי כץ'), ('T', '18:00'), ('S', 'גיא מור')]},
            {'tutor_loc': 'שירי - זום', 'rows': [('T', '19:00'), ('S', 'נוי פז')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(sig(res.differences),
                         [('שירי לוי', DT1, '16:00', 'להסיר', 'טל אור')])
        self.assertEqual(self._missing_keys(res.missing_darush_sessions),
                         [('שיר', DT1, '16:00'), ('שירי', DT1, '19:00')])
        by_canon = {m['canon']: m for m in res.missing_darush_sessions}
        self.assertEqual(by_canon['שיר']['tutor'], 'שיר כהן')
        self.assertEqual(set(by_canon['שיר']['students']), {'אורי כץ'})
        self.assertIn('אורי כץ', notes_of(report, 'אנגלית', 'שיר'))
        self.assertNotIn('אורי כץ', notes_of(report, 'אנגלית', 'שירי'))
        self.assertIn('טל אור', notes_of(report, 'אנגלית', 'שירי'))

    def test_similar_tutor_names_when_only_one_is_in_darush(self):
        # שיר is on the roster but has no column in דרוש תיקון at all; שירי does. שיר's
        # schedule lesson at the hour of שירי's (unmatched) דרוש lesson must stay שיר's.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'שירי לוי', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'שיר - זום', 'rows': [('T', '16:00'), ('S', 'אורי כץ')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual(sig(diffs), [('שירי לוי', DT1, '16:00', 'להסיר', 'טל אור')])
        self.assertEqual(self._missing_keys(missing), [('שיר', DT1, '16:00')])

    def test_misspelled_unknown_tutor_name_still_matches_by_substring(self):
        # the typo tolerance itself is kept — for a name that is NOT a known tutor
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'אביבית כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'אביבי - זום', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual((diffs, empty, missing), ([], [], []))

    def test_time_slot_with_only_debris_is_not_a_lesson(self):
        # a formula artefact / a bare branch name under a time marker is not a lesson
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '19:00'), ('S', '=counta(A1:A9)'),
                      ('S', 'זום')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual((diffs, empty, missing), ([], [], []))

    def test_lesson_whose_students_all_gave_notice_is_not_a_lesson(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'),
                      ('T', '19:00'), ('S', 'אורי כץ', None, True)]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual((diffs, empty, missing), ([], [], []))

    def test_english_label_puts_the_missing_lesson_on_the_english_sheet(self):
        # ינון is a math tutor, but this schedule lesson is labelled English. It was
        # filed under English and then never drawn, because the English sheet only had
        # rows for tutors on the English roster.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '18:00 אנגלית'), ('S', 'מאיה כץ')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(res.missing_darush_sessions[0]['subject'], 'אנגלית')
        self.assertIn('מאיה כץ', notes_of(report, 'אנגלית', 'ינון'))


# ═══════════════════════════════════════════════════════════════════════════════
# A lesson in דרוש תיקון that is missing from the tutors' schedule (ייצוא שיטס)
# ═══════════════════════════════════════════════════════════════════════════════

class TestLessonOnlyInDarush(unittest.TestCase):
    def test_tutor_has_a_column_but_not_that_lesson(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '18:00'), ('S', 'מאיה כץ'),
                      ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(sig(res.differences),
                         [('ינון לוי', DT1, '18:00', 'להסיר', 'מאיה כץ'),
                          ('ינון לוי', DT1, '18:00', 'להסיר', 'עידו ברק')])
        note = notes_of(report, 'מתמטיקה', 'ינון')
        self.assertIn('בשיעור של 18:00 - להסיר את: מאיה כץ, עידו ברק', note)

    def test_tutor_has_no_column_at_all_in_the_schedule(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'tutor': 'ינון לוי', 'rows': [('T', '17:00'), ('S', 'מאיה כץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(sig(res.differences), [('ינון לוי', DT1, '17:00', 'להסיר', 'מאיה כץ')])
        self.assertIn('מאיה כץ', notes_of(report, 'מתמטיקה', 'ינון'))

    def test_tutor_has_lessons_on_other_days_only(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': D2, 'tutor': 'ינון לוי', 'rows': [('T', '17:00'), ('S', 'מאיה כץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': H2, 'tutor_loc': 'יניב - גאולים', 'rows': []},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(sig(diffs), [('ינון לוי', DT2, '17:00', 'להסיר', 'מאיה כץ')])

    def test_empty_schedule_column_is_reported_once_with_the_lesson_count(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '18:00'), ('S', 'מאיה כץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - גאולים', 'rows': [('T', '16:00'), ('T', '18:00')]},
        ]}])
        res, report, counts = run_and_report(self, wb1, wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual([(e['kind'], e['canon'], e['count']) for e in res.empty_sessions],
                         [('empty', 'ינון', 2)])
        self.assertIn('ייצוא שיטס ריק — יש 2 שיעורים בדרוש תיקון',
                      notes_of(report, 'מתמטיקה', 'ינון'))
        self.assertEqual(counts['empty_sessions'], 1)

    def test_date_with_no_schedule_column_is_reported_not_ignored(self):
        # The schedule sheet covers Sunday and Tuesday; דרוש תיקון also has a lesson on
        # Monday. There is nothing to compare it with — it used to be skipped without a
        # word ("that week isn't in the file"). Now: one clear warning per tutor per
        # date, with the number of lessons and their hours.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': D2, 'tutor': 'ינון לוי',
             'rows': [('T', '17:00'), ('S', 'מאיה כץ'), ('T', '15:00'), ('S', 'עידו ברק')]},
            {'date': D3, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': H3, 'tutor_loc': 'ינון - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual(len(res.empty_sessions), 1)
        e = res.empty_sessions[0]
        self.assertEqual((e['kind'], e['canon'], e['date'], e['count'], e['times']),
                         ('no_sheet', 'ינון', DT2, 2, ['15:00', '17:00']))
        rows = rows_of(report, 'מתמטיקה', 'ינון')
        self.assertEqual([r['date'] for r in rows], ['11.05'])
        self.assertIn('אין עמודה בייצוא שיטס לתאריך זה — 2 שיעורים בדרוש תיקון', rows[0]['note'])
        self.assertIn('15:00, 17:00', rows[0]['note'])
        self.assertTrue(any('אין עמודות לתאריכים' in n['text'] and '11.05.2026' in n['text']
                            for n in res.notices))

    def test_no_schedule_sheet_at_all_reports_every_tutor_and_date(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'tutor': 'שיר כהן', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
            {'date': D2, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(sorted((e['canon'], e['date'], e['subject']) for e in res.empty_sessions),
                         [('ינון', DT1, 'מתמטיקה'), ('ינון', DT2, 'מתמטיקה'),
                          ('שיר', DT1, 'אנגלית')])
        self.assertEqual(len(rows_of(report, 'מתמטיקה', 'ינון')), 2)
        self.assertEqual(len(rows_of(report, 'אנגלית', 'שיר')), 1)

    def test_not_in_system_note_on_a_lesson_missing_from_the_schedule(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'tutor': 'יניב כהן',
             'rows': [('T', '17:00'), ('S', 'מאיה כץ (לא נכנסת למערכת)'), ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual({(d['type'], d['student']) for d in diffs},
                         {('להסיר', 'עידו ברק'), ('לא מתעדכן', 'מאיה כץ')})

    def test_not_in_system_note_never_becomes_the_student_name(self):
        # Found while writing the test above: the name is the LONGEST piece left after
        # cutting the note out, and the note pattern stopped at "נכנס" — so
        # "מאיה כץ (לא נכנסת למערכת)" left "ת למערכת", which is longer than "מאיה כץ",
        # and the report said to enter a student called "ת למערכת" into the system.
        cases = {
            'מאיה כץ (לא נכנסת למערכת)': 'מאיה כץ',
            'דן לי לא נכנס למערכת': 'דן לי',
            'לא מתעדכנת במערכת - נועה שמש': 'נועה שמש',
            'רון בכר לא הצלחתי להכניס אותו למערכת': 'רון בכר',
            'טל אור - לא נכנסה': 'טל אור',
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                wb1 = make_darush_wb([
                    {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', raw)]},
                ])
                wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
                    {'day_header': H1, 'tutor_loc': 'סיגל - זום', 'rows': [('T', '16:00'), ('S', 'טל רום')]},
                ]}])
                diffs, *_ = be.run_comparison(wb1, wb2)
                self.assertEqual([(d['type'], d['student']) for d in diffs],
                                 [('לא מתעדכן', expected)])


# ═══════════════════════════════════════════════════════════════════════════════
# The roster
# ═══════════════════════════════════════════════════════════════════════════════

class TestRoster(unittest.TestCase):
    def test_tutors_who_left_are_off_the_roster(self):
        for name in ('נגה', 'דקל', 'איתן', 'עמרי'):
            with self.subTest(name=name):
                self.assertNotIn(name, be.MATH_TUTORS)
                self.assertNotIn(name, be.ENG_TUTORS)
                self.assertIn(name, be.FORMER_TUTORS)
                self.assertEqual(be.tutor_status(name), 'former')

    def test_gal_teaches_english_only(self):
        self.assertIn('גל', be.ENG_TUTORS)
        self.assertNotIn('גל', be.MATH_TUTORS)
        self.assertEqual(be.tutor_subject('גל', None), 'אנגלית')

    def test_new_tutors_are_on_the_right_roster(self):
        for name in ('אביבית', 'ינון'):
            with self.subTest(name=name):
                self.assertIn(name, be.MATH_TUTORS)
                self.assertNotIn(name, be.ENG_TUTORS)
                self.assertEqual(be.tutor_subject(name, None), 'מתמטיקה')
                self.assertEqual(be.tutor_status(name), 'active')
        for name in ('שיר', 'שירי'):
            with self.subTest(name=name):
                self.assertIn(name, be.ENG_TUTORS)
                self.assertNotIn(name, be.MATH_TUTORS)
                self.assertEqual(be.tutor_subject(name, None), 'אנגלית')
                self.assertEqual(be.tutor_status(name), 'active')

    def test_no_one_is_both_active_and_former(self):
        self.assertEqual((be.MATH_TUTORS | be.ENG_TUTORS) & set(be.FORMER_TUTORS), set())

    def test_slot_label_always_wins_over_the_roster(self):
        self.assertEqual(be.tutor_subject('גל', 'מתמטיקה'), 'מתמטיקה')
        self.assertEqual(be.tutor_subject('ינון', 'אנגלית'), 'אנגלית')
        self.assertEqual(be.tutor_subject('נגה', 'מתמטיקה'), 'מתמטיקה')

    def test_former_tutor_keeps_their_old_subject_as_default(self):
        self.assertEqual(be.tutor_subject('נגה', None), 'אנגלית')
        self.assertEqual(be.tutor_subject('דקל', None), 'מתמטיקה')
        self.assertEqual(be.tutor_subject('איתן', None), be.DEFAULT_SUBJECT)

    def test_unknown_tutor_defaults_and_is_flagged_unknown(self):
        self.assertEqual(be.tutor_subject('פלוני', None), be.DEFAULT_SUBJECT)
        self.assertEqual(be.tutor_status('פלוני'), 'unknown')

    def test_app_settings_lists_follow_the_roster(self):
        # the app's settings screen shows sorted(MATH_TUTORS) / sorted(ENG_TUTORS)
        self.assertEqual(sorted(be.MATH_TUTORS),
                         sorted(['אדיר', 'אלעד', 'דעאל', 'יניב', 'מיכאל', 'מיקה', 'נדב', 'ניצן',
                                 'עמית', 'קרן', 'אלכס', 'אביבית', 'ינון']))
        self.assertEqual(sorted(be.ENG_TUTORS),
                         sorted(['גריפין', 'סיגל', 'סמרה', 'ענבר', 'קמיל', 'נועה', 'ניצן', 'גל',
                                 'נעה', 'שיר', 'שירי']))


# ═══════════════════════════════════════════════════════════════════════════════
# New tutors: every basic check, for each of them
# ═══════════════════════════════════════════════════════════════════════════════

NEW_TUTORS = [('אביבית', 'מתמטיקה'), ('ינון', 'מתמטיקה'), ('שיר', 'אנגלית'), ('שירי', 'אנגלית')]
REASSIGNED_TUTORS = [('גל', 'אנגלית')]


class TestNewTutorsBasicChecks(unittest.TestCase):
    """One scenario that contains every kind of gap, run once per new tutor (and for
    גל, who is now English-only) — each gap must come out, on the right sheet, under
    the right name."""

    def _scenario(self, first):
        full = f'{first} ישראלי'
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': full,
             'rows': [('T', '15:00'), ('S', 'דני לוי', GREEN), ('S', 'נועה שמש'), ('S', 'עידו ברק'),
                      ('S', 'הדס נחום', GREEN),
                      ('T', '17:00'), ('S', 'רון בכר'), ('S', 'טל אור')]},       # only in darush
            {'date': D2, 'tutor': full, 'rows': [('T', '15:00'), ('S', 'יעל גבע')]},  # empty column
            {'date': D3, 'tutor': 'יניב כהן', 'rows': [('T', '15:00'), ('S', 'ליה רז')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': f'{first} - צורן',
             'rows': [('T', '15:00'), ('S', 'דני לוי', GREEN),     # same in both — no gap
                      ('S', 'נועה שמש', None),                    # attendance not marked
                      ('S', 'תמר אזולאי', GREEN),                 # to add
                      ('S', 'הדס נחום', RED),                     # mark red
                      ('T', '19:00'), ('S', 'אורי כץ', GREEN), ('S', 'בר סבן', None)]},  # only in yitzua
            {'day_header': H2, 'tutor_loc': f'{first} - צורן', 'rows': [('T', '15:00')]},
            {'day_header': H3, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '15:00'), ('S', 'ליה רז')]},
            {'tutor_loc': f'{first} - זום', 'rows': [('T', '16:00'), ('S', 'נוי פז')]},  # no darush that day
        ]}])
        return full, wb1, wb2

    def test_every_gap_type_is_found_and_reported_for_each_new_tutor(self):
        for first, subject in NEW_TUTORS + REASSIGNED_TUTORS:
            with self.subTest(tutor=first):
                full, wb1, wb2 = self._scenario(first)
                res, report, counts = run_and_report(self, wb1, wb2)
                mine = [d for d in res.differences if d['tutor'] == full]

                self.assertEqual(sig(mine), sorted([
                    (full, DT1, '15:00', 'לסמן נוכחות', 'נועה שמש'),
                    (full, DT1, '15:00', 'להוסיף', 'תמר אזולאי'),
                    (full, DT1, '15:00', 'להסיר', 'עידו ברק'),
                    (full, DT1, '15:00', 'לסמן באדום', 'הדס נחום'),
                    (full, DT1, '17:00', 'להסיר', 'רון בכר'),
                    (full, DT1, '17:00', 'להסיר', 'טל אור'),
                ]))
                self.assertEqual(len(res.differences), len(mine))   # יניב has no gaps
                self.assertTrue(all(d['subject'] == subject for d in mine))

                self.assertEqual(
                    sorted((m['tutor'], m['date'], m['time'], m['subject'], tuple(m['students']))
                           for m in res.missing_darush_sessions),
                    [(full, DT1, '19:00', subject, ('אורי כץ', 'בר סבן')),
                     (full, DT3, '16:00', subject, ('נוי פז',))])
                self.assertEqual(
                    [(e['kind'], e['tutor'], e['date'], e['count'], e['subject'])
                     for e in res.empty_sessions],
                    [('empty', full, DT2, 1, subject)])
                self.assertEqual([n for n in res.notices if n['level'] != 'info'], [])

                # ...and all of it is on the tutor's rows of the right sheet
                other = 'אנגלית' if subject == 'מתמטיקה' else 'מתמטיקה'
                self.assertEqual(rows_of(report, other, first), [])
                self.assertIn(first, report[subject + ':header'])
                note = notes_of(report, subject, first)
                for expected in (
                        'בשיעור של 15:00', 'להוסיף את: תמר אזולאי 🟢', 'להסיר את: עידו ברק',
                        'יש לסמן באדום: 🔴 הדס נחום', 'לא סומנה נוכחות: ⬜ נועה שמש',
                        'בשיעור של 17:00 - להסיר את: רון בכר, טל אור',
                        'שיעור של 19:00 קיים בייצוא שיטס בלבד', 'אורי כץ 🟢', 'בר סבן ⬜יש לסמן',
                        'שיעור של 16:00 קיים בייצוא שיטס בלבד', 'נוי פז',
                        'ייצוא שיטס ריק — יש 1 שיעור בדרוש תיקון'):
                    self.assertIn(expected, note)
                self.assertNotIn('ללא פערים', note)
                self.assertEqual(counts, {'diffs': 6, 'missing_darush_sessions': 2,
                                          'empty_sessions': 1, 'notices': len(res.notices)})

    def test_new_tutor_with_matching_files_shows_no_gaps_row(self):
        for first, subject in NEW_TUTORS + REASSIGNED_TUTORS:
            with self.subTest(tutor=first):
                wb1 = make_darush_wb([
                    {'date': D1, 'tutor': f'{first} ישראלי',
                     'rows': [('T', '15:00'), ('S', 'דני לוי')]},
                ])
                wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
                    {'day_header': H1, 'tutor_loc': f'{first} - צורן',
                     'rows': [('T', '15:00'), ('S', 'דני לוי')]},
                ]}])
                res, report, _ = run_and_report(self, wb1, wb2)
                self.assertEqual(res.as_tuple()[0], [])
                self.assertEqual([r['note'] for r in rows_of(report, subject, first)], ['ללא פערים'])

    def test_new_tutor_only_in_schedule_is_reported_on_their_own_sheet(self):
        for first, subject in NEW_TUTORS + REASSIGNED_TUTORS:
            with self.subTest(tutor=first):
                wb1 = make_darush_wb([
                    {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '15:00'), ('S', 'ליה רז')]},
                ])
                wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
                    {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
                     'rows': [('T', '15:00'), ('S', 'ליה רז')]},
                    {'tutor_loc': f'{first} - צורן', 'rows': [('T', '15:00'), ('S', 'דני לוי')]},
                ]}])
                res, report, _ = run_and_report(self, wb1, wb2)
                self.assertEqual([(m['canon'], m['subject']) for m in res.missing_darush_sessions],
                                 [(first, subject)])
                self.assertIn('דני לוי', notes_of(report, subject, first))

    def test_new_tutor_only_in_darush_is_reported_on_their_own_sheet(self):
        for first, subject in NEW_TUTORS + REASSIGNED_TUTORS:
            with self.subTest(tutor=first):
                wb1 = make_darush_wb([
                    {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '15:00'), ('S', 'ליה רז')]},
                    {'tutor': f'{first} ישראלי', 'rows': [('T', '15:00'), ('S', 'דני לוי')]},
                ])
                wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
                    {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
                     'rows': [('T', '15:00'), ('S', 'ליה רז')]},
                ]}])
                res, report, _ = run_and_report(self, wb1, wb2)
                self.assertEqual([(d['type'], d['student'], d['subject']) for d in res.differences],
                                 [('להסיר', 'דני לוי', subject)])
                self.assertIn('להסיר את: דני לוי', notes_of(report, subject, first))


# ═══════════════════════════════════════════════════════════════════════════════
# Tutors who left
# ═══════════════════════════════════════════════════════════════════════════════

class TestFormerTutors(unittest.TestCase):
    def test_former_tutor_absent_from_files_is_nowhere_in_the_report(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'תמר אזולאי')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        everything = ' '.join(r['note'] for s in ('מתמטיקה', 'אנגלית') for r in report[s])
        everything += report['מתמטיקה:header'] + report['אנגלית:header']
        for name in ('נגה', 'דקל', 'איתן'):
            self.assertNotIn(name, everything)
            self.assertNotIn(name, res.tutor_full_map)
        self.assertEqual([n for n in res.notices if n['kind'] == 'former_tutor'], [])
        absent = [n for n in res.notices if n['kind'] == 'absent_tutors']
        self.assertEqual(len(absent), 1)
        for name in ('נגה', 'דקל', 'איתן'):       # a former tutor is not "missing"
            self.assertNotIn(name, absent[0]['text'])

    def test_former_tutor_still_in_both_files_is_compared_and_flagged(self):
        # נגה left, but still has a lesson in both files with a gap. The gap must be
        # reported like anyone else's — and the fact that she still appears is itself
        # flagged. On the ENGLISH sheet (her old subject), not dumped under math.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'נגה לוי',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'נגה - זום', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(sig(res.differences), [('נגה לוי', DT1, '16:00', 'להסיר', 'עידו ברק')])
        self.assertEqual(res.differences[0]['subject'], 'אנגלית')
        former = [n for n in res.notices if n['kind'] == 'former_tutor']
        self.assertEqual([n['canon'] for n in former], ['נגה'])
        self.assertIn('נגה לוי', former[0]['text'])
        note = notes_of(report, 'אנגלית', 'נגה')
        self.assertIn('הוסר/ה מרשימת המתרגלים', note)
        self.assertIn('להסיר את: עידו ברק', note)
        self.assertEqual(rows_of(report, 'מתמטיקה', 'נגה'), [])

    def test_former_tutor_with_matching_files_is_still_flagged(self):
        # no gap between the files — but a lesson registered for someone who left is
        # exactly what the coordinator has to hear about
        for first, sheet in (('נגה', 'אנגלית'), ('דקל', 'מתמטיקה'), ('איתן', 'מתמטיקה')):
            with self.subTest(tutor=first):
                wb1 = make_darush_wb([
                    {'date': D1, 'tutor': f'{first} לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
                ])
                wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
                    {'day_header': H1, 'tutor_loc': f'{first} - זום',
                     'rows': [('T', '16:00'), ('S', 'דני לוי')]},
                ]}])
                res, report, _ = run_and_report(self, wb1, wb2)
                self.assertEqual(res.differences, [])
                self.assertEqual([n['canon'] for n in res.notices if n['kind'] == 'former_tutor'],
                                 [first])
                note = notes_of(report, sheet, first)
                self.assertIn('הוסר/ה מרשימת המתרגלים', note)
                self.assertIn('1 שיעורים בדרוש תיקון', note)
                self.assertNotIn('ללא פערים', note)

    def test_former_tutor_only_in_darush_lesson_is_reported(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'tutor': 'דקל אבני', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(sig(res.differences), [('דקל אבני', DT1, '16:00', 'להסיר', 'דני לוי')])
        note = notes_of(report, 'מתמטיקה', 'דקל')
        self.assertIn('להסיר את: דני לוי', note)
        self.assertIn('הוסר/ה מרשימת המתרגלים', note)

    def test_former_tutor_only_in_schedule_lesson_is_reported(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
            {'tutor_loc': 'איתן - צורן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual([(m['canon'], m['time']) for m in res.missing_darush_sessions],
                         [('איתן', '16:00')])
        self.assertEqual([n['canon'] for n in res.notices if n['kind'] == 'former_tutor'], ['איתן'])
        note = notes_of(report, 'מתמטיקה', 'איתן')
        self.assertIn('שיעור חסר בדרוש תיקון', note)
        self.assertIn('הוסר/ה מרשימת המתרגלים', note)

    def test_former_tutor_name_does_not_capture_a_current_tutors_lessons(self):
        # 'גל' (current, English) next to former tutors in the same file: each keeps
        # their own lessons and their own sheet.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'גל שחר', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
            {'tutor': 'נגה לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'גל - זום', 'rows': [('T', '16:00'), ('S', 'טל אור'), ('S', 'נוי פז')]},
            {'tutor_loc': 'נגה - זום', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(sig(res.differences), [('גל שחר', DT1, '16:00', 'להוסיף', 'נוי פז')])
        self.assertEqual(res.differences[0]['subject'], 'אנגלית')
        self.assertIn('נוי פז', notes_of(report, 'אנגלית', 'גל'))
        self.assertEqual(rows_of(report, 'מתמטיקה', 'גל'), [])


# ═══════════════════════════════════════════════════════════════════════════════
# Notices: what cannot be compared is reported as such
# ═══════════════════════════════════════════════════════════════════════════════

class TestNotices(unittest.TestCase):
    def test_unknown_tutor_is_compared_and_flagged(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'רותם דגן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'רותם - זום', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual(sig(res.differences), [('רותם דגן', DT1, '16:00', 'להסיר', 'עידו ברק')])
        self.assertEqual([n['canon'] for n in res.notices if n['kind'] == 'unknown_tutor'], ['רותם'])
        note = notes_of(report, 'מתמטיקה', 'רותם')
        self.assertIn('אינו/ה ברשימת המתרגלים', note)
        self.assertIn('להסיר את: עידו ברק', note)

    def test_active_tutors_get_no_roster_notice(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'tutor': 'שירי כהן', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - זום', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'tutor_loc': 'שירי - זום', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual([n for n in res.notices if n['level'] != 'info'], [])

    def test_roster_tutors_missing_from_both_files_are_listed_as_info(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'tutor_loc': 'שיר - זום', 'rows': [('T', '16:00')]},     # has a column: not absent
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        absent = [n for n in res.notices if n['kind'] == 'absent_tutors']
        self.assertEqual(len(absent), 1)
        self.assertEqual(absent[0]['level'], 'info')
        self.assertIn('ינון', absent[0]['text'])
        self.assertIn('שירי', absent[0]['text'])
        self.assertNotIn('יניב', absent[0]['text'])
        self.assertNotIn('שיר,', absent[0]['text'] + ',')   # שיר has a (empty) column
        self.assertTrue(any(r['general'] and 'ינון' in r['note'] for r in report['מתמטיקה']))

    def test_unreadable_darush_date_header_is_reported(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': 'שבוע הבא', 'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertTrue(any('שבוע הבא' in n['text'] and 'לא נבדקו' in n['text'] for n in res.notices))

    def test_unreadable_schedule_day_header_is_reported(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': 'יום שני', 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertTrue(any("'יום שני'" in n['text'] for n in res.notices))

    def test_names_with_no_lesson_time_are_reported(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('S', 'אורי כץ'), ('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('S', 'בר סבן'), ('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res = be.compare(wb1, wb2)
        texts = [n['text'] for n in res.notices if n['kind'] == 'data']
        self.assertTrue(any('דרוש תיקון' in t and 'אורי כץ' in t for t in texts))
        self.assertTrue(any('ייצוא שיטס' in t and 'בר סבן' in t for t in texts))
        self.assertEqual(res.differences, [])

    def test_second_darush_sheet_is_reported_as_not_checked(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        ws = wb1.create_sheet('סניף ב')
        ws.cell(1, 1, D2); ws.cell(2, 1, 'ינון לוי'); ws.cell(5, 1, '16:00'); ws.cell(6, 1, 'מאיה כץ')
        wb1.create_sheet('הסברים').cell(1, 1, 'טקסט חופשי')
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res = be.compare(wb1, wb2)
        texts = [n['text'] for n in res.notices if n['kind'] == 'data']
        self.assertTrue(any('סניף ב' in t for t in texts))
        self.assertFalse(any('הסברים' in t for t in texts))

    def test_ignored_schedule_header_is_not_a_tutor(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'tutor_loc': 'הערות', 'rows': [('T', '16:00'), ('S', 'להביא מחשבון')]},
        ]}])
        diffs, tfm, drange, empty, missing = be.run_comparison(wb1, wb2)
        self.assertEqual((diffs, empty, missing), ([], [], []))

    def test_run_comparison_is_compare_without_the_notices(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'נגה לוי', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'נגה - זום', 'rows': [('T', '16:00'), ('S', 'תמר אזולאי')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual(be.run_comparison(wb1, wb2), res.as_tuple())
        self.assertEqual(len(res.as_tuple()), 5)


# ═══════════════════════════════════════════════════════════════════════════════
# The Excel report really contains every gap
# ═══════════════════════════════════════════════════════════════════════════════

class TestReportCoverage(unittest.TestCase):
    def _tmp(self):
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
        self.addCleanup(lambda: os.path.exists(path) and os.remove(path))
        return path

    def _diff(self, tutor, subject, student='דני לוי', gap='להוסיף', time='16:00', att='הגיע'):
        return {'tutor': tutor, 'date': DT1, 'time': time, 'type': gap, 'student': student,
                'attendance': att, 'subject': subject, 'location': 'זום'}

    def test_english_gap_of_a_math_roster_tutor_is_written(self):
        # יניב is on the math roster only. An English-labelled lesson of his used to be
        # filtered into the English sheet's data and then never drawn.
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00 אנגלית'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - גאולים',
             'rows': [('T', '16:00 אנגלית'), ('S', 'דני לוי'), ('S', 'תמר אזולאי')]},
        ]}])
        res, report, counts = run_and_report(self, wb1, wb2)
        self.assertTrue(all(d['subject'] == 'אנגלית' for d in res.differences))
        note = notes_of(report, 'אנגלית', 'יניב')
        self.assertIn('להוסיף את: תמר אזולאי', note)
        self.assertIn('להסיר את: עידו ברק', note)
        self.assertEqual(counts['diffs'], 2)
        # and his own (math) sheet still lists him, with nothing to fix there
        self.assertEqual([r['note'] for r in rows_of(report, 'מתמטיקה', 'יניב')], ['ללא פערים'])

    def test_math_gap_of_an_english_roster_tutor_is_written(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'שירי לוי', 'rows': [('T', '16:00 מתמטיקה'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'שירי - זום',
             'rows': [('T', '16:00 מתמטיקה'), ('S', 'דני לוי'), ('S', 'תמר אזולאי')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertIn('להוסיף את: תמר אזולאי', notes_of(report, 'מתמטיקה', 'שירי'))

    def test_gap_of_a_tutor_missing_from_tutor_full_map_is_still_written(self):
        # belt and braces: even a diff whose tutor is in no map at all gets a row
        path = self._tmp()
        counts = be.build_report([self._diff('פלוני אלמוני', 'אנגלית')], {}, 'x', path, [], [])
        report = read_report(path)
        self.assertIn('להוסיף את: דני לוי', notes_of(report, 'אנגלית', 'פלוני'))
        self.assertEqual(counts['diffs'], 1)

    def test_gap_with_an_unexpected_subject_goes_to_the_default_sheet(self):
        path = self._tmp()
        be.build_report([self._diff('יניב כהן', 'מדעים')], {'יניב': 'יניב כהן'}, 'x', path, [], [])
        self.assertIn('דני לוי', notes_of(read_report(path), be.DEFAULT_SUBJECT, 'יניב'))

    def test_gap_with_an_unexpected_type_is_still_printed(self):
        path = self._tmp()
        be.build_report([self._diff('יניב כהן', 'מתמטיקה', gap='סוג חדש')],
                        {'יניב': 'יניב כהן'}, 'x', path, [], [])
        note = notes_of(read_report(path), 'מתמטיקה', 'יניב')
        self.assertIn('סוג חדש', note)
        self.assertIn('דני לוי', note)

    def test_every_gap_type_has_its_own_text(self):
        ds = [self._diff('יניב כהן', 'מתמטיקה', student=f'תלמיד {i}', gap=g, att=None)
              for i, g in enumerate(be.ALL_GAP_TYPES)]
        note = be.build_note(ds)
        for i in range(len(be.ALL_GAP_TYPES)):
            self.assertIn(f'תלמיד {i}', note)
        self.assertEqual(note.count(' | '), len(be.ALL_GAP_TYPES) - 1)

    def test_warnings_of_a_tutor_missing_from_tutor_full_map_are_still_written(self):
        path = self._tmp()
        empty = [{'kind': 'empty', 'date': DT1, 'canon': 'פלוני', 'tutor': 'פלוני', 'subject': 'אנגלית',
                  'location': None, 'count': 3}]
        missing = [{'kind': 'missing_darush', 'date': DT2, 'canon': 'אלמוני', 'tutor': 'אלמוני',
                    'time': '17:00', 'subject': 'מתמטיקה', 'location': 'זום',
                    'students': {'דני לוי': 'הגיע'}}]
        counts = be.build_report([], {}, 'x', path, empty, missing)
        report = read_report(path)
        self.assertIn('יש 3 שיעורים בדרוש תיקון', notes_of(report, 'אנגלית', 'פלוני'))
        self.assertIn('שיעור של 17:00', notes_of(report, 'מתמטיקה', 'אלמוני'))
        self.assertEqual((counts['empty_sessions'], counts['missing_darush_sessions']), (1, 1))

    def test_old_style_warning_items_without_kind_still_render(self):
        # entries shaped the way they were before 'kind'/'students' existed
        self.assertEqual(be.warning_kind({'count': 2}), 'empty')
        self.assertEqual(be.warning_kind({'time': '16:00'}), 'missing_darush')
        self.assertIn('יש 2 שיעורים', be.warning_text({'count': 2}))
        self.assertIn('יש 1 שיעור ', be.warning_text({'count': 1}))
        self.assertEqual(be.warning_text({'time': '16:00'}),
                         'שיעור חסר בדרוש תיקון — שיעור של 16:00 קיים בייצוא שיטס בלבד')

    def test_notices_are_written_to_the_report(self):
        path = self._tmp()
        notices = [{'kind': 'data', 'level': 'warn', 'text': 'התראה כללית', 'tutor': None, 'canon': None},
                   {'kind': 'former_tutor', 'level': 'warn', 'text': 'התראת מתרגל', 'tutor': 'נגה לוי',
                    'canon': 'נגה'}]
        counts = be.build_report([], {'נגה': 'נגה לוי'}, 'x', path, [], [], notices)
        report = read_report(path)
        self.assertEqual(counts['notices'], 2)
        for sheet in ('מתמטיקה', 'אנגלית'):
            self.assertTrue(any(r['note'] == 'התראה כללית' for r in report[sheet]))
        self.assertIn('התראת מתרגל', notes_of(report, 'אנגלית', 'נגה'))

    def test_report_counts_match_everything_handed_in(self):
        full, wb1, wb2 = TestNewTutorsBasicChecks()._scenario('ינון')
        res, report, counts = run_and_report(self, wb1, wb2)
        self.assertEqual(counts['diffs'], len(res.differences))
        self.assertEqual(counts['empty_sessions'], len(res.empty_sessions))
        self.assertEqual(counts['missing_darush_sessions'], len(res.missing_darush_sessions))
        self.assertEqual(counts['notices'], len(res.notices))


# ═══════════════════════════════════════════════════════════════════════════════
# The invariant itself, over many random schedules
# ═══════════════════════════════════════════════════════════════════════════════

class TestNothingIsDroppedRandomized(unittest.TestCase):
    """Builds random pairs of files from a known 'truth' (which lessons exist on which
    side, with which students and which attendance colour), computes by hand what the
    report MUST contain, and checks the tool's output against it exactly — both the
    comparison result and the rows of the Excel file.

    The tutor mix is deliberately awkward: new tutors, similar names (שיר/שירי), a
    tutor who left, and one nobody has heard of."""

    TUTORS = ['יניב', 'ינון', 'אביבית', 'שיר', 'שירי', 'גל', 'ניצן', 'נגה', 'דקל', 'רותם']
    DATES = [datetime(2026, 5, d) for d in (3, 4, 5, 6, 7)]
    DAYS = ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי']
    TIMES = ['13:00', '14:30', '16:00', '17:30', '19:00']     # 90 min apart: never "fuzzy"
    STUDENTS = ['אביגיל רוזנברג', 'בועז שטיין', 'גלעד מזרחי', 'דורית פרידמן', 'הילה וקנין',
                'זיו קליין', 'חנן ביטון', 'טליה גולן', 'יובל אוחיון', 'כרמל סויסה',
                'ליאור בן דוד', 'מעיין חדד', 'נתנאל פרץ', 'סהר אלמוג', 'עופרי דהן',
                'פזית שושן', 'צליל ורדי', 'קורל טנא', 'רעות יוסף', 'שקד מלכה']
    Y_FILLS = [GREEN, GREEN, RED, None]
    D_FILLS = [None, None, GREEN, RED]
    ATT = {GREEN: 'הגיע', RED: 'לא הגיע', None: 'לא סומן'}

    def test_student_pool_names_never_fuzzy_match_each_other(self):
        # otherwise the hand-computed expectation below would be wrong, not the tool
        for i, a in enumerate(self.STUDENTS):
            for b in self.STUDENTS[i + 1:]:
                self.assertFalse(be.names_match(a, b), (a, b))

    def _build(self, rng):
        darush, yitzua = {}, {}     # (date, canon, time) -> {student: fill}
        skipped_date = rng.choice(self.DATES + [None])      # a day the schedule sheet omits
        for date in self.DATES:
            for canon in self.TUTORS:
                for t in self.TIMES:
                    if rng.random() > 0.35:
                        continue
                    side = rng.choice(['both', 'both', 'both', 'darush', 'yitzua'])
                    d_sts, y_sts = {}, {}
                    for st in rng.sample(self.STUDENTS, rng.randint(1, 4)):
                        where = side if side != 'both' else rng.choice(
                            ['both', 'both', 'both', 'darush', 'yitzua'])
                        if where in ('both', 'darush'):
                            d_sts[st] = rng.choice(self.D_FILLS)
                        if where in ('both', 'yitzua'):
                            y_sts[st] = rng.choice(self.Y_FILLS)
                    if d_sts:
                        darush[(date, canon, t)] = d_sts
                    if y_sts and date != skipped_date:
                        yitzua[(date, canon, t)] = y_sts

        full = {c: f'{c} כהן' for c in self.TUTORS}
        d_cols = []
        for date in self.DATES:
            first = True
            for canon in self.TUTORS:
                lessons = sorted((k[2], v) for k, v in darush.items() if k[:2] == (date, canon))
                if not lessons:
                    continue
                rows = []
                for t, sts in lessons:
                    rows.append(('T', t))
                    rows += [('S', n, f) for n, f in sts.items()]
                d_cols.append({'date': date.strftime('%d.%m.%Y') if first else None,
                               'tutor': full[canon], 'rows': rows})
                first = False
        y_cols = []
        for date, day in zip(self.DATES, self.DAYS):
            if date == skipped_date:
                continue
            first = True
            for canon in self.TUTORS:
                lessons = sorted((k[2], v) for k, v in yitzua.items() if k[:2] == (date, canon))
                if not lessons and not first:
                    continue
                rows = []
                for t, sts in lessons:
                    rows.append(('T', t))
                    rows += [('S', n, f) for n, f in sts.items()]
                y_cols.append({'day_header': f"יום {day} {date.strftime('%d.%m.%Y')}" if first else None,
                               'tutor_loc': f'{canon} - זום' if lessons else 'הערות', 'rows': rows})
                first = False
        wb1 = make_darush_wb(d_cols)
        wb2 = make_yitzua_wb([{'name': 'שבוע', 'columns': y_cols}])
        return darush, yitzua, skipped_date, full, wb1, wb2

    def _expected(self, darush, yitzua, skipped_date, full):
        d_dates = sorted({k[0] for k in darush})
        if not d_dates:
            return set(), set(), set()
        lo, hi = d_dates[0], d_dates[-1]
        d_tutors = {k[1] for k in darush}
        name = lambda c: full[c] if c in d_tutors else c
        diffs, missing, no_sheet = set(), set(), {}
        for key, y_sts in yitzua.items():
            date, canon, t = key
            if not (lo <= date <= hi):
                continue
            if key not in darush:
                missing.add((name(canon), date, t, frozenset(y_sts)))
                continue
            d_sts = darush[key]
            for st, yf in y_sts.items():
                if st not in d_sts:
                    diffs.add((name(canon), date, t, 'להוסיף', st))
                elif yf is None:
                    diffs.add((name(canon), date, t, 'לסמן נוכחות', st))
                elif yf == RED and d_sts[st] == GREEN:
                    diffs.add((name(canon), date, t, 'לסמן באדום', st))
                elif yf == GREEN and d_sts[st] == RED:
                    diffs.add((name(canon), date, t, 'לסמן בירוק', st))
            for st in d_sts:
                if st not in y_sts:
                    diffs.add((name(canon), date, t, 'להסיר', st))
        for key, d_sts in darush.items():
            date, canon, t = key
            if key in yitzua:
                continue
            if date == skipped_date:
                no_sheet.setdefault((name(canon), date), []).append(t)
            else:
                for st in d_sts:
                    diffs.add((name(canon), date, t, 'להסיר', st))
        return diffs, missing, {(k[0], k[1], len(v)) for k, v in no_sheet.items()}

    def test_result_and_report_match_the_hand_computed_truth(self):
        for seed in range(60):
            with self.subTest(seed=seed):
                rng = random.Random(seed)
                darush, yitzua, skipped_date, full, wb1, wb2 = self._build(rng)
                exp_diffs, exp_missing, exp_no_sheet = self._expected(darush, yitzua, skipped_date, full)
                res, report, counts = run_and_report(self, wb1, wb2)

                got_diffs = [(d['tutor'], d['date'], d['time'], d['type'], d['student'])
                             for d in res.differences]
                self.assertEqual(len(got_diffs), len(set(got_diffs)), 'duplicate diffs')
                self.assertEqual(set(got_diffs), exp_diffs)
                self.assertEqual({(m['tutor'], m['date'], m['time'], frozenset(m['students']))
                                  for m in res.missing_darush_sessions}, exp_missing)
                self.assertEqual(len(res.missing_darush_sessions), len(exp_missing))
                self.assertEqual({(e['tutor'], e['date'], e['count']) for e in res.empty_sessions},
                                 exp_no_sheet)
                self.assertTrue(all(e['kind'] == 'no_sheet' for e in res.empty_sessions))

                # every gap is on a row of the Excel report, on its subject's sheet
                self.assertEqual(counts['diffs'], len(exp_diffs))
                self.assertEqual(counts['missing_darush_sessions'], len(exp_missing))
                self.assertEqual(counts['empty_sessions'], len(exp_no_sheet))
                for d in res.differences:
                    rows = [r for r in rows_of(report, d['subject'], d['tutor'].split()[0])
                            if r['date'] == d['date'].strftime('%d.%m')
                            and r['note'].startswith(f"בשיעור של {d['time']} ")]
                    self.assertEqual(len(rows), 1, d)
                    self.assertIn(d['student'], rows[0]['note'])
                for m in res.missing_darush_sessions:
                    rows = [r for r in rows_of(report, m['subject'], m['tutor'].split()[0])
                            if r['date'] == m['date'].strftime('%d.%m')
                            and f"שיעור של {m['time']} קיים" in r['note']]
                    self.assertEqual(len(rows), 1, m)
                    for st in m['students']:
                        self.assertIn(st, rows[0]['note'])
                for e in res.empty_sessions:
                    rows = [r for r in rows_of(report, e['subject'], e['tutor'].split()[0])
                            if r['date'] == e['date'].strftime('%d.%m')
                            and 'אין עמודה בייצוא שיטס' in r['note']]
                    self.assertEqual(len(rows), 1, e)

                # the ledger: every lesson of either file, each with exactly one status
                d_tutors = {k[1] for k in darush}
                lo, hi = min(k[0] for k in darush), max(k[0] for k in darush)
                truth = {}
                for key in set(darush) | {k for k in yitzua if lo <= k[0] <= hi}:
                    in_d, in_y = key in darush, key in yitzua and lo <= key[0] <= hi
                    if in_d and in_y:
                        status = 'both'
                    elif in_y:
                        status = 'only_yitzua'
                    else:
                        status = 'not_compared' if key[0] == skipped_date else 'only_darush'
                    truth[key] = status
                got = {}
                for sx in res.sessions:
                    key = (sx['date'], sx['canon'], sx['time'])
                    self.assertNotIn(key, got, 'a lesson appears twice in the ledger')
                    got[key] = 'both' if sx['status'] in ('match', 'gaps') else sx['status']
                self.assertEqual(got, truth)
                for sx in res.sessions:
                    has_gap = any(st['gap'] for st in sx['students'])
                    self.assertEqual(sx['status'] == 'gaps', has_gap and sx['status'] in ('match', 'gaps'))
                acc = res.accounting
                self.assertTrue(acc['balanced'])
                self.assertEqual(acc['darush_lessons'], len(darush))
                self.assertEqual(acc['yitzua_lessons'], sum(1 for k in yitzua if lo <= k[0] <= hi))
                # every gap in the flat list is on exactly one ledger student, and back
                ledger_gaps = sorted((sx['tutor'], sx['date'], sx['time'], st['gap'],
                                      st['darush_name'] if st['gap'] in ('לסמן באדום', 'לסמן בירוק')
                                      else st['name'])
                                     for sx in res.sessions for st in sx['students'] if st['gap'])
                self.assertEqual(ledger_gaps, sorted(got_diffs))

                # roster notices: exactly the non-active tutors that have anything
                present = {t.split()[0] for t in res.tutor_full_map.values()}
                self.assertEqual({n['canon'] for n in res.notices if n['kind'] == 'former_tutor'},
                                 present & {'נגה', 'דקל'})
                self.assertEqual({n['canon'] for n in res.notices if n['kind'] == 'unknown_tutor'},
                                 present & {'רותם'})


# ═══════════════════════════════════════════════════════════════════════════════
# The ledger and the accounting check
# ═══════════════════════════════════════════════════════════════════════════════

class TestLedgerAndAccounting(unittest.TestCase):
    def _statuses(self, res):
        return sorted((sx['canon'], sx['time'], sx['status']) for sx in res.sessions)

    def test_every_lesson_gets_exactly_one_status(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '14:00'), ('S', 'דני לוי'),              # match
                      ('T', '16:00'), ('S', 'רון בכר'), ('S', 'טל אור'),   # gaps
                      ('T', '18:00'), ('S', 'גיא מור')]},              # only in darush
            {'tutor': 'סיגל אור', 'rows': [('T', '15:00'), ('S', 'נוי פז')]},   # empty column
            {'date': D2, 'tutor': 'ינון לוי', 'rows': [('T', '15:00'), ('S', 'ליה רז')]},  # no column
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '14:00'), ('S', 'דני לוי'), ('T', '16:00'), ('S', 'רון בכר'),
                      ('T', '20:00'), ('S', 'אורי כץ')]},              # only in yitzua
            {'tutor_loc': 'סיגל - זום', 'rows': [('T', '15:00')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual(self._statuses(res), sorted([
            ('יניב', '14:00', 'match'), ('יניב', '16:00', 'gaps'), ('יניב', '18:00', 'only_darush'),
            ('יניב', '20:00', 'only_yitzua'), ('ינון', '15:00', 'not_compared'),
            ('סיגל', '15:00', 'not_compared')]))
        reasons = {sx['canon']: sx['reason'] for sx in res.sessions if sx['status'] == 'not_compared'}
        self.assertEqual(reasons, {'סיגל': 'empty', 'ינון': 'no_sheet'})
        acc = res.accounting
        self.assertEqual((acc['darush_lessons'], acc['yitzua_lessons']), (5, 3))
        self.assertEqual((acc['match'], acc['gaps'], acc['only_yitzua'], acc['only_darush'],
                          acc['not_compared']), (1, 1, 1, 1, 2))
        self.assertTrue(acc['balanced'])
        self.assertEqual([n for n in res.notices if n['kind'] == 'accounting'], [])

    def test_matched_lesson_with_nothing_to_fix_is_in_the_ledger_with_its_roster(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN)]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'דני לוי', GREEN)]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual(len(res.sessions), 1)
        sx = res.sessions[0]
        self.assertEqual((sx['status'], sx['match'], sx['location'], sx['subject']),
                         ('match', 'exact', 'צורן', 'מתמטיקה'))
        self.assertEqual(sx['students'], [
            {'name': 'דני לוי', 'darush_name': 'דני לוי', 'in_yitzua': True, 'in_darush': True,
             'attendance': 'הגיע', 'darush_attendance': 'הגיע', 'name_match': 'exact', 'gap': None}])

    def test_ledger_roster_carries_each_students_gap(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק'), ('S', 'הדס נחום', GREEN)]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי', None), ('S', 'תמר אזולאי'), ('S', 'הדס נחום', RED)]},
        ]}])
        res = be.compare(wb1, wb2)
        gaps = {st['name']: st['gap'] for st in res.sessions[0]['students']}
        self.assertEqual(gaps, {'דני לוי': 'לסמן נוכחות', 'תמר אזולאי': 'להוסיף',
                                'הדס נחום': 'לסמן באדום', 'עידו ברק': 'להסיר'})

    def test_how_a_lesson_and_a_student_were_paired_is_recorded(self):
        # nothing is paired "quietly": a lesson matched on a nearby hour and a student
        # matched on a similar / first-name-only spelling both say so in the ledger
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לבקוביץ'), ('S', 'דנה לוי'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:20'), ('S', 'דני לבקוביץ'), ('S', 'דנה'), ('S', 'רון בכר')]},
        ]}])
        res = be.compare(wb1, wb2)
        sx = res.sessions[0]
        self.assertEqual((sx['status'], sx['match'], sx['time'], sx['darush_time']),
                         ('match', 'fuzzy_time', '16:20', '16:00'))
        self.assertEqual({st['name']: (st['darush_name'], st['name_match']) for st in sx['students']},
                         {'דני לבקוביץ': ('דני לבקוביץ', 'exact'), 'דנה': ('דנה לוי', 'first_name'),
                          'רון בכר': ('רון בכר', 'exact')})
        self.assertEqual(res.accounting['fuzzy_time'], 1)

    def test_fuzzy_spelling_is_recorded_as_fuzzy(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לבקוביץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'דני לבקוביז')]},
        ]}])
        res = be.compare(wb1, wb2)
        st = res.sessions[0]['students'][0]
        self.assertEqual((st['name'], st['darush_name'], st['name_match']),
                         ('דני לבקוביז', 'דני לבקוביץ', 'fuzzy'))

    def test_tutor_name_typo_pairing_is_recorded(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'אביבית כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'אביבי - זום', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual((res.sessions[0]['match'], res.sessions[0]['tutor']),
                         ('fuzzy_tutor', 'אביבית כהן'))
        self.assertEqual(res.accounting['fuzzy_tutor'], 1)

    def test_gaps_of_a_fuzzy_time_lesson_say_which_hour_darush_uses(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:20'), ('S', 'דני לוי')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertEqual([(d['time'], d['darush_time']) for d in res.differences], [('16:20', '16:00')])
        self.assertIn('בשיעור של 16:20 (בדרוש תיקון: 16:00) - להסיר את: עידו ברק',
                      notes_of(report, 'מתמטיקה', 'יניב'))

    def test_exact_time_gaps_carry_no_darush_time(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertNotIn('darush_time', res.differences[0])

    def test_debris_only_slots_are_accounted_as_ignored_on_both_sides(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '18:00'), ('S', '=counta(B1:B9)')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '19:00'), ('S', '=counta(A1:A9)')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual(self._statuses(res), [('יניב', '16:00', 'match'), ('יניב', '18:00', 'ignored'),
                                              ('יניב', '19:00', 'ignored')])
        self.assertEqual((res.accounting['ignored_darush'], res.accounting['ignored_yitzua']), (1, 1))
        self.assertTrue(res.accounting['balanced'])
        self.assertEqual((res.differences, res.missing_darush_sessions), ([], []))

    def test_balanced_on_every_scenario_of_the_new_tutor_suite(self):
        for first, _ in NEW_TUTORS:
            _, wb1, wb2 = TestNewTutorsBasicChecks()._scenario(first)
            res = be.compare(wb1, wb2)
            self.assertTrue(res.accounting['balanced'], (first, res.accounting))
            self.assertEqual(len(res.sessions),
                             res.accounting['match'] + res.accounting['gaps']
                             + res.accounting['only_yitzua'] + res.accounting['only_darush']
                             + res.accounting['not_compared'])

    def test_empty_workbooks_balance_at_zero(self):
        res = be.compare(Workbook(), make_yitzua_wb([]))
        self.assertEqual(res.sessions, [])
        self.assertTrue(res.accounting['balanced'])
        self.assertEqual((res.accounting['darush_lessons'], res.accounting['yitzua_lessons']), (0, 0))


# ═══════════════════════════════════════════════════════════════════════════════
# A student who moved between lessons
# ═══════════════════════════════════════════════════════════════════════════════

class TestMovedStudent(unittest.TestCase):
    def test_remove_here_and_add_there_same_day_is_linked(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק'),
                      ('T', '18:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'),
                      ('T', '18:00'), ('S', 'רון בכר'), ('S', 'עידו ברק')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        rem = by_type(res.differences, 'להסיר')[0]
        add = by_type(res.differences, 'להוסיף')[0]
        self.assertEqual(rem['moved_to'], {'tutor': 'יניב כהן', 'time': '18:00'})
        self.assertEqual(add['moved_from'], {'tutor': 'יניב כהן', 'time': '16:00'})
        note = notes_of(report, 'מתמטיקה', 'יניב')
        self.assertIn('להסיר את: עידו ברק (עבר/ה לשיעור של 18:00)', note)
        self.assertIn('להוסיף את: עידו ברק 🟢 (עבר/ה מהשיעור של 16:00)', note)

    def test_move_to_another_tutor_names_the_tutor(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
            {'tutor': 'ינון לוי', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'tutor_loc': 'ינון - צורן', 'rows': [('T', '16:00'), ('S', 'רון בכר'), ('S', 'עידו ברק')]},
        ]}])
        res, report, _ = run_and_report(self, wb1, wb2)
        self.assertIn('להסיר את: עידו ברק (עבר/ה לשיעור של 16:00 אצל ינון)',
                      notes_of(report, 'מתמטיקה', 'יניב'))
        self.assertIn('(עבר/ה מהשיעור של 16:00 אצל יניב)', notes_of(report, 'מתמטיקה', 'ינון'))

    def test_different_days_are_not_linked(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'עידו ברק')]},
            {'date': D2, 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': H2, 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'רון בכר'), ('S', 'עידו ברק')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertFalse(any('moved_to' in d or 'moved_from' in d for d in res.differences))

    def test_ambiguous_move_is_not_guessed(self):
        # the student to remove appears as an ADD in two other lessons that day
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '14:00'), ('S', 'דני לוי'), ('S', 'עידו ברק'),
                      ('T', '16:00'), ('S', 'רון בכר'), ('T', '18:00'), ('S', 'טל אור')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '14:00'), ('S', 'דני לוי'),
                      ('T', '16:00'), ('S', 'רון בכר'), ('S', 'עידו ברק'),
                      ('T', '18:00'), ('S', 'טל אור'), ('S', 'עידו ברק')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual(len(by_type(res.differences, 'להוסיף')), 2)
        self.assertFalse(any('moved_to' in d or 'moved_from' in d for d in res.differences))

    def test_a_move_does_not_change_what_is_reported(self):
        # linking is a hint only: both gaps are still there, with the same type
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'עידו ברק'), ('T', '18:00'), ('S', 'רון בכר')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '18:00'), ('S', 'רון בכר'), ('S', 'עידו ברק')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual(sig(res.differences),
                         [('יניב כהן', DT1, '16:00', 'להסיר', 'עידו ברק'),
                          ('יניב כהן', DT1, '18:00', 'להוסיף', 'עידו ברק')])



if __name__ == '__main__':
    unittest.main()
