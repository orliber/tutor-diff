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
from collections import Counter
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
        # ...but the lesson is not ignored either: one "not compared" item per tutor per
        # date. Nothing at all is filled in the schedule, so the reason is "the schedule
        # has not reached this date" (a hole INSIDE a filled schedule is 'no_sheet' —
        # see TestLessonOnlyInDarush and TestQA3AfterTheSchedule).
        self.assertEqual([(e['kind'], e['canon'], e['count']) for e in empty],
                         [('after_schedule', 'יניב', 1)])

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
    def test_two_different_tutors_same_first_name_are_kept_apart(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'דקל כהן',
             'rows': [('T', '16:00'), ('S', 'אבי כרמל')]},
            {'tutor': 'דקל לוי',
             'rows': [('T', '17:00'), ('S', 'בר זהבי')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'דקל - זום', 'rows': [('T', '16:00')]},
        ]}])
        # This used to raise and block the whole report (QA report 13.12.2026, #5). The
        # two are now kept apart by their full names — see TestQA5SameFirstName.
        res = be.compare(wb1, wb2)
        self.assertEqual(sorted(res.tutor_full_map.values()), ['דקל כהן', 'דקל לוי'])
        self.assertEqual(sorted(k for k in res.tutor_full_map), ['דקל כהן', 'דקל לוי'])
        msg = ' '.join(n['text'] for n in res.notices if n['kind'] == 'same_first_name')
        self.assertIn('דקל כהן', msg)
        self.assertIn('דקל לוי', msg)
        self.assertTrue(res.accounting['balanced'])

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

    def test_zoom_before_the_name_is_dropped_and_the_name_kept(self):
        self.assertEqual(be.clean_student_name('זום נועם- השלמה'), 'נועם')
        self.assertEqual(be.clean_student_name('זום דנה לוי'), 'דנה לוי')
        self.assertEqual(be.clean_student_name('דנה לוי זום'), 'דנה לוי')
        self.assertEqual(be.clean_student_name('זום'), '')
        self.assertEqual(be.clean_student_name('זום ח'), '')
        self.assertEqual(be.clean_student_name('דנה לוי השלמה'), 'דנה לוי')

    def test_noise_word_mid_name_truncates(self):
        # Decision #3: documented, accepted limitation — NOT a bug to fix.
        self.assertEqual(be.clean_student_name('גיל עוז'), 'גיל')

    def test_first_name_that_is_also_a_branch_word_is_kept(self):
        # Was "Decision #3: documented, not fixed" ('עמי לוי' → ''): the real schedules
        # turned out to hold about a hundred such cells each (students whose first name
        # is אסף / מתן / יצחק), every one of them dropped from the comparison without a
        # word. A first-name-like branch word FOLLOWED by a real name word is a student.
        self.assertEqual(be.clean_student_name('עמי לוי'), 'עמי לוי')
        self.assertEqual(be.clean_student_name('אסף כהן ט'), 'אסף כהן')
        self.assertEqual(be.clean_student_name('יצחק לוי עד 5.1'), 'יצחק לוי')
        self.assertEqual(be.clean_student_name('מתן בן-דוד'), 'מתן בן-דוד')

    def test_a_branch_word_that_is_not_followed_by_a_name_is_still_a_note(self):
        for note in ('מתן', 'אסף', 'עמי אסף', 'מתן זום', 'אסף 5.1', 'יצחק ט', 'ניצני עוז',
                     'תל מונד דני לוי', 'צורן דני לוי'):
            self.assertEqual(be.clean_student_name(note), '', note)

    def test_a_note_about_moving_up_a_grade_is_not_part_of_the_name(self):
        # QA item 16: "… עולה לח" (moving up to grade 8) reached the message for the tutor
        self.assertEqual(be.clean_student_name('דנה לוי עולה לח'), 'דנה לוי')
        self.assertEqual(be.clean_student_name('דנה לוי עולה לכיתה ח'), 'דנה לוי')
        self.assertTrue(be.names_match(be.clean_student_name('דנה לוי עולה לח'), 'דנה לוי'))

    def test_the_old_rule_is_one_switch_away(self):
        with_policy(self, first_name_branch_word='drop')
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
        self.assertFalse(be.is_time_marker('דנה לביא'))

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
            # D2 is a day the schedule IS filled for (יניב taught) — and ינון is not on it
            {'day_header': H2, 'tutor_loc': 'יניב - גאולים', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
        ]}])
        diffs, *_ = be.run_comparison(wb1, wb2)
        self.assertEqual(sig(diffs), [('ינון לוי', DT2, '17:00', 'להסיר', 'מאיה כץ')])

    def test_empty_schedule_column_is_reported_once_with_the_lesson_count(self):
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'ינון לוי',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '18:00'), ('S', 'מאיה כץ')]},
            {'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'ינון - גאולים', 'rows': [('T', '16:00'), ('T', '18:00')]},
            # the day itself is filled (יניב's column is) — only ינון's column is empty
            {'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
        ]}])
        res, report, counts = run_and_report(self, wb1, wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual([(e['kind'], e['canon'], e['count']) for e in res.empty_sessions],
                         [('empty', 'ינון', 2)])
        note = notes_of(report, 'מתמטיקה', 'ינון')
        self.assertIn('העמודה בייצוא שיטס ריקה — 2 שיעורים בדרוש תיקון (שעות: 16:00, 18:00)', note)
        # decision of 13.12.2026: check with the tutor — never an automatic "remove"
        self.assertIn('אם השיעור התקיים — למלא בשיבוץ; אם לא — להסיר מהמערכת', note)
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
                        'העמודה בייצוא שיטס ריקה — 1 שיעור בדרוש תיקון'):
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
        self.assertIn(' 3 שיעורים בדרוש תיקון', notes_of(report, 'אנגלית', 'פלוני'))
        self.assertIn('שיעור של 17:00', notes_of(report, 'מתמטיקה', 'אלמוני'))
        self.assertEqual((counts['empty_sessions'], counts['missing_darush_sessions']), (1, 1))

    def test_old_style_warning_items_without_kind_still_render(self):
        # entries shaped the way they were before 'kind'/'students' existed
        self.assertEqual(be.warning_kind({'count': 2}), 'empty')
        self.assertEqual(be.warning_kind({'time': '16:00'}), 'missing_darush')
        self.assertIn(' 2 שיעורים', be.warning_text({'count': 2}))
        self.assertIn(' 1 שיעור ', be.warning_text({'count': 1}))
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
        # the last day inside the period on which the schedule holds a student
        y_dates = [k[0] for k in yitzua if lo <= k[0] <= hi]
        filled_until = max(y_dates) if y_dates else None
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
            if filled_until is None or date > filled_until:
                no_sheet.setdefault((name(canon), date, 'after_schedule'), []).append(t)
            elif date == skipped_date:
                no_sheet.setdefault((name(canon), date, 'no_sheet'), []).append(t)
            else:
                for st in d_sts:
                    diffs.add((name(canon), date, t, 'להסיר', st))
        return diffs, missing, {(k[0], k[1], len(v), k[2]) for k, v in no_sheet.items()}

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
                self.assertEqual({(e['tutor'], e['date'], e['count'], e['kind'])
                                  for e in res.empty_sessions}, exp_no_sheet)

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
                            and r['note'] == be.warning_text(e)]
                    self.assertEqual(len(rows), 1, e)
                    self.assertIn('אין עמודה בייצוא שיטס' if e['kind'] == 'no_sheet'
                                  else 'השיבוץ עוד לא מולא לתאריך הזה', rows[0]['note'])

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
        # D2 has no column — and nothing in the schedule is filled past D1
        self.assertEqual(reasons, {'סיגל': 'empty', 'ינון': 'after_schedule'})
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
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '18:00'), ('S', 'כפר יונה')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '19:00'), ('S', 'כפר יונה')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual(self._statuses(res), [('יניב', '16:00', 'match'), ('יניב', '18:00', 'ignored'),
                                              ('יניב', '19:00', 'ignored')])
        self.assertEqual((res.accounting['ignored_darush'], res.accounting['ignored_yitzua']), (1, 1))
        self.assertTrue(res.accounting['balanced'])
        self.assertEqual((res.differences, res.missing_darush_sessions), ([], []))

    def test_a_formula_left_in_a_student_row_is_not_a_lesson(self):
        # '=counta(B1:B9)' shown as text under a time: nothing to compare, nothing to report
        wb1 = make_darush_wb([
            {'date': D1, 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '18:00'), ('S', '=counta(B1:B9)')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': H1, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('T', '19:00'), ('S', '=counta(A1:A9)')]},
        ]}])
        res = be.compare(wb1, wb2)
        self.assertEqual(self._statuses(res), [('יניב', '16:00', 'match')])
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




# ═══════════════════════════════════════════════════════════════════════════════
# Deep review: pairing of names and lessons, headers, and cells that used to be
# dropped without a word. Every case here was a false "להסיר"/"להוסיף" or a lost gap.
# ═══════════════════════════════════════════════════════════════════════════════

def _d(*cols):
    return make_darush_wb([{'date': d, 'tutor': tu, 'rows': rows} for d, tu, rows in cols])

def _y(*cols):
    out = []
    for c in cols:
        spec = {'day_header': c[0], 'tutor_loc': c[1], 'rows': c[2]}
        if len(c) > 3: spec['row3'] = c[3]
        out.append(spec)
    return make_yitzua_wb([{'name': 'week', 'columns': out}])

import contextlib as _ctx
from datetime import date
from build_excel import session_explain

@_ctx.contextmanager
def _policy(**kw):
    saved = {k: be.POLICY[k] for k in kw}
    be.POLICY.update(kw)
    try: yield
    finally: be.POLICY.update(saved)

@_ctx.contextmanager
def _roster(math=(), eng=()):
    m, e = set(be.MATH_TUTORS), set(be.ENG_TUTORS)
    be.MATH_TUTORS |= set(math); be.ENG_TUTORS |= set(eng)
    try: yield
    finally:
        be.MATH_TUTORS.clear(); be.MATH_TUTORS.update(m); be.ENG_TUTORS.clear(); be.ENG_TUTORS.update(e)

def _gaps(res):
    return sorted((d['type'], d['student'], d['time']) for d in res.differences)

def _statuses(res):
    return sorted((s['time'], s['status']) for s in res.sessions)


class TestNamePairingPrefersTheIdenticalName(unittest.TestCase):
    def test_identical_name_wins_over_a_similar_one_listed_first(self):
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'נועה כץ'), ('S', 'נועה כהן')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'נועה כהן')])))
        self.assertEqual(_gaps(res), [('להסיר', 'נועה כץ', '16:00')])

    def test_siblings_keep_their_own_attendance_in_any_row_order(self):
        d = _d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'יואב בירן', GREEN), ('S', 'יובל בירן', RED)]))
        for rows in ([('S', 'יובל בירן', GREEN), ('S', 'יואב בירן', RED)],
                     [('S', 'יואב בירן', RED), ('S', 'יובל בירן', GREEN)]):
            res = run(d, _y((H1, 'יניב - צורן', [('T', '16:00')] + rows)))
            self.assertEqual(_gaps(res), [('לסמן באדום', 'יואב בירן', '16:00'),
                                          ('לסמן בירוק', 'יובל בירן', '16:00')], rows)

    def test_a_typo_takes_the_closest_name_not_the_first(self):
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'נועה כהנא'), ('S', 'נועה כהן')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'נועה כהןן')])))
        self.assertEqual(_gaps(res), [('להסיר', 'נועה כהנא', '16:00')])

    def test_a_bare_first_name_with_two_candidates_is_not_paired_with_the_first(self):
        for order in (['נועה גבע', 'נועה כהן'], ['נועה כהן', 'נועה גבע']):
            res = run(_d((D1, 'יניב כהן', [('T', '16:00')] + [('S', n) for n in order])),
                      _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'נועה')])))
            self.assertEqual(sorted(g[:2] for g in _gaps(res)),
                             [('להוסיף', 'נועה'), ('להסיר', 'נועה גבע'), ('להסיר', 'נועה כהן')], order)

    def test_a_bare_first_name_with_one_candidate_is_still_paired(self):
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'נועה גבע'), ('S', 'דן רז')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'נועה'), ('S', 'דן רז')])))
        self.assertEqual(_gaps(res), [])
        self.assertEqual([x['name_match'] for x in res.sessions[0]['students'] if x['name'] == 'נועה'],
                         ['first_name'])

    def test_two_students_told_apart_by_a_surname_initial_stay_two(self):
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'נועה בלום', GREEN), ('S', 'נועה דיין', RED)])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'נועה ב', GREEN), ('S', 'נועה ד', RED)])))
        self.assertEqual(_gaps(res), [])
        self.assertEqual(len(res.sessions[0]['students']), 2)

    def test_the_same_student_typed_twice_is_still_one(self):
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'נועה בלום')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'נועה בלום'), ('S', 'נועה בלום')])))
        self.assertEqual(_gaps(res), [])

    def test_a_pairing_by_similar_spelling_is_told_to_the_reader(self):
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'הילי שגיא'), ('S', 'דן רז')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'הילה שגיא'), ('S', 'דן רז')])))
        sx = res.sessions[0]
        self.assertTrue(sx.get('verify'))
        self.assertIn('הילה שגיא', session_explain(sx)); self.assertIn('הילי שגיא', session_explain(sx))
        note = [n for n in res.notices if n['kind'] == 'similar_names']
        self.assertEqual([(p['name'], p['darush_name'], p['lessons']) for p in note[0]['pairs']],
                         [('הילה שגיא', 'הילי שגיא', 1)])
        # a vowel letter in the surname, or a second surname left out, is the same student
        for a, b in (('דנה כהן', 'דנה כוהן'), ('דנה שטיין', 'דנה שטין'), ('דנה לוי', 'דנה לוי כהן')):
            res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', b)])),
                      _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', a)])))
            self.assertEqual((_gaps(res), bool(res.sessions[0].get('verify'))), ([], False), (a, b))
            self.assertFalse([n for n in res.notices if n['kind'] == 'similar_names'])
        # a different first name can always be another person
        for a, b in (('מיכל אברהם', 'מיכאל אברהם'), ('יואב בירן', 'יובל בירן')):
            res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', b)])),
                      _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', a)])))
            self.assertTrue(res.sessions[0].get('verify'), (a, b))
        # a mark or a space is not a different spelling
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'דן רז')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'דן  רז.')])))
        self.assertFalse(res.sessions[0].get('verify'))


class TestSubstituteAndHeaderSpellings(unittest.TestCase):
    ROWS = [('T', '16:00'), ('S', 'אלון בר'), ('S', 'בני גור')]

    def test_substitute_header_in_the_masculine(self):
        for hdr in ('דן מחליף את יניב - צורן', 'דנה מחליפה את יניב - צורן', 'דן צורן - מחליף את יניב'):
            res = run(_d((D1, 'יניב כהן', self.ROWS)), _y((H1, hdr, self.ROWS)))
            self.assertEqual((_gaps(res), _statuses(res)), ([], [('16:00', 'match')]), hdr)

    def test_hidden_mark_or_hyphenated_first_name_in_the_header(self):
        for hdr, full in (('יניב‏ - צורן', 'יניב כהן'), ('לי-אור - צורן', 'לי-אור כהן'),
                          ('לי-אור-צורן', 'לי-אור כהן')):
            rows_y = [('T', '16:10')] + self.ROWS[1:]
            res = run(_d((D1, full, self.ROWS)), _y((H1, hdr, rows_y)))
            self.assertEqual(_gaps(res), [], hdr)
            self.assertEqual([s['tutor'] for s in res.sessions], [full], hdr)

    def test_header_merged_over_two_columns(self):
        wb = _y((H1, 'יניב - זום', [('T', '16:00'), ('S', 'אלון בר')]),
                (None, '', [('T', '17:00'), ('S', 'דוד טל'), ('S', 'הדס זיו')]))
        ws = wb['week']; ws.cell(2, 2).value = None; ws.merge_cells('A2:B2')
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])), wb)
        self.assertEqual(sorted(m['time'] for m in res.missing_darush_sessions), ['17:00'])

    def test_a_column_with_lessons_and_no_header_is_reported(self):
        wb = _y((H1, 'יניב - זום', [('T', '16:00'), ('S', 'אלון בר')]),
                (None, '', [('T', '17:00'), ('S', 'דוד טל'), ('S', 'הדס זיו')]))
        wb['week'].cell(2, 2).value = None
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])), wb)
        self.assertTrue(any('ללא שם מתרגל' in n['text'] and 'B' in n['text'] for n in res.notices))
        wb1 = _d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')]), (None, 'x', [('T', '17:00'), ('S', 'דוד טל')]))
        wb1.active.cell(2, 2).value = None
        res = run(wb1, _y((H1, 'יניב - זום', [('T', '16:00'), ('S', 'אלון בר')])))
        self.assertTrue(any('דרוש תיקון' in n['text'] and 'ללא שם מתרגל' in n['text'] for n in res.notices))

    def test_a_note_column_without_header_is_not_reported(self):
        wb = _y((H1, 'יניב - זום', [('T', '16:00'), ('S', 'אלון בר')]),
                (None, '', [('S', 'להביא דפי עבודה', None), ('S', 'חדר 3', None)]))
        wb['week'].cell(2, 2).value = None
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])), wb)
        self.assertFalse(any('ללא שם מתרגל' in n['text'] for n in res.notices))

    def test_day_header_that_is_a_formula_is_reported(self):
        wb = _y((H1, 'יניב - צורן', self.ROWS), ('=A1+1', 'יניב - צורן', [('T', '16:00'), ('S', 'גדי חן')]))
        res = run(_d((D1, 'יניב כהן', self.ROWS), (D2, 'יניב כהן', [('T', '16:00'), ('S', 'גדי חן')])), wb)
        self.assertEqual(_gaps(res), [])
        self.assertTrue(any('=A1+1' in n['text'] for n in res.notices))


class TestTimeCellsThatWereNotRead(unittest.TestCase):
    D = [('T', '15:00'), ('S', 'אלון בר'), ('S', 'בני גור'), ('T', '16:30'), ('S', 'גדי חן'), ('S', 'דוד טל')]

    def _with(self, cell):
        rows = [('T', '15:00'), ('S', 'אלון בר'), ('S', 'בני גור'), ('T', cell), ('S', 'גדי חן'), ('S', 'דוד טל')]
        return run(_d((D1, 'יניב כהן', self.D)), _y((H1, 'יניב - צורן', rows)))

    def test_time_typed_with_a_dot_and_stored_as_a_number(self):
        res = self._with(16.3)
        self.assertEqual((_gaps(res), _statuses(res)), ([], [('15:00', 'match'), ('16:30', 'match')]))

    def test_time_followed_by_a_long_note(self):
        for cell in ('16:30-18:00 אנגלית קבוצה חדשה', '16:30:00 שיעור השלמה לקבוצה של יום שלישי שעבר, נא לעדכן'):
            res = self._with(cell)
            self.assertEqual((_gaps(res), _statuses(res)), ([], [('15:00', 'match'), ('16:30', 'match')]), cell)

    def test_a_bare_number_or_formula_between_lessons_is_reported_not_swallowed(self):
        for cell in (16, '16', 18.0, '=A4+TIME(1,30,0)'):
            res = self._with(cell)
            shown = str(cell) if isinstance(cell, str) else str(int(cell))
            self.assertTrue(any(shown in n['text'] for n in res.notices), cell)

    def test_a_count_formula_under_the_names_changes_nothing(self):
        rows = [('T', '15:00'), ('S', 'אלון בר'), ('S', 'בני גור'), ('S', '=COUNTA(A5:A6)', None)]
        res = run(_d((D1, 'יניב כהן', self.D[:3])), _y((H1, 'יניב - צורן', rows)))
        self.assertEqual((_gaps(res), _statuses(res)), ([], [('15:00', 'match')]))

    def test_a_student_cell_that_mentions_an_hour_is_a_student(self):
        d = _d((D1, 'יניב כהן', [('T', '17:00'), ('S', 'אלון בר'), ('S', 'בני גור'), ('S', 'גדי חן'), ('S', 'דוד טל')]))
        for cell in ('בני גור (מגיע ב17:15)', 'בני גור (17:30)', 'בני גור - 17:15', 'בני גור 17:15'):
            res = run(d, _y((H1, 'יניב - צורן', [('T', '17:00'), ('S', 'אלון בר'), ('S', cell, GREEN),
                                                 ('S', 'גדי חן'), ('S', 'דוד טל')])))
            self.assertEqual((_gaps(res), _statuses(res)), ([], [('17:00', 'match')]), cell)

    def test_branch_or_subject_before_the_time_is_still_a_time(self):
        for cell in ('צורן- 16:30', 'זום 16:30', 'זום רופין 16:30', 'מתמטיקה 16:30', '16:30 - שיעור השלמה',
                     '16:30 קבוצה ב', '16:30- רופין'):
            res = self._with(cell)
            self.assertEqual(_statuses(res), [('15:00', 'match'), ('16:30', 'match')], cell)
            self.assertEqual([g for g in _gaps(res) if g[0] in ('להוסיף', 'להסיר')], [], cell)


class TestLessonsArePairedByTheirStudents(unittest.TestCase):
    A = [('S', 'אלון בר'), ('S', 'בני גור')]
    C = [('S', 'גדי חן'), ('S', 'דוד טל')]

    def _run(self, sys_rows, sch_rows):
        return run(_d((D1, 'יניב כהן', sys_rows)), _y((H1, 'יניב - צורן', sch_rows)))

    def test_the_closer_clock_does_not_beat_the_right_students(self):
        res = self._run([('T', '15:00')] + self.A + [('T', '15:30')] + self.C,
                        [('T', '15:20')] + self.A + [('T', '15:50')] + self.C)
        self.assertEqual([g for g in _gaps(res) if g[0] in ('להוסיף', 'להסיר')], [])
        self.assertEqual(res.missing_darush_sessions, [])

    def test_a_schedule_written_half_an_hour_early(self):
        res = self._run([('T', '16:30')] + self.A + [('T', '17:00')] + self.C,
                        [('T', '16:00')] + self.A + [('T', '16:30')] + self.C)
        self.assertEqual([g for g in _gaps(res) if g[0] in ('להוסיף', 'להסיר')], [])
        self.assertEqual({d.get('darush_time') for d in res.differences} - {None}, set())
        self.assertEqual(sorted((s['time'], s['darush_time']) for s in res.sessions),
                         [('16:00', '16:30'), ('16:30', '17:00')])

    def test_the_lesson_with_the_students_takes_the_system_lesson(self):
        res = self._run([('T', '16:30')] + self.C, [('T', '16:00')] + self.A + [('T', '16:20')] + self.C)
        self.assertEqual([g for g in _gaps(res) if g[0] == 'להסיר'], [])
        self.assertEqual([(m['time'], sorted(m['students'])) for m in res.missing_darush_sessions],
                         [('16:00', ['אלון בר', 'בני גור'])])

    def test_the_same_hour_with_shared_students_is_never_given_away(self):
        res = self._run([('T', '16:00'), ('S', 'אלון בר'), ('S', 'גדי חן'), ('T', '16:30')] + self.C,
                        [('T', '16:00'), ('S', 'אלון בר'), ('S', 'גדי חן'), ('S', 'דוד טל')])
        self.assertEqual([g for g in _gaps(res) if g[2] == '16:00'], [('להוסיף', 'דוד טל', '16:00')])
        self.assertEqual(sorted((s['time'], s['status']) for s in res.sessions),
                         [('16:00', 'gaps'), ('16:30', 'only_darush')])

    def test_the_clock_decides_when_the_students_do_not(self):
        with _policy(pair_lessons='clock'):
            res = self._run([('T', '16:30')] + self.A + [('T', '17:00')] + self.C,
                            [('T', '16:00')] + self.A + [('T', '16:30')] + self.C)
            self.assertEqual(len([g for g in _gaps(res) if g[0] == 'להסיר']), 4)


class TestThingsThatUsedToVanish(unittest.TestCase):
    def test_names_without_a_time_under_a_new_or_former_tutor(self):
        rows = [('S', 'גדי חן'), ('S', 'דוד טל'), ('S', 'הדס זיו')]
        for hdr in ('רותם - זום', 'דקל - זום'):
            res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])),
                      _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר')]), (None, hdr, rows)))
            self.assertEqual([e['kind'] for e in res.empty_sessions], ['timeless_names'], hdr)
            self.assertEqual(sorted(res.empty_sessions[0]['students']), ['גדי חן', 'דוד טל', 'הדס זיו'])
            self.assertTrue(res.accounting['balanced'])

    def test_a_single_unmarked_note_under_an_unknown_header_is_still_nothing(self):
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר')]),
                     (None, 'תזכורות - זום', [('S', 'להביא מחשבון', None)])))
        self.assertEqual(res.empty_sessions, [])

    # A single cell in row 3 (where the first time cell normally is), with nothing but a time
    # cell or nothing at all under it, used to be read as a note and dropped — whatever it was.
    @staticmethod
    def _row3(wb, col, text, fill=None):
        cell = wb.worksheets[0].cell(3, col, text)
        if fill: _apply_rows(wb.worksheets[0], col, 3, [('S', text, fill)])
        return wb

    def test_a_lone_row3_cell_coloured_as_attendance_is_a_student_not_a_note(self):
        for colour in (RED, GREEN):
            wy = self._row3(_y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר')]), (None, 'קרן - זום', [])),
                            2, 'גיא מור', colour)
            res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])), wy)
            self.assertEqual([(e['kind'], sorted(e['students'])) for e in res.empty_sessions],
                             [('timeless_names', ['גיא מור'])])
            self.assertTrue(res.accounting['balanced'])

    def test_a_lone_coloured_row3_cell_above_a_time_cell_is_kept_too(self):
        wy = self._row3(_y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר')])), 1, 'גיא מור', GREEN)
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])), wy)
        self.assertIn('גיא מור', [n for e in res.empty_sessions for n in e['students']]
                      + [st['name'] for sx in res.sessions for st in sx['students']])

    def test_a_lone_uncoloured_row3_cell_that_names_a_student_of_that_day_is_said(self):
        # it stays a note (one uncoloured name must not turn the rest of a lesson into
        # "to remove"), but it is not passed over in silence
        wy = self._row3(_y((H1, 'יניב - צורן', [])), 1, 'גיא מור')
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר'), ('S', 'גיא מור')])), wy)
        self.assertEqual(_gaps(res), [])
        self.assertEqual([sx['status'] for sx in res.sessions], ['not_compared'])
        self.assertTrue(any('גיא מור' in n['text'] and 'כהערה' in n['text'] for n in res.notices), res.notices)

    def test_a_coloured_row3_cell_with_a_student_and_an_hour_is_a_student(self):
        # it used to be taken for the first time cell of the column, and the student was gone
        wy = self._row3(_y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר')]), (None, 'קרן - זום', [])),
                        2, 'גיא מור השלמה ב 13:15', RED)
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])), wy)
        self.assertTrue(any('גיא מור' in n for e in res.empty_sessions for n in e['students'])
                        or any('גיא מור' in st['name'] for sx in res.sessions for st in sx['students']), res.empty_sessions)

    def test_a_coloured_to_do_line_in_row3_is_still_a_note(self):
        wy = self._row3(_y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר')])), 1, 'לבדוק מי הפסיד בשבוע שעבר ולשבץ', GREEN)
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])), wy)
        self.assertEqual(res.empty_sessions, [])
        self.assertEqual(_statuses(res), [('16:00', 'match')])

    def test_a_lone_uncoloured_row3_note_stays_a_silent_note(self):
        wy = self._row3(_y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר')])), 1, 'לא מלמד היום')
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])), wy)
        self.assertEqual(_gaps(res), [])
        self.assertFalse(any('לא מלמד' in n['text'] for n in res.notices))

    def test_not_in_system_note_on_a_student_who_is_in_the_schedule(self):
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר'), ('S', 'בני גור (לא נכנס למערכת)')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר'), ('S', 'בני גור')])))
        self.assertEqual(_gaps(res), [('לא מתעדכן', 'בני גור', '16:00')])

    def test_subject_written_only_in_the_system_file(self):
        with _roster(math={'ניצן'}, eng={'ניצן'}):
            res = run(_d((D1, 'ניצן לוי', [('T', '16:00 אנגלית'), ('S', 'אלון בר'), ('S', 'בני גור')])),
                      _y((H1, 'ניצן - צורן', [('T', '16:00'), ('S', 'אלון בר')])))
        self.assertEqual({d['subject'] for d in res.differences}, {'אנגלית'})
        self.assertEqual(res.sessions[0]['subject'], 'אנגלית')

    def test_schedule_lessons_next_to_the_period_are_mentioned_when_no_period_was_given(self):
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר')]),
                     (H2, 'יניב - צורן', [('T', '16:00'), ('S', 'גדי חן')])))
        self.assertTrue(any('11.05.2026' in n['text'] and 'מחוץ' in n['text'] for n in res.notices))
        res = run(_d((D1, 'יניב כהן', [('T', '16:00'), ('S', 'אלון בר')])),
                  _y((H1, 'יניב - צורן', [('T', '16:00'), ('S', 'אלון בר')]),
                     (H2, 'יניב - צורן', [('T', '16:00'), ('S', 'גדי חן')])),
                  (date(2026, 5, 10), date(2026, 5, 11)))
        self.assertFalse(any('מחוץ' in n['text'] for n in res.notices))
        self.assertEqual([m['time'] for m in res.missing_darush_sessions], ['16:00'])

if __name__ == '__main__':
    unittest.main()


# ═══════════════════════════════════════════════════════════════════════════════
# QA report of 13.12.2026 — one class per finding. Every workbook here is invented.
# ═══════════════════════════════════════════════════════════════════════════════

def run(wb1, wb2, date_range=None):
    import contextlib, io
    with contextlib.redirect_stdout(io.StringIO()):
        return be.compare(wb1, wb2, date_range)


def lessons(res, **want):
    """Ledger lessons matching every given field."""
    return [sx for sx in res.sessions if all(sx.get(k) == v for k, v in want.items())]


def removes(res):
    return [d for d in res.differences if d['type'] == be.GAP_REMOVE]


def with_policy(testcase, **changes):
    """Switch one of the recorded decisions for the length of a test."""
    old = dict(be.POLICY)
    be.POLICY.update(changes)
    testcase.addCleanup(lambda: (be.POLICY.clear(), be.POLICY.update(old)))


class TestQA1WrongFiles(unittest.TestCase):
    """#1: a file that is not דרוש תיקון must never end in "everything matches"."""

    def _schedule(self, header='יום ראשון 10.05.2026'):
        return make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': header, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]}]}])

    def test_an_old_gap_report_as_darush_is_refused(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, 'old.xlsx')
            d = {'tutor': 'יניב כהן', 'date': datetime(2026, 5, 10), 'time': '16:00',
                 'type': be.GAP_ADD, 'student': 'דני לוי', 'attendance': 'הגיע',
                 'subject': 'מתמטיקה', 'location': 'צורן'}
            import contextlib, io
            with contextlib.redirect_stdout(io.StringIO()):
                be.build_report([d], {'יניב': 'יניב כהן'}, '10.05.2026 — 10.05.2026', path)
            old_report = load_workbook(path)
        problem = be.input_problem(old_report, self._schedule())
        self.assertIsNotNone(problem)
        self.assertIn('דוח פערים', problem)

    def test_darush_without_a_single_lesson_is_refused(self):
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן', 'rows': []}])
        res = run(wb1, self._schedule())
        self.assertEqual(res.accounting['darush_lessons'], 0)
        problem = be.input_problem(wb1, self._schedule(), res)
        self.assertIn('דרוש תיקון', problem)
        self.assertIn('שיעור', problem)

    def test_schedule_without_a_lesson_in_the_period_is_refused(self):
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00'), ('S', 'דני לוי')]}])
        wb2 = self._schedule('יום ראשון 08.03.2026')        # two months earlier
        res = run(wb1, wb2)
        problem = be.input_problem(wb1, wb2, res)
        self.assertIn('שיבוץ', problem)
        self.assertIn('08.03.2026', problem)                 # where the schedule does have lessons

    def test_a_normal_pair_has_no_problem(self):
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]}])
        res = run(wb1, self._schedule())
        self.assertIsNone(be.input_problem(wb1, self._schedule(), res))

    def test_two_schedule_files_get_their_own_message(self):
        problem = be.input_problem(self._schedule(), self._schedule())
        self.assertIn('שני הקבצים', problem)
        self.assertIn('שיבוץ', problem)

    def test_two_darush_files_get_their_own_message(self):
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00'), ('S', 'דני לוי')]}])
        wb1b = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                                'rows': [('T', '16:00'), ('S', 'דני לוי')]}])
        problem = be.input_problem(wb1, wb1b)
        self.assertIn('שני הקבצים', problem)
        self.assertIn('דרוש תיקון', problem)


class TestQA2SharedColumn(unittest.TestCase):
    """#2: a schedule column headed by two tutors ("עמית ואביבית - צור יצחק")."""

    def _schedule(self, header='עמית ואביבית - צור יצחק'):
        return make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': header,
             'rows': [('T', '14:45'), ('S', 'דני לוי'), ('S', 'נועה שמש'),
                      ('T', '16:15'), ('S', 'טל אור'), ('S', 'גיא מור')]}]}])

    def test_each_lesson_goes_to_the_tutor_darush_lists(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'עמית כהן',
             'rows': [('T', '14:45'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
            {'tutor': 'אביבית לוי', 'rows': [('T', '16:15'), ('S', 'טל אור'), ('S', 'גיא מור')]},
        ])
        res = run(wb1, self._schedule())
        self.assertEqual(res.differences, [])
        self.assertEqual([(sx['canon'], sx['time'], sx['status']) for sx in
                          sorted(res.sessions, key=lambda s: s['time'])],
                         [('עמית', '14:45', 'match'), ('אביבית', '16:15', 'match')])
        self.assertEqual(lessons(res, canon='עמית')[0]['shared_with'], ['אביבית לוי'])
        self.assertEqual(lessons(res, canon='אביבית')[0]['shared_with'], ['עמית כהן'])
        self.assertTrue(res.accounting['balanced'])

    def test_notice_names_the_tutor_missing_from_darush(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'עמית כהן',
             'rows': [('T', '14:45'), ('S', 'דני לוי'), ('S', 'נועה שמש'),
                      ('T', '16:15'), ('S', 'טל אור'), ('S', 'גיא מור')]},
        ])
        res = run(wb1, self._schedule())
        self.assertEqual(res.differences, [])
        self.assertEqual({sx['canon'] for sx in res.sessions}, {'עמית'})
        shared = [n for n in res.notices if n['kind'] == 'shared_column']
        self.assertEqual(len(shared), 1)
        self.assertIn('אביבית', shared[0]['text'])
        self.assertIn('משותפת', shared[0]['text'])
        self.assertIn('10.05.2026', shared[0]['text'])
        # …and אביבית is not reported as "not found in either file": she is in a header
        absent = [n for n in res.notices if n['kind'] == 'absent_tutors']
        self.assertTrue(all('אביבית' not in n['text'] for n in absent))

    def test_a_lesson_darush_lists_under_neither_stays_with_the_first_name(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'עמית כהן',
             'rows': [('T', '14:45'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
        ])
        res = run(wb1, self._schedule())
        only = lessons(res, status='only_yitzua')
        self.assertEqual([(sx['canon'], sx['time']) for sx in only], [('עמית', '16:15')])
        self.assertEqual(only[0]['shared_with'], ['אביבית'])
        self.assertEqual(len(res.missing_darush_sessions), 1)

    def test_header_without_a_dash(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'ניצן בר',
             'rows': [('T', '14:45'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
            {'tutor': 'ענבר גל', 'rows': [('T', '16:15'), ('S', 'טל אור'), ('S', 'גיא מור')]},
        ])
        res = run(wb1, self._schedule('ניצן וענבר צור יצחק'))
        self.assertEqual(res.differences, [])
        self.assertEqual({(sx['canon'], sx['time']) for sx in res.sessions},
                         {('ניצן', '14:45'), ('ענבר', '16:15')})
        self.assertEqual({sx['location'] for sx in res.sessions}, {'צור יצחק'})

    def test_same_hour_for_both_is_split_by_the_students(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'עמית כהן',
             'rows': [('T', '14:45'), ('S', 'טל אור'), ('S', 'גיא מור')]},
            {'tutor': 'אביבית לוי', 'rows': [('T', '14:45'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'עמית ואביבית - צור יצחק',
             'rows': [('T', '14:45'), ('S', 'דני לוי'), ('S', 'נועה שמש')]}]}])
        res = run(wb1, wb2)
        self.assertEqual(lessons(res, status='match')[0]['canon'], 'אביבית')
        # עמית's own 14:45 is still a lesson that is in דרוש תיקון only
        self.assertEqual([(sx['canon'], sx['status']) for sx in lessons(res, canon='עמית')],
                         [('עמית', 'only_darush')])

    def test_a_second_word_that_is_not_a_tutor_is_not_a_shared_column(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'עמית כהן',
             'rows': [('T', '14:45'), ('S', 'דני לוי'), ('S', 'נועה שמש'),
                      ('T', '16:15'), ('S', 'טל אור'), ('S', 'גיא מור')]}])
        res = run(wb1, self._schedule('עמית ותיקים - צור יצחק'))
        self.assertEqual([n for n in res.notices if n['kind'] == 'shared_column'], [])
        self.assertTrue(all(sx['shared_with'] is None for sx in res.sessions))

    def test_recorded_alternative_first_name_only(self):
        with_policy(self, shared_column='first')
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'עמית כהן',
             'rows': [('T', '14:45'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
            {'tutor': 'אביבית לוי', 'rows': [('T', '16:15'), ('S', 'טל אור'), ('S', 'גיא מור')]},
        ])
        res = run(wb1, self._schedule())
        self.assertEqual({sx['canon'] for sx in res.sessions if sx['in_yitzua']}, {'עמית'})
        self.assertEqual(len([n for n in res.notices if n['kind'] == 'shared_column']), 1)


class TestQA3CancelledAndEmptyColumns(unittest.TestCase):
    """#3: "חולה התבטל" in the header, an empty column on a past date, and dates the
    schedule has not reached yet. Three decisions of 13.12.2026 — see DECISIONS.md."""

    def _darush(self):
        return make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'ענבר גל',
             'rows': [('T', '13:45'), ('S', 'דני לוי'), ('S', 'נועה שמש'),
                      ('T', '15:15'), ('S', 'טל אור')]},
            {'tutor': 'אלכס רום', 'rows': [('T', '16:00'), ('S', 'גיא מור'), ('S', 'עומר חן')]},
            {'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'date': '12.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ])

    def _schedule(self, cancelled_rows):
        return make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'ענבר - צור יצחק חולה התבטל',
             'rows': cancelled_rows},
            {'tutor_loc': 'אלכס- עמיאסף', 'rows': []},
            {'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'day_header': 'יום שלישי 12.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ]}])

    STRUCK = [('T', '13:45'), ('S', 'דני לוי', None, True), ('S', 'נועה שמש', None, True),
              ('T', '15:15'), ('S', 'טל אור', None, True)]

    def test_cancelled_per_header_is_a_gap_to_remove(self):
        for rows in (self.STRUCK, []):
            res = run(self._darush(), self._schedule(rows))
            mine = sorted(lessons(res, canon='ענבר'), key=lambda s: s['time'])
            self.assertEqual([(sx['status'], sx['reason']) for sx in mine],
                             [('only_darush', 'cancelled')] * 2)
            self.assertEqual(sorted(d['student'] for d in removes(res) if d['tutor'] == 'ענבר גל'),
                             ['דני לוי', 'טל אור', 'נועה שמש'])
            self.assertIn('בוטל', be.session_explain(mine[0]))
            self.assertIn('חולה התבטל', be.session_explain(mine[0]))
            self.assertTrue(res.accounting['balanced'])

    def test_cancel_word_with_students_in_the_column_is_compared_normally(self):
        rows = [('T', '13:45'), ('S', 'דני לוי'), ('S', 'נועה שמש'), ('T', '15:15'), ('S', 'טל אור')]
        res = run(self._darush(), self._schedule(rows))
        self.assertEqual([sx['status'] for sx in lessons(res, canon='ענבר')], ['match', 'match'])

    def test_a_cancel_word_in_the_DAY_header_removes_nothing_by_itself(self):
        # Only the tutor's own column header is a cancellation (DECISIONS.md, ג). A
        # whole day headed "בוטל" is compared like any other day.
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'טל אור')]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026 בוטל', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'טל אור')]}]}])
        res = run(wb1, wb2)
        self.assertEqual([sx['status'] for sx in res.sessions], ['match'])
        self.assertEqual(res.differences, [])

    def test_recorded_alternative_cancelled_is_only_checked(self):
        with_policy(self, cancelled_column='check')
        res = run(self._darush(), self._schedule(self.STRUCK))
        self.assertEqual({(sx['status'], sx['reason']) for sx in lessons(res, canon='ענבר')},
                         {('not_compared', 'cancelled')})
        self.assertEqual([d for d in removes(res) if d['tutor'] == 'ענבר גל'], [])

    def test_empty_column_on_a_past_date_is_checked_with_the_tutor_not_removed(self):
        res = run(self._darush(), self._schedule(self.STRUCK))
        mine = lessons(res, canon='אלכס')
        self.assertEqual([(sx['status'], sx['reason']) for sx in mine], [('not_compared', 'empty')])
        self.assertEqual([d for d in res.differences if d['tutor'] == 'אלכס רום'], [])
        text = be.session_explain(mine[0])
        self.assertIn('אם השיעור התקיים', text)
        self.assertIn('להסיר', text)
        self.assertNotIn('יש למלא את השיבוץ.', text)
        es = [e for e in res.empty_sessions if e['canon'] == 'אלכס']
        self.assertEqual(len(es), 1)
        self.assertIn('אם', be.warning_text(es[0]))

    def test_recorded_alternatives_for_an_empty_past_column(self):
        with_policy(self, empty_past_column='remove')
        res = run(self._darush(), self._schedule(self.STRUCK))
        self.assertEqual([(sx['status'], sx['reason']) for sx in lessons(res, canon='אלכס')],
                         [('only_darush', 'empty')])
        self.assertEqual(sorted(d['student'] for d in removes(res) if d['tutor'] == 'אלכס רום'),
                         ['גיא מור', 'עומר חן'])
        be.POLICY['empty_past_column'] = 'fill'
        res = run(self._darush(), self._schedule(self.STRUCK))
        mine = lessons(res, canon='אלכס')
        self.assertEqual([(sx['status'], sx['reason']) for sx in mine], [('not_compared', 'empty')])
        self.assertIn('למלא', be.session_explain(mine[0]))
        self.assertNotIn('אם השיעור התקיים', be.session_explain(mine[0]))


class TestQA3AfterTheSchedule(unittest.TestCase):
    """Lessons in דרוש תיקון on dates after the last day anyone filled in the schedule."""

    def _files(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'date': '11.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'date': '12.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'tutor': 'אלכס רום', 'rows': [('T', '17:00'), ('S', 'גיא מור')]},
            {'date': '13.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'date': '17.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            # 11.05 has no column at all — a hole INSIDE the filled part
            {'day_header': 'יום שלישי 12.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'tutor_loc': 'אלכס - מתן', 'rows': []},
            # 13.05: the column exists but nobody has filled that day yet
            {'day_header': 'יום רביעי 13.05.2026', 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00')]},
            # 17.05: no sheet yet
        ]}])
        return wb1, wb2

    def test_reasons(self):
        res = run(*self._files())
        got = {(sx['date'].day, sx['canon']): (sx['status'], sx['reason']) for sx in res.sessions}
        self.assertEqual(got, {
            (10, 'יניב'): ('match', None),
            (11, 'יניב'): ('not_compared', 'no_sheet'),
            (12, 'יניב'): ('match', None),
            (12, 'אלכס'): ('not_compared', 'empty'),
            (13, 'יניב'): ('not_compared', 'after_schedule'),
            (17, 'יניב'): ('not_compared', 'after_schedule'),
        })
        self.assertEqual(res.accounting['after_schedule'], 2)
        self.assertEqual(res.accounting['filled_until'], '2026-05-12')
        self.assertTrue(res.accounting['balanced'])
        self.assertEqual(removes(res), [])

    def test_names_written_ahead_do_not_count_as_filled(self):
        # Seen in the real files: a tutor types next week's regular students in advance.
        # Those cells have no attendance colour. "Filled" means attendance was marked —
        # otherwise one pre-typed column would make every other tutor's column on that
        # future day look like "an empty column on a day that has passed".
        wb1, wb2 = self._files()
        ws1, ws2 = wb1.active, wb2['שבוע1']
        ws1.cell(2, 7, 'אלכס רום')          # 17.05, next to יניב's column
        ws1.cell(5, 7, '17:00'); ws1.cell(6, 7, 'גיא מור')
        ws2.cell(1, 5, 'יום ראשון 17.05.2026')
        ws2.cell(2, 5, 'אלכס - מתן'); ws2.cell(4, 5, '17:00'); ws2.cell(5, 5, 'גיא מור')   # no colour
        ws2.cell(2, 6, 'יניב - צורן')        # יניב's column for that day: still empty
        res = run(wb1, wb2)
        self.assertEqual(res.accounting['filled_until'], '2026-05-12')
        got = {(sx['date'].day, sx['canon']): (sx['status'], sx['reason']) for sx in res.sessions}
        self.assertEqual(got[(17, 'יניב')], ('not_compared', 'after_schedule'))
        # the lesson that IS written is compared as always
        self.assertEqual(got[(17, 'אלכס')], ('gaps', None))
        self.assertEqual([d['type'] for d in res.differences if d['date'].day == 17], [be.GAP_UNMARKED])

    def test_a_tutor_who_did_fill_that_later_day_keeps_the_missing_lesson_as_a_gap(self):
        # Found by re-running the independent check on the real files: after the last
        # day with marked attendance, a tutor had already typed two lessons for a later
        # day, and דרוש תיקון listed a THIRD lesson for that tutor that day. The two were
        # compared, the third was hidden as "after the schedule". But for this tutor the
        # schedule does cover that day — the lesson is missing from it, and that is a gap.
        wb1, wb2 = self._files()
        ws1, ws2 = wb1.active, wb2['שבוע1']
        ws1.cell(7, 6, '18:00'); ws1.cell(8, 6, 'גיא מור')      # 17.05 יניב: a second lesson
        ws2.cell(1, 5, 'יום ראשון 17.05.2026')
        ws2.cell(2, 5, 'יניב - צורן'); ws2.cell(4, 5, '16:00'); ws2.cell(5, 5, 'מאיה כץ')  # no colour
        res = run(wb1, wb2)
        self.assertEqual(res.accounting['filled_until'], '2026-05-12')
        got = {(sx['date'].day, sx['time']): (sx['status'], sx['reason'])
               for sx in res.sessions if sx['canon'] == 'יניב'}
        self.assertEqual(got[(17, '16:00')], ('gaps', None))
        self.assertEqual(got[(17, '18:00')], ('only_darush', None))
        self.assertEqual([(d['date'].day, d['time'], d['student']) for d in res.differences
                          if d['type'] == be.GAP_REMOVE], [(17, '18:00', 'גיא מור')])
        # the day he has NOT filled stays "after the schedule"
        self.assertEqual(got[(13, '16:00')], ('not_compared', 'after_schedule'))
        self.assertTrue(res.accounting['balanced'])

    def test_without_any_attendance_mark_the_last_day_with_names_counts(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'date': '11.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'מאיה כץ', None)]}]}])
        res = run(wb1, wb2)
        self.assertEqual(res.accounting['filled_until'], '2026-05-10')

    def test_text_names_the_last_filled_day(self):
        res = run(*self._files())
        sx = lessons(res, reason='after_schedule')[0]
        self.assertIn('12.05', be.session_explain(sx))
        kinds = Counter(be.warning_kind(e) for e in res.empty_sessions)
        self.assertEqual(kinds, {'no_sheet': 1, 'empty': 1, 'after_schedule': 2})
        note = [n for n in res.notices if n['kind'] == 'after_schedule']
        self.assertEqual(len(note), 1)
        self.assertIn('12.05.2026', note[0]['text'])
        self.assertIn('2 ', note[0]['text'])

    def test_headline_only_when_most_lessons_were_not_compared(self):
        # here 4 of the 6 lessons could not be compared — that is worth a headline
        res = run(*self._files())
        head = [n for n in res.notices if n['kind'] == 'coverage']
        self.assertEqual(len(head), 1)
        self.assertEqual(head[0]['level'], 'warn')
        self.assertIn('4 מתוך 6', head[0]['text'])
        self.assertIn('12.05.2026', head[0]['text'])
        # …and with one lesson out of three after the schedule's end, it is not
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'date': '11.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'date': '12.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
            {'day_header': 'יום שני 11.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ]}])
        res = run(wb1, wb2)
        self.assertEqual([n for n in res.notices if n['kind'] == 'coverage'], [])
        self.assertEqual(res.accounting['after_schedule'], 1)


class TestQA4NamesWithoutATime(unittest.TestCase):
    """#4: students typed with no time cell above them — and a time typed as 1203."""

    A = [('S', 'דני לוי'), ('S', 'נועה שמש'), ('S', 'רון בכר')]
    B = [('S', 'טל אור'), ('S', 'גיא מור'), ('S', 'עומר חן'), ('S', 'מאיה כץ')]
    C = [('S', 'עידו ברק'), ('S', 'הדס נחום')]

    def _darush(self):
        return make_darush_wb([{'date': '10.05.2026', 'tutor': 'גריפין שדה',
                                'rows': [('T', '13:30')] + self.A + [('T', '15:00')] + self.B
                                        + [('T', '16:30')] + self.C}])

    def _schedule(self, rows):
        return make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'גריפין-שרונה', 'rows': rows}]}])

    def test_blocks_are_matched_to_darush_by_their_students(self):
        rows = self.A + [('T', 1203.0)] + self.B + [('T', '16:30')] + self.C
        res = run(self._darush(), self._schedule(rows))
        self.assertEqual(res.differences, [])
        got = sorted((sx['time'], sx['status'], sx['match']) for sx in res.sessions)
        self.assertEqual(got, [('13:30', 'match', 'by_names'), ('15:00', 'match', 'by_names'),
                               ('16:30', 'match', 'exact')])
        self.assertTrue(res.accounting['balanced'])
        self.assertEqual(res.accounting['by_names'], 2)

    def test_first_student_typed_in_the_row_of_the_time(self):
        # The real 02.08 column: row 3 — where the first time normally is — holds the
        # first student. He used to be read as a "label" and dropped, so the lesson came
        # out with a false "להסיר".
        wb2 = self._schedule([self.A[1], self.A[2], ('T', 1203.0)] + self.B + [('T', '16:30')] + self.C)
        wb2['שבוע1'].cell(3, 1, self.A[0][1]).fill = PatternFill(fill_type='solid', fgColor=GREEN)
        res = run(self._darush(), wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual(sorted((sx['time'], sx['status'], sx['match']) for sx in res.sessions),
                         [('13:30', 'match', 'by_names'), ('15:00', 'match', 'by_names'),
                          ('16:30', 'match', 'exact')])

    def test_a_note_in_the_row_of_the_time_is_still_just_a_note(self):
        rows = [('T', '13:30')] + self.A + [('T', '15:00')] + self.B + [('T', '16:30')] + self.C
        for note in ('שיעור השלמה', 'מתמטיקה', 'קבוצת חזקים'):
            wb2 = self._schedule(rows)
            wb2['שבוע1'].cell(3, 1, note)
            res = run(self._darush(), wb2)
            self.assertEqual(res.differences, [], note)
            self.assertEqual({sx['status'] for sx in res.sessions}, {'match'}, note)
            self.assertEqual([n for n in res.notices if n['kind'] == 'data'], [], note)

    def test_the_number_is_called_out(self):
        rows = self.A + [('T', 1203.0)] + self.B + [('T', '16:30')] + self.C
        res = run(self._darush(), self._schedule(rows))
        texts = ' '.join(n['text'] for n in res.notices)
        self.assertIn('1203', texts)
        self.assertIn('שעה', texts)
        self.assertIn('ללא שעת שיעור', texts)       # the missing time is still something to fix

    def test_gaps_inside_a_block_are_still_reported(self):
        rows = [('S', 'דני לוי'), ('S', 'נועה שמש'), ('S', 'פלג רון'),
                ('T', '15:00')] + self.B + [('T', '16:30')] + self.C
        res = run(self._darush(), self._schedule(rows))
        self.assertEqual(sorted((d['type'], d['student'], d['time']) for d in res.differences),
                         [(be.GAP_ADD, 'פלג רון', '13:30'), (be.GAP_REMOVE, 'רון בכר', '13:30')])
        self.assertEqual(lessons(res, time='13:30')[0]['match'], 'by_names')

    def test_unplaceable_names_never_turn_into_remove(self):
        rows = [('S', 'פלג רון'), ('S', 'סהר אלמוג'),
                ('T', '15:00')] + self.B + [('T', '16:30')] + self.C
        res = run(self._darush(), self._schedule(rows))
        self.assertEqual(removes(res), [])
        d1330 = [sx for sx in res.sessions if sx['time'] == '13:30']
        self.assertEqual([(sx['status'], sx['reason'], sx['in_darush']) for sx in d1330],
                         [('not_compared', 'timeless', True)])
        self.assertIn('השעה חסרה בשיבוץ', be.session_explain(d1330[0]))
        block = [sx for sx in res.sessions if sx['status'] == 'not_compared' and sx['in_yitzua']]
        self.assertEqual(len(block), 1)
        self.assertEqual(sorted(st['name'] for st in block[0]['students']), ['סהר אלמוג', 'פלג רון'])
        self.assertTrue(res.accounting['balanced'])

    def test_number_typed_as_a_time_after_a_real_time(self):
        rows = [('T', '13:30')] + self.A + [('T', 1500)] + self.B + [('T', '16:30')] + self.C
        res = run(self._darush(), self._schedule(rows))
        self.assertEqual(res.differences, [])
        self.assertEqual(sorted((sx['time'], sx['status']) for sx in res.sessions),
                         [('13:30', 'match'), ('15:00', 'match'), ('16:30', 'match')])

    def test_names_after_blank_rows_with_no_time_cell(self):
        # QA #9, third note: the 16:30 group written after blank rows, with its time cell missing
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'גריפין-שרונה',
             'rows': [('T', '13:30')] + self.A + [('T', '15:00')] + self.B}]}])
        ws = wb2['שבוע1']
        for i, (_, name) in enumerate(self.C):
            ws.cell(18 + i, 1, name).fill = PatternFill(fill_type='solid', fgColor=GREEN)
        res = run(self._darush(), wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual(sorted((sx['time'], sx['status'], sx['match']) for sx in res.sessions),
                         [('13:30', 'match', 'exact'), ('15:00', 'match', 'exact'),
                          ('16:30', 'match', 'by_names')])
        self.assertTrue(res.accounting['balanced'])
        self.assertIn('16:30', ' '.join(n['text'] for n in res.notices))

    def test_a_merged_class_without_a_gap_is_still_reported(self):
        # No blank rows: the tutor really wrote both groups under 15:00 — keep both gaps
        rows = [('T', '13:30')] + self.A + [('T', '15:00')] + self.B + self.C
        res = run(self._darush(), self._schedule(rows))
        self.assertEqual(sorted(d['student'] for d in res.differences if d['type'] == be.GAP_ADD),
                         ['הדס נחום', 'עידו ברק'])
        self.assertEqual(sorted(d['student'] for d in removes(res)), ['הדס נחום', 'עידו ברק'])


class TestQA5SameFirstName(unittest.TestCase):
    """#5: two tutors called נועה in דרוש תיקון must not block the report."""

    def _darush(self, second_time='17:00'):
        return make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'נועה צדוק',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
            {'tutor': 'נועה קדמי', 'rows': [('T', second_time), ('S', 'טל אור'), ('S', 'גיא מור')]},
            {'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ])

    def _schedule(self, h1, h2, t2='17:00'):
        return make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': h1,
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
            {'tutor_loc': h2, 'rows': [('T', t2), ('S', 'טל אור'), ('S', 'גיא מור'), ('S', 'פלג רון')]},
            {'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ]}])

    def test_no_exception_and_both_tutors_are_in_the_report(self):
        res = run(self._darush(), self._schedule('נועה צדוק - עמי אסף', 'נועה ק - זום'))
        self.assertEqual(set(res.tutor_full_map.values()), {'נועה צדוק', 'נועה קדמי', 'יניב כהן'})
        self.assertEqual({(sx['tutor'], sx['status']) for sx in res.sessions},
                         {('נועה צדוק', 'match'), ('נועה קדמי', 'gaps'), ('יניב כהן', 'match')})
        self.assertEqual([(d['tutor'], d['type'], d['student']) for d in res.differences],
                         [('נועה קדמי', be.GAP_ADD, 'פלג רון')])
        self.assertTrue(res.accounting['balanced'])
        self.assertTrue(any(n['kind'] == 'same_first_name' for n in res.notices))

    def test_surname_initial_with_a_dot(self):
        res = run(self._darush(), self._schedule('נועה צ. - עמי אסף', 'נועה ק. - זום'))
        self.assertEqual({(sx['tutor'], sx['status']) for sx in res.sessions},
                         {('נועה צדוק', 'match'), ('נועה קדמי', 'gaps'), ('יניב כהן', 'match')})

    def test_bare_first_name_is_resolved_by_the_lesson_in_darush(self):
        res = run(self._darush(), self._schedule('נועה - עמי אסף', 'נועה - זום'))
        self.assertEqual({(sx['tutor'], sx['status']) for sx in res.sessions},
                         {('נועה צדוק', 'match'), ('נועה קדמי', 'gaps'), ('יניב כהן', 'match')})

    def test_unresolvable_lessons_are_not_compared_and_nothing_else_is_blocked(self):
        # both teach at 16:00 and the header says only "נועה"; the students do not tell them apart
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'נועה - זום',
             'rows': [('T', '16:00'), ('S', 'פלג רון'), ('S', 'סהר אלמוג')]},
            {'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'מאיה כץ')]},
        ]}])
        res = run(self._darush(second_time='16:00'), wb2)
        self.assertEqual(res.differences, [])
        got = sorted((sx['tutor'], sx['status'], sx['reason']) for sx in res.sessions)
        self.assertEqual(got, [('יניב כהן', 'match', None),
                               ('נועה', 'not_compared', 'ambiguous'),
                               ('נועה צדוק', 'not_compared', 'ambiguous'),
                               ('נועה קדמי', 'not_compared', 'ambiguous')])
        self.assertTrue(res.accounting['balanced'])
        text = ' '.join(n['text'] for n in res.notices if n['kind'] == 'same_first_name')
        self.assertIn('נועה צדוק', text)
        self.assertIn('נועה קדמי', text)
        self.assertIn('שם משפחה', text)

    def test_excel_report_has_a_row_for_each_of_them(self):
        res = run(self._darush(), self._schedule('נועה צדוק - עמי אסף', 'נועה ק - זום'))
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, 'r.xlsx')
            import contextlib, io
            with contextlib.redirect_stdout(io.StringIO()):
                be.build_report(res.differences, res.tutor_full_map, res.date_range_str, path,
                                res.empty_sessions, res.missing_darush_sessions, res.notices)
            ws = load_workbook(path)['אנגלית']
            names = [ws.cell(r, 7).value for r in range(4, ws.max_row + 1) if ws.cell(r, 7).value]
        self.assertEqual(sorted(names), ['נועה צדוק', 'נועה קדמי'])


class TestQA6JunkCells(unittest.TestCase):
    """#6: a stray character in a student cell is not a student to add."""

    def _run(self, junk):
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'גל')]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'גל'), ('S', junk)]}]}])
        return run(wb1, wb2)

    def test_single_characters_and_symbols_are_ignored_with_a_notice(self):
        for junk in ('a', 'x', 'ab', '.', '--', 'א'):
            res = self._run(junk)
            self.assertEqual(res.differences, [], junk)
            self.assertEqual([sx['status'] for sx in res.sessions], ['match'], junk)
            note = [n for n in res.notices if 'תוכן לא מזוהה' in n['text']]
            self.assertEqual(len(note), 1, junk)
            self.assertIn('A7', note[0]['text'])
            self.assertIn(f"'{junk}'", note[0]['text'])

    def test_short_real_names_are_kept(self):
        # two-letter Hebrew names are real (גל, טל, שי, חן) — and so is a Latin-script name
        for name in ('טל', 'שי', 'Emma', 'לי אור'):
            res = self._run(name)
            self.assertEqual([(d['type'], d['student']) for d in res.differences],
                             [(be.GAP_ADD, name)], name)
            self.assertEqual([n for n in res.notices if 'תוכן לא מזוהה' in n['text']], [], name)

    def test_junk_in_darush_is_not_a_student_to_remove(self):
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'a')]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]}]}])
        res = run(wb1, wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual(len([n for n in res.notices if 'תוכן לא מזוהה' in n['text']]), 1)


class TestQA15ExcelBranchLegend(unittest.TestCase):
    """#15: the list of branches in column B sat beside the data rows, so every row
    looked as if it belonged to whichever branch happened to be on its line."""

    def _sheet(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'tutor': 'אביבית לוי', 'rows': [('T', '15:00'), ('S', 'טל אור')]},
            {'tutor': 'ינון שדה', 'rows': [('T', '17:00'), ('S', 'גיא מור')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]},
            {'tutor_loc': 'אביבית - צור יצחק', 'rows': [('T', '15:00'), ('S', 'טל אור'), ('S', 'רון בכר')]},
            {'tutor_loc': 'ינון - זום', 'rows': [('T', '17:00'), ('S', 'גיא מור'), ('S', 'עומר חן')]},
        ]}])
        res = be.compare(wb1, wb2)
        fd, path = tempfile.mkstemp(suffix='.xlsx'); os.close(fd)
        self.addCleanup(lambda: os.path.exists(path) and os.remove(path))
        be.build_report(res.differences, res.tutor_full_map, res.date_range_str, path,
                        res.empty_sessions, res.missing_darush_sessions, res.notices)
        from openpyxl import load_workbook
        return load_workbook(path)['מתמטיקה']

    def test_no_branch_name_beside_a_data_row(self):
        ws = self._sheet()
        data = [r for r in range(4, ws.max_row + 1) if ws.cell(r, 7).value or ws.cell(r, 6).value]
        self.assertGreaterEqual(len(data), 3)
        for r in data:
            self.assertIsNone(ws.cell(r, 2).value,
                              f"row {r}: column B says '{ws.cell(r, 2).value}' beside the row of "
                              f"'{ws.cell(r, 7).value}' at '{ws.cell(r, 4).value}'")

    def test_the_colours_are_still_explained_under_the_table_as_a_legend(self):
        ws = self._sheet()
        last_data = max(r for r in range(4, ws.max_row + 1) if ws.cell(r, 6).value)
        titles = [r for r in range(1, ws.max_row + 1) if 'מקרא' in str(ws.cell(r, 4).value or '')]
        self.assertEqual(len(titles), 1)
        self.assertGreater(titles[0], last_data)
        legend = [ws.cell(r, 4).value for r in range(titles[0] + 1, ws.max_row + 1) if ws.cell(r, 4).value]
        self.assertEqual(legend, list(be.BRANCHES_ORDER))
        # each legend cell carries the colour the data rows of that branch are filled with
        row_of = {ws.cell(r, 4).value: r for r in range(titles[0] + 1, ws.max_row + 1)}
        data_fill = {ws.cell(r, 4).value: ws.cell(r, 4).fill.fgColor.rgb for r in range(4, last_data + 1)}
        for branch in ('צורן', 'צור יצחק', 'זום'):
            self.assertEqual(ws.cell(row_of[branch], 4).fill.fgColor.rgb, data_fill[branch], branch)


class TestExcelSheetIsEasyToWorkWith(TestQA15ExcelBranchLegend):
    """The report is a long list that the office scrolls through and prints."""

    def test_the_header_stays_in_view_while_scrolling(self):
        ws = self._sheet()
        self.assertEqual(ws.cell(3, 5).value, 'הערות')
        self.assertEqual(ws.freeze_panes, 'A4')

    def test_it_prints_one_page_wide_with_the_header_on_every_page(self):
        ws = self._sheet()
        self.assertTrue(ws.sheet_properties.pageSetUpPr.fitToPage)
        self.assertEqual(ws.page_setup.fitToWidth, 1)
        self.assertEqual(ws.page_setup.fitToHeight, 0)       # as many pages long as needed
        self.assertEqual(ws.print_title_rows, '$1:$3')


class TestQAStudentNamedLikeABranch(unittest.TestCase):
    """A student whose first name is a branch word (אסף, מתן, יצחק, עמי, עוז) used to be
    invisible in both files — so no gap of theirs could ever reach the report."""

    def _wbs(self, d_names, y_names):
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00')] + [('S', n) for n in d_names]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00')] + [('S', n) for n in y_names]}]}])
        return wb1, wb2

    def test_in_the_schedule_only_is_a_student_to_add(self):
        for name in ('אסף כהן', 'מתן לוי', 'יצחק אור ט', 'עמי דור', 'עוז שחר'):
            res = run(*self._wbs(['דני לוי'], ['דני לוי', name]))
            self.assertEqual([(d['type'], d['student']) for d in res.differences],
                             [(be.GAP_ADD, be.clean_student_name(name))], name)
            self.assertTrue(be.clean_student_name(name).startswith(name.split()[0]))

    def test_in_darush_only_is_a_student_to_remove(self):
        res = run(*self._wbs(['דני לוי', 'אסף כהן'], ['דני לוי']))
        self.assertEqual([(d['type'], d['student']) for d in res.differences],
                         [(be.GAP_REMOVE, 'אסף כהן')])

    def test_in_both_files_is_a_match(self):
        res = run(*self._wbs(['דני לוי', 'מתן לוי'], ['דני לוי', 'מתן לוי ט']))
        self.assertEqual(res.differences, [])
        self.assertEqual([sx['status'] for sx in res.sessions], ['match'])

    def test_a_lesson_of_such_students_only_is_a_lesson(self):
        # before: the lesson had no readable student at all, and vanished with them
        res = run(*self._wbs([], ['אסף כהן', 'מתן לוי']))
        self.assertEqual([(sx['status'], sx['time']) for sx in res.sessions], [('only_yitzua', '16:00')])

    def test_a_branch_note_in_a_student_row_is_still_not_a_student(self):
        res = run(*self._wbs(['דני לוי'], ['דני לוי', 'מתן', 'עמי אסף', 'אסף זום']))
        self.assertEqual(res.differences, [])


class TestMarkedCellsAreNeverDroppedSilently(unittest.TestCase):
    """Found by re-running the independent check on the real files: a cell the tutor
    coloured as "came" / "did not come" is a student by the tutor's own marking. Two
    ways of writing it made the student vanish without a word — and then the report
    told the office to REMOVE a lesson that took place."""

    LONG = 'מאיה גפן - לא הגיעה לשיעור כי המשפחה עוד לא חידשה את המנוי לחודש הבא'

    def _run(self, schedule_rows, darush_names):
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00')] + [('S', n) for n in darush_names]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00')] + schedule_rows}]}])
        return run(wb1, wb2)

    def _unread(self, res):
        return [n for n in res.notices if 'תוכן לא מזוהה' in n['text']]

    def test_zoom_written_before_the_name(self):
        self.assertTrue(len(self.LONG) > 50)
        res = self._run([('S', 'דני לוי'), ('S', 'זום נועם שדה- השלמה')], ['דני לוי', 'נועם שדה'])
        self.assertEqual(res.differences, [])
        self.assertEqual([sx['status'] for sx in res.sessions], ['match'])
        # …and when the system does not have that student, it is a student to add
        res = self._run([('S', 'דני לוי'), ('S', 'זום נועם שדה- השלמה')], ['דני לוי'])
        self.assertEqual([(d['type'], d['student']) for d in res.differences], [(be.GAP_ADD, 'נועם שדה')])

    def test_the_word_alone_is_still_a_note(self):
        res = self._run([('S', 'דני לוי'), ('S', 'זום', None)], ['דני לוי'])
        self.assertEqual(res.differences, [])
        self.assertEqual(self._unread(res), [])

    def test_a_marked_cell_with_a_long_note_is_still_a_student(self):
        res = self._run([('S', 'דני לוי'), ('S', self.LONG, RED)], ['דני לוי'])
        self.assertEqual([(d['type'], d['student'], d['attendance']) for d in res.differences],
                         [(be.GAP_ADD, 'מאיה גפן', 'לא הגיע')])
        res = self._run([('S', 'דני לוי'), ('S', self.LONG, GREEN)], ['דני לוי', 'מאיה גפן'])
        self.assertEqual(res.differences, [])
        # the note may also come in brackets or on a second line
        for cell in ('מאיה גפן (ט) רשומה בשעה אחרת כי המערכת לא נותנת לי להזיז אותה לכאן',
                     'מאיה גפן-יב\nלא רשומה כי המערכת לא מאפשרת לי להוסיף אותה כרגע בכלל'):
            self.assertTrue(len(cell) > 50)
            res = self._run([('S', 'דני לוי'), ('S', cell)], ['דני לוי'])
            self.assertEqual([(d['type'], d['student']) for d in res.differences],
                             [(be.GAP_ADD, 'מאיה גפן')], cell)

    def test_a_long_note_with_no_mark_stays_a_note(self):
        res = self._run([('S', 'דני לוי'), ('S', self.LONG, None)], ['דני לוי'])
        self.assertEqual(res.differences, [])
        self.assertEqual(self._unread(res), [])

    def test_a_marked_cell_that_gives_no_name_is_reported_not_dropped(self):
        for cell in ('תל מונד', 'יצחק',
                     'עד סוף החודש לא מגיעים לשיעורים בגלל טיול שנתי ומחנה קיץ של התנועה'):
            res = self._run([('S', 'דני לוי'), ('S', cell, GREEN)], ['דני לוי'])
            self.assertEqual(res.differences, [], cell)
            note = self._unread(res)
            self.assertEqual(len(note), 1, cell)
            self.assertIn('A6', note[0]['text'])
            self.assertIn('מסומן', note[0]['text'])

    def test_a_struck_marked_cell_is_still_skipped(self):
        wb1 = make_darush_wb([{'date': '10.05.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00'), ('S', 'דני לוי')]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי'), ('S', self.LONG, RED)]}]}])
        from openpyxl.styles import Font
        wb2['שבוע1'].cell(6, 1).font = Font(strike=True)
        res = run(wb1, wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual(self._unread(res), [])


class TestSmallTypingSlips(unittest.TestCase):
    """A dot, a star, a bracket, a hidden character, a number in front of the name: none
    of these is a different student, a different lesson time or a different day. Each
    case here is something a person types without noticing; the shapes come from the
    real schedules (the names are invented)."""

    def _run(self, cell='דנה לוי', darush='דנה לוי', time='16:00', dtime='16:00',
             day='יום ראשון 10.05.2026', ddate='10.05.2026'):
        wb1 = make_darush_wb([{'date': ddate, 'tutor': 'יניב כהן',
                               'rows': [('T', dtime), ('S', 'גיא מור'), ('S', darush)]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': day, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', time), ('S', 'גיא מור'), ('S', cell)]}]}])
        return run(wb1, wb2)

    def _same(self, res, what):
        self.assertEqual([(d['type'], d['student']) for d in res.differences], [], what)
        self.assertEqual([sx['status'] for sx in res.sessions], ['match'], what)

    MARKS = ['דנה לוי.', 'דנה לוי,', 'דנה לוי*', 'דנה לוי *', '*דנה לוי', 'דנה לוי!', 'דנה לוי:',
             'דנה לוי;', 'דנה לוי-', 'דנה לוי -', '- דנה לוי', 'דנה לוי..', 'דנה לוי...',
             '.דנה לוי', 'דנה, לוי', 'דנה. לוי', 'דנה לוי?', 'דנה לוי ??',
             '"דנה לוי"', "'דנה לוי'", 'דנה לוי/', 'דנה לוי\\', 'דנה לוי_', 'דנה לוי #',
             'דנה לוי +', 'דנה לוי =', 'דנה לוי <-', 'דנה לוי ->', 'דנה לוי •', '• דנה לוי',
             'דנה לוי 🙂', 'דנה לוי ✓', 'דנה לוי v', 'דנה לוי x',
             # a symbol that slipped INSIDE a word
             'דנה לו:י', 'דנה ל)וי', 'ד(נה לוי', 'דנה ל*וי',
             # brackets that were opened and never closed, or closed and never opened
             'דנה לוי (', 'דנה לוי )', 'דנה לוי (ט', 'דנה לוי [חדשה]', 'דנה לוי {זמני}',
             'דנה לוי (השלמה)', 'דנה לוי (ט) (עד סוף החודש)',
             # a note after a dash
             'דנה לוי - פרטי', 'דנה לוי -פרטי כפול', 'דנה לוי- פרטי', 'דנה לוי - נווה ירק* (יב 5)',
             'דנה לוי - השלמה', 'דנה לוי-השלמה עם רון',
             # the grade, in every way it gets typed
             'דנה לוי - י"א', 'דנה לוי- י"ב', 'דנה לוי י"א', 'דנה לוי י״א', "דנה לוי ח'",
             'דנה לוי-ח', 'דנה לוי—ט', 'דנה לוי–ט', 'דנה לוי ־ ט',
             # numbering
             '1. דנה לוי', '1) דנה לוי', '12. דנה לוי', '3 - דנה לוי',
             # things nobody can see
             'דנה לוי‏', '‏דנה לוי', 'דנה לוי‎', 'דנה לוי​', '﻿דנה לוי',
             'דנה לוי', 'דנה  לוי', ' דנה לוי ', 'דנה\tלוי', 'דנה לוי\n', 'דנה\nלוי',
             'דנה לויֿ', 'דַּנָה לֵוִי']

    def test_a_stray_mark_is_not_a_different_student(self):
        for cell in self.MARKS:
            res = self._run(cell)
            self._same(res, repr(cell))
            # …and the report shows the name, not the slip
            names = sorted(st['name'] for sx in res.sessions for st in sx['students'])
            self.assertEqual(names, ['גיא מור', 'דנה לוי'], repr(cell))

    def test_the_same_slip_on_the_system_side(self):
        for cell in ('דנה לוי.', 'דנה לוי ', 'דנה  לוי', 'דנה לוי*', 'דנה לוי‏',
                     'דנה לוי', 'דנה לוי (ט)'):
            self._same(self._run(darush=cell), repr(cell))

    def test_surname_first_is_the_same_student(self):
        self._same(self._run('לוי דנה'), 'schedule')
        self._same(self._run(darush='לוי דנה'), 'system')
        self.assertTrue(be.names_match('לוי דנה', 'דנה לוי'))
        self.assertFalse(be.names_match('לוי דנה', 'דנה כהן'))

    def test_real_parts_of_a_name_are_kept(self):
        for name, want in (("ג'ון סמית", "ג'ון סמית"), ('יואב בן-דוד', 'יואב בן-דוד'),
                           ('שירה לי גולן', 'שירה לי גולן'), ('Emma Stone', 'Emma Stone'),
                           ('בן אל טל', 'בן אל טל'), ("מיכאלה רבינוביץ'", 'מיכאלה רבינוביץ'),
                           ('עידן (שחר - י', 'עידן שחר')):
            self.assertEqual(be.clean_student_name(name), want, name)

    def test_the_same_name_reads_the_same_in_both_files(self):
        # however the cleaner shortens a name, it must shorten it identically on both sides
        for a, b in (('גיל-עד כהן', 'גיל עד כהן'), ('יואב בר-לב', 'יואב בר לב'),
                     ('יואב בן-דוד', 'יואב בן דוד'), ("ג'ון סמית", 'ג׳ון סמית'), ('דנה לוי-כהן', 'דנה לוי כהן')):
            self.assertTrue(be.names_match(be.clean_student_name(a), be.clean_student_name(b)), (a, b))
            self._same(self._run(a, darush=b), (a, b))

    def test_a_note_is_still_not_a_student(self):
        for note in ('1.5', '12', '(הערה)', '...', '***', '- - -', '1.', 'ח', 'י"א', '=counta(Y5:Y13)'):
            self.assertEqual(be.clean_student_name(note), '', note)

    def test_a_slip_in_the_lesson_time(self):
        for t in ('16:00.', '16:00 ', ' 16:00', '16:00*', '16;00', '16:00-', '16:00:00', '16:00‏',
                  '16：00', '16:00?', '(16:00)', "16:00'", '16 :00', '16: 00', '4:00', '04:00',
                  '4:00 PM', '4:00pm', '16:00 - 17:30.'):
            self._same(self._run(time=t), 'schedule ' + repr(t))
        for t in ('16:00 ', '16:00:00', '16:00 - 17:30', '16:00-17:30', '16.00', '16,00', '4:00 PM',
                  '4:00', '16:00.'):
            self._same(self._run(dtime=t), 'system ' + repr(t))

    def test_an_afternoon_hour_typed_without_the_12(self):
        # lessons run from the morning to the evening; nobody teaches at four at night
        self.assertEqual(be.xtime('4:00'), '16:00')
        self.assertEqual(be.xtime('1:30'), '13:30')
        self.assertEqual(be.xtime('7:15'), '19:15')
        self.assertEqual(be.xtime(dt_time(4, 0)), '16:00')
        self.assertEqual(be.xtime('8:00'), '08:00')
        self.assertEqual(be.xtime('12:30'), '12:30')
        self.assertEqual(be.xtime('9:00 PM'), '21:00')
        self.assertEqual(be.xtime('12:00 PM'), '12:00')

    def test_a_slip_in_the_day_header(self):
        for day in ('יום ראשון 10.05.2026.', 'יום ראשון, 10.05.2026', 'יום ראשון - 10.05.2026',
                    'יום ראשון 10.05.2026*', 'יום ראשון 10/5', 'יום ראשון 10.05.26',
                    'יום ראשון\n10.05.2026', 'יום ראשון 10.05.2026‏', 'יום ראשון (10.05.2026)',
                    'יום ראשון 10-05-2026', 'יום ראשון 10 .05.2026', 'יום ראשון 10. 05. 2026',
                    'יום ראשון 10,05,2026', 'ראשון 10.05.2026', '10.05.2026', '10.05.2026 יום ראשון'):
            self._same(self._run(day=day), repr(day))

    def test_a_slip_in_the_system_date(self):
        for d in ('10.05.2026.', ' 10.05.2026 ', '10/05/2026', '10.5.2026', '10.05.26', '10-05-2026',
                  '2026-05-10', '10.05.2026‏'):
            self._same(self._run(ddate=d), repr(d))

    def test_a_dash_between_two_numbers_is_not_read_as_a_date(self):
        # sheet names and notes such as "12-17" or "שבוע 3-4" must stay what they are
        for text in ('12-17', 'שבוע 3-4', '16:00-17:30', '10-12 תלמידים'):
            self.assertIsNone(be.parse_date(text), text)


class TestQA9MovedAndDoubled(unittest.TestCase):
    """#9: the "moved to another lesson" hint, and a student scheduled twice."""

    def test_a_similar_name_at_another_tutor_does_not_hide_the_move(self):
        # The real case: מאיה moved 14:30 → 16:00 at one tutor, while another tutor that
        # day had a DIFFERENT מאיה removed. The fuzzy name match saw two candidates and
        # gave up; an exact name must win over a similar one.
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '14:30'), ('S', 'מאיה גפן'), ('S', 'דני לוי'),
                      ('T', '16:00'), ('S', 'טל אור')]},
            {'tutor': 'סיגל אור', 'rows': [('T', '10:30'), ('S', 'מאיה גפני'), ('S', 'גיא מור')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '14:30'), ('S', 'דני לוי'), ('T', '16:00'), ('S', 'טל אור'), ('S', 'מאיה גפן')]},
            {'tutor_loc': 'סיגל - זום', 'rows': [('T', '10:30'), ('S', 'גיא מור')]},
        ]}])
        self.assertTrue(be.names_match('מאיה גפן', 'מאיה גפני'))      # the trap is real
        res = run(wb1, wb2)
        by = {(d['type'], d['student'], d['time']): d for d in res.differences}
        self.assertEqual(by[(be.GAP_REMOVE, 'מאיה גפן', '14:30')]['moved_to'],
                         {'tutor': 'יניב כהן', 'time': '16:00'})
        self.assertEqual(by[(be.GAP_ADD, 'מאיה גפן', '16:00')]['moved_from'],
                         {'tutor': 'יניב כהן', 'time': '14:30'})
        self.assertNotIn('moved_to', by[(be.GAP_REMOVE, 'מאיה גפני', '10:30')])

    def test_two_equally_good_candidates_are_still_left_alone(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '14:30'), ('S', 'מאיה גפן'), ('T', '16:00'), ('S', 'טל אור'),
                      ('T', '18:00'), ('S', 'גיא מור')]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '14:30'), ('S', 'דני לוי'), ('T', '16:00'), ('S', 'טל אור'), ('S', 'מאיה גפן'),
                      ('T', '18:00'), ('S', 'גיא מור'), ('S', 'מאיה גפן')]}]}])
        res = run(wb1, wb2)
        self.assertTrue(all('moved_to' not in d and 'moved_from' not in d for d in res.differences))

    def test_student_scheduled_twice_the_same_day_gets_a_notice(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'טל אור'), ('T', '17:30'), ('S', 'גיא מור')]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'טל אור'), ('S', 'טליה דור'),
                      ('T', '17:30'), ('S', 'גיא מור'), ('S', 'טליה דור')]}]}])
        res = run(wb1, wb2)
        self.assertEqual(sorted((d['type'], d['student'], d['time']) for d in res.differences),
                         [(be.GAP_ADD, 'טליה דור', '16:00'), (be.GAP_ADD, 'טליה דור', '17:30')])
        note = [n for n in res.notices if 'פעמיים' in n['text']]
        self.assertEqual(len(note), 1)
        self.assertIn('טליה דור', note[0]['text'])
        self.assertIn('16:00', note[0]['text'])
        self.assertIn('17:30', note[0]['text'])
        self.assertEqual(note[0]['tutor'], 'יניב כהן')

    def test_a_student_who_is_registered_twice_in_both_files_is_not_news(self):
        wb1 = make_darush_wb([
            {'date': '10.05.2026', 'tutor': 'יניב כהן',
             'rows': [('T', '16:00'), ('S', 'טליה דור'), ('T', '17:30'), ('S', 'טליה דור')]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום ראשון 10.05.2026', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'טליה דור'), ('T', '17:30'), ('S', 'טליה דור')]}]}])
        res = run(wb1, wb2)
        self.assertEqual([n for n in res.notices if 'פעמיים' in n['text']], [])


class TestQA10Year(unittest.TestCase):
    """#10: the year of a schedule header ("יום א 28.12") must not come from the clock."""

    def test_a_period_that_crosses_new_year(self):
        wb1 = make_darush_wb([
            {'date': '28.12.2025', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': '30.12.2025', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': '01.01.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': '04.01.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ])
        wb2 = make_yitzua_wb([{'name': '28.12-2.1', 'columns': [
            {'day_header': 'יום א 28.12', 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': 'יום ג 30.12', 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': 'יום ה 01.01', 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': 'יום א 04.01', 'tutor_loc': 'יניב - צורן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
        ]}])
        res = run(wb1, wb2)
        self.assertEqual([(sx['date'], sx['status']) for sx in sorted(res.sessions, key=lambda s: s['date'])],
                         [(datetime(2025, 12, 28), 'match'), (datetime(2025, 12, 30), 'match'),
                          (datetime(2026, 1, 1), 'match'), (datetime(2026, 1, 4), 'match')])

    def test_the_year_never_comes_from_the_clock_when_the_files_have_one(self):
        # files from another year than "today", whenever today is
        for year in (2019, 2031):
            wb1 = make_darush_wb([{'date': f'10.05.{year}', 'tutor': 'יניב כהן',
                                   'rows': [('T', '16:00'), ('S', 'דני לוי')]}])
            wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
                {'day_header': 'יום א 10.05', 'tutor_loc': 'יניב - צורן',
                 'rows': [('T', '16:00'), ('S', 'דני לוי')]}]}])
            res = run(wb1, wb2)
            self.assertEqual([(sx['date'], sx['status']) for sx in res.sessions],
                             [(datetime(year, 5, 10), 'match')])

    def test_dates_without_a_year_take_it_from_the_file_name_range(self):
        wb1 = make_darush_wb([{'date': '10.05', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00'), ('S', 'דני לוי')]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום א 10.05', 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]}]}])
        window = be.date_range_from_filename('תוכנית-כיתה-2019-05-01-to-2019-05-31.xlsx')
        res = run(wb1, wb2, window)
        self.assertEqual([(sx['date'], sx['status']) for sx in res.sessions],
                         [(datetime(2019, 5, 10), 'match')])

    def test_workbook_without_any_year_reports_none(self):
        wb = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': 'יום א 10.05', 'tutor_loc': 'יניב - צורן', 'rows': []}]}])
        self.assertIsNone(be.infer_year_from_workbook(wb))


class TestQA11DayHeaders(unittest.TestCase):
    """#11: day headers written with a slash, a geresh, a two-digit year or as a real date."""

    def _status(self, header):
        wb1 = make_darush_wb([{'date': '25.02.2026', 'tutor': 'יניב כהן',
                               'rows': [('T', '16:00'), ('S', 'דני לוי')]}])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': header, 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]}]}])
        res = run(wb1, wb2)
        self.assertEqual([n for n in res.notices if n['kind'] == 'data'], [], header)
        return [(sx['date'], sx['status']) for sx in res.sessions]

    def test_every_way_the_real_files_write_a_day(self):
        for header in ("יום ד' 25/02", "יום ד' 25/2", 'יום ד׳ 25.02', "יום ד' 25/02/26", "יום ד'  25/02/2026",
                       'יום רביעי 25.2.26', datetime(2026, 2, 25), 'יום ד 25.02 - בוטלו הלימודים בבתי הספר'):
            self.assertEqual(self._status(header), [(datetime(2026, 2, 25), 'match')], header)

    def test_a_real_date_header_between_text_headers_keeps_its_own_columns(self):
        # the columns under a date-typed header used to be filed under the PREVIOUS day
        wb1 = make_darush_wb([
            {'date': '24.02.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'date': '25.02.2026', 'tutor': 'יניב כהן', 'rows': [('T', '16:00'), ('S', 'טל אור')]},
        ])
        wb2 = make_yitzua_wb([{'name': 'שבוע1', 'columns': [
            {'day_header': "יום ג' 24/02/2026", 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'דני לוי')]},
            {'day_header': datetime(2026, 2, 25), 'tutor_loc': 'יניב - צורן',
             'rows': [('T', '16:00'), ('S', 'טל אור')]},
        ]}])
        res = run(wb1, wb2)
        self.assertEqual(res.differences, [])
        self.assertEqual(sorted((sx['date'].day, sx['status']) for sx in res.sessions),
                         [(24, 'match'), (25, 'match')])

    def test_impossible_dates_are_reported_not_crashed_on(self):
        self.assertIsNone(be.parse_date('יום א 45.99'))
        self.assertIsNone(be.parse_date('יום א 31.02.2026'))
        self.assertIsNone(be.parse_date('יום ראשון'))
