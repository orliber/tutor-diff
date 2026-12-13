"""
Permanent regression suite for app.py (the PyQt6 desktop GUI). Pure stdlib
unittest — no pytest, no new dependencies (see requirements.txt: PyQt6 +
openpyxl only). Runs headless via QT_QPA_PLATFORM=offscreen, set below BEFORE
PyQt6 is ever imported — this is the same technique proven out in this
session's own scratchpad driver scripts (see e.g.
cancel_stress_test.py / test_flowlayout_isolated.py).

Run with:  python3 -m unittest test_app.py -v

Scope: app.py has zero prior automated coverage — every check of it this
session was a manual screenshot-driven pass. This file targets the testable
logic/state-transitions/data-transformations (pure functions, static
methods, signal-driven state machines) and deliberately does NOT try to
assert on pixel-level appearance — that stays a manual/screenshot concern.
"""

import os
os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')

import shutil
import subprocess
import sys
import tempfile
import unittest
from datetime import datetime
from unittest.mock import patch

from openpyxl import Workbook
from openpyxl.styles import PatternFill

from PyQt6.QtCore import Qt, QTimer, QSettings, QStandardPaths
from PyQt6.QtWidgets import QApplication, QWidget, QFileDialog

import app as appmod

# Captured before any test's setUp() can run: _IsolatedMainWindowTestCase
# patches app.subprocess.run to keep app.py from spawning a real 'open'/
# osascript process — but app.subprocess IS the same module object as this
# file's own `subprocess` import (modules are singletons), so that patch
# would silently intercept TestMainWindowCancelStress's own use of
# subprocess.run() too, turning its child-process isolation into a no-op
# MagicMock instead of an actual subprocess call. Grabbing the real function
# now, before it can ever be patched, sidesteps that collision.
_REAL_SUBPROCESS_RUN = subprocess.run

GREEN = PatternFill(fill_type='solid', fgColor='FF00FF00')
NONE_FILL = PatternFill()


# ═══════════════════════════════════════════════════════════════════════════════
# Module-level QApplication — Qt forbids constructing more than one per
# process, so every test in this file shares a single offscreen instance.
# ═══════════════════════════════════════════════════════════════════════════════

_APP = None


def setUpModule():
    global _APP
    _APP = QApplication.instance() or QApplication(['test_app'])
    _APP.setLayoutDirection(Qt.LayoutDirection.RightToLeft)


# No tearDownModule that quits/destroys _APP: Qt does not support recreating
# a QApplication in the same process, and leaving the shared instance alive
# for the interpreter's own shutdown to reclaim is the standard PyQt-testing
# pattern — it's what avoids "wrapped C/C++ object has been deleted" errors
# from any widget whose __del__ happens to run after an explicit teardown.


# ═══════════════════════════════════════════════════════════════════════════════
# Self-contained darush/yitzua .xlsx fixture builder
# ═══════════════════════════════════════════════════════════════════════════════
#
# Mirrors the exact cell layout run_comparison() expects (see
# test_build_excel.py's make_darush_wb/make_yitzua_wb docstring for the
# authoritative shape — read-only reference, never imported from here).
# Deliberately produces at least one real gap (one 'להסיר', one 'להוסיף') so
# Worker.run() takes its success path (an all-matching pair would hit the
# "no gaps found" branch and emit .error instead of .finished).

def _build_tiny_fixtures(directory):
    d_path = os.path.join(directory, 'darush.xlsx')
    y_path = os.path.join(directory, 'yitzua.xlsx')

    wb1 = Workbook()
    ws1 = wb1.active
    ws1.cell(1, 1, '01.05.2026')
    ws1.cell(2, 1, 'אדיר כהן')
    ws1.cell(5, 1, '14:00')
    ws1.cell(6, 1, 'יוסי לוי').fill = GREEN       # matches yitzua -> no diff
    ws1.cell(7, 1, 'דנה כהן').fill = NONE_FILL     # only in darush -> 'להסיר'
    wb1.save(d_path)

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = 'שבוע'
    ws2.cell(1, 1, 'יום שישי 01.05.2026')
    ws2.cell(2, 1, 'אדיר - כפר יונה')
    ws2.cell(4, 1, '14:00')
    ws2.cell(5, 1, 'יוסי לוי').fill = GREEN        # matches darush -> no diff
    ws2.cell(6, 1, 'עידן ברק').fill = NONE_FILL    # only in yitzua -> 'להוסיף'
    wb2.save(y_path)

    return d_path, y_path


# ═══════════════════════════════════════════════════════════════════════════════
# Base class for tests that need a real MainWindow
# ═══════════════════════════════════════════════════════════════════════════════

class _IsolatedMainWindowTestCase(unittest.TestCase):
    """Constructs a real MainWindow, isolated from the developer's actual
    QSettings('TutorDiff', 'TutorDiff') — the SAME preferences the real
    installed app reads/writes — and from QStandardPaths.AppDataLocation
    (where _save_run_history() would otherwise copy real files on every
    successful run). Without this isolation, a permanent test suite would
    silently pollute the real app's saved file paths, screen, and run
    history every time it ran. subprocess.run is also patched out so no
    real 'open'/osascript process is ever spawned."""

    def setUp(self):
        self._tmp = tempfile.mkdtemp(prefix='tutordiff_gui_test_')
        settings_path = os.path.join(self._tmp, 'settings.ini')
        appdata_dir = os.path.join(self._tmp, 'appdata')
        os.makedirs(appdata_dir, exist_ok=True)

        def _isolated_qsettings(*_args, **_kwargs):
            return QSettings(settings_path, QSettings.Format.IniFormat)

        self._patches = [
            patch('app.QSettings', new=_isolated_qsettings),
            patch('app.QStandardPaths.writableLocation', return_value=appdata_dir),
            patch('app.subprocess.run'),
        ]
        for p in self._patches:
            p.start()

        self.win = appmod.MainWindow()

    def tearDown(self):
        # Every worker that's ever run on this window, not just the latest
        # one: _cancel() keeps cancelled-but-still-finishing workers alive in
        # self.win._retiring_workers precisely so a rapid cancel-then-run
        # doesn't drop the only Python reference to a QThread whose OS thread
        # hasn't actually stopped yet (see _retiring_workers' definition in
        # MainWindow.__init__). A test that fires several rounds (e.g. the
        # cancel-stress test) can end with more than one of those still
        # technically running — deleting a running QThread is undefined
        # behavior in Qt/PyQt, and this reliably crashed the whole test
        # *process* (a segfault after every individual test had already
        # passed) before every one of them was waited out here too.
        workers = list(getattr(self.win, '_retiring_workers', []))
        current = getattr(self.win, '_worker', None)
        if current is not None:
            workers.append(current)
        for worker in workers:
            if worker.isRunning():
                worker.request_cancel()
                worker.wait(3000)
        self.win.close()
        self.win.deleteLater()
        QApplication.processEvents()
        for p in reversed(self._patches):
            p.stop()
        shutil.rmtree(self._tmp, ignore_errors=True)


# ═══════════════════════════════════════════════════════════════════════════════
# _smart_filename — pure string transformation
# ═══════════════════════════════════════════════════════════════════════════════

class TestSmartFilename(unittest.TestCase):
    def test_normal_two_date_range(self):
        got = appmod.MainWindow._smart_filename('01.05.2026 — 31.05.2026')
        self.assertEqual(got, 'דוח_פערים_01.05-31.05.xlsx')

    def test_single_digit_day_and_month(self):
        got = appmod.MainWindow._smart_filename('1.5.2026 — 31.12.2026')
        self.assertEqual(got, 'דוח_פערים_1.5-31.12.xlsx')

    def test_same_start_and_end_date(self):
        got = appmod.MainWindow._smart_filename('01.05.2026 — 01.05.2026')
        self.assertEqual(got, 'דוח_פערים_01.05-01.05.xlsx')

    def test_malformed_single_date_falls_back(self):
        got = appmod.MainWindow._smart_filename('01.05.2026')
        self.assertEqual(got, 'דוח_פערים.xlsx')

    def test_empty_string_falls_back(self):
        got = appmod.MainWindow._smart_filename('')
        self.assertEqual(got, 'דוח_פערים.xlsx')

    def test_three_part_malformed_range_falls_back(self):
        got = appmod.MainWindow._smart_filename('01.05.2026 — 15.05.2026 — 31.05.2026')
        self.assertEqual(got, 'דוח_פערים.xlsx')


# ═══════════════════════════════════════════════════════════════════════════════
# _set_step guard clause — pure, no MainWindow instance needed
# ═══════════════════════════════════════════════════════════════════════════════

class TestSetStepGuard(unittest.TestCase):
    def test_safe_noop_before_stepper_chips_exist(self):
        class _Bare:
            pass
        bare = _Bare()
        appmod.MainWindow._set_step(bare, 2)  # must not raise AttributeError


# ═══════════════════════════════════════════════════════════════════════════════
# FlowLayout — pure geometry logic (Qt's own well-known "Flow Layout" example)
# ═══════════════════════════════════════════════════════════════════════════════

class TestFlowLayout(unittest.TestCase):
    """QWidget().setFixedSize(w, h) makes QWidgetItem.sizeHint() report
    exactly (w, h) regardless of fonts/styles (setFixedSize pins both min and
    max size, and sizeHint() is bounded-to-max/expanded-to-min) — so these
    wrap assertions are deterministic across machines/fonts, unlike relying
    on QPushButton text metrics."""

    def _make_flow(self, n=6, item_w=100, item_h=30, h_spacing=8, v_spacing=8):
        container = QWidget()
        flow = appmod.FlowLayout(container, h_spacing=h_spacing, v_spacing=v_spacing)
        children = []
        for _ in range(n):
            w = QWidget()
            w.setFixedSize(item_w, item_h)
            flow.addWidget(w)
            children.append(w)
        return container, flow, children

    def test_wide_container_keeps_everything_on_one_row(self):
        container, flow, children = self._make_flow(n=6, item_w=100, h_spacing=8)
        # 6*100 + 5*8 = 640 needed; give generous headroom
        container.resize(900, 300)
        container.show()
        QApplication.processEvents()
        QApplication.processEvents()
        ys = {c.y() for c in children}
        self.assertEqual(len(ys), 1, 'all items should share one row when there is enough width')
        container.close()

    def test_narrow_container_wraps_to_multiple_rows(self):
        container, flow, children = self._make_flow(n=6, item_w=100, h_spacing=8)
        # Only room for 2 items per row (2*100 + 8 = 208 < 250 < 308 needed for 3)
        container.resize(250, 500)
        container.show()
        QApplication.processEvents()
        QApplication.processEvents()
        ys = [c.y() for c in children]
        self.assertGreater(len(set(ys)), 1, 'narrow container should wrap onto more than one row')
        self.assertEqual(children[0].y(), children[1].y(), 'first two items share the first row')
        self.assertGreater(children[2].y(), children[0].y(), 'third item wraps to a new row')
        container.close()

    def test_heightforwidth_grows_when_wrapping_more(self):
        container, flow, _children = self._make_flow(n=6, item_w=100, h_spacing=8)
        h_wide = flow.heightForWidth(900)
        h_narrow = flow.heightForWidth(250)
        self.assertGreater(h_narrow, h_wide,
                            'a narrower width that forces more wrapped rows must report a taller height')
        container.close()

    def test_single_item_minimum_size_matches_item(self):
        container = QWidget()
        flow = appmod.FlowLayout(container, h_spacing=8, v_spacing=8)
        w = QWidget()
        w.setFixedSize(77, 33)
        flow.addWidget(w)
        self.assertEqual(flow.minimumSize(), w.minimumSize())
        container.close()


# ═══════════════════════════════════════════════════════════════════════════════
# _detect_file_type — pure function (row-1 inspection)
# ═══════════════════════════════════════════════════════════════════════════════

class TestDetectFileType(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.mkdtemp(prefix='tutordiff_detect_test_')

    def tearDown(self):
        shutil.rmtree(self._tmp, ignore_errors=True)

    def _save(self, name, cell_value):
        path = os.path.join(self._tmp, name)
        wb = Workbook()
        wb.active.cell(1, 1, cell_value)
        wb.save(path)
        return path

    def test_detects_yitzua_from_yom_header(self):
        path = self._save('y.xlsx', 'יום ראשון 01.05.2026')
        self.assertEqual(appmod._detect_file_type(path), 'yitzua')

    def test_detects_darush_from_date_pattern(self):
        path = self._save('d.xlsx', '01.05.2026')
        self.assertEqual(appmod._detect_file_type(path), 'darush')

    def test_returns_none_for_unrecognized_content(self):
        path = self._save('x.xlsx', 'שלום עולם')
        self.assertIsNone(appmod._detect_file_type(path))

    def test_returns_none_for_missing_file(self):
        self.assertIsNone(appmod._detect_file_type(os.path.join(self._tmp, 'nope.xlsx')))

    def test_returns_none_for_empty_sheet(self):
        path = os.path.join(self._tmp, 'empty.xlsx')
        Workbook().save(path)
        self.assertIsNone(appmod._detect_file_type(path))


# ═══════════════════════════════════════════════════════════════════════════════
# _grouped_sessions — pure grouping/sorting logic
# ═══════════════════════════════════════════════════════════════════════════════

class TestGroupedSessions(unittest.TestCase):
    def test_groups_by_date_tutor_time_and_sorts_by_date_then_time(self):
        diffs = [
            {'date': datetime(2026, 5, 2), 'tutor': 'א', 'time': '10:00', 'student': 'X', 'type': 'להוסיף'},
            {'date': datetime(2026, 5, 1), 'tutor': 'א', 'time': '09:00', 'student': 'Y', 'type': 'להוסיף'},
            {'date': datetime(2026, 5, 1), 'tutor': 'א', 'time': '09:00', 'student': 'Z', 'type': 'להסיר'},
            {'date': datetime(2026, 5, 1), 'tutor': 'ב', 'time': '09:00', 'student': 'W', 'type': 'להוסיף'},
        ]
        grouped = appmod.MainWindow._grouped_sessions(diffs)
        self.assertEqual(len(grouped), 3)
        gids = [gid for gid, _ in grouped]
        self.assertEqual(gids[0], (datetime(2026, 5, 1), 'א', '09:00'))
        self.assertEqual(gids[-1], (datetime(2026, 5, 2), 'א', '10:00'))
        first_group = dict(grouped)[(datetime(2026, 5, 1), 'א', '09:00')]
        self.assertEqual({d['student'] for d in first_group}, {'Y', 'Z'})

    def test_empty_input_yields_no_groups(self):
        self.assertEqual(appmod.MainWindow._grouped_sessions([]), [])


# ═══════════════════════════════════════════════════════════════════════════════
# _student_pills — pure widget-shape logic (rows only for non-empty buckets)
# ═══════════════════════════════════════════════════════════════════════════════

class TestStudentPills(unittest.TestCase):
    def test_only_nonempty_type_buckets_produce_a_row(self):
        glist = [
            {'type': 'להוסיף', 'student': 'א', 'attendance': 'הגיע'},
            {'type': 'להסיר', 'student': 'ב', 'attendance': None},
        ]
        lay = appmod.MainWindow._student_pills(glist)
        self.assertEqual(lay.count(), 2)  # add-row + remove-row, no mark-row

    def test_all_three_type_buckets_each_produce_a_row(self):
        glist = [
            {'type': 'להוסיף', 'student': 'א', 'attendance': 'הגיע'},
            {'type': 'להסיר', 'student': 'ב', 'attendance': None},
            {'type': 'לסמן באדום', 'student': 'ג', 'attendance': None},
        ]
        lay = appmod.MainWindow._student_pills(glist)
        self.assertEqual(lay.count(), 3)

    def test_empty_list_produces_no_rows(self):
        lay = appmod.MainWindow._student_pills([])
        self.assertEqual(lay.count(), 0)


# ═══════════════════════════════════════════════════════════════════════════════
# DropZone — set_file / _clear
# ═══════════════════════════════════════════════════════════════════════════════

class TestDropZone(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.mkdtemp(prefix='tutordiff_dropzone_test_')

    def tearDown(self):
        shutil.rmtree(self._tmp, ignore_errors=True)

    def test_starts_empty_with_clear_button_hidden(self):
        zone = appmod.DropZone('t', 's')
        self.assertIsNone(zone.file_path)
        self.assertTrue(zone._clear_btn.isHidden())

    def test_set_file_short_name_shows_full_name_and_metadata(self):
        path = os.path.join(self._tmp, 'a.xlsx')
        with open(path, 'wb') as f:
            f.write(b'x')
        zone = appmod.DropZone('t', 's')
        zone.set_file(path)
        self.assertEqual(zone.file_path, path)
        self.assertEqual(zone._file.text(), 'a.xlsx')
        self.assertNotEqual(zone._meta.text(), '')
        self.assertFalse(zone._clear_btn.isHidden())

    def test_set_file_long_name_gets_truncated(self):
        long_name = ('א' * 40) + '.xlsx'
        fake_path = os.path.join(self._tmp, long_name)
        zone = appmod.DropZone('t', 's')
        zone.set_file(fake_path)  # need not exist on disk: metadata lookup is try/except-guarded
        self.assertEqual(zone.file_path, fake_path)
        self.assertTrue(zone._file.text().endswith('…'))
        self.assertLessEqual(len(zone._file.text()), 34)

    def test_clear_resets_state(self):
        path = os.path.join(self._tmp, 'a.xlsx')
        with open(path, 'wb') as f:
            f.write(b'x')
        zone = appmod.DropZone('t', 's')
        zone.set_file(path)
        zone._clear()
        self.assertIsNone(zone.file_path)
        self.assertEqual(zone._file.text(), '')
        self.assertEqual(zone._meta.text(), '')
        self.assertTrue(zone._clear_btn.isHidden())

    def test_file_changed_signal_fires_on_set_file(self):
        path = os.path.join(self._tmp, 'a.xlsx')
        with open(path, 'wb') as f:
            f.write(b'x')
        zone = appmod.DropZone('t', 's')
        seen = []
        zone.file_changed.connect(seen.append)
        zone.set_file(path)
        self.assertEqual(seen, [path])


# ═══════════════════════════════════════════════════════════════════════════════
# ResultsCard — zero-value tiles are skipped
# ═══════════════════════════════════════════════════════════════════════════════

class TestResultsCard(unittest.TestCase):
    def test_only_positive_counts_get_a_tile(self):
        card = appmod.ResultsCard()
        # total(5)=math+eng, add=4, warn=5 shown; remove=0, mark=0 skipped
        card.show_results(path='/tmp/x.xlsx', math_count=3, eng_count=2,
                           mark_count=0, warnings_count=5, add_count=4, remove_count=0)
        self.assertEqual(card._tiles_row.count(), 3)
        self.assertEqual(card._output_path, '/tmp/x.xlsx')

    def test_all_zero_counts_show_no_tiles(self):
        card = appmod.ResultsCard()
        card.show_results(path='/tmp/y.xlsx', math_count=0, eng_count=0)
        self.assertEqual(card._tiles_row.count(), 0)

    def test_hide_results_clears_output_path(self):
        card = appmod.ResultsCard()
        card.show_results(path='/tmp/x.xlsx', math_count=1, eng_count=0)
        card.hide_results()
        self.assertIsNone(card._output_path)


# ═══════════════════════════════════════════════════════════════════════════════
# Worker cooperative cancellation — THE regression coverage for the deadlock
# fix (QThread.terminate()+wait() -> a cooperative flag checked at 6 stage
# boundaries). Worker.run() is called synchronously here (never via
# .start()), so this whole class is fast and has zero timing dependency —
# this is the coverage that matters most for the bug that was fixed.
# ═══════════════════════════════════════════════════════════════════════════════

class TestWorkerCancellation(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.mkdtemp(prefix='tutordiff_worker_test_')
        self.darush_path, self.yitzua_path = _build_tiny_fixtures(self._tmp)
        self.output_path = os.path.join(self._tmp, 'report.xlsx')

    def tearDown(self):
        shutil.rmtree(self._tmp, ignore_errors=True)

    def _new_worker(self, output=None):
        return appmod.Worker(self.darush_path, self.yitzua_path, False, None, None,
                              output or self.output_path)

    def test_cancel_before_run_emits_nothing_and_writes_no_file(self):
        worker = self._new_worker()
        finished_calls = []
        error_calls = []
        worker.finished.connect(finished_calls.append)
        worker.error.connect(error_calls.append)

        worker.request_cancel()
        worker.run()  # synchronous — deterministic, no threading/timing involved

        self.assertEqual(finished_calls, [], 'finished must never fire once cancel was requested')
        self.assertEqual(error_calls, [], 'a cancel-in-flight must not surface as an error either')
        self.assertFalse(os.path.exists(self.output_path),
                          'no report should be written after an immediate cancel')

    def test_no_cancel_runs_to_completion(self):
        worker = self._new_worker()
        finished_calls = []
        error_calls = []
        worker.finished.connect(finished_calls.append)
        worker.error.connect(error_calls.append)

        worker.run()

        self.assertEqual(error_calls, [])
        self.assertEqual(len(finished_calls), 1)
        result = finished_calls[0]
        self.assertEqual(result['output'], self.output_path)
        self.assertTrue(os.path.exists(self.output_path), 'a completed run must produce the report file')
        self.assertGreater(len(result['diffs']), 0)
        self.assertEqual(result['add'], 1)
        self.assertEqual(result['remove'], 1)

    def test_cancel_at_every_checkpoint_never_finishes(self):
        # Worker.run() checks `if self._check_cancel(): return` at exactly six
        # points (grep the source): after fix_xlsx, after load_workbook, after
        # the structural-validation block, after run_comparison, after the
        # "no diffs found" guard, and after build_report. Cancellation
        # arriving at ANY of them must stop the worker before .finished /
        # .error ever fire — this sweeps all six deterministically.
        for stop_after in range(6):
            with self.subTest(checkpoint=stop_after + 1):
                output = os.path.join(self._tmp, 'report_{}.xlsx'.format(stop_after))
                worker = self._new_worker(output=output)
                calls = {'n': 0}

                def _check(_calls=calls, _stop=stop_after):
                    _calls['n'] += 1
                    return _calls['n'] > _stop

                worker._check_cancel = _check
                finished_calls = []
                error_calls = []
                worker.finished.connect(finished_calls.append)
                worker.error.connect(error_calls.append)

                worker.run()

                self.assertEqual(finished_calls, [])
                self.assertEqual(error_calls, [])
                if stop_after < 5:  # cancel landed strictly before build_report ran
                    self.assertFalse(os.path.exists(output))


# ═══════════════════════════════════════════════════════════════════════════════
# Malformed/corrupt input files — Worker.run() must turn these into a
# friendly Hebrew error signal, not let a raw zipfile/openpyxl exception
# (with local file paths and a full traceback) reach the user-facing dialog.
# ═══════════════════════════════════════════════════════════════════════════════

class TestMalformedFileHandling(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.mkdtemp(prefix='tutordiff_malformed_test_')
        self.darush_path, self.yitzua_path = _build_tiny_fixtures(self._tmp)
        self.output_path = os.path.join(self._tmp, 'report.xlsx')

    def tearDown(self):
        shutil.rmtree(self._tmp, ignore_errors=True)

    def _new_worker(self):
        return appmod.Worker(self.darush_path, self.yitzua_path, False, None, None,
                              self.output_path)

    @staticmethod
    def _corrupt(path):
        with open(path, 'wb') as f:
            f.write(b'this is not a zip file or an excel workbook at all')

    def test_corrupt_darush_file_emits_friendly_error(self):
        self._corrupt(self.darush_path)
        worker = self._new_worker()
        errors, finished = [], []
        worker.error.connect(errors.append)
        worker.finished.connect(finished.append)

        worker.run()  # must not raise

        self.assertEqual(finished, [])
        self.assertEqual(len(errors), 1)
        self.assertIn('דרוש תיקון', errors[0])
        self.assertNotIn('Traceback', errors[0])
        self.assertNotIn('zipfile', errors[0].lower())

    def test_corrupt_yitzua_file_emits_friendly_error(self):
        self._corrupt(self.yitzua_path)
        worker = self._new_worker()
        errors, finished = [], []
        worker.error.connect(errors.append)
        worker.finished.connect(finished.append)

        worker.run()

        self.assertEqual(finished, [])
        self.assertEqual(len(errors), 1)
        self.assertIn('ייצוא שיטס', errors[0])
        self.assertNotIn('Traceback', errors[0])

    def test_valid_zip_but_not_a_real_workbook_emits_friendly_error(self):
        # A real zip archive (so fix_xlsx's re-zip step itself succeeds) that
        # simply isn't an xlsx package — this exercises the load_workbook()
        # try/except specifically, not the fix_xlsx() one.
        import zipfile
        with zipfile.ZipFile(self.darush_path, 'w') as z:
            z.writestr('hello.txt', 'not an excel file')
        worker = self._new_worker()
        errors, finished = [], []
        worker.error.connect(errors.append)
        worker.finished.connect(finished.append)

        worker.run()

        self.assertEqual(finished, [])
        self.assertEqual(len(errors), 1)
        self.assertIn('דרוש תיקון', errors[0])
        self.assertNotIn('Traceback', errors[0])

    def test_missing_file_emits_friendly_error(self):
        # e.g. the file was deleted/unmounted between selection and Run.
        os.remove(self.darush_path)
        worker = self._new_worker()
        errors, finished = [], []
        worker.error.connect(errors.append)
        worker.finished.connect(finished.append)

        worker.run()

        self.assertEqual(finished, [])
        self.assertEqual(len(errors), 1)
        self.assertIn('דרוש תיקון', errors[0])
        self.assertNotIn('Traceback', errors[0])


# ═══════════════════════════════════════════════════════════════════════════════
# MainWindow rapid run/cancel cycling — integration-level proof that the
# deadlock class is gone under real async conditions (real QThread.start(),
# not a synchronous .run() call). Before the fix, QThread.terminate() landing
# mid-bytecode on the worker thread could hang QThread.wait() forever; this
# repeatedly races _run() against _cancel() and asserts the whole thing
# finishes inside a generous but finite watchdog budget instead of hanging
# the test process.
# ═══════════════════════════════════════════════════════════════════════════════

class TestMainWindowCancelStress(_IsolatedMainWindowTestCase):
    """This is the only test in the whole file that calls real QThread.start()
    (15 rapid cycles) inside a real nested app.exec()/app.quit() loop — every
    other test either never threads or drives Worker.run() synchronously.
    Running it in the same process as the rest of this file's ~50 other
    tests was a reproducible source of a segfault in some LATER, otherwise
    unrelated MainWindow's teardown — never in this test's own assertions
    (which always pass on their own), and which teardown it lands on moved
    between runs, confirming a genuine timing race rather than a bug in any
    specific test. Isolating the real run in a child process keeps the
    parent test process — and therefore every other test — from ever
    touching real threading at all, which is what actually stops it."""

    def test_rapid_run_cancel_cycles_never_hang(self):
        if os.environ.get('_TUTORDIFF_STRESS_CHILD') == '1':
            self._run_stress_cycles()
            return
        env = dict(os.environ)
        env['_TUTORDIFF_STRESS_CHILD'] = '1'
        env.setdefault('QT_QPA_PLATFORM', 'offscreen')
        proc = _REAL_SUBPROCESS_RUN(
            [sys.executable, '-m', 'unittest', '-v',
             'test_app.TestMainWindowCancelStress.test_rapid_run_cancel_cycles_never_hang'],
            cwd=os.path.dirname(os.path.abspath(__file__)) or '.',
            env=env, capture_output=True, text=True, timeout=30,
        )
        self.assertEqual(
            proc.returncode, 0,
            'stress-test child process failed — a real deadlock/crash '
            f'regression, not the isolation itself:\n'
            f'--- stdout ---\n{proc.stdout}\n--- stderr ---\n{proc.stderr}'
        )

    def _run_stress_cycles(self):
        d_path, y_path = _build_tiny_fixtures(self._tmp)
        self.win.darush_zone.set_file(d_path)
        self.win.yitzua_zone.set_file(y_path)

        rounds = 15
        state = {'i': 0, 'hung': False}
        app = QApplication.instance()

        def on_watchdog():
            state['hung'] = True
            app.quit()

        def start_round():
            if state['i'] >= rounds:
                app.quit()
                return
            state['i'] += 1
            self.win._run()
            QTimer.singleShot(15, do_cancel)

        def do_cancel():
            self.win._cancel()
            QTimer.singleShot(60, start_round)

        # QFileDialog.getSaveFileName is a real MODAL dialog — if the tiny
        # comparison ever wins the race against cancel(), _on_worker_finished
        # would call it and hang the whole offscreen test process forever
        # waiting for input nothing can supply. Stub it so BOTH possible
        # outcomes of the race (cancelled, or completed) stay safe; only the
        # no-hang property is asserted below, not which outcome occurred.
        save_path = os.path.join(self._tmp, 'stress_report.xlsx')

        # A real (stoppable) QTimer for the watchdog, not a fire-and-forget
        # QTimer.singleShot: this test finishes in roughly a second, and an
        # orphaned 20s singleShot left armed in the shared QApplication could
        # fire mid-way through a LATER test's own event loop and call quit()
        # on it. Stopping it explicitly once exec() returns closes that hole.
        watchdog = QTimer()
        watchdog.setSingleShot(True)
        watchdog.timeout.connect(on_watchdog)

        with patch.object(QFileDialog, 'getSaveFileName', return_value=(save_path, '')):
            watchdog.start(20000)
            QTimer.singleShot(50, start_round)
            app.exec()
        watchdog.stop()

        # Wait out every worker this test ever started, not just the latest
        # one — see _retiring_workers' definition in MainWindow.__init__.
        for worker in list(getattr(self.win, '_retiring_workers', [])) + \
                      [getattr(self.win, '_worker', None)]:
            if worker is not None and worker.isRunning():
                worker.wait(3000)

        self.assertFalse(state['hung'],
                          'a run/cancel cycle failed to complete within the watchdog budget '
                          '— possible deadlock regression')
        self.assertEqual(state['i'], rounds)


# ═══════════════════════════════════════════════════════════════════════════════
# _set_step — Home-screen stepper chip styling
# ═══════════════════════════════════════════════════════════════════════════════

class TestStepperState(_IsolatedMainWindowTestCase):
    def test_default_state_after_construction_is_step_1(self):
        _chip, dot, _label = self.win._stepper_chips[1]
        self.assertIn(appmod.PRIMARY, dot.styleSheet())

    def test_set_step_marks_exactly_one_chip_active(self):
        for step in (1, 2, 3):
            with self.subTest(step=step):
                self.win._set_step(step)
                for n, (_chip, dot, _label) in self.win._stepper_chips.items():
                    if n == step:
                        self.assertIn(appmod.PRIMARY, dot.styleSheet())
                        self.assertIn('white', dot.styleSheet())
                    else:
                        self.assertIn('#e7ddcf', dot.styleSheet())
                        self.assertNotIn(appmod.PRIMARY, dot.styleSheet())


# ═══════════════════════════════════════════════════════════════════════════════
# Warnings banner — tutor grouping / collapse-past-threshold
# ═══════════════════════════════════════════════════════════════════════════════

class TestWarnBannerGrouping(_IsolatedMainWindowTestCase):
    @staticmethod
    def _make_res(n_tutors):
        empty_sessions = [
            {'date': datetime(2026, 5, 1 + i), 'canon': 'ת{}'.format(i),
             'tutor': 'מתרגל {}'.format(i), 'subject': 'מתמטיקה',
             'location': 'ירקון', 'count': 1}
            for i in range(n_tutors)
        ]
        return {
            'diffs': [], 'drange': '01.05.2026 — 10.05.2026',
            'empty_sessions': empty_sessions, 'missing_darush': [],
            'add': 0, 'remove': 0, 'mark': 0, 'warnings': n_tutors,
            'output': '', 'math': 0, 'eng': 0,
        }

    def test_no_warnings_hides_banner(self):
        self.win._populate_preview(self._make_res(0))
        self.assertTrue(self.win._warn_banner.isHidden())
        self.assertEqual(self.win._warn_group_widgets, [])

    def test_at_threshold_shows_every_group_with_no_toggle(self):
        threshold = self.win._warn_collapse_threshold
        self.win._populate_preview(self._make_res(threshold))
        self.assertFalse(self.win._warn_banner.isHidden())
        self.assertEqual(len(self.win._warn_group_widgets), threshold)
        self.assertIsNone(self.win._warn_toggle_btn)
        for group in self.win._warn_group_widgets:
            self.assertFalse(group.isHidden())

    def test_above_threshold_collapses_extras_behind_a_toggle(self):
        threshold = self.win._warn_collapse_threshold
        n = threshold + 2
        self.win._populate_preview(self._make_res(n))

        self.assertEqual(len(self.win._warn_group_widgets), n)
        self.assertIsNotNone(self.win._warn_toggle_btn)
        for i, group in enumerate(self.win._warn_group_widgets):
            self.assertEqual(group.isHidden(), i >= threshold,
                              'group {} hidden-state should flip exactly at the threshold'.format(i))
        self.assertIn(str(n), self.win._warn_toggle_btn.text())

        self.win._toggle_warn_expanded()
        self.assertTrue(self.win._warn_expanded)
        for group in self.win._warn_group_widgets:
            self.assertFalse(group.isHidden())

        self.win._toggle_warn_expanded()
        self.assertFalse(self.win._warn_expanded)
        for i, group in enumerate(self.win._warn_group_widgets):
            self.assertEqual(group.isHidden(), i >= threshold)

    def test_groups_ordered_by_each_tutors_earliest_date(self):
        # Tutor 2's only warning is earliest even though it's built/listed
        # third — groups must reorder by min(date), not by input order.
        res = self._make_res(3)
        res['empty_sessions'][2]['date'] = datetime(2026, 4, 1)
        self.win._populate_preview(res)

        from PyQt6.QtWidgets import QLabel
        rendered_order = [
            group.findChildren(QLabel)[0].text()
            for group in self.win._warn_group_widgets
        ]
        self.assertEqual(rendered_order, ['מתרגל 2', 'מתרגל 0', 'מתרגל 1'])


# ═══════════════════════════════════════════════════════════════════════════════
# Misc MainWindow state-transition helpers
# ═══════════════════════════════════════════════════════════════════════════════

class TestMainWindowHelpers(_IsolatedMainWindowTestCase):
    def test_fallback_drop_zone_prefers_first_empty_zone(self):
        self.assertIs(self.win._fallback_drop_zone(), self.win.darush_zone)

        garbage = os.path.join(self._tmp, 'garbage.xlsx')
        with open(garbage, 'wb') as f:
            f.write(b'not a real xlsx')

        self.win.darush_zone.set_file(garbage)
        self.assertIs(self.win._fallback_drop_zone(), self.win.yitzua_zone)

        self.win.yitzua_zone.set_file(garbage)
        self.assertIs(self.win._fallback_drop_zone(), self.win.darush_zone)

    def test_swap_files_exchanges_the_two_paths(self):
        d = os.path.join(self._tmp, 'd.xlsx')
        y = os.path.join(self._tmp, 'y.xlsx')
        for p in (d, y):
            with open(p, 'wb') as f:
                f.write(b'not a real xlsx')

        self.win.darush_zone.set_file(d)
        self.win.yitzua_zone.set_file(y)
        self.win._swap_files()

        self.assertEqual(self.win.darush_zone.file_path, y)
        self.assertEqual(self.win.yitzua_zone.file_path, d)

    def test_swap_with_one_empty_zone_clears_the_other(self):
        d = os.path.join(self._tmp, 'd.xlsx')
        with open(d, 'wb') as f:
            f.write(b'not a real xlsx')

        self.win.darush_zone.set_file(d)
        self.win._swap_files()

        self.assertIsNone(self.win.darush_zone.file_path)
        self.assertEqual(self.win.yitzua_zone.file_path, d)


# ═══════════════════════════════════════════════════════════════════════════════
# _on_worker_finished's final shutil.move (temp report -> user-chosen
# destination) runs on the GUI thread inside a Qt slot. Left uncaught, an
# OSError there (full disk, a read-only/ejected destination, permission
# denied) risks PyQt6 aborting the whole process instead of just failing the
# one save — prove it degrades to a friendly alert and a working UI instead.
# ═══════════════════════════════════════════════════════════════════════════════

class TestSaveFailureHandling(_IsolatedMainWindowTestCase):
    def test_move_failure_shows_alert_and_resets_ui_without_raising(self):
        src_dir = tempfile.mkdtemp(dir=self._tmp)
        fake_output = os.path.join(src_dir, 'report.xlsx')
        with open(fake_output, 'wb') as f:
            f.write(b'stand-in for a finished report')

        res = {
            'output': fake_output, 'drange': '01.05.2026 — 31.05.2026',
            'diffs': [], 'empty_sessions': [], 'missing_darush': [],
            'math': 0, 'eng': 0, 'mark': 0, 'warnings': 0, 'add': 0, 'remove': 0,
        }

        self.win.build_btn.setEnabled(False)
        chosen = os.path.join(self._tmp, 'chosen_destination.xlsx')
        alert_calls = []
        with patch('PyQt6.QtWidgets.QFileDialog.getSaveFileName', return_value=(chosen, '')), \
             patch('app.shutil.move', side_effect=OSError('No space left on device')), \
             patch('app._alert', side_effect=lambda *a, **k: alert_calls.append(a)):
            self.win._on_worker_finished(res)  # must not raise

        self.assertEqual(len(alert_calls), 1)
        self.assertIn('שגיאה בשמירה', alert_calls[0])
        self.assertTrue(self.win.build_btn.isEnabled(),
                         'UI must be usable again after a failed save, not stuck mid-run')
        self.assertFalse(os.path.isdir(src_dir),
                          'the source temp dir must still be cleaned up even when the move fails')

    def test_successful_move_still_works(self):
        # Regression guard for the try/finally restructuring itself.
        src_dir = tempfile.mkdtemp(dir=self._tmp)
        fake_output = os.path.join(src_dir, 'report.xlsx')
        with open(fake_output, 'wb') as f:
            f.write(b'stand-in for a finished report')

        res = {
            'output': fake_output, 'drange': '01.05.2026 — 31.05.2026',
            'diffs': [], 'empty_sessions': [], 'missing_darush': [],
            'math': 0, 'eng': 0, 'mark': 0, 'warnings': 0, 'add': 0, 'remove': 0,
        }
        chosen = os.path.join(self._tmp, 'chosen_destination.xlsx')

        with patch('PyQt6.QtWidgets.QFileDialog.getSaveFileName', return_value=(chosen, '')):
            self.win._on_worker_finished(res)

        self.assertTrue(os.path.exists(chosen))
        self.assertFalse(os.path.isdir(src_dir))
        self.assertEqual(self.win._last['output'], chosen)


# ═══════════════════════════════════════════════════════════════════════════════
# Payment-critical gaps, end to end through Worker.run() (real .xlsx files on
# disk -> fix_xlsx -> compare -> build_report -> the dict the UI renders).
#
# The comparison rules themselves are pinned down in test_build_excel.py; what
# these check is that the APP doesn't lose any of it on the way: that a run
# whose only finding is an unmarked attendance / a lesson that exists in one
# file only / a tutor who left is NOT answered with "no gaps found", that the
# counts handed to the UI are right, and that the saved report contains it.
# ═══════════════════════════════════════════════════════════════════════════════

def _write_darush(path, columns):
    """columns: [(date_str_or_None, tutor_full, [(time, [(student, fill)])])]"""
    wb = Workbook()
    ws = wb.active
    for col, (date, tutor, lessons) in enumerate(columns, start=1):
        if date:
            ws.cell(1, col, date)
        ws.cell(2, col, tutor)
        row = 5
        for t, students in lessons:
            ws.cell(row, col, t); row += 1
            for name, fill in students:
                ws.cell(row, col, name).fill = fill; row += 1
    wb.save(path)


def _write_yitzua(path, columns):
    """columns: [(day_header_or_None, tutor_loc, [(time, [(student, fill)])])]"""
    wb = Workbook()
    ws = wb.active
    ws.title = 'שבוע'
    for col, (header, tutor, lessons) in enumerate(columns, start=1):
        if header:
            ws.cell(1, col, header)
        ws.cell(2, col, tutor)
        row = 4
        for t, students in lessons:
            ws.cell(row, col, t); row += 1
            for name, fill in students:
                ws.cell(row, col, name).fill = fill; row += 1
    wb.save(path)


def _report_text(path):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    return {ws.title: ' ## '.join(str(ws.cell(r, 5).value) + ' @' + str(ws.cell(r, 7).value or '')
                                  for r in range(4, ws.max_row + 1) if ws.cell(r, 5).value)
            for ws in wb.worksheets}


class TestWorkerPaymentCriticalGaps(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.mkdtemp(prefix='tutordiff_gaps_test_')
        self.output = os.path.join(self._tmp, 'report.xlsx')

    def tearDown(self):
        shutil.rmtree(self._tmp, ignore_errors=True)

    def _run(self, darush_cols, yitzua_cols, darush_name='darush.xlsx', date_filter=None):
        d = os.path.join(self._tmp, darush_name)
        y = os.path.join(self._tmp, 'yitzua.xlsx')
        _write_darush(d, darush_cols)
        _write_yitzua(y, yitzua_cols)
        use_filter = date_filter is not None
        start, end = date_filter or (None, None)
        worker = appmod.Worker(d, y, use_filter, start, end, self.output)
        finished, errors = [], []
        worker.finished.connect(finished.append)
        worker.error.connect(errors.append)
        worker.run()
        return finished, errors

    # ── QA items 1, 8: the wrong file must be refused, with a message that says why ──
    def _run_paths(self, d, y):
        worker = appmod.Worker(d, y, False, None, None, self.output)
        finished, errors = [], []
        worker.finished.connect(finished.append)
        worker.error.connect(errors.append)
        worker.run()
        return finished, errors

    D_OK = [('01.05.2026', 'יניב כהן', [('14:00', [('יוסי לוי', NONE_FILL), ('דנה כהן', NONE_FILL)])])]
    Y_OK = [('יום שישי 01.05.2026', 'יניב - צורן', [('14:00', [('יוסי לוי', GREEN)])])]

    def test_an_old_gap_report_chosen_as_darush_is_refused(self):
        finished, errors = self._run(self.D_OK, self.Y_OK)
        self.assertEqual(errors, [])
        report = os.path.join(self._tmp, 'old_report.xlsx')
        shutil.copy(self.output, report)
        y = os.path.join(self._tmp, 'yitzua.xlsx')
        for d_path, y_path, word in ((report, y, '"דרוש תיקון"'), (os.path.join(self._tmp, 'darush.xlsx'), report, '"שיבוץ"')):
            finished, errors = self._run_paths(d_path, y_path)
            self.assertEqual(finished, [])
            self.assertEqual(len(errors), 1)
            self.assertIn('דוח פערים', errors[0])
            self.assertIn(word, errors[0])

    def test_two_schedule_files_are_refused(self):
        a = os.path.join(self._tmp, 'a.xlsx'); b = os.path.join(self._tmp, 'b.xlsx')
        _write_yitzua(a, self.Y_OK); _write_yitzua(b, self.Y_OK)
        finished, errors = self._run_paths(a, b)
        self.assertEqual(finished, [])
        self.assertEqual(errors, ['שני הקבצים שנבחרו הם קבצי שיבוץ. יש לבחור גם קובץ דרוש תיקון.'])

    def test_two_darush_files_are_refused(self):
        a = os.path.join(self._tmp, 'a.xlsx'); b = os.path.join(self._tmp, 'b.xlsx')
        _write_darush(a, self.D_OK); _write_darush(b, self.D_OK)
        finished, errors = self._run_paths(a, b)
        self.assertEqual(finished, [])
        self.assertEqual(errors, ['שני הקבצים שנבחרו הם קבצי דרוש תיקון. יש לבחור גם קובץ שיבוץ.'])

    def test_a_darush_file_with_no_lesson_is_not_no_gaps(self):
        finished, errors = self._run(
            [('01.05.2026', 'יניב כהן', [('14:00', [])]), ('02.05.2026', 'יניב כהן', [('16:00', [])])],
            self.Y_OK)
        self.assertEqual(finished, [])
        self.assertEqual(len(errors), 1)
        self.assertIn('לא נמצא אף שיעור', errors[0])
        self.assertNotIn('לא נמצאו פערים', errors[0])

    def test_a_schedule_of_another_period_is_not_a_report(self):
        finished, errors = self._run(
            self.D_OK, [('יום חמישי 01.05.2025', 'יניב - צורן', [('14:00', [('יוסי לוי', GREEN)])])])
        self.assertEqual(finished, [])
        self.assertEqual(len(errors), 1)
        self.assertIn('לא נמצא אף שיעור בתקופה שנבדקה', errors[0])
        self.assertIn('01.05.2025', errors[0])

    def test_unmarked_attendance_alone_is_a_finding_not_no_gaps(self):
        # The reported bug, through the whole app: rosters identical, tutor
        # marked nothing. Must produce a report — not "the files match".
        finished, errors = self._run(
            [('01.05.2026', 'יניב כהן', [('14:00', [('יוסי לוי', NONE_FILL), ('דנה כהן', NONE_FILL)])])],
            [('יום שישי 01.05.2026', 'יניב - צורן',
              [('14:00', [('יוסי לוי', NONE_FILL), ('דנה כהן', GREEN)])])])
        self.assertEqual(errors, [])
        self.assertEqual(len(finished), 1)
        res = finished[0]
        self.assertEqual([(d['type'], d['student']) for d in res['diffs']],
                         [('לסמן נוכחות', 'יוסי לוי')])
        self.assertEqual(res['unmarked'], 1)
        self.assertEqual((res['add'], res['remove'], res['mark']), (0, 0, 0))
        text = _report_text(self.output)['מתמטיקה']
        self.assertIn('לא סומנה נוכחות: ⬜ יוסי לוי @יניב', text)

    def test_lesson_only_in_schedule_for_tutor_missing_from_darush(self):
        # ינון's lesson was never entered into the system at all.
        finished, errors = self._run(
            [('01.05.2026', 'אדיר כהן', [('14:00', [('יוסי לוי', NONE_FILL)])])],
            [('יום שישי 01.05.2026', 'אדיר - כפר יונה', [('14:00', [('יוסי לוי', GREEN)])]),
             (None, 'ינון - צורן', [('16:00', [('עידן ברק', GREEN), ('טל אור', NONE_FILL)])])])
        self.assertEqual(errors, [])
        res = finished[0]
        self.assertEqual(res['diffs'], [])
        self.assertEqual([(m['canon'], m['time']) for m in res['missing_darush']], [('ינון', '16:00')])
        self.assertEqual(res['warnings'], 1)
        text = _report_text(self.output)['מתמטיקה']
        self.assertIn('שיעור של 16:00 קיים בייצוא שיטס בלבד', text)
        self.assertIn('עידן ברק 🟢', text)
        self.assertIn('טל אור ⬜יש לסמן', text)
        self.assertIn('@ינון', text)

    def test_lesson_only_in_darush_for_new_english_tutor(self):
        finished, errors = self._run(
            [('01.05.2026', 'אדיר כהן', [('14:00', [('יוסי לוי', NONE_FILL)])]),
             (None, 'שירי לוי', [('16:00', [('עידן ברק', NONE_FILL)])])],
            [('יום שישי 01.05.2026', 'אדיר - כפר יונה', [('14:00', [('יוסי לוי', GREEN)])])])
        self.assertEqual(errors, [])
        res = finished[0]
        self.assertEqual([(d['type'], d['student'], d['subject']) for d in res['diffs']],
                         [('להסיר', 'עידן ברק', 'אנגלית')])
        self.assertEqual((res['math'], res['eng'], res['remove']), (0, 1, 1))
        self.assertIn('להסיר את: עידן ברק @שירי', _report_text(self.output)['אנגלית'])

    def test_truly_matching_files_still_say_no_gaps(self):
        finished, errors = self._run(
            [('01.05.2026', 'אדיר כהן', [('14:00', [('יוסי לוי', NONE_FILL)])])],
            [('יום שישי 01.05.2026', 'אדיר - כפר יונה', [('14:00', [('יוסי לוי', GREEN)])])])
        self.assertEqual(finished, [])
        self.assertEqual(len(errors), 1)
        self.assertIn('לא נמצאו פערים', errors[0])
        self.assertFalse(os.path.exists(self.output))

    def test_former_tutor_in_matching_files_still_produces_a_report(self):
        # No gap between the files, but נגה no longer teaches — a lesson that is
        # still registered for her has to reach the coordinator.
        finished, errors = self._run(
            [('01.05.2026', 'נגה לוי', [('14:00', [('יוסי לוי', NONE_FILL)])])],
            [('יום שישי 01.05.2026', 'נגה - זום', [('14:00', [('יוסי לוי', GREEN)])])])
        self.assertEqual(errors, [])
        res = finished[0]
        self.assertEqual(res['diffs'], [])
        self.assertEqual([n['kind'] for n in res['notices'] if n['level'] != 'info'], ['former_tutor'])
        self.assertEqual(res['warnings'], 1)
        self.assertIn('הוסר/ה מרשימת המתרגלים', _report_text(self.output)['אנגלית'])

    _LATE_LESSON = dict(
        darush_cols=[('01.05.2026', 'אדיר כהן', [('14:00', [('יוסי לוי', NONE_FILL)])])],
        yitzua_cols=[('יום שישי 01.05.2026', 'אדיר - כפר יונה', [('14:00', [('יוסי לוי', GREEN)])]),
                     ('יום רביעי 20.05.2026', 'אדיר - כפר יונה', [('14:00', [('עידן ברק', GREEN)])])])

    def test_period_in_the_darush_file_name_widens_the_check(self):
        # דרוש תיקון's only column is 01.05, but its file name says the export
        # covers the whole of May — so the schedule lesson on 20.05 is inside
        # the checked period and is a lesson missing from דרוש תיקון.
        finished, errors = self._run(
            darush_name='תוכנית-כיתה-2026-05-01-to-2026-05-31__1_.xlsx', **self._LATE_LESSON)
        self.assertEqual(errors, [])
        self.assertEqual([(m['date'], m['time']) for m in finished[0]['missing_darush']],
                         [(datetime(2026, 5, 20), '14:00')])

    def test_without_a_period_only_the_darush_dates_are_checked(self):
        finished, errors = self._run(**self._LATE_LESSON)
        self.assertEqual(finished, [])
        self.assertIn('לא נמצאו פערים', errors[0])

    def test_date_filter_widens_the_check_and_then_limits_the_result(self):
        finished, errors = self._run(
            date_filter=(datetime(2026, 5, 1), datetime(2026, 5, 31)), **self._LATE_LESSON)
        self.assertEqual(errors, [])
        self.assertEqual([m['date'] for m in finished[0]['missing_darush']], [datetime(2026, 5, 20)])

        finished, errors = self._run(
            date_filter=(datetime(2026, 5, 1), datetime(2026, 5, 10)), **self._LATE_LESSON)
        self.assertEqual(finished, [])
        self.assertIn('לא נמצאו פערים בין', errors[0])


# ═══════════════════════════════════════════════════════════════════════════════
# The preview screen shows the gap types / warnings added with the fixes above
# ═══════════════════════════════════════════════════════════════════════════════

class TestNewGapTypesInUI(_IsolatedMainWindowTestCase):
    def test_student_pills_have_a_row_for_every_gap_type(self):
        from build_excel import ALL_GAP_TYPES
        glist = [{'type': t, 'student': 'תלמיד {}'.format(i), 'attendance': None}
                 for i, t in enumerate(ALL_GAP_TYPES)]
        lay = appmod.MainWindow._student_pills(glist)
        # להסיר + לא מתעדכן share one row; every other type has its own
        self.assertEqual(lay.count(), len(ALL_GAP_TYPES) - 1)

    def test_unmarked_and_mark_green_each_get_a_row(self):
        glist = [{'type': 'לסמן נוכחות', 'student': 'א', 'attendance': 'לא סומן'},
                 {'type': 'לסמן בירוק', 'student': 'ב', 'attendance': None}]
        self.assertEqual(appmod.MainWindow._student_pills(glist).count(), 2)

    def test_unknown_gap_type_is_still_shown(self):
        glist = [{'type': 'סוג שעוד לא קיים', 'student': 'א', 'attendance': None}]
        self.assertEqual(appmod.MainWindow._student_pills(glist).count(), 1)

    def _labels(self, widget):
        from PyQt6.QtWidgets import QLabel
        return [lbl.text() for lbl in widget.findChildren(QLabel)]

    def test_warn_group_renders_every_kind_of_item(self):
        items = [
            {'kind': 'empty', 'date': datetime(2026, 5, 1), 'tutor': 'ינון לוי', 'canon': 'ינון',
             'subject': 'מתמטיקה', 'location': None, 'count': 2},
            {'kind': 'no_sheet', 'date': datetime(2026, 5, 2), 'tutor': 'ינון לוי', 'canon': 'ינון',
             'subject': 'מתמטיקה', 'location': None, 'count': 1, 'times': ['16:00']},
            {'kind': 'missing_darush', 'date': datetime(2026, 5, 3), 'tutor': 'ינון לוי',
             'canon': 'ינון', 'time': '17:00', 'subject': 'מתמטיקה', 'location': 'צורן',
             'students': {'עידן ברק': 'הגיע', 'טל אור': 'לא סומן'}},
        ]
        text = ' ## '.join(self._labels(self.win._build_warn_group('ינון לוי', items)))
        self.assertIn('01.05.2026 — העמודה בייצוא שיטס ריקה — 2 שיעורים בדרוש תיקון לא הושוו. '
                      'לבדוק עם המתרגל: אם השיעור התקיים — למלא בשיבוץ; אם לא — להסיר מהמערכת.', text)
        self.assertIn('02.05.2026 — אין עמודה בייצוא שיטס לתאריך זה — 1 שיעור בדרוש תיקון '
                      '(שעות: 16:00) לא הושווה. יש לבדוק.', text)
        self.assertIn('03.05.2026 — שיעור חסר בדרוש תיקון — שיעור של 17:00', text)
        self.assertIn('עידן ברק 🟢', text)
        self.assertIn('טל אור ⬜יש לסמן', text)

    def test_notices_are_shown_in_the_warning_banner(self):
        res = {
            'diffs': [], 'drange': '01.05.2026 — 10.05.2026',
            'empty_sessions': [], 'missing_darush': [],
            'notices': [{'kind': 'former_tutor', 'level': 'warn', 'tutor': 'נגה לוי', 'canon': 'נגה',
                         'text': 'נגה לוי הוסר/ה מרשימת המתרגלים אך עדיין מופיע/ה בקבצים'}],
            'add': 0, 'remove': 0, 'mark': 0, 'warnings': 1, 'output': '', 'math': 0, 'eng': 0,
        }
        self.win._populate_preview(res)
        self.assertFalse(self.win._warn_banner.isHidden())
        self.assertIn('נגה לוי הוסר/ה מרשימת המתרגלים',
                      ' ## '.join(self._labels(self.win._warn_banner)))

    def test_nav_badge_counts_blocking_notices(self):
        self.win._last = {'empty_sessions': [{}], 'missing_darush': [{}, {}],
                          'notices': [{'level': 'warn'}, {'level': 'info'}]}
        self.win._preview_badge = self.win._preview_badge or __import__('PyQt6.QtWidgets').QtWidgets.QLabel()
        self.win._update_nav_badge()
        self.assertEqual(self.win._preview_badge.text(), '4')

    def _later(self, day):
        return {'kind': 'after_schedule', 'date': datetime(2026, 5, day), 'tutor': 'ינון לוי',
                'canon': 'ינון', 'subject': 'מתמטיקה', 'location': None, 'count': 1,
                'times': ['16:00'], 'filled_until': datetime(2026, 5, 10)}

    def test_lessons_after_the_schedule_are_one_line_not_one_warning_each(self):
        # The browser app folds them into one line; here every one was its own warning,
        # so a schedule that covers a week of the month buried the real gaps under
        # hundreds of "not compared yet" rows.
        note = ('3 שיעורים בדרוש תיקון הם בתאריכים שהשיבוץ עוד לא מכסה (אחרי 10.05.2026, '
                'היום האחרון שסומנה בו נוכחות בשיבוץ) ולא הושוו.')
        res = {
            'diffs': [], 'drange': '01.05.2026 — 31.05.2026',
            'empty_sessions': [self._later(11), self._later(12), self._later(13),
                               {'kind': 'empty', 'date': datetime(2026, 5, 4), 'tutor': 'ינון לוי',
                                'canon': 'ינון', 'subject': 'מתמטיקה', 'location': None, 'count': 1}],
            'missing_darush': [],
            'notices': [{'kind': 'after_schedule', 'level': 'info', 'text': note}],
            'add': 0, 'remove': 0, 'mark': 0, 'warnings': 1, 'output': '', 'math': 0, 'eng': 0,
        }
        self.win._populate_preview(res)
        text = ' ## '.join(self._labels(self.win._warn_banner))
        self.assertIn('04.05.2026 — העמודה בייצוא שיטס ריקה', text)
        self.assertIn(note, text)
        for day in ('11.05.2026', '12.05.2026', '13.05.2026'):
            self.assertNotIn(day + ' —', text)
        self.assertIn('שימו לב — 2 דברים לבדוק', text)
        self.win._last = res
        self.win._preview_badge = self.win._preview_badge or __import__('PyQt6.QtWidgets').QtWidgets.QLabel()
        self.win._update_nav_badge()
        self.assertEqual(self.win._preview_badge.text(), '1')

    def test_the_other_recorded_choice_lists_every_lesson(self):
        import build_excel as be
        old = be.POLICY['after_schedule']; be.POLICY['after_schedule'] = 'show'
        self.addCleanup(be.POLICY.__setitem__, 'after_schedule', old)
        res = {'diffs': [], 'drange': '', 'empty_sessions': [self._later(11), self._later(12)],
               'missing_darush': [], 'notices': [],
               'add': 0, 'remove': 0, 'mark': 0, 'warnings': 2, 'output': '', 'math': 0, 'eng': 0}
        self.win._populate_preview(res)
        text = ' ## '.join(self._labels(self.win._warn_banner))
        self.assertIn('11.05.2026 —', text)
        self.assertIn('12.05.2026 —', text)

    def test_settings_roster_reflects_the_current_tutors(self):
        for name in ('ינון', 'אביבית'):
            self.assertIn(name, appmod.MATH_TUTORS)
        for name in ('שיר', 'שירי', 'גל'):
            self.assertIn(name, appmod.ENG_TUTORS)
        for name in ('נגה', 'דקל', 'איתן'):
            self.assertNotIn(name, appmod.MATH_TUTORS | appmod.ENG_TUTORS)
        self.assertNotIn('גל', appmod.MATH_TUTORS)


# ═══════════════════════════════════════════════════════════════════════════════
# Global crash guard — the last line of defense against PyQt6 aborting the
# whole process when a Python exception escapes a Qt slot invoked from the
# event loop. Proves the installed hook shows an alert and, critically,
# never itself raises (including when the alert machinery is also broken).
# ═══════════════════════════════════════════════════════════════════════════════

class TestCrashGuard(unittest.TestCase):
    def test_hook_shows_alert_and_does_not_raise(self):
        original_hook = sys.excepthook
        try:
            appmod._install_crash_guard()
            installed = sys.excepthook
            self.assertIsNot(installed, original_hook)

            alert_calls = []
            try:
                raise ValueError('boom')
            except ValueError:
                exc_info = sys.exc_info()
            with patch('app._alert', side_effect=lambda *a, **k: alert_calls.append(a)):
                installed(*exc_info)  # must not raise

            self.assertEqual(len(alert_calls), 1)
            self.assertIn('שגיאה בלתי צפויה', alert_calls[0])
        finally:
            sys.excepthook = original_hook

    def test_hook_survives_the_alert_dialog_itself_failing(self):
        original_hook = sys.excepthook
        try:
            appmod._install_crash_guard()
            installed = sys.excepthook
            try:
                raise ValueError('boom')
            except ValueError:
                exc_info = sys.exc_info()
            with patch('app._alert', side_effect=RuntimeError('dialog system is down too')):
                installed(*exc_info)  # must still not raise
        finally:
            sys.excepthook = original_hook


if __name__ == '__main__':
    unittest.main()
