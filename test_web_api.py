"""
Tests for the browser version of the tool:

  web_api.py       the JSON bridge the page talks to (and that web/engine.json ships)
  web_app.py       the local server that runs it natively
  web/             the generated files must match the sources they were generated from

Run:  python3 -m unittest test_web_api.py
"""

import base64
import contextlib
import io
import json
import os
import sys
import threading
import unittest
import urllib.error
import urllib.request

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, 'web'))

import build_excel as be
import web_api
import web_app
import build_web


def quiet(fn, *args, **kwargs):
    """build_excel prints progress lines; keep the test output readable."""
    with contextlib.redirect_stdout(io.StringIO()):
        return fn(*args, **kwargs)


def report_rows(xlsx_bytes):
    """Every non-empty row of every sheet of a report, as text."""
    wb = load_workbook(io.BytesIO(xlsx_bytes))
    return {ws.title: [' | '.join(str(c) for c in row if c is not None)
                       for row in ws.iter_rows(values_only=True) if any(c is not None for c in row)]
            for ws in wb}


class Base(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.darush, cls.yitzua, cls.name = quiet(web_api.demo_files)

    def setUp(self):
        web_api.reset_roster()
        self.addCleanup(web_api.reset_roster)       # no test may leak a roster into the next


# ════════════════════════════════════════════════════════════════════════════════
# web_api
# ════════════════════════════════════════════════════════════════════════════════

class TestAnalyze(Base):
    def setUp(self):
        super().setUp()
        self.r = quiet(web_api.analyze, self.darush, self.yitzua, self.name)

    def test_result_is_plain_json(self):
        again = json.loads(json.dumps(self.r, ensure_ascii=False))
        self.assertEqual(again, self.r)

    def test_period_comes_from_the_file_name(self):
        self.assertEqual(self.r['period'], {'from': '2026-05-03', 'to': '2026-05-07'})

    def test_the_demo_week_contains_one_of_everything(self):
        # The demo is what the page opens with, so it has to show every kind of finding.
        statuses = {sx['status'] for sx in self.r['sessions']}
        self.assertEqual(statuses, {'match', 'gaps', 'only_yitzua', 'not_compared'})
        gaps = {st['gap'] for sx in self.r['sessions'] for st in sx['students'] if st['gap']}
        self.assertLessEqual({be.GAP_ADD, be.GAP_REMOVE, be.GAP_UNMARKED, be.GAP_MARK_RED}, gaps)
        self.assertEqual({n['kind'] for n in self.r['notices']},
                         {'data', 'former_tutor', 'unknown_tutor', 'absent_tutors'})
        self.assertTrue(any(st['move'] for sx in self.r['sessions'] for st in sx['students']))

    def test_ledger_balances_and_matches_the_accounting(self):
        acc = self.r['accounting']
        self.assertTrue(acc['balanced'])
        by = {}
        for sx in self.r['sessions']:
            by[sx['status']] = by.get(sx['status'], 0) + 1
        for status in ('match', 'gaps', 'only_yitzua', 'only_darush', 'not_compared'):
            self.assertEqual(by.get(status, 0), acc[status], status)
        self.assertEqual(by.get('match', 0) + by.get('gaps', 0) + by.get('only_yitzua', 0), acc['yitzua_lessons'])
        self.assertEqual(by.get('match', 0) + by.get('gaps', 0) + by.get('only_darush', 0)
                         + by.get('not_compared', 0), acc['darush_lessons'])

    def test_every_gap_of_the_comparison_reaches_the_ui_result(self):
        # Payment-critical: the JSON the page draws from must hold exactly the gaps the
        # comparison found — same students, same types — and every one-sided lesson.
        result = web_api._last['result']
        from_compare = sorted((d['date'].strftime('%Y-%m-%d'), d['tutor'], d['time'], d['type'], d['student'])
                              for d in result.differences)
        from_json = sorted(
            (sx['date'], sx['tutor'], sx['time'], st['gap'],
             st['darush_name'] if st['gap'] in (be.GAP_MARK_RED, be.GAP_MARK_GREEN) else st['name'])
            for sx in self.r['sessions'] for st in sx['students'] if st['gap'])
        self.assertEqual(from_json, from_compare)
        self.assertEqual(sum(1 for sx in self.r['sessions'] if sx['status'] == 'only_yitzua'),
                         len(result.missing_darush_sessions))
        self.assertEqual(self.r['totals']['only_yitzua'], len(result.missing_darush_sessions))

    def test_session_ids_are_unique_and_stable(self):
        ids = [sx['id'] for sx in self.r['sessions']]
        self.assertEqual(len(ids), len(set(ids)))
        again = quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        self.assertEqual([sx['id'] for sx in again['sessions']], ids)   # "handled" ticks survive a re-run

    def test_tutor_rows_add_up_to_the_sessions(self):
        for t in self.r['tutors']:
            mine = [sx for sx in self.r['sessions'] if sx['tutor'] == t['tutor']]
            self.assertEqual(t['open_items'], sum(1 for sx in mine if sx['status'] != 'match'), t['tutor'])
            self.assertEqual(sum(t['gap_types'].values()),
                             sum(1 for sx in mine for st in sx['students'] if st['gap']), t['tutor'])

    def test_new_tutors_and_tutors_who_left_are_reported(self):
        by_canon = {t['canon']: t for t in self.r['tutors']}
        for new in ('אביבית', 'ינון', 'שיר', 'שירי'):
            self.assertEqual(by_canon[new]['status'], 'active', new)
        self.assertEqual(by_canon['נגה']['status'], 'former')
        self.assertEqual(by_canon['רותם']['status'], 'unknown')
        # Ynon's lesson that exists only in the schedule — the miss that started all this
        ynon = [sx for sx in self.r['sessions'] if sx['canon'] == 'ינון' and sx['status'] == 'only_yitzua']
        self.assertEqual(len(ynon), 1)
        self.assertTrue(ynon[0]['text'])

    def test_analyze_json_folds_user_errors_into_the_envelope(self):
        out = json.loads(quiet(web_api.analyze_json, b'not a spreadsheet', self.yitzua, 'x.xlsx'))
        self.assertFalse(out['ok'])
        self.assertIn('דרוש תיקון', out['error'])
        out = json.loads(quiet(web_api.analyze_json, self.darush, b'nope', 'x.xlsx'))
        self.assertIn('שיבוץ', out['error'])

    def test_swapped_files_are_refused_not_compared(self):
        out = json.loads(quiet(web_api.analyze_json, self.yitzua, self.darush, self.name))
        self.assertFalse(out['ok'])

    def test_explicit_dates_override_the_file_name(self):
        r = quiet(web_api.analyze, self.darush, self.yitzua, self.name, '2026-05-03', '2026-05-04')
        self.assertEqual(r['period'], {'from': '2026-05-03', 'to': '2026-05-04'})


class TestDetectFileType(Base):
    def test_each_file_is_recognised_by_content(self):
        self.assertEqual(web_api.detect_file_type(self.darush), 'darush')
        self.assertEqual(web_api.detect_file_type(self.yitzua), 'yitzua')

    def test_junk_is_none(self):
        self.assertIsNone(web_api.detect_file_type(b''))
        self.assertIsNone(web_api.detect_file_type(b'PK\x03\x04 broken zip'))

    def test_accepts_memoryview_like_the_browser_passes(self):
        self.assertEqual(web_api.detect_file_type(memoryview(self.darush)), 'darush')


class TestReport(Base):
    def test_report_before_any_analysis_is_a_user_error(self):
        web_api._last['result'] = None
        with self.assertRaises(web_api.UserError):
            web_api.report_xlsx()

    def test_report_holds_every_gap_student(self):
        r = quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        text = '\n'.join(row for rows in report_rows(quiet(web_api.report_xlsx)).values() for row in rows)
        for sx in r['sessions']:
            for st in sx['students']:
                if st['gap']:
                    name = st['darush_name'] if st['gap'] in (be.GAP_MARK_RED, be.GAP_MARK_GREEN) else st['name']
                    self.assertIn(name, text, f"{sx['tutor']} {sx['day']} {sx['time']}: {st['gap']}")

    def test_narrowed_report_drops_other_days_gaps(self):
        r = quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        full = '\n'.join(row for rows in report_rows(quiet(web_api.report_xlsx)).values() for row in rows)
        narrow = '\n'.join(row for rows in report_rows(quiet(web_api.report_xlsx, '2026-05-03', '2026-05-03')).values()
                           for row in rows)
        later = [st['name'] for sx in r['sessions'] if sx['date'] > '2026-05-03'
                 for st in sx['students'] if st['gap'] == be.GAP_ADD]
        self.assertTrue(later)
        for name in later:
            self.assertIn(name, full)
            self.assertNotIn(name, narrow)

    def test_filenames(self):
        quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        self.assertEqual(web_api.report_filename(), 'דוח_פערים_03.05-07.05.xlsx')
        self.assertEqual(web_api.report_filename('2026-05-03', '2026-05-04'), 'דוח_פערים_03.05-04.05.xlsx')


class TestRoster(Base):
    def test_default_roster_is_the_one_in_build_excel(self):
        r = web_api.get_roster()
        for name in ('אביבית', 'ינון'):
            self.assertIn(name, r['math'])
        for name in ('שיר', 'שירי', 'גל'):
            self.assertIn(name, r['eng'])
        self.assertNotIn('גל', r['math'])
        for name in ('נגה', 'דקל', 'איתן'):
            self.assertIn(name, r['former'])
            self.assertNotIn(name, r['math'] + r['eng'])

    def test_adding_an_unknown_tutor_removes_the_notice(self):
        before = quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        self.assertTrue(any(n['kind'] == 'unknown_tutor' and n['canon'] == 'רותם' for n in before['notices']))
        roster = web_api.get_roster()
        roster['math'].append('רותם')
        json.loads(web_api.set_roster_json(json.dumps(roster, ensure_ascii=False)))
        after = quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        self.assertFalse(any(n['kind'] == 'unknown_tutor' for n in after['notices']))
        # …and nothing else moved: a roster change never adds or removes a gap
        gaps = lambda r: sorted((sx['id'], st['name'], st['gap']) for sx in r['sessions']
                                for st in sx['students'] if st['gap'])
        self.assertEqual(gaps(after), gaps(before))

    def test_removing_a_tutor_from_the_roster_keeps_their_gaps(self):
        # Payment-critical: the roster classifies, it never filters.
        before = quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        roster = web_api.get_roster()
        roster['math'] = [n for n in roster['math'] if n != 'ינון']
        web_api.set_roster(roster)
        after = quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        ynon = lambda r: sorted((sx['id'], sx['status']) for sx in r['sessions'] if sx['canon'] == 'ינון')
        self.assertEqual(ynon(after), ynon(before))
        self.assertTrue(ynon(after))
        self.assertTrue(any(n['kind'] == 'unknown_tutor' and n['canon'] == 'ינון' for n in after['notices']))

    def test_active_wins_over_former_and_full_names_are_reduced(self):
        r = web_api.set_roster({'math': ['דקל לוי', '  '], 'eng': [], 'former': {'דקל': 'מתמטיקה', 'נגה': 'כימיה'}})
        self.assertEqual(r['math'], ['דקל'])
        self.assertEqual(r['former'], {'נגה': None})

    def test_reset_restores_the_shipped_roster(self):
        shipped = web_api.default_roster()
        web_api.set_roster({'math': ['א'], 'eng': ['ב'], 'former': {}})
        self.assertEqual(web_api.reset_roster(), shipped)
        self.assertEqual(sorted(be.MATH_TUTORS), shipped['math'])


# ════════════════════════════════════════════════════════════════════════════════
# web_app — the local server
# ════════════════════════════════════════════════════════════════════════════════

class TestLocalServer(Base):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.app = web_app.App(port=0, auto_exit=False)
        cls.thread = threading.Thread(target=cls.app.serve, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.app.stop()
        cls.thread.join(timeout=5)

    def request(self, path, body=None, headers=None, api=True):
        h = {'X-Tutor-Diff': '1'} if api else {}
        h.update(headers or {})
        data = None if body is None else json.dumps(body).encode('utf-8')
        req = urllib.request.Request(self.app.url.rstrip('/') + path, data=data, headers=h,
                                     method='POST' if body is not None else 'GET')
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))    # never through a proxy
        try:
            with opener.open(req, timeout=20) as r:
                return r.status, r.read()
        except urllib.error.HTTPError as e:
            return e.code, e.read()

    def call(self, fn, *args):
        enc = [{'$b64': base64.b64encode(a).decode('ascii')} if isinstance(a, bytes) else a for a in args]
        status, body = self.request('/api/call', {'fn': fn, 'args': enc})
        self.assertEqual(status, 200)
        return json.loads(body)

    def test_listens_on_this_computer_only(self):
        self.assertEqual(self.app.httpd.server_address[0], '127.0.0.1')

    def test_serves_the_page_marked_for_the_native_engine(self):
        status, body = self.request('/', api=False)
        self.assertEqual(status, 200)
        self.assertIn('data-engine="native"', body.decode('utf-8')[:300])
        status, body = self.request('/demo.json', api=False)
        self.assertEqual(json.loads(body)['accounting']['balanced'], True)

    def test_serves_nothing_else_from_disk(self):
        for path in ('/web_api.py', '/../build_excel.py', '/engine.json', '/pylibs.json', '/py/pyodide.js'):
            self.assertEqual(self.request(path, api=False)[0], 404, path)

    def test_full_flow_matches_the_direct_call(self):
        self.assertEqual(self.call('detect_file_type', self.yitzua), {'ok': True, 'value': 'yitzua'})
        out = json.loads(self.call('analyze_json', self.darush, self.yitzua, self.name)['value'])
        self.assertTrue(out['ok'])
        direct = quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        self.assertEqual(out['result'], direct)
        xlsx = base64.b64decode(self.call('report_xlsx')['value']['$b64'])
        self.assertEqual(report_rows(xlsx), report_rows(quiet(web_api.report_xlsx)))
        self.assertEqual(self.call('report_filename')['value'], 'דוח_פערים_03.05-07.05.xlsx')

    def test_user_errors_come_back_as_messages(self):
        out = json.loads(self.call('analyze_json', b'junk', self.yitzua, 'a.xlsx')['value'])
        self.assertFalse(out['ok'])
        web_api._last['result'] = None
        out = self.call('report_xlsx')
        self.assertFalse(out['ok'])
        self.assertIn('אין תוצאות', out['error'])

    def test_only_whitelisted_functions_can_be_called(self):
        for fn in ('_load', 'set_roster', 'demo_files', '__import__', 'eval'):
            out = self.call(fn)
            self.assertFalse(out['ok'], fn)
        self.assertEqual(set(web_app.CALLABLE), {'detect_file_type', 'analyze_json', 'demo_json', 'set_roster_json',
                                                 'reset_roster', 'report_xlsx', 'report_filename'})

    def test_api_refuses_requests_that_are_not_from_the_page(self):
        body = {'fn': 'demo_json', 'args': []}
        self.assertEqual(self.request('/api/call', body, api=False)[0], 403)                    # no marker header
        self.assertEqual(self.request('/api/call', body, {'Origin': 'https://evil.example'})[0], 403)
        self.assertEqual(self.request('/api/call', body, {'Host': 'evil.example'})[0], 403)     # DNS rebinding
        self.assertEqual(self.request('/api/ping', api=False)[0], 403)
        self.assertEqual(self.request('/', headers={'Host': 'evil.example'}, api=False)[0], 403)

    def test_bad_requests(self):
        status, _ = self.request('/api/call', {'nope': 1})
        self.assertEqual(status, 400)
        self.assertFalse(self.call('demo_json', 1, 2, 3, 4)['ok'])          # wrong arguments: an error, not a crash
        self.assertEqual(self.request('/api/ping')[0], 200)                  # …and the server is still up

    def test_ping_and_bye_move_the_idle_deadline(self):
        import time
        self.request('/api/ping')
        after_ping = self.app.deadline - time.monotonic()
        self.assertGreater(after_ping, web_app.IDLE_AFTER_PING - 5)
        req_status, _ = self.request('/api/bye', {}, api=False)
        self.assertEqual(req_status, 200)
        self.assertLess(self.app.deadline - time.monotonic(), web_app.IDLE_AFTER_BYE + 1)
        self.request('/api/ping')                                            # a reload: alive again
        self.assertGreater(self.app.deadline - time.monotonic(), web_app.IDLE_AFTER_PING - 5)


# ════════════════════════════════════════════════════════════════════════════════
# web/ — generated files must be current
# ════════════════════════════════════════════════════════════════════════════════

class TestGeneratedFiles(unittest.TestCase):
    HINT = 'run:  python3 web/build_web.py'

    def test_engine_json_ships_the_current_sources(self):
        # The page runs the copy inside engine.json. If it is stale, a logic fix here
        # would not reach the web app — and nobody would notice.
        with open(build_web.ENGINE_PATH, encoding='utf-8') as f:
            engine = json.load(f)
        self.assertEqual(engine['app'], build_web.app_sources(), self.HINT)
        self.assertEqual(set(engine['app']), {'build_excel.py', 'web_api.py'})

    def test_pylibs_json_holds_the_libraries_the_engine_imports(self):
        with open(build_web.LIBS_PATH, encoding='utf-8') as f:
            libs = json.load(f)
        self.assertIn('openpyxl/__init__.py', libs['files'])
        self.assertIn('et_xmlfile/__init__.py', libs['files'])
        self.assertEqual(set(libs['versions']), {'openpyxl', 'et_xmlfile'})

    def test_demo_json_is_the_current_demo_result(self):
        with open(build_web.DEMO_PATH, encoding='utf-8') as f:
            shipped = json.load(f)
        self.assertEqual(shipped, json.loads(build_web.demo_text()), self.HINT)

    def test_page_and_build_script_pin_the_same_runtime_version(self):
        with open(os.path.join(HERE, 'web', 'index.html'), encoding='utf-8') as f:
            html = f.read()
        self.assertIn(build_web.PYODIDE_BASE, html)

    def test_page_calls_only_functions_the_server_exposes(self):
        import re
        with open(os.path.join(HERE, 'web', 'index.html'), encoding='utf-8') as f:
            html = f.read()
        called = set(re.findall(r'\bcall\("(\w+)"', html))
        self.assertTrue(called)
        self.assertLessEqual(called, set(web_app.CALLABLE))
        for fn in called:
            self.assertTrue(callable(getattr(web_api, fn)), fn)

    def test_page_has_the_marker_the_server_rewrites(self):
        self.assertIn('data-engine="native"', web_app.index_html()[:300])


if __name__ == '__main__':
    unittest.main()
