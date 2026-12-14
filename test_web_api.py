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
        self.assertEqual(statuses, {'match', 'gaps', 'only_yitzua', 'only_darush', 'not_compared'})
        reasons = {sx['reason'] for sx in self.r['sessions'] if sx['reason']}
        self.assertEqual(reasons, {'empty', 'after_schedule', 'cancelled'})
        self.assertIn('by_names', {sx['match'] for sx in self.r['sessions']})
        self.assertTrue(any(sx['shared_with'] for sx in self.r['sessions']))
        gaps = {st['gap'] for sx in self.r['sessions'] for st in sx['students'] if st['gap']}
        self.assertLessEqual({be.GAP_ADD, be.GAP_REMOVE, be.GAP_UNMARKED, be.GAP_MARK_RED}, gaps)
        self.assertEqual({n['kind'] for n in self.r['notices']},
                         {'data', 'former_tutor', 'unknown_tutor', 'absent_tutors',
                          'shared_column', 'after_schedule'})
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
            self.assertEqual(t['open_items'],
                             sum(1 for sx in mine if sx['status'] != 'match' and not sx['hidden']),
                             t['tutor'])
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


class TestExcelSaysExactlyWhatWasFound(Base):
    """The file that is sent on. Read back with plain openpyxl — none of the engine's own
    readers — every action in it is one the comparison found, and every action the
    comparison found is in it: no line missing, no line extra, in both directions."""

    LABELS = [('להוסיף את:', be.GAP_ADD), ('להסיר את:', be.GAP_REMOVE),
              ('יש לסמן באדום:', be.GAP_MARK_RED), ('יש לסמן בירוק:', be.GAP_MARK_GREEN),
              ('לא סומנה נוכחות:', be.GAP_UNMARKED), ('להזין למערכת:', be.GAP_NOT_IN_SYS)]

    def actions(self, xlsx_bytes):
        import re
        from collections import Counter
        out, bad = Counter(), []
        for ws in load_workbook(io.BytesIO(xlsx_bytes)):
            for row in ws.iter_rows():
                for c in row:
                    if not isinstance(c.value, str):
                        continue
                    if c.value.startswith('#') or c.value in ('None', 'nan') or 'Traceback' in c.value:
                        bad.append((ws.title, c.coordinate, c.value))
                    for line in c.value.split('\n'):
                        for part in line.split(' | '):
                            for label, kind in self.LABELS:
                                at = part.find(label)
                                if at < 0:
                                    continue
                                for name in part[at + len(label):].split(','):
                                    name = re.sub(r'\([^)]*\)', '', name)
                                    name = re.sub('יש לסמן|[\U0001F534\U0001F7E2\u2B1C\u26A0\uFE0F]', '', name).strip()
                                    if name:
                                        out[(kind, name)] += 1
                                break
        return out, bad

    def check(self, darush, yitzua, name, lo=None, hi=None):
        from collections import Counter
        quiet(web_api.analyze, darush, yitzua, name, lo, hi)
        result = web_api._last['result']
        a, b = web_api._parse_iso(lo), web_api._parse_iso(hi)
        want = Counter((d['type'], d['student']) for d in result.differences
                       if not (a and b) or a <= d['date'] <= b)
        got, bad = self.actions(quiet(web_api.report_xlsx, lo, hi))
        self.assertEqual(bad, [])
        self.assertEqual(want - got, Counter(), 'found by the comparison, missing from the Excel')
        self.assertEqual(got - want, Counter(), 'in the Excel, not found by the comparison')
        return want

    def test_the_demo_report(self):
        want = self.check(self.darush, self.yitzua, self.name)
        self.assertGreater(sum(want.values()), 10)
        self.assertEqual({k for k, _ in want} - {l[1] for l in self.LABELS}, set())

    def test_a_report_narrowed_to_dates(self):
        self.check(self.darush, self.yitzua, self.name, '2026-05-03', '2026-05-04')

    def test_every_gap_type_and_awkward_names(self):
        G, R = 'FF00FF00', 'FFFF0000'
        darush = _darush([
            ('10.05.2026', 'יניב כהן', [('T', '16:00'), ('S', "ג'ון סמית", G), ('S', 'דנה בן-דוד', G),
                                       ('S', 'רון (לא נכנס למערכת)'), ('S', 'אלון בר', G),
                                       ('S', 'בני גור', R), ('S', 'הדס זיו', G)]),
            (None, 'קרן לוי', [('T', '17:00'), ('S', 'גדי חן', G)])])
        yitzua = _schedule([
            ('יום ראשון 10.05.2026', 'יניב - צורן', [('T', '16:00'), ('S', "ג'ון סמית", R), ('S', 'דנה בן-דוד', None),
                                                     ('S', 'רון', G), ('S', 'אלון בר', G), ('S', 'בני גור', G),
                                                     ('S', 'נועה כהן (אחות של דנה)', G)]),
            (None, 'קרן - זום', [('T', '18:30'), ('S', 'דוד טל', G)])])
        want = self.check(darush, yitzua, 'דרוש תיקון 10.05.2026.xlsx')
        self.assertEqual({k for k, _ in want}, {l[1] for l in self.LABELS})


class TestReportIdentity(Base):
    """Two tabs of the local app share one process. The Excel a tab downloads must be the
    report that tab shows — never the one another tab made in between."""

    def test_the_excel_of_another_report_is_refused(self):
        first = quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        self.assertTrue(quiet(web_api.report_xlsx, None, None, first['report_id']))
        second = quiet(web_api.analyze, self.darush, self.yitzua, self.name, '2026-05-03', '2026-05-04')
        self.assertNotEqual(first['report_id'], second['report_id'])
        with self.assertRaises(web_api.UserError) as ctx:
            quiet(web_api.report_xlsx, None, None, first['report_id'])
        self.assertEqual(str(ctx.exception), web_api.STALE_REPORT)
        self.assertTrue(quiet(web_api.report_xlsx, None, None, second['report_id']))
        self.assertTrue(quiet(web_api.report_xlsx))          # a caller that names no report: as before

    def test_the_roster_in_force_can_be_read(self):
        web_api.set_roster({'math': ['רותם'], 'eng': [], 'former': {}})
        self.assertEqual(json.loads(web_api.get_roster_json())['math'], ['רותם'])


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
        # the report id counts the reports of this process: the two calls are two reports
        self.assertEqual(out['result'].pop('report_id') + 1, direct.pop('report_id'))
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
                                                 'reset_roster', 'report_xlsx', 'report_filename', 'get_roster_json'})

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

class TestVersionStamp(unittest.TestCase):
    """QA #17: the page says which build it is. The version is written into index.html
    when the site or the Mac app is built (web/stamp_version.py); the copy in the
    repository always says 'dev'."""

    def _html(self):
        with open(os.path.join(HERE, 'web', 'index.html'), encoding='utf-8') as f:
            return f.read()

    def test_the_repository_copy_is_never_stamped(self):
        self.assertEqual(self._html().count('<meta name="tutor-diff-version" content="dev">'), 1)

    def test_stamp_writes_the_version_and_can_be_repeated(self):
        import stamp_version
        once = stamp_version.stamp(self._html(), '2026.12.13-abc1234')
        self.assertIn('<meta name="tutor-diff-version" content="2026.12.13-abc1234">', once)
        self.assertNotIn('content="dev"', once)
        twice = stamp_version.stamp(once, '2027.01.02-def5678')
        self.assertEqual(twice.count('<meta name="tutor-diff-version"'), 1)
        self.assertIn('content="2027.01.02-def5678"', twice)
        self.assertEqual(twice.replace('2027.01.02-def5678', 'dev'), self._html())   # nothing else changed

    def test_a_version_that_is_not_plain_text_is_refused(self):
        import stamp_version
        for bad in ('', '"><script>alert(1)</script>', 'a b', 'x' * 80):
            with self.assertRaises(ValueError, msg=bad):
                stamp_version.stamp(self._html(), bad)

    def test_a_page_without_the_tag_is_an_error_not_a_silent_no_op(self):
        import stamp_version
        with self.assertRaises(ValueError):
            stamp_version.stamp('<html><head></head></html>', '1.0')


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


# ════════════════════════════════════════════════════════════════════════════════
# QA report of 13.12.2026 — what the bridge must refuse, and what it passes to the page
# ════════════════════════════════════════════════════════════════════════════════

def _xlsx(wb):
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _darush(columns):
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active
    for col, (date, tutor, rows) in enumerate(columns, start=1):
        if date: ws.cell(1, col, date)
        ws.cell(2, col, tutor)
        web_api._put(ws, col, 5, rows)
    return _xlsx(wb)


def _schedule(columns, title='שבוע'):
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.title = title
    for col, (header, tutor, rows) in enumerate(columns, start=1):
        if header: ws.cell(1, col, header)
        ws.cell(2, col, tutor)
        web_api._put(ws, col, 4, rows, default_fill='FF00FF00')
    return _xlsx(wb)


class TestRefusedInputs(Base):
    """#1, #8: no report may come out of files that were not really compared."""

    def _error(self, darush, yitzua, name=''):
        out = json.loads(quiet(web_api.analyze_json, darush, yitzua, name))
        self.assertFalse(out['ok'], 'a report was produced')
        return out['error']

    def test_an_old_gap_report_instead_of_darush(self):
        quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        old_report = quiet(web_api.report_xlsx)
        self.assertIn('דוח פערים', self._error(old_report, self.yitzua, 'דוח_פערים_03.05-07.05.xlsx'))

    def test_an_old_gap_report_instead_of_the_schedule(self):
        quiet(web_api.analyze, self.darush, self.yitzua, self.name)
        old_report = quiet(web_api.report_xlsx)
        self.assertIn('דוח פערים', self._error(self.darush, old_report, self.name))

    def test_two_schedule_files(self):
        err = self._error(self.yitzua, self.yitzua)
        self.assertIn('שני הקבצים שנבחרו הם קבצי שיבוץ', err)
        self.assertIn('דרוש תיקון', err)
        self.assertNotIn('שם פרטי', err)               # the misleading message of before

    def test_two_darush_files(self):
        self.assertIn('שני הקבצים שנבחרו הם קבצי דרוש תיקון', self._error(self.darush, self.darush))

    def test_darush_with_no_lesson_at_all(self):
        empty = _darush([('03.05.2026', 'יניב כהן', [('T', '16:00')])])
        err = self._error(empty, self.yitzua)
        self.assertIn('לא נמצא אף שיעור', err)
        self.assertIn('דרוש תיקון', err)

    def test_schedule_with_no_lesson_in_the_period(self):
        march = _schedule([('יום ראשון 08.03.2026', 'יניב - צורן', [('T', '16:00'), ('S', 'דני לוי')])])
        err = self._error(self.darush, march, self.name)
        self.assertIn('בקובץ השיבוץ לא נמצא אף שיעור בתקופה שנבדקה', err)
        self.assertIn('03.05.2026', err)       # the period that was checked…
        self.assertIn('08.03.2026', err)       # …and where the schedule does have lessons

    def test_two_tutors_with_one_first_name_no_longer_block_the_report(self):
        d = _darush([('03.05.2026', 'נועה צדוק', [('T', '16:00'), ('S', 'דני לוי')]),
                     (None, 'נועה קדמי', [('T', '17:00'), ('S', 'טל אור')])])
        y = _schedule([('יום ראשון 03.05.2026', 'נועה צ - זום', [('T', '16:00'), ('S', 'דני לוי')]),
                       (None, 'נועה ק - זום', [('T', '17:00'), ('S', 'טל אור')])])
        r = quiet(web_api.analyze, d, y)
        self.assertEqual(sorted(t['tutor'] for t in r['tutors']), ['נועה צדוק', 'נועה קדמי'])
        self.assertEqual({sx['status'] for sx in r['sessions']}, {'match'})
        self.assertEqual(len({sx['id'] for sx in r['sessions']}), 2)


class TestWhatThePageGets(Base):
    """The fields the page renders the new cases from."""

    def _result(self):
        d = _darush([
            ('03.05.2026', 'יניב כהן', [('T', '16:00'), ('S', 'דני לוי')]),
            (None, 'ענבר גל', [('T', '15:00'), ('S', 'טל אור')]),
            (None, 'אלכס רום', [('T', '17:00'), ('S', 'גיא מור')]),
            ('04.05.2026', 'יניב כהן', [('T', '16:00'), ('S', 'דני לוי')]),
            ('05.05.2026', 'יניב כהן', [('T', '16:00'), ('S', 'דני לוי')]),
            ('06.05.2026', 'יניב כהן', [('T', '16:00'), ('S', 'דני לוי')]),
        ])
        y = _schedule([
            ('יום ראשון 03.05.2026', 'יניב - צורן', [('T', '16:00'), ('S', 'דני לוי')]),
            (None, 'ענבר - זום חולה התבטל', []),
            (None, 'אלכס - מתן', []),
            ('יום שני 04.05.2026', 'יניב - צורן', [('T', '16:00'), ('S', 'דני לוי')]),
        ])
        return quiet(web_api.analyze, d, y)

    def test_every_lesson_carries_its_explanation_and_reason(self):
        r = self._result()
        by = {(sx['day'], sx['canon']): sx for sx in r['sessions']}
        self.assertEqual((by[('03.05', 'ענבר')]['status'], by[('03.05', 'ענבר')]['reason']),
                         ('only_darush', 'cancelled'))
        self.assertIn('בוטל', by[('03.05', 'ענבר')]['explain'])
        self.assertEqual(by[('03.05', 'אלכס')]['reason'], 'empty')
        self.assertIn('אם השיעור התקיים', by[('03.05', 'אלכס')]['explain'])
        self.assertEqual(by[('05.05', 'יניב')]['reason'], 'after_schedule')
        self.assertIn('04.05', by[('05.05', 'יניב')]['explain'])
        self.assertEqual(by[('03.05', 'יניב')]['explain'], '')

    def test_lessons_after_the_schedule_are_hidden_and_not_counted_as_open(self):
        r = self._result()
        hidden = [sx for sx in r['sessions'] if sx['hidden']]
        self.assertEqual([sx['day'] for sx in hidden], ['05.05', '06.05'])
        self.assertEqual(r['totals']['after_schedule'], 2)
        self.assertEqual(r['totals']['not_compared'], 1)        # אלכס — the two hidden ones are apart
        self.assertEqual(r['totals']['open_lessons'], 2)        # ענבר (cancelled) + אלכס (empty)
        yaniv = [t for t in r['tutors'] if t['canon'] == 'יניב'][0]
        self.assertEqual((yaniv['open_items'], yaniv['after_schedule']), (0, 2))
        self.assertEqual(r['filled_until'], '2026-05-04')
        self.assertEqual(r['policy'], dict(be.POLICY))

    def test_recorded_alternative_shows_them_as_open_lessons(self):
        old = dict(be.POLICY)
        self.addCleanup(lambda: (be.POLICY.clear(), be.POLICY.update(old)))
        be.POLICY['after_schedule'] = 'show'
        r = self._result()
        self.assertEqual([sx for sx in r['sessions'] if sx['hidden']], [])
        self.assertEqual(r['totals']['open_lessons'], 4)
        self.assertEqual(r['totals']['not_compared'], 3)

    def test_report_keeps_a_row_for_every_not_compared_lesson(self):
        self._result()
        text = ' '.join(row for rows in report_rows(quiet(web_api.report_xlsx)).values() for row in rows)
        self.assertIn('השיבוץ עוד לא מולא לתאריך הזה (מולא עד 04.05)', text)
        self.assertIn('העמודה בייצוא שיטס ריקה', text)
        self.assertIn("השיעור בוטל לפי כותרת העמודה בשיבוץ ('ענבר - זום חולה התבטל')", text)
        self.assertIn('להסיר את: טל אור', text)
