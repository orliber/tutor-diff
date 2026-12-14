#!/usr/bin/env python3
"""Smoke test of the PACKAGED browser app (the PyInstaller build of web_app.py).

    python3 web/smoke_packaged.py "dist/<name>.app/Contents/MacOS/<name>"      (macOS)
    python3 web/smoke_packaged.py "dist/<name>/<name>"                         (Linux / Windows)

Starts the packaged program the way a double-click does (minus the browser), and checks what a
broken bundle gets wrong: that it starts at all, serves the page marked for the local engine, runs
the comparison (the demo week must come out exactly as web/demo.json has it) and writes the Excel
report. Standard library only, so it needs nothing installed beside the bundle itself.
"""
import base64
import json
import os
import subprocess
import sys
import time
import urllib.request

PORT = 8799
BASE = f'http://127.0.0.1:{PORT}'
HEADERS = {'Content-Type': 'application/json', 'X-Tutor-Diff': '1'}


def get(path):
    with urllib.request.urlopen(urllib.request.Request(BASE + path, headers=HEADERS), timeout=10) as r:
        return r.read()


def call(fn, *args):
    body = json.dumps({'fn': fn, 'args': list(args)}).encode('utf-8')
    req = urllib.request.Request(BASE + '/api/call', data=body, headers=HEADERS, method='POST')
    with urllib.request.urlopen(req, timeout=60) as r:
        out = json.loads(r.read().decode('utf-8'))
    if not out.get('ok'):
        raise SystemExit(f'{fn} failed: {out.get("error")}')
    return out['value']


def main():
    if len(sys.argv) != 2 or not os.path.isfile(sys.argv[1]):
        raise SystemExit('usage: smoke_packaged.py <path to the packaged executable>')
    here = os.path.dirname(os.path.abspath(__file__))
    with open(os.path.join(here, 'demo.json'), encoding='utf-8') as f:
        expected = json.load(f)

    proc = subprocess.Popen([sys.argv[1], '--no-browser', '--keep-open', '--port', str(PORT)])
    try:
        for _ in range(120):                         # a cold start of a bundle can take a while
            if proc.poll() is not None:
                raise SystemExit(f'the app exited at once (code {proc.returncode})')
            try:
                get('/api/ping')
                break
            except OSError:
                time.sleep(0.5)
        else:
            raise SystemExit('the app did not start answering within 60 seconds')
        print('started and answers')

        page = get('/').decode('utf-8')
        assert 'data-engine="native"' in page, 'the page is not marked for the local engine'
        print('serves the page')

        result = json.loads(call('demo_json', None, None))
        assert result['ok'], result
        # the id of the report belongs to the running app, not to the demo data
        assert isinstance(result['result'].pop('report_id', None), int), 'the report carries no id'
        assert result['result'] == expected, 'the demo week differs from web/demo.json'
        print(f'comparison runs: {len(expected["sessions"])} lessons, identical to web/demo.json')

        report = base64.b64decode(call('report_xlsx')['$b64'])
        assert report[:2] == b'PK' and len(report) > 4000, 'the Excel report is not a workbook'
        print(f'Excel report written: {len(report)} bytes, named {call("report_filename")}')
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=10)
        except subprocess.TimeoutExpired:
            proc.kill()
    print('OK')


if __name__ == '__main__':
    main()
