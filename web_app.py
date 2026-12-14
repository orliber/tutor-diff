#!/usr/bin/env python3
"""
דוח פערים מתרגלים — the browser version, run from this computer.

    python3 web_app.py            # opens the app in the default browser
    python3 web_app.py --port 8700 --no-browser

Starts a tiny web server on THIS computer only (127.0.0.1), serves web/index.html and
answers its calls with the same code the tests cover (web_api.py → build_excel.py).
Nothing is uploaded anywhere and no internet connection is needed. The server closes
itself a short while after the last browser tab of the app is closed.

Only the standard library + openpyxl: no PyQt, so this is also the version to package
when PyQt is a problem (see build_web_app.sh).
"""

import argparse
import base64
import json
import os
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import web_api

HERE = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))   # PyInstaller unpacks here
WEB_DIR = os.path.join(HERE, 'web')
DEFAULT_PORT = 8642
MAX_BODY = 64 * 1024 * 1024          # two xlsx files as base64 are a few MB at most

# What the page may call — nothing else in web_api is reachable from the browser.
CALLABLE = {
    'detect_file_type': web_api.detect_file_type,
    'analyze_json':     web_api.analyze_json,
    'demo_json':        web_api.demo_json,
    'set_roster_json':  web_api.set_roster_json,
    'get_roster_json':  web_api.get_roster_json,
    'reset_roster':     web_api.reset_roster,
    'report_xlsx':      web_api.report_xlsx,
    'report_filename':  web_api.report_filename,
}

IDLE_AFTER_PING = 150     # seconds without a ping before the server may close (a hidden tab pings ~once a minute)
IDLE_AFTER_BYE = 6        # …after the page said it is closing (a reload pings again within this)
IDLE_NEVER_OPENED = 600   # nobody ever opened the page


def call(fn, args):
    """Run one whitelisted web_api function. Bytes travel as {'$b64': '…'} both ways.
    Returns the JSON-able envelope the page expects."""
    func = CALLABLE.get(fn)
    if func is None:
        return {'ok': False, 'error': f'פעולה לא מוכרת: {fn}'}
    if not isinstance(args, list):
        return {'ok': False, 'error': 'args חייב להיות רשימה'}
    try:
        decoded = [base64.b64decode(a['$b64']) if isinstance(a, dict) and '$b64' in a else a for a in args]
        value = func(*decoded)
    except (web_api.UserError, ValueError) as exc:
        return {'ok': False, 'error': str(exc)}
    except Exception as exc:                     # a bug, not a user mistake — still answer the page
        return {'ok': False, 'error': f'שגיאה פנימית: {type(exc).__name__}: {exc}'}
    if isinstance(value, (bytes, bytearray)):
        value = {'$b64': base64.b64encode(bytes(value)).decode('ascii')}
    return {'ok': True, 'value': value}


def index_html():
    """web/index.html, marked so the page talks to this server instead of loading the
    in-browser Python runtime."""
    with open(os.path.join(WEB_DIR, 'index.html'), encoding='utf-8') as f:
        html = f.read()
    marked = html.replace('<html lang="he" dir="rtl">', '<html lang="he" dir="rtl" data-engine="native">', 1)
    if marked == html:
        raise RuntimeError('web/index.html: the <html> tag changed — update index_html() in web_app.py')
    return marked


class App:
    """The server plus the 'close when nobody is looking' watchdog."""

    def __init__(self, port=DEFAULT_PORT, auto_exit=True):
        self.lock = threading.Lock()                 # web_api keeps module state: one call at a time
        self.deadline = time.monotonic() + IDLE_NEVER_OPENED
        self.auto_exit = auto_exit
        app = self

        class Handler(BaseHTTPRequestHandler):
            server_version = 'tutor-diff'

            def log_message(self, *args):            # quiet: this runs behind a double-click
                pass

            # ── helpers ──
            def _send(self, status, body, ctype='application/json; charset=utf-8'):
                if isinstance(body, (dict, list)):
                    body = json.dumps(body, ensure_ascii=False).encode('utf-8')
                elif isinstance(body, str):
                    body = body.encode('utf-8')
                self.send_response(status)
                self.send_header('Content-Type', ctype)
                self.send_header('Content-Length', str(len(body)))
                self.send_header('Cache-Control', 'no-store')
                self.send_header('X-Content-Type-Options', 'nosniff')
                self.end_headers()
                self.wfile.write(body)

            def _local(self):
                """Only this computer's own browser, on the address we listen on: a web
                site in another tab must not be able to reach the API (a wrong Host is how
                a DNS-rebinding page shows up; a foreign Origin is a cross-site request)."""
                port = self.server.server_address[1]
                if self.headers.get('Host', '') not in (f'127.0.0.1:{port}', f'localhost:{port}'):
                    return False
                origin = self.headers.get('Origin')
                return origin in (None, f'http://127.0.0.1:{port}', f'http://localhost:{port}')

            def _api_allowed(self):
                # The custom header can't be sent cross-site without a CORS preflight,
                # which this server never approves.
                return self._local() and self.headers.get('X-Tutor-Diff') == '1'

            # ── routes ──
            def do_GET(self):
                path = self.path.split('?', 1)[0]
                if not self._local():
                    return self._send(403, {'ok': False, 'error': 'forbidden'})
                if path in ('/', '/index.html'):
                    return self._send(200, index_html(), 'text/html; charset=utf-8')
                if path == '/demo.json':
                    with open(os.path.join(WEB_DIR, 'demo.json'), 'rb') as f:
                        return self._send(200, f.read())
                if path == '/api/ping':
                    if not self._api_allowed():
                        return self._send(403, {'ok': False, 'error': 'forbidden'})
                    app.deadline = time.monotonic() + IDLE_AFTER_PING
                    return self._send(200, {'ok': True, 'engine': 'native'})
                return self._send(404, {'ok': False, 'error': 'not found'})

            def do_POST(self):
                path = self.path.split('?', 1)[0]
                if path == '/api/bye':               # sendBeacon: no custom header possible
                    if not self._local():
                        return self._send(403, {'ok': False, 'error': 'forbidden'})
                    app.deadline = min(app.deadline, time.monotonic() + IDLE_AFTER_BYE)
                    return self._send(200, {'ok': True})
                if path != '/api/call':
                    return self._send(404, {'ok': False, 'error': 'not found'})
                if not self._api_allowed():
                    return self._send(403, {'ok': False, 'error': 'forbidden'})
                try:
                    length = int(self.headers.get('Content-Length', '0'))
                except ValueError:
                    length = -1
                if length < 0 or length > MAX_BODY:
                    return self._send(413, {'ok': False, 'error': 'הקובץ גדול מדי'})
                try:
                    req = json.loads(self.rfile.read(length).decode('utf-8'))
                    fn, args = req['fn'], req.get('args', [])
                except (ValueError, KeyError, TypeError):
                    return self._send(400, {'ok': False, 'error': 'בקשה לא תקינה'})
                app.deadline = time.monotonic() + IDLE_AFTER_PING
                with app.lock:
                    out = call(fn, args)
                return self._send(200, out)

        self.httpd = self._bind(Handler, port)
        self.port = self.httpd.server_address[1]
        self.url = f'http://127.0.0.1:{self.port}/'

    @staticmethod
    def _bind(handler, port):
        try:
            return ThreadingHTTPServer(('127.0.0.1', port), handler)
        except OSError:                              # port taken (the app is already open?) — any free one
            return ThreadingHTTPServer(('127.0.0.1', 0), handler)

    def serve(self):
        if self.auto_exit:
            threading.Thread(target=self._watchdog, daemon=True).start()
        try:
            self.httpd.serve_forever()
        finally:
            self.httpd.server_close()

    def _watchdog(self):
        # Three misses in a row, not one: after the computer wakes from sleep the deadline
        # has passed although the page is still open, and it pings again within seconds.
        misses = 0
        while misses < 3:
            time.sleep(5)
            misses = misses + 1 if time.monotonic() > self.deadline else 0
        self.httpd.shutdown()

    def stop(self):
        self.httpd.shutdown()


def main(argv=None):
    ap = argparse.ArgumentParser(description='דוח פערים מתרגלים — גרסת הדפדפן, רצה מהמחשב הזה')
    ap.add_argument('--port', type=int, default=DEFAULT_PORT)
    ap.add_argument('--no-browser', action='store_true', help="don't open the browser")
    ap.add_argument('--keep-open', action='store_true', help="don't close when the page is closed")
    args = ap.parse_args(argv)
    app = App(args.port, auto_exit=not args.keep_open)
    print(f'דוח פערים מתרגלים פתוח בכתובת {app.url}  (Ctrl+C לסגירה)')
    if not args.no_browser:
        threading.Timer(0.4, lambda: webbrowser.open(app.url)).start()
    try:
        app.serve()
    except KeyboardInterrupt:
        pass


if __name__ == '__main__':
    main()
