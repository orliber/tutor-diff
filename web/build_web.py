#!/usr/bin/env python3
"""
Regenerates the generated files the web app (web/index.html) loads, so that the web/
folder is self-contained (it can be put on any static web server as it is):

  web/engine.json  the source of build_excel.py and web_api.py — the SAME files the
                   tests cover, copied verbatim, not a second implementation. This is
                   what the page runs inside the browser (Pyodide).
  web/pylibs.json  the pure-Python source of openpyxl + et_xmlfile, so nothing has to be
                   downloaded from PyPI at runtime. Changes only when openpyxl is upgraded.
  web/demo.json    the result of the built-in demo week (web_api.demo_result()), shown
                   instantly while the Python engine is still loading.

Run it after ANY change to build_excel.py / web_api.py (or an openpyxl upgrade):

    python3 web/build_web.py

test_web_api.py fails if engine.json or demo.json is stale, so a logic fix can't silently miss the
web app.

    python3 web/build_web.py --runtime

additionally downloads the Python runtime itself (Pyodide, pinned version, every file
checked against its sha256) into web/py/. The page uses that copy when it is there and
the CDN otherwise. A copy beside the page is REQUIRED where the page may only fetch its
own files (a Claude artifact); on an ordinary web server it is optional. web/py/ is
13 MB of third-party binaries, so it is git-ignored and rebuilt on demand.
"""
import base64
import contextlib
import hashlib
import importlib
import io
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

APP_FILES = ('build_excel.py', 'web_api.py')
LIBRARIES = ('openpyxl', 'et_xmlfile')
# Pyodide: the version here must equal the one in the CDN address inside index.html.
PYODIDE_VERSION = '0.27.7'
PYODIDE_BASE = f'https://cdn.jsdelivr.net/pyodide/v{PYODIDE_VERSION}/full/'
PYODIDE_FILES = {   # name -> sha256 of the published file
    'pyodide.js':        'b4cb23a53aba19c221659b9fb40a2f18281d685691dc06647fb0afd0681baf98',
    'pyodide.asm.js':    '6b4c90de5b7172873f04f21884d0e9d2274e305fe32116558fe3e4fbe3618d51',
    'pyodide.asm.wasm':  'a50dd1843f805a0b7c45b61037ee0d7b26dfe85efe0e18ef95a34ad24e401f5f',
    'pyodide-lock.json': '9c45b916001a750f4102fc287494f3eab215909c7535c626a20db80fd6333e2c',
    'python_stdlib.zip': '16611534726e5d8ac2bd8f926410b2dcb8d6f49aa24913463533b457a2115c16',
}
RUNTIME_DIR = os.path.join(HERE, 'py')
ENGINE_PATH = os.path.join(HERE, 'engine.json')
LIBS_PATH = os.path.join(HERE, 'pylibs.json')
DEMO_PATH = os.path.join(HERE, 'demo.json')


def collect(package):
    mod = importlib.import_module(package)
    base = os.path.dirname(mod.__file__)
    files = {}
    for dirpath, dirnames, filenames in os.walk(base):
        dirnames[:] = sorted(d for d in dirnames if d != '__pycache__')
        for fn in sorted(filenames):
            if fn.endswith('.py'):
                full = os.path.join(dirpath, fn)
                rel = os.path.join(package, os.path.relpath(full, base)).replace(os.sep, '/')
                with open(full, encoding='utf-8') as f:
                    files[rel] = f.read()
    return files, getattr(mod, '__version__', '')


def app_sources():
    out = {}
    for name in APP_FILES:
        with open(os.path.join(ROOT, name), encoding='utf-8') as f:
            out[name] = f.read()
    return out


def libraries():
    files, versions = {}, {}
    for pkg in LIBRARIES:
        f, v = collect(pkg)
        files.update(f)
        versions[pkg] = v
    return {'versions': versions, 'files': files}


def demo_text():
    import web_api
    with contextlib.redirect_stdout(io.StringIO()):
        web_api.reset_roster()
        result = web_api.demo_result()
    result.pop('report_id', None)      # the demo file is not a report of this process
    return json.dumps(result, ensure_ascii=False, indent=1) + '\n'


def fetch_runtime(source=None):
    """Download (or copy from `source`, a folder that already holds the files) the Pyodide
    runtime into web/py/. The standard library is stored as base64 inside a JSON file
    (python_stdlib.json) rather than as the .zip: an artifact host refuses to serve
    archives, and the page turns it back into the zip in memory."""
    import urllib.request
    os.makedirs(RUNTIME_DIR, exist_ok=True)
    for name, digest in PYODIDE_FILES.items():
        if source:
            with open(os.path.join(source, name), 'rb') as f:
                data = f.read()
        else:
            with urllib.request.urlopen(PYODIDE_BASE + name, timeout=120) as r:
                data = r.read()
        got = hashlib.sha256(data).hexdigest()
        if got != digest:
            raise SystemExit(f'{name}: sha256 {got} is not the pinned {digest} — not written')
        if name == 'python_stdlib.zip':
            with open(os.path.join(RUNTIME_DIR, 'python_stdlib.json'), 'w', encoding='ascii') as out:
                json.dump({'sha256': digest, 'zip_base64': base64.b64encode(data).decode('ascii')}, out)
        else:
            with open(os.path.join(RUNTIME_DIR, name), 'wb') as out:
                out.write(data)
        print(f'py/{name}: {len(data) // 1024} KB, sha256 ok')


def main():
    if '--runtime' in sys.argv[1:]:
        rest = [a for a in sys.argv[1:] if a != '--runtime']
        fetch_runtime(rest[0] if rest else None)
    libs = libraries()
    with open(LIBS_PATH, 'w', encoding='utf-8') as out:
        json.dump(libs, out, ensure_ascii=False)
    with open(ENGINE_PATH, 'w', encoding='utf-8') as out:
        json.dump({'app': app_sources()}, out, ensure_ascii=False)
    with open(DEMO_PATH, 'w', encoding='utf-8') as out:
        out.write(demo_text())
    print('pylibs.json:', libs['versions'], len(libs['files']), 'files,', os.path.getsize(LIBS_PATH) // 1024, 'KB')
    print('engine.json:', os.path.getsize(ENGINE_PATH) // 1024, 'KB')
    print('demo.json:', os.path.getsize(DEMO_PATH) // 1024, 'KB')


if __name__ == '__main__':
    main()
