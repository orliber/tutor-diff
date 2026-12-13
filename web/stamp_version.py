#!/usr/bin/env python3
"""Write the version of a build into web/index.html, where the page shows it in the rail.

    python3 web/stamp_version.py 2026.12.13-abc1234

Run by the two workflows right before they package the page (.github/workflows/site.yml for
the site, mac-app.yml for the Mac app) — never committed: the copy in the repository says
"dev", and test_web_api.py fails if it does not.
"""
import os
import re
import sys

INDEX = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'index.html')
TAG = re.compile(r'<meta name="tutor-diff-version" content="[^"]*">')


def stamp(html, version):
    """`html` with the version tag set to `version`. ValueError when the version is not
    a short plain token (it goes into an attribute) or the page has no such tag."""
    if not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9._-]{0,39}', version or ''):
        raise ValueError(f'not a version: {version!r} (letters, digits, dot, dash, underscore; up to 40)')
    if len(TAG.findall(html)) != 1:
        raise ValueError('index.html: expected exactly one <meta name="tutor-diff-version" …> tag')
    return TAG.sub(f'<meta name="tutor-diff-version" content="{version}">', html)


def main():
    if len(sys.argv) != 2:
        raise SystemExit('usage: stamp_version.py <version>')
    with open(INDEX, encoding='utf-8') as f:
        html = f.read()
    try:
        html = stamp(html, sys.argv[1])
    except ValueError as e:
        raise SystemExit(str(e))
    with open(INDEX, 'w', encoding='utf-8') as f:
        f.write(html)
    print('stamped', sys.argv[1])


if __name__ == '__main__':
    main()
