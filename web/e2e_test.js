#!/usr/bin/env node
/*
 * End-to-end test of the browser app in a real (headless) Chromium.
 *
 *   node web/e2e_test.js            the app as web_app.py serves it   (native engine)
 *   node web/e2e_test.js static     web/ as a plain static site       (Pyodide engine; needs internet
 *                                   for the runtime unless web/py/ exists)
 *
 * Needs Node + Playwright (npm i playwright && npx playwright install chromium). It is NOT part of
 * the Python test run: the three unittest files cover the logic; this covers the page — that the two
 * files can be dropped in any order, that every gap the comparison found is on the screen, the filters,
 * "handled", the message for the tutor, the roster, the period, and that the downloaded Excel is the
 * very report build_report() produces.
 */
const { chromium } = require('playwright');
const { spawn, spawnSync } = require('child_process');
const fs = require('fs'), os = require('os'), path = require('path');

const ROOT = path.resolve(__dirname, '..');
const NATIVE = process.argv[2] !== 'static';
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'tutor-diff-e2e-'));
const DARUSH_NAME = 'תוכנית-כיתה-2026-05-03-to-2026-05-07.xlsx';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function python(code, ...args) {
  const r = spawnSync('python3', ['-c', code, ...args], { cwd: ROOT, encoding: 'utf8' });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}
// the demo week as two real files + what a direct Python run says about them
python(`
import sys, json, io, contextlib, web_api
out = sys.argv[1]
with contextlib.redirect_stdout(io.StringIO()):
    d, y, name = web_api.demo_files()
    expected = web_api.analyze(d, y, name)
open(out + '/darush.xlsx', 'wb').write(d); open(out + '/export.xlsx', 'wb').write(y)
json.dump(expected, open(out + '/expected.json', 'w', encoding='utf-8'), ensure_ascii=False)
`, TMP);
// files are handed to the page from memory, so no test depends on how the OS spells a Hebrew file name
const mem = (file, name) => ({ name: name || file, mimeType: XLSX, buffer: fs.readFileSync(path.join(TMP, file)) });
fs.writeFileSync(path.join(TMP, 'broken.xlsx'), 'this is not a spreadsheet');

let fails = 0;
const ok = (cond, what) => { console.log((cond ? 'PASS ' : 'FAIL ') + what); if (!cond) fails++; };
const TYPES = { '.js': 'text/javascript', '.wasm': 'application/wasm', '.html': 'text/html; charset=utf-8', '.json': 'application/json' };

(async () => {
  let server = null, url;
  if (NATIVE) {
    server = spawn('python3', ['web_app.py', '--no-browser', '--keep-open', '--port', '8765'], { cwd: ROOT, stdio: 'ignore' });
    process.on('exit', () => server.kill());
    url = 'http://127.0.0.1:8765/';
    await new Promise((r) => setTimeout(r, 1500));
  } else {
    url = 'http://tutor-diff.test/index.html';
  }
  const browser = await chromium.launch();
  const page = await (await browser.newContext({ viewport: { width: 1360, height: 900 } })).newPage();
  const errors = [];
  page.on('pageerror', (e) => errors.push(String(e)));
  if (!NATIVE) {
    // web/ served from disk by intercepting requests: no server process needed
    await page.route('http://tutor-diff.test/**', (route) => {
      const file = path.join(ROOT, 'web', decodeURIComponent(new URL(route.request().url()).pathname));
      if (!file.startsWith(path.join(ROOT, 'web')) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) return route.fulfill({ status: 404, body: '' });
      route.fulfill({ status: 200, contentType: TYPES[path.extname(file)] || 'application/octet-stream', body: fs.readFileSync(file) });
    });
  }
  await page.goto(url);
  await page.waitForSelector('.engine.ready', { timeout: 150000 });
  await page.waitForFunction(() => document.querySelector('#busy').hidden);
  ok((await page.textContent('#engine')).includes(NATIVE ? 'במחשב הזה' : 'מוכן'), 'engine is up: ' + (await page.textContent('#engine')).trim());
  ok(await page.isVisible('#tag-demo'), 'opens on clearly marked demo data');
  const idle = () => page.waitForFunction(() => document.querySelector('#busy').hidden);

  // ── both files at once, the schedule first and under a meaningless name ──
  await page.setInputFiles('#file-input', [mem('export.xlsx'), mem('darush.xlsx', DARUSH_NAME)]);
  await page.waitForFunction(() => !S.demo && S.result && document.querySelector('#busy').hidden, null, { timeout: 60000 });
  ok(!(await page.isVisible('#tag-demo')), 'demo tag gone after upload');
  ok((await page.textContent('#slot-yitzua span:last-child')) === 'export.xlsx', 'schedule recognised by its content, not its name');
  const exp = JSON.parse(fs.readFileSync(path.join(TMP, 'expected.json'), 'utf8'));
  ok(JSON.stringify(await page.evaluate(() => S.result)) === JSON.stringify(exp), 'result in the browser is identical to the direct Python result');
  ok((await page.textContent('.balance-note')).includes('מתאזן'), 'ledger says it balances');
  const open = exp.sessions.filter((s) => s.status !== 'match').length;
  ok(await page.locator('.lesson').count() === open, `all ${open} lessons that need work are drawn`);
  const gapStudents = exp.sessions.flatMap((s) => s.students.filter((st) => st.gap).map((st) => st.name));
  const text = await page.textContent('#work');
  ok(gapStudents.every((n) => text.includes(n)), `all ${gapStudents.length} gap students are on the screen`);

  // ── filters ──
  await page.click('.ledger .legend >> text=רק בשיבוץ');
  ok(await page.locator('.lesson').count() === exp.sessions.filter((s) => s.status === 'only_yitzua').length, 'status chip filters');
  await page.click('text=ביטול הסינון');
  await page.click('.ledger .legend >> text=נוכחות לא סומנה');
  ok(await page.locator('.lesson').count() === exp.sessions.filter((s) => s.students.some((st) => st.gap === 'לסמן נוכחות')).length, 'gap-type chip filters');
  await page.click('text=ביטול הסינון');
  await page.fill('#q', 'ינון');
  ok(await page.locator('.group').count() === 1 && (await page.textContent('.group h3')).includes('ינון'), 'search narrows to one tutor');
  ok(await page.evaluate(() => document.activeElement.id === 'q'), 'search keeps the focus while typing');
  await page.fill('#q', '');
  await page.click('#show-ok');
  ok(await page.locator('.lesson').count() === exp.sessions.length, '"show matched lessons" shows every lesson of both files');
  await page.click('#show-ok');
  await page.click('.tutor >> text=יניב כהן');
  ok(await page.locator('.group').count() === 1, 'picking a tutor shows only that tutor');
  await page.click('.tutor >> text=כל המתרגלים');

  // ── handled ──
  await page.locator('.l-done input').first().check();
  ok((await page.textContent('.progress')).includes('1'), 'progress counts a handled lesson');
  await page.click('#hide-done');
  ok(await page.locator('.lesson').count() === open - 1, '"hide handled" removes it from the list');
  await page.click('#hide-done');

  // ── message for the tutor ──
  await page.locator('.group', { hasText: 'יניב כהן' }).locator('text=הודעה למתרגל').click();
  const msg = await page.inputValue('#msg-text');
  ok(msg.includes('היי יניב') && msg.includes('לא סומנה נוכחות'), 'tutor message lists the unmarked attendance');
  await page.click('#dlg-msg [data-close]');

  // ── Excel ──
  const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 30000 }), page.click('#btn-export')]);
  await dl.saveAs(path.join(TMP, 'full.xlsx'));
  ok(await page.evaluate(() => call('report_filename')) === 'דוח_פערים_03.05-07.05.xlsx', 'report is named after the period');

  // ── roster ──
  ok((await page.textContent('.notices')).includes('רותם'), 'unknown tutor notice shown');
  await page.locator('.notices li', { hasText: 'רותם' }).locator('text=הוספה למתמטיקה').click();
  await page.waitForFunction(() => document.querySelector('#busy').hidden && S.result.roster.math.includes('רותם'), null, { timeout: 30000 });
  ok(!(await page.textContent('.notices')).includes('רותם אינו'), 'adding the tutor to the roster clears the notice');
  await page.click('#btn-roster');
  await page.click('#roster-reset');
  await page.waitForFunction(() => document.querySelector('#busy').hidden && !S.result.roster.math.includes('רותם'), null, { timeout: 30000 });
  ok(true, 'roster reset restores the shipped list');

  // ── period ──
  await page.fill('#d-to', '2026-05-04');
  await page.dispatchEvent('#d-to', 'change');
  await page.waitForFunction(() => document.querySelector('#busy').hidden && S.result.period.to === '2026-05-04', null, { timeout: 30000 });
  const days = await page.locator('.lesson .l-time > span .num').allTextContents();
  ok(days.length > 0 && days.every((d) => d === '03.05' || d === '04.05'), 'narrowed period shows only its days: ' + [...new Set(days)].join(','));
  const [dl2] = await Promise.all([page.waitForEvent('download', { timeout: 30000 }), page.click('#btn-export')]);
  await dl2.saveAs(path.join(TMP, 'narrow.xlsx'));
  await page.click('#d-reset');
  await page.waitForFunction(() => document.querySelector('#busy').hidden && S.result.period.to === '2026-05-07', null, { timeout: 30000 });
  ok(await page.evaluate(() => S.result.sessions.length) === exp.sessions.length, 'period reset brings every lesson back');

  // ── a broken file ──
  await page.setInputFiles('#file-input', [mem('broken.xlsx')]);
  await page.waitForFunction(() => !document.querySelector('#error').hidden, null, { timeout: 30000 });
  ok((await page.textContent('#error')).includes('פגום'), 'broken file gives a readable Hebrew error');
  ok(await page.locator('.lesson').count() === 0, 'no stale result is left under an error');
  await browser.close();
  if (server) server.kill();

  // ── the downloaded reports are exactly what build_report() writes ──
  const same = python(`
import sys, io, contextlib, web_api
from openpyxl import load_workbook
tmp = sys.argv[1]
cells = lambda src: {ws.title: [[c.value for c in row] for row in ws.iter_rows()] for ws in load_workbook(src)}
d = open(tmp + '/darush.xlsx', 'rb').read(); y = open(tmp + '/export.xlsx', 'rb').read()
with contextlib.redirect_stdout(io.StringIO()):
    web_api.analyze(d, y, sys.argv[2]); full = web_api.report_xlsx()
    web_api.analyze(d, y, sys.argv[2], '2026-05-03', '2026-05-04'); narrow = web_api.report_xlsx('2026-05-03', '2026-05-04')
print(cells(tmp + '/full.xlsx') == cells(io.BytesIO(full)), cells(tmp + '/narrow.xlsx') == cells(io.BytesIO(narrow)))
`, TMP, DARUSH_NAME).trim();
  ok(same === 'True True', 'downloaded Excel (full and narrowed) is cell-for-cell the native report');
  ok(errors.length === 0, 'no script errors on the page' + (errors.length ? ': ' + errors[0] : ''));

  fs.rmSync(TMP, { recursive: true, force: true });
  console.log(fails ? `${fails} FAILED` : 'ALL PASSED');
  process.exit(fails ? 1 : 0);
})().catch((e) => { console.error('CRASH', e); process.exit(1); });
