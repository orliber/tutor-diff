#!/usr/bin/env node
/*
 * End-to-end test of the browser app in a real (headless) Chromium.
 *
 *   node web/e2e_test.js            the app as web_app.py serves it   (native engine)
 *   node web/e2e_test.js static     web/ as a plain static site       (Pyodide engine; needs internet
 *                                   for the runtime unless web/py/ exists)
 *
 * Needs Node + Playwright (npm i playwright && npx playwright install chromium). It is NOT part of
 * the Python test run: the three unittest files cover the logic; this covers the page and its five
 * screens — that the two files can be dropped in any order, that every gap the comparison found is on
 * the gaps screen, the filters, "handled", the message for the tutor, the summary, the roster in the
 * settings, a date range, the history, and that the downloaded Excel is the very report
 * build_report() produces.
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
  ok((await page.textContent('#engine')).includes(NATIVE ? 'במחשב הזה' : 'מוכן'), 'engine is up: ' + (await page.textContent('#engine')).trim());
  const idle = (cond) => page.waitForFunction(`document.querySelector('#busy').hidden && (${cond || 'true'})`, null, { timeout: 60000 });
  const lessons = () => page.locator('.lesson').count();
  const exp = JSON.parse(fs.readFileSync(path.join(TMP, 'expected.json'), 'utf8'));
  const open = exp.sessions.filter((s) => s.status !== 'match').length;

  // ── home: nothing to see before there are files ──
  ok(await page.isVisible('.home') && await page.isDisabled('#btn-run'), 'opens on the home screen, with the report button off');
  ok(await page.getAttribute('#nav a[data-route=gaps]', 'aria-disabled') === 'true', 'gaps and summary are closed until there is a report');

  // ── both files dropped at once, the schedule first and under a meaningless name ──
  await page.evaluate((files) => {
    const dt = new DataTransfer();
    for (const f of files) dt.items.add(new File([Uint8Array.from(atob(f.b64), (c) => c.charCodeAt(0))], f.name));
    document.body.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true }));
  }, [mem('export.xlsx'), mem('darush.xlsx', DARUSH_NAME)].map((f) => ({ name: f.name, b64: f.buffer.toString('base64') })));
  await page.waitForFunction(() => document.querySelectorAll('.drop.has').length === 2);
  ok((await page.textContent('#drop-yitzua .fname')) === 'export.xlsx', 'schedule recognised by its content, not its name');
  ok((await page.textContent('.steps .now')).includes('יצירת דוח'), 'stepper moves to step 2');
  await page.click('#btn-run');
  await idle(`S.result && location.hash === '#gaps'`);
  ok(JSON.stringify(await page.evaluate(() => S.result)) === JSON.stringify(exp), 'result in the browser is identical to the direct Python result');

  // ── gaps screen ──
  ok(await lessons() === open, `all ${open} lessons that need work are drawn`);
  ok((await page.textContent('#nav-badge')) === String(open), 'the rail counts the open lessons');
  const gapStudents = exp.sessions.flatMap((s) => s.students.filter((st) => st.gap).map((st) => st.name));
  const text = await page.textContent('#view');
  ok(gapStudents.every((n) => text.includes(n)), `all ${gapStudents.length} gap students are on the screen`);
  await page.click('.tile.t-lesson');
  ok(await lessons() === exp.sessions.filter((s) => ['only_yitzua', 'only_darush', 'not_compared'].includes(s.status)).length, 'the "lessons in one file only" tile filters');
  await page.click('.tile.t-lesson');
  await page.click('.tile.t-attend');
  ok(await lessons() === exp.sessions.filter((s) => s.students.some((st) => /לסמן/.test(st.gap || ''))).length, 'the attendance tile filters');
  await page.click('.tile.t-attend');
  await page.locator('#f-q').pressSequentially('ינון');
  const who = await page.locator('.lesson .l-who').allTextContents();
  ok(who.length > 0 && who.every((t) => t.includes('ינון')), 'search narrows to one tutor');
  ok(await page.evaluate(() => document.activeElement.id === 'f-q'), 'search keeps the focus while typing');
  await page.click('#f-clear');
  await page.check('#f-ok');
  ok(await lessons() === exp.sessions.length, '"matched lessons too" shows every lesson of both files');
  await page.uncheck('#f-ok');

  // ── message for the tutor ──
  await page.selectOption('#f-tutor', 'יניב כהן');
  ok((await page.locator('.lesson .l-who').allTextContents()).every((t) => t === 'יניב כהן'), 'picking a tutor shows only that tutor');
  await page.click('#btn-msg');
  const msg = await page.inputValue('#msg-text');
  ok(msg.includes('היי יניב') && msg.includes('לא סומנה נוכחות'), 'tutor message lists the unmarked attendance');
  await page.click('#dlg-msg [data-close]');
  await page.click('#f-clear');

  // ── handled ──
  await page.locator('.lesson .btn.end').first().click();
  ok((await page.textContent('.progress')).includes('טופלו 1 '), 'progress counts a handled lesson');
  ok((await page.textContent('#nav-badge')) === String(open - 1), 'and the rail count drops');
  await page.check('#f-done');
  ok(await lessons() === open - 1, '"hide handled" removes it from the list');
  await page.uncheck('#f-done');

  // ── Excel ──
  const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 30000 }), page.click('#btn-export')]);
  await dl.saveAs(path.join(TMP, 'full.xlsx'));
  ok(await page.evaluate(() => call('report_filename')) === 'דוח_פערים_03.05-07.05.xlsx', 'report is named after the period');

  // ── summary screen ──
  await page.click('#nav a[data-route=summary]');
  ok((await page.textContent('.ok-note')).includes('מתאזן'), 'summary: the ledger says it balances');
  await page.locator('.person', { hasText: 'ינון' }).click();
  await page.waitForSelector('.lessons');
  ok((await page.locator('.lesson .l-who').allTextContents()).every((t) => t.includes('ינון')), 'a tutor on the summary opens that tutor\'s lessons');
  await page.click('#f-clear');

  // ── roster: from a notice, and on the settings screen ──
  await page.click('#attention summary');
  ok((await page.textContent('#attention')).includes('רותם'), 'unknown tutor notice shown');
  await page.locator('#attention li', { hasText: 'רותם' }).locator('text=הוספה למתמטיקה').click();
  await idle(`S.result.roster.math.includes('רותם')`);
  ok(!(await page.textContent('#view')).includes('רותם אינו'), 'adding the tutor to the roster clears the notice');
  await page.click('#nav a[data-route=config]');
  await page.waitForSelector('#lists .list');
  ok((await page.textContent('#lists .list')).includes('רותם'), 'settings show the roster, with the new tutor');
  await page.click('#roster-reset');
  await idle(`!S.result.roster.math.includes('רותם')`);
  ok(true, 'roster reset restores the shipped list');

  // ── a date range: a new report ──
  await page.click('#nav a[data-route=home]');
  await page.waitForSelector('.home');
  ok(await page.isVisible('#btn-results'), 'home shows step 3 and a way back to the results');
  await page.check('#use-range');
  await page.fill('#d-to', '2026-05-04');
  await page.dispatchEvent('#d-to', 'change');
  ok(await page.isEnabled('#btn-run'), 'changing the dates asks for a new report');
  await page.click('#btn-run');
  await idle(`S.result && location.hash === '#gaps'`);
  const days = await page.locator('.day-head .num').allTextContents();
  ok(days.length > 0 && days.every((d) => d === '03.05' || d === '04.05'), 'narrowed period shows only its days: ' + [...new Set(days)].join(','));
  const [dl2] = await Promise.all([page.waitForEvent('download', { timeout: 30000 }), page.click('#btn-export')]);
  await dl2.saveAs(path.join(TMP, 'narrow.xlsx'));

  // ── history: kept in the browser, survives a reload ──
  await page.click('#nav a[data-route=history]');
  await page.waitForSelector('.hist-item');
  ok(await page.locator('.hist-item').count() === 2, 'both reports are in the history');
  await page.reload();
  await page.waitForSelector('.engine.ready', { timeout: 150000 });
  ok(await page.locator('.hist-item').count() === 2, 'history survives a reload');
  await page.locator('.hist-item').last().locator('text=פתיחה').click();
  await page.waitForSelector('.lessons');
  ok(await lessons() === open && (await page.textContent('.progress')).includes('טופלו 1 '), 'a saved report opens with its lessons and its "handled" marks');
  ok(await page.isVisible('#banner') && await page.isDisabled('#btn-export'), 'a saved report is marked as such; Excel needs the files again');

  // ── a broken file ──
  await page.click('#nav a[data-route=home]');
  await page.waitForSelector('.home');
  await page.setInputFiles('#file-darush', [mem('broken.xlsx')]);
  await page.waitForSelector('#drop-darush.has');
  await page.setInputFiles('#file-yitzua', [mem('export.xlsx')]);
  await page.waitForSelector('#drop-yitzua.has');
  await page.click('#btn-run');
  await page.waitForFunction(() => !document.querySelector('#error').hidden, null, { timeout: 30000 });
  ok((await page.textContent('#error')).includes('פגום'), 'broken file gives a readable Hebrew error');
  ok(await page.isVisible('.home') && await lessons() === 0, 'no stale result is left under an error');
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
