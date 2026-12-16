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
 *
 * It also holds the checks for the screen findings of the QA report of 13.12.2026 (marked QA#n):
 * the wrong file in a slot, the headline when the schedule does not cover the period, lessons after
 * the last filled day, the two tiles, the summary note, the history of a narrowed report, the
 * message for the tutor, the roster messages, "handled" marks after a re-export, a full storage.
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

# the same export saved again (other bytes, same lessons), and one in which the first open lesson changed
from openpyxl import load_workbook, Workbook
wb = load_workbook(io.BytesIO(d)); wb.properties.title = 'saved again ' * 60; wb.save(out + '/darush_resaved.xlsx')
wb = load_workbook(io.BytesIO(d)); ws = wb.active
col = next(c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value == 'אביבית לוי')
row = max(r for r in range(1, ws.max_row + 1) if ws.cell(r, col).value is not None) + 1
ws.cell(row, col, 'זיו חדש'); wb.save(out + '/darush_changed.xlsx')

# a schedule that covers one day of a five-day export, with a column that names no branch
def book(columns, first_row, title=None, fill=None):
    wb = Workbook(); ws = wb.active
    if title: ws.title = title
    for c, (head, tutor, rows) in enumerate(columns, start=1):
        if head: ws.cell(1, c, head)
        ws.cell(2, c, tutor)
        web_api._put(ws, c, first_row, rows, default_fill=fill)
    return wb
days = ['10.05.2026', '11.05.2026', '12.05.2026', '13.05.2026', '14.05.2026']
book([(day, 'יניב כהן', [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש')]) for day in days], 5).save(out + '/cov_darush.xlsx')
book([('יום ראשון 10.05.2026', 'יניב', [('T', '16:00'), ('S', 'דני לוי'), ('S', 'נועה שמש'), ('S', 'טל אור')])],
     4, 'שבוע', 'FF00FF00').save(out + '/cov_export.xlsx')
# two spellings that may be one student or two: paired, and asked about
book([('10.05.2026', 'יניב כהן', [('T', '16:00'), ('S', 'הילי שגיא'), ('S', 'נועה שמש')])], 5).save(out + '/sim_darush.xlsx')
book([('יום ראשון 10.05.2026', 'יניב', [('T', '16:00'), ('S', 'הילה שגיא'), ('S', 'נועה שמש')])],
     4, 'שבוע', 'FF00FF00').save(out + '/sim_export.xlsx')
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
  // web/ served from disk by intercepting requests: no server process needed
  const serve = (route) => {
    const file = path.join(ROOT, 'web', decodeURIComponent(new URL(route.request().url()).pathname));
    if (!file.startsWith(path.join(ROOT, 'web')) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) return route.fulfill({ status: 404, body: '' });
    route.fulfill({ status: 200, contentType: TYPES[path.extname(file)] || 'application/octet-stream', body: fs.readFileSync(file) });
  };
  if (!NATIVE) await page.route('http://tutor-diff.test/**', serve);
  await page.goto(url);
  await page.waitForSelector('.engine.ready', { timeout: 150000 });
  ok((await page.textContent('#engine')).includes(NATIVE ? 'במחשב הזה' : 'מוכן'), 'engine is up: ' + (await page.textContent('#engine')).trim());
  const idle = (cond) => page.waitForFunction(`document.querySelector('#busy').hidden && (${cond || 'true'})`, null, { timeout: 60000 });
  const lessons = () => page.locator('.lesson').count();
  // text of an element that may not be there (a missing one is a failed check, not a crash)
  const T = async (sel) => { const l = page.locator(sel); return (await l.count()) ? ((await l.first().textContent()) || '') : ''; };
  const tap = async (sel) => { if (await page.locator(sel).count()) await page.locator(sel).first().click(); };
  const exp = JSON.parse(fs.readFileSync(path.join(TMP, 'expected.json'), 'utf8'));
  // "open" = what needs work now: not a match, and not a lesson the schedule has simply not reached yet
  const later = exp.sessions.filter((s) => s.hidden).length;
  const open = exp.sessions.filter((s) => s.status !== 'match' && !s.hidden).length;
  ok(later > 0 && exp.policy.after_schedule === 'group', `the demo has ${later} lessons after the last filled day`);
  const upload = async (darush, yitzua) => {
    await page.click('#nav a[data-route=home]');
    await page.waitForSelector('.home');
    await page.setInputFiles('#file-darush', [darush]);
    await page.waitForFunction((n) => S.files.darush && S.files.darush.name === n && !S.result, darush.name);
    if (yitzua) {
      await page.setInputFiles('#file-yitzua', [yitzua]);
      await page.waitForFunction((n) => S.files.yitzua && S.files.yitzua.name === n, yitzua.name);
    }
    await page.click('#btn-run');
  };
  ok((await T('#version')).trim().length > 0, 'QA#17 the rail says which version this is: ' + (await T('#version')).trim());

  // ── home: nothing to see before there are files ──
  ok(await page.isVisible('.home') && await page.isDisabled('#btn-run'), 'opens on the home screen, with the report button off');
  ok(await page.getAttribute('#nav a[data-route=gaps]', 'aria-disabled') === 'true', 'gaps and summary are closed until there is a report');

  // ── both files dropped at once, the schedule first and under a meaningless name ──
  const drop = (files) => page.evaluate((list) => {
    const dt = new DataTransfer();
    for (const f of list) dt.items.add(new File([Uint8Array.from(atob(f.b64), (c) => c.charCodeAt(0))], f.name));
    document.body.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true }));
  }, files.map((f) => ({ name: f.name, b64: f.buffer.toString('base64') })));
  await drop([mem('export.xlsx'), mem('darush.xlsx', DARUSH_NAME)]);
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
  // QA#14: "in one file only" and "not compared" are two different things, and two tiles
  const oneFile = exp.sessions.filter((s) => ['only_yitzua', 'only_darush'].includes(s.status)).length;
  const skipped = exp.sessions.filter((s) => s.status === 'not_compared' && !s.hidden).length;
  ok((await page.textContent('.tile.t-lesson strong')) === String(oneFile), `QA#14 the "one file only" tile counts ${oneFile} lessons, not the uncompared ones`);
  ok((await T('.tile.t-skip strong')) === String(skipped), `QA#14 a tile of its own for the ${skipped} lessons that were not compared`);
  await page.click('.tile.t-lesson');
  ok(await lessons() === oneFile, 'the "lessons in one file only" tile filters');
  await page.click('.tile.t-lesson');
  await tap('.tile.t-skip');
  ok(await lessons() === skipped, 'the "not compared" tile filters');
  await tap('.tile.t-skip');
  // QA#7/14/16: lessons after the last day filled in the schedule are one line, behind a button
  ok((await page.textContent('.head')).includes(`${open} שיעורים דורשים טיפול`), `the heading counts ${open} lessons, without the ${later} the schedule has not reached`);
  const line = await T('#later');
  ok(line.includes(String(later)) && line.includes('06.05'), 'QA#7 one line for the lessons after the last filled day: ' + line.trim().slice(0, 90));
  ok(!(await page.locator('.day-head .num').allTextContents()).includes('07.05'), 'and they are not drawn as cards');
  await tap('#later-toggle');
  ok(await lessons() === open + later && (await page.locator('.day-head .num').allTextContents()).includes('07.05'), 'the button shows them');
  ok((await page.textContent('#nav-badge')) === String(open), 'showing them does not change the count of open lessons');
  await tap('#later-toggle');
  ok(await lessons() === open, 'and hides them again');
  // QA#3: a cancelled lesson says so; an empty column on a past date asks, it does not order
  ok((await T('.lesson[data-id="2026-05-06|סיגל|15:00"]')).includes('בוטל'), 'QA#3 the cancelled lesson is explained as cancelled');
  const empty = await T('.lesson[data-id="2026-05-04|סיגל|15:00"]');
  ok(empty.includes('אם השיעור התקיים') && !empty.includes('יש למלא את השיבוץ.'), 'QA#3 an empty column on a past date: ask the tutor, not "fill the schedule"');
  await page.click('.tile.t-attend');
  ok(await lessons() === exp.sessions.filter((s) => s.students.some((st) => /לסמן/.test(st.gap || ''))).length, 'the attendance tile filters');
  await page.click('.tile.t-attend');
  await page.locator('#f-q').pressSequentially('ינון');
  const who = await page.locator('.lesson .l-who').allTextContents();
  ok(who.length > 0 && who.every((t) => t.includes('ינון')), 'search narrows to one tutor');
  ok(await page.evaluate(() => document.activeElement.id === 'f-q'), 'search keeps the focus while typing');
  await page.click('#f-clear');
  await page.check('#f-ok');
  ok(await lessons() === exp.sessions.length - later, '"matched lessons too" shows every lesson of both files that was compared');
  const named = await T('.lesson[data-id="2026-05-06|אביבית|15:00"]');
  ok(named.includes('הותאם לפי שמות התלמידים'), 'QA#4 a lesson matched by its students says the time is missing in the schedule');
  const shared = await T('.lesson[data-id="2026-05-05|אדיר|14:00"]');
  ok(shared.includes('עמודה משותפת') && shared.includes('אלעד'), 'QA#2 a lesson from a shared column says who it is shared with');
  await page.uncheck('#f-ok');

  // ── message for the tutor ──
  await page.selectOption('#f-tutor', 'יניב כהן');
  ok((await page.locator('.lesson .l-who').allTextContents()).every((t) => t === 'יניב כהן'), 'picking a tutor shows only that tutor');
  await page.click('#btn-msg');
  const msg = await page.inputValue('#msg-text');
  ok(msg.includes('היי יניב') && msg.includes('לא סומנה נוכחות'), 'tutor message lists the unmarked attendance');
  ok(!msg.split('\n').some((l) => l.startsWith('•') && l.includes('07.05')), 'QA#16 no line about a date the schedule has not reached yet');
  // the same text can be handed to WhatsApp (the user picks the contact there)
  await page.evaluate(() => { window.__opened = []; window.open = (u, t, f) => { window.__opened.push([u, t, f]); return null; }; });
  await tap('#msg-wa');
  const wa = (await page.evaluate(() => window.__opened))[0] || [];
  ok(String(wa[0]).startsWith('https://wa.me/?text=') && decodeURIComponent(String(wa[0]).split('text=')[1] || '') === msg,
     'tutor message: the WhatsApp button opens WhatsApp with exactly the message shown');
  ok(wa[1] === '_blank' && String(wa[2]).includes('noopener'), 'tutor message: WhatsApp opens in a new tab, detached from this page');
  // …including a text the user edited in the box
  await page.fill('#msg-text', msg + '\nתודה!');
  await tap('#msg-wa');
  ok(decodeURIComponent(String((await page.evaluate(() => window.__opened))[1][0]).split('text=')[1]) === msg + '\nתודה!', 'tutor message: an edited text is what gets sent');
  if (!(await page.isVisible('#dlg-msg'))) await page.click('#btn-msg');
  await page.click('#dlg-msg [data-close]');
  await page.selectOption('#f-tutor', 'סיגל אור');
  await page.click('#btn-msg');
  const msg2 = await page.inputValue('#msg-text');
  ok(msg2.includes('04.05') && msg2.includes('אם התקיים'), 'QA#16 an empty column is a question to the tutor');
  ok(!msg2.includes('06.05'), 'QA#16 a lesson the tutor cancelled in the schedule is not asked about again');
  await page.click('#dlg-msg [data-close]');
  await page.selectOption('#f-tutor', 'אביבית לוי');
  await tap('#btn-msg');
  ok((await page.inputValue('#msg-text')).includes('חסרה שעה'), 'QA#16 names without a time: the tutor is asked to add the time');
  if (await page.isVisible('#dlg-msg')) await page.click('#dlg-msg [data-close]');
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
  const note = await page.textContent('.ok-note');
  ok(note.includes('מתאזן'), 'summary: the ledger says it balances');
  // QA#13: "every lesson was checked" is not true while some were not compared
  const nc = exp.sessions.filter((s) => s.status === 'not_compared').length;
  ok(await page.locator('.ok-note.warn').count() === 1 && !note.includes('כל שיעור משני הקבצים נבדק'), 'QA#13 the note is a warning, not a green "everything was checked"');
  ok(note.includes(`${nc} שיעורים לא הושוו`) && note.includes(`${later} בתאריכים שהשיבוץ עוד לא מכסה`), 'QA#13 and says how many were not compared and why: ' + note.trim().slice(0, 110));
  ok((await page.locator('.fig', { hasText: 'דורשים טיפול' }).locator('strong').textContent()) === String(open), 'summary counts the open lessons like the gaps screen');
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
  // low: the roster screen says what it did instead of swallowing it
  const rosterMsg = async (key, value) => {
    await page.fill('#add-' + key, value);
    await page.press('#add-' + key, 'Enter');
    return (await T('#roster-msg')).trim();
  };
  ok((await rosterMsg('math', 'יניב')).includes('כבר ברשימה'), 'roster: a name that is already there is answered');
  ok((await rosterMsg('eng', 'נועה בדיקה')).includes('שם פרטי'), 'roster: a full name is explained (the list is by first name)');
  ok((await rosterMsg('math', '<b>x</b>')).includes('אותיות'), 'roster: a name that is not letters is refused with a reason');
  ok(!(await page.textContent('#lists')).includes('<b>'), 'and is not added');
  const moved = await rosterMsg('former', 'אדיר');
  ok(moved.includes('אדיר') && moved.includes('מתמטיקה'), 'roster: moving a tutor to "left" says it was taken out of the subject');
  await page.click('#roster-reset');
  await idle(`!S.result.roster.math.includes('רותם') && S.result.roster.math.includes('אדיר')`);
  ok(true, 'roster reset restores the shipped list');

  // ── low: "handled" marks belong to the lesson, not to the bytes of the files ──
  await upload(mem('darush_resaved.xlsx', DARUSH_NAME));
  await idle(`S.result && location.hash === '#gaps'`);
  ok((await page.textContent('.progress')).includes('טופלו 1 '), 'the same export saved again keeps the "handled" mark');
  await upload(mem('darush_changed.xlsx', DARUSH_NAME));
  await idle(`S.result && location.hash === '#gaps'`);
  ok((await page.textContent('.progress')).includes('טופלו 0 '), 'a handled lesson whose gaps changed is open again');
  await upload(mem('darush.xlsx', DARUSH_NAME));
  await idle(`S.result && location.hash === '#gaps'`);
  ok((await page.textContent('.progress')).includes('טופלו 1 '), 'and the mark is back with the lesson as it was');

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
  const narrow = exp.sessions.filter((s) => s.date <= '2026-05-04');
  const narrowOpen = narrow.filter((s) => s.status !== 'match' && !s.hidden).length;
  const gapsOf = (list, types) => list.reduce((n, s) => n + s.students.filter((st) => types.includes(st.gap)).length, 0);
  ok(await lessons() === narrowOpen, `the narrowed report has ${narrowOpen} open lessons`);
  ok(await page.locator('#later').count() === 0, 'no "after the schedule" line when none of those lessons is in the range');
  const [dl2] = await Promise.all([page.waitForEvent('download', { timeout: 30000 }), page.click('#btn-export')]);
  await dl2.saveAs(path.join(TMP, 'narrow.xlsx'));

  // ── history: kept in the browser, survives a reload ──
  await page.click('#nav a[data-route=history]');
  await page.waitForSelector('.hist-item');
  ok(await page.locator('.hist-item').count() === 2, 'both reports are in the history');
  // QA#12: the entry of a narrowed report carries the numbers that were on the screen, not the whole file's
  const nums = (await page.locator('.hist-item').first().locator('.nums').textContent()).replace(/\s+/g, ' ');
  ok((await page.locator('.hist-item').first().textContent()).includes('03.05.2026 עד 04.05.2026'), 'QA#12 the newest entry is the narrowed report');
  ok(nums.includes(`${narrowOpen} שיעורים לטיפול`) && nums.includes(`${gapsOf(narrow, ['להוסיף', 'לא מתעדכן'])} להוסיף`)
    && nums.includes(`${gapsOf(narrow, ['להסיר'])} להסיר`), 'QA#12 with the numbers of the narrowed period: ' + nums.trim());
  const fullNums = (await page.locator('.hist-item').last().locator('.nums').textContent()).replace(/\s+/g, ' ');
  ok(fullNums.includes(`${open} שיעורים לטיפול`) && fullNums.includes(`${gapsOf(exp.sessions, ['להסיר'])} להסיר`), 'QA#12 and the full report with its own: ' + fullNums.trim());
  await page.reload();
  await page.waitForSelector('.engine.ready', { timeout: 150000 });
  ok(await page.locator('.hist-item').count() === 2, 'history survives a reload');
  await page.locator('.hist-item').first().locator('text=פתיחה').click();
  await page.waitForSelector('.lessons');
  const histDays = await page.locator('.day-head .num').allTextContents();
  ok(await lessons() === narrowOpen && histDays.every((d) => d === '03.05' || d === '04.05'), 'QA#12 the narrowed report opens narrowed: ' + [...new Set(histDays)].join(','));
  await page.click('#nav a[data-route=history]');
  await page.locator('.hist-item').last().locator('text=פתיחה').click();
  await page.waitForSelector('.lessons');
  ok(await lessons() === open && (await page.textContent('.progress')).includes('טופלו 1 '), 'a saved report opens with its lessons and its "handled" marks');
  ok(await page.isVisible('#banner') && await page.isDisabled('#btn-export'), 'a saved report is marked as such; Excel needs the files again');

  // ── QA#1, QA#8: the wrong file in a slot is refused, in words that name the mistake ──
  await upload(mem('full.xlsx', 'דוח_פערים_03.05-07.05.xlsx'), mem('export.xlsx'));
  await page.waitForFunction(() => !document.querySelector('#error').hidden, null, { timeout: 30000 });
  ok((await page.textContent('#error')).includes('דוח פערים'), 'QA#1 an old gap report instead of the system export is refused: ' + (await page.textContent('#error')).slice(0, 60));
  ok(await page.isVisible('.home') && await page.evaluate(() => !S.result), 'QA#1 and no report is shown');
  await drop([mem('export.xlsx', 'a.xlsx'), mem('export.xlsx', 'b.xlsx')]);       // the same schedule twice, dropped together
  await page.waitForFunction(() => S.files.darush && S.files.yitzua && /^[ab]\.xlsx$/.test(S.files.darush.name) && /^[ab]\.xlsx$/.test(S.files.yitzua.name));
  await page.click('#btn-run');
  await page.waitForFunction(() => document.querySelector('#error').textContent.includes('קבצי שיבוץ'), null, { timeout: 30000 });
  ok(true, 'QA#8 two schedule files: "' + (await page.textContent('#error')).slice(0, 70) + '"');

  // ── QA#7: a schedule that covers a small part of the period opens with a headline ──
  await upload(mem('cov_darush.xlsx'), mem('cov_export.xlsx'));
  await idle(`S.result && location.hash === '#gaps'`);
  const headline = await T('.headline');
  ok(headline.includes('מכסה רק חלק') && headline.includes('4 מתוך 5'), 'QA#7 headline: ' + headline.trim().slice(0, 80));
  ok(await lessons() === 1 && (await T('#later')).includes('4'), 'QA#7 one open lesson; the four the schedule has not reached are one line');
  await page.click('#nav a[data-route=summary]');
  await page.waitForSelector('.ledger-figs');
  ok((await T('.headline')).includes('מכסה רק חלק'), 'QA#7 the headline is on the summary too');
  ok((await page.textContent('#view')).includes('ללא סניף'), 'low: gaps of a lesson with no branch are a "no branch" row, not missing from the chart');

  // ── low: a full browser storage is said, not swallowed ──
  await page.evaluate(() => {
    let chunk = 'x'.repeat(1024 * 1024), i = 0;
    try { for (;;) localStorage.setItem('td:test-fill:' + i++, chunk); } catch (_) {}
    try { for (chunk = 'x'.repeat(1024); ; ) localStorage.setItem('td:test-fill:' + i++, chunk); } catch (_) {}
  });
  const before = await page.evaluate(() => (JSON.parse(localStorage.getItem('td:history')) || []).length);
  await upload(mem('darush.xlsx', 'תוכנית-כיתה-2026-05-03-to-2026-05-07 (2).xlsx'), mem('export.xlsx'));
  await idle(`S.result && location.hash === '#gaps'`);
  ok(await lessons() === open, 'with the storage full the report is still produced');
  ok((await page.textContent('#toast')).includes('היסטוריה'), 'and the page says the history could not keep it: ' + (await page.textContent('#toast')).trim());
  ok(await page.evaluate(() => (JSON.parse(localStorage.getItem('td:history')) || []).length) <= before + 1, 'the history is not corrupted');
  await page.evaluate(() => { for (const k of Object.keys(localStorage)) if (k.startsWith('td:test-fill:')) localStorage.removeItem(k); });

  // ══ deep review ══
  // ── H2: the dates of a saved report do not narrow the next comparison ──
  await page.click('#nav a[data-route=history]');
  await page.locator('.hist-item').first().locator('text=פתיחה').click();          // the narrowed one: 03–04.05
  await page.waitForSelector('.lessons');
  await upload(mem('darush.xlsx', DARUSH_NAME), mem('export.xlsx'));
  await idle(`S.result && location.hash === '#gaps'`);
  ok(await page.evaluate(() => !S.useRange) && await lessons() === open, 'H2 new files after a saved narrowed report are compared in full, not in its dates');

  // ── H5: the tiles and the progress count what the filters leave ──
  const someTutor = exp.sessions.find((s) => s.status === 'gaps').tutor;
  const mine = exp.sessions.filter((s) => s.tutor === someTutor);
  const mineOpen = mine.filter((s) => s.status !== 'match' && !s.hidden).length;
  await page.selectOption('#f-tutor', someTutor);
  ok((await T('#tile-add strong')) === String(gapsOf(mine, ['להוסיף', 'לא מתעדכן'])) && (await T('#tile-remove strong')) === String(gapsOf(mine, ['להסיר'])),
    `H5 with one tutor chosen the tiles count that tutor's gaps (${gapsOf(mine, ['להוסיף', 'לא מתעדכן'])} to add, ${gapsOf(mine, ['להסיר'])} to remove)`);
  ok((await T('.progress')).replace(/\s+/g, ' ').includes(`מתוך ${mineOpen}`) && (await T('#scope-note')).includes(String(open)), 'H5 the progress is of the filter, and a line says out of how many');
  await page.click('#f-clear');
  // ── M1: a search keeps what was typed, spaces included ──
  const twoWords = gapStudents.find((n) => n.includes(' '));
  await page.click('#f-q');
  await page.keyboard.type(twoWords, { delay: 5 });
  ok((await page.inputValue('#f-q')) === twoWords && await lessons() > 0, 'M1 a full name with a space can be typed into the search: ' + (await page.inputValue('#f-q')));
  await page.click('#f-clear');
  // ── M9: an opened list stays open when a lesson is marked ──
  const firstCard = page.locator('article.lesson').first();
  if (await firstCard.locator('details').count()) {
    await firstCard.locator('summary').first().click();
    await firstCard.locator('button:has-text("סמן כטופל"), button:has-text("טופל ✓")').first().click();
    ok(await page.locator('article.lesson').first().locator('details').first().evaluate((d) => d.open), 'M9 the list opened in a card is still open after the card was marked');
    await page.locator('article.lesson').first().locator('button:has-text("סמן כטופל"), button:has-text("טופל ✓")').first().click();   // and back
  }
  // ── M5: nothing runs off the side of a phone screen ──
  await page.setViewportSize({ width: 390, height: 800 });
  await page.check('#f-ok');
  ok(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), 'M5 at phone width the gaps screen does not scroll sideways');
  await page.uncheck('#f-ok');
  await page.setViewportSize({ width: 1360, height: 900 });

  // ── H6: the Excel is of the report on this screen, whatever the engine did since ──
  await page.evaluate(() => call('demo_json', '2026-05-03', '2026-05-03'));       // another tab of the local app made a report
  const [dl3] = await Promise.all([page.waitForEvent('download', { timeout: 30000 }), page.click('#btn-export')]);
  await dl3.saveAs(path.join(TMP, 'stale.xlsx'));

  // ── H1: a date range with no lesson in it is refused, not reported as "no gaps" ──
  await page.click('#nav a[data-route=home]');
  await page.waitForSelector('.home');
  await page.check('#use-range');
  // ── M2: the date field is not replaced while it is typed into ──
  await page.evaluate(() => { document.querySelector('#d-from').mark = 1; });
  await page.fill('#d-from', '2030-01-01');
  await page.dispatchEvent('#d-from', 'change');
  ok(await page.evaluate(() => document.querySelector('#d-from').mark === 1 && S.from === '2030-01-01' && !S.result), 'M2 a typed date is taken without redrawing the field under the fingers');
  await page.fill('#d-to', '2030-01-05');
  await page.dispatchEvent('#d-to', 'change');
  await page.click('#btn-run');
  await page.waitForFunction(() => !document.querySelector('#error').hidden, null, { timeout: 30000 });
  ok((await page.textContent('#error')).includes('אין אף שיעור') && (await page.textContent('#error')).includes('03.05.2026'), 'H1 an empty date range is refused: ' + (await page.textContent('#error')).slice(0, 90));
  ok(await page.isVisible('.home') && await page.evaluate(() => !S.result), 'H1 and no "no gaps" report is shown');
  await page.click('#nav a[data-route=config]');
  await page.waitForFunction(() => S.route === 'config');
  ok(await page.isHidden('#error'), 'M11 the error does not follow to another screen');
  await page.click('#nav a[data-route=home]');
  await page.waitForSelector('.home');
  await page.uncheck('#use-range');

  // ── M8: files that were not taken are named ──
  await drop([mem('darush.xlsx', DARUSH_NAME), mem('export.xlsx'), { name: 'notes.txt', mimeType: 'text/plain', buffer: Buffer.from('x') }]);
  await page.waitForFunction(() => !document.querySelector('#toast').hidden && document.querySelector('#toast').textContent.includes('notes.txt'), null, { timeout: 30000 });
  ok(await page.evaluate(() => S.files.darush && S.files.yitzua && true), 'M8 a file that is not xlsx is said by name, and the two xlsx files are taken');
  await drop([{ name: 'old.xls', mimeType: 'application/vnd.ms-excel', buffer: Buffer.from('x') }]);
  ok((await page.textContent('#error')).includes('xls'), 'M8 an old xls file gets its own explanation');

  // ── H4: names paired by a similar spelling are asked about, once ──
  await upload(mem('sim_darush.xlsx'), mem('sim_export.xlsx'));
  await idle(`S.result && location.hash === '#gaps'`);
  const sim = await T('#similar');
  ok(sim.includes('הילה שגיא') && sim.includes('הילי שגיא'), 'H4 a panel names the two spellings that were paired');
  ok(!(await T('#empty')).includes('זהים'), 'H4 lessons paired by a similar spelling are not called identical: ' + (await T('#empty')).trim().slice(0, 60));
  await page.locator('#similar button:has-text("הצגת השיעורים")').click();
  ok(await lessons() === 1 && (await page.textContent('article.lesson')).includes('איות דומה'), 'H4 its lesson can be opened from the panel, and says why');
  await page.locator('#similar button:has-text("אותו תלמיד")').click();
  ok(await page.locator('#similar').count() === 0, 'H4 "the same student" settles it');
  await page.reload();
  await page.waitForSelector('.engine.ready', { timeout: 150000 });
  // ── L14: after a reload the last report is one press away ──
  ok((await T('#last-report')).includes('10.05'), 'L14 the home screen offers the last report after a reload');
  await page.click('#btn-last');
  await page.waitForSelector('#view .head');
  ok(await page.locator('#similar').count() === 0, 'H4 and the answer is remembered in this browser');
  // ── M4: the settings screen shows the roster in force, not the one frozen in a saved report ──
  await page.evaluate(() => { S.result = { ...S.result, roster: { math: ['זזז'], eng: [], former: {} } }; });
  await page.click('#nav a[data-route=config]');
  await page.waitForSelector('#view .head');
  ok(!(await page.textContent('#view')).includes('זזז') && (await page.textContent('#view')).includes('יניב'), 'M4 settings show the roster the engine uses now');
  // ── M10: deleting from the history takes two presses ──
  await page.click('#nav a[data-route=history]');
  await page.waitForSelector('.hist-item');
  const kept = await page.locator('.hist-item').count();
  await page.locator('.hist-item').first().locator('[data-del]').click();
  ok(await page.locator('.hist-item').count() === kept && (await page.locator('.hist-item').first().locator('[data-del]').textContent()).includes('שוב'), 'M10 one press on "delete" only asks');
  await page.locator('.hist-item').first().locator('[data-del]').click();
  ok(await page.locator('.hist-item').count() === kept - 1, 'M10 the second press deletes');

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

  // ── the engine does not start: the screen says at which step and why, and a retry works ──
  if (!NATIVE && fs.existsSync(path.join(ROOT, 'web', 'py', 'pyodide.js'))) {
    const p2 = await browser.newPage();
    let blocked = true;
    const asked = [];
    await p2.route('http://tutor-diff.test/**', (route) => {
      const where = new URL(route.request().url()).pathname;
      asked.push(where);
      return blocked && where.startsWith('/py/') ? route.fulfill({ status: 404, body: '' }) : serve(route);
    });
    await p2.route('https://cdn.jsdelivr.net/**', (route) => route.abort());          // a network that blocks the CDN
    await p2.goto(url);
    await p2.waitForSelector('.engine.error', { timeout: 60000 });
    const said = await p2.textContent('#error');
    ok(said.includes('cdn.jsdelivr.net') && said.includes('שלב') && said.includes('חלון פרטי'), 'a blocked download is named on the screen: ' + said.trim().slice(0, 150));
    blocked = false;
    asked.length = 0;
    await p2.click('#engine-retry');
    await p2.waitForSelector('.engine.ready', { timeout: 150000 });
    ok(await p2.isHidden('#error'), '"try again" starts the engine once the download gets through');
    ok(asked.includes('/py/pyodide.asm.wasm') && asked.includes('/engine.json'), 'the runtime comes from the site itself, not from another server');
    await p2.close();
  }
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
print(cells(tmp + '/full.xlsx') == cells(io.BytesIO(full)), cells(tmp + '/narrow.xlsx') == cells(io.BytesIO(narrow)),
      cells(tmp + '/stale.xlsx') == cells(io.BytesIO(full)))
`, TMP, DARUSH_NAME).trim();
  ok(same.startsWith('True True'), 'downloaded Excel (full and narrowed) is cell-for-cell the native report');
  ok(same.endsWith(' True'), 'H6 after the engine made another report, the Excel is still the report on the screen');
  ok(errors.length === 0, 'no script errors on the page' + (errors.length ? ': ' + errors[0] : ''));

  fs.rmSync(TMP, { recursive: true, force: true });
  console.log(fails ? `${fails} FAILED` : 'ALL PASSED');
  process.exit(fails ? 1 : 0);
})().catch((e) => { console.error('CRASH', e); process.exit(1); });
