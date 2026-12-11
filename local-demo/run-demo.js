#!/usr/bin/env node
/**
 * Local working sample: loads the real ../apps-script/Code.gs into a simulated Google Sheets
 * environment, walks through all 8 assignment test cases on a controlled clock, verifies the
 * results, and writes an HTML walkthrough (output/index.html) plus a snapshot per step.
 *
 *   npm run demo            → run + verify + HTML report
 *   npm run screenshots     → same, plus PNG screenshots into ../screenshots (needs Playwright)
 */
'use strict';
process.env.TZ = 'Asia/Kolkata';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { createServices } = require('./gas-mock');
const { page, emailPage, fmtDate, CSS, esc } = require('./render');

const ROOT = __dirname;
const OUT = path.join(ROOT, 'output');
const SHOTS = path.join(ROOT, '..', 'screenshots');
const WANT_SHOTS = process.argv.includes('--screenshots');
fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT, { recursive: true });

// ── controlled clock: the script's "new Date()" reads this ──
let NOW = new Date('2026-12-10T09:00:00+05:30').getTime(); // Thursday
const clock = { now: () => NOW };
const setClock = iso => { NOW = new Date(iso).getTime(); };
const clockStr = () => { const d = new Date(NOW); return ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][d.getDay()] + ' ' + fmtDate(d, true); };
class FakeDate extends Date {
  constructor(...a) { if (a.length === 0) super(NOW); else super(...a); }
  static now() { return NOW; }
}

// ── load Code.gs ──
const logLines = [];
const log = m => { logLines.push(m); console.log('   ' + m); };
const svc = createServices(clock, log);
const ctx = Object.assign({ console, Date: FakeDate, Math, JSON, Object, Array, String, Number, Boolean, RegExp, Error, isNaN, encodeURIComponent }, svc.globals);
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(ROOT, '..', 'apps-script', 'Code.gs'), 'utf8'), ctx, { filename: 'Code.gs' });
const ss = svc.ss;
const sh = n => ss.getSheetByName(n);

// ── helpers that mimic a person using the sheet ──
function userEdit(sheetName, row, col, value) {
  const rg = sh(sheetName).getRange(row, col);
  rg.setValue(value);
  ctx.handleEdit({ range: rg, value });
}
function lastToast() { return ss.toasts[ss.toasts.length - 1] || ''; }
function findRow(sheetName, id, from = 1) {
  const s = sh(sheetName);
  for (let r = from; r <= s.getLastRow(); r++) if (s.getRange(r, 1).getValue() === id) return r;
  throw new Error(id + ' not found in ' + sheetName);
}
function selectEmployee(name) { userEdit('My_Tasks', 2, 2, name); }
function employeeComplete(emp, cycleId, proof) {
  selectEmployee(emp);
  const r = findRow('My_Tasks', cycleId, 6);
  sh('My_Tasks').getRange(r, 7).setValue(proof); // typing into column G (no trigger needed)
  userEdit('My_Tasks', r, 8, true);              // ticking "Mark Done"
  return lastToast();
}
function managerAck(cycleId, action) {
  const start = Number(svc.props.MGR_LIST_START);
  const r = findRow('Manager_View', cycleId, start);
  userEdit('Manager_View', r, 8, action);
  userEdit('Manager_View', r, 7, true);
  return lastToast();
}
function submitDailyForm(emp, task, text, email) {
  const answers = { 'Your name': emp, 'Task': task, 'Paste the update you posted in the WhatsApp group': text };
  ctx.handleDailyForm({ response: {
    getItemResponses: () => Object.keys(answers).map(k => ({ getItem: () => ({ getTitle: () => k }), getResponse: () => answers[k] })),
    getRespondentEmail: () => email
  } });
}
function cycle(id) {
  const s = sh('Cycles'); const H = s.getRange(1, 1, 1, 23).getValues()[0];
  const r = findRow('Cycles', id, 2); const v = s.getRange(r, 1, 1, 23).getValues()[0];
  const o = {}; H.forEach((h, i) => { o[h] = v[i]; }); return o;
}
const countRows = n => sh(n).getLastRow() - 1;

// ── report & checks ──
const steps = [];
let current = null;
const checks = [];
function step(test, title, text) { current = { test, title, text, clock: clockStr(), logs: [], snaps: [] }; steps.push(current); console.log('\n▶ ' + test + ' — ' + title + '  [' + current.clock + ']'); logLines.length = 0; }
function note(m) { log(m); current.logs.push(m); }
function check(desc, ok) { checks.push({ test: current.test, desc, ok: !!ok }); current.logs.push((ok ? '✅ ' : '❌ ') + desc); console.log('   ' + (ok ? '✅' : '❌') + ' ' + desc); }
let snapNo = 0;
function snap(name, sheetName, opts = {}) {
  snapNo++;
  const file = p2(snapNo) + '-' + name + '.html';
  fs.writeFileSync(path.join(OUT, file), page(ss, sheetName, clockStr(), opts));
  current.snaps.push({ file, caption: opts.caption || sheetName, width: opts.width || 1500 });
}
function snapMail(name, mail, caption) {
  snapNo++;
  const file = p2(snapNo) + '-' + name + '.html';
  fs.writeFileSync(path.join(OUT, file), emailPage(mail, clockStr()));
  current.snaps.push({ file, caption, width: 1150 });
}
const p2 = n => String(n).padStart(2, '0');
const mails = () => svc.mailbox.length;

// ════════════════════════ ROBUSTNESS (regression) ════════════════════════
function freshContext(opts) {
  const s = createServices(clock, () => { }, opts);
  const c = Object.assign({ console, Date: FakeDate, Math, JSON, Object, Array, String, Number, Boolean, RegExp, Error, isNaN, encodeURIComponent }, s.globals);
  vm.createContext(c);
  vm.runInContext(fs.readFileSync(path.join(ROOT, '..', 'apps-script', 'Code.gs'), 'utf8'), c, { filename: 'Code.gs' });
  return { s, c };
}
step('Robustness', 'Functions run before setup(), and standalone Apps Script projects',
  'Regression for "TypeError: Cannot read properties of null (reading \'getRange\')": running checkAndEscalate / refreshViews / simAdvance before setup() must build the sheet automatically. A standalone project (created at script.google.com rather than from the sheet) must create and remember its own spreadsheet.');
for (const fn of ['checkAndEscalate', 'refreshViews', 'simAdvance6h']) {
  const { s, c } = freshContext();
  let err = null; try { c[fn](); } catch (e) { err = e.message; }
  check(fn + '() before setup() runs without error and builds all 10 tabs', !err && s.ss.getSheets().filter(x => x.name !== 'Sheet1').length === 10);
}
{
  const { s, c } = freshContext({ standalone: true });
  let err = null; try { c.setup(); } catch (e) { err = e.message; }
  check('Standalone project: setup() creates its own spreadsheet', !err && s.ss.created && s.props.SS_ID);
  check('Standalone project: onOpen trigger installed for the menu', s.triggers.some(t => t.getHandlerFunction() === 'onOpen'));
  err = null; try { c.checkAndEscalate(); } catch (e) { err = e.message; }
  check('Standalone project: hourly check works after setup', !err);
}

// ════════════════════════ SCENARIO ════════════════════════
step('Setup', 'Run setup() on a blank sheet',
  'setup() builds every tab, loads the demo tasks (dates relative to "today"), installs the hourly check + edit triggers and generates the first cycles. The 15-day (T003) and 30-day (T004) tasks are deliberately already past due.');
ctx.setup();
// point emails at readable demo addresses
ctx.setCfg_('Manager Email', 'ops.manager@allo-demo.in');
ctx.setCfg_('Leadership Emails', 'founder@allo-demo.in, coo@allo-demo.in');
note('Triggers installed: ' + svc.triggers.map(t => t.getHandlerFunction() + ' (' + t.kind + ')').join(', '));
check('10 tabs created', ss.getSheets().length === 10);
check('Hourly + onEdit triggers installed', svc.triggers.length === 2);
check('Every task has an open/scheduled cycle', countRows('Cycles') >= 5);
snap('task-master', 'Task_Master', { caption: 'Task_Master – recurring task definitions with per-task SLA hours (last 3 columns auto-filled)', cols: 15, width: 1900 });
snap('cycles-initial', 'Cycles', { caption: 'Cycles – system register, one row per task cycle (unique Cycle ID)', cols: 23, width: 2600 });

setClock('2026-12-10T10:00:00+05:30');
step('Test 1 + 2', 'Recurring cycle & single-point completion (7-day task)',
  'Employee B opens My_Tasks, types the portal Ticket ID in column G and ticks Mark Done. That one tick is the only update: the cycle closes, the next 7-day cycle is created, the logs and the manager view update.');
selectEmployee('Employee B');
snap('my-tasks-employee-b-before', 'My_Tasks', { caption: 'My_Tasks (Employee B) before – T002-C001 is open', width: 1550 });
const logBefore = countRows('Completion_Log');
let t = employeeComplete('Employee B', 'T002-C001', 'TKT-1001');
note('Toast: ' + t);
const c1 = cycle('T002-C001'), c2 = cycle('T002-C002');
check('T002-C001 closed as Completed with Ticket ID TKT-1001', c1.Status === 'Completed' && c1['Ticket ID / Proof'] === 'TKT-1001');
check('Completed By / Completed At recorded', c1['Completed By'] && c1['Completed At']);
check('Next cycle T002-C002 created automatically, due 7 days later', c2 && Math.round((c2['Due Date'] - c1['Due Date']) / 864e5) === 7);
check('Exactly one Completion_Log row added', countRows('Completion_Log') === logBefore + 1);
check('Task_Master "Current Cycle" moved to C002', String(sh('Task_Master').getRange(3, 13).getValue()).startsWith('T002-C002'));
snap('my-tasks-employee-b-after', 'My_Tasks', { caption: 'After one tick: C001 done (green), C002 already scheduled as the next cycle', toast: t, width: 1550 });
t = employeeComplete('Employee B', 'T002-C001', 'TKT-1001');
note('Second tick attempt on the same cycle → "' + t + '"');
check('Re-ticking the same task gives no second completion', countRows('Completion_Log') === logBefore + 1);
t = employeeComplete('Employee C', 'T003-C001', 'TKT-1001');
note('Employee C tries to reuse TKT-1001 → "' + t + '"');
check('Re-used Ticket ID rejected', /already used/.test(t) && cycle('T003-C001').Status === 'Overdue');
snap('my-tasks-duplicate-ticket-rejected', 'My_Tasks', { caption: 'Validation: a Ticket ID already used on another cycle is rejected, the tick is undone', toast: t, width: 1550 });

setClock('2026-12-10T10:40:00+05:30');
step('Test 3a', 'Daily task – "post, then paste" from My_Tasks',
  'Employee A posts the daily operations update in the WhatsApp group, then pastes the same text into column G and ticks Mark Done before the 11:00 cut-off.');
t = employeeComplete('Employee A', 'T001-C001', 'Ops update 10-Dec: 42 orders dispatched, 3 pending QC, no escalations.');
note('Toast: ' + t);
check('Daily cycle closed on time with the WhatsApp text as proof', cycle('T001-C001').Status === 'Completed');
check('Tomorrow\'s daily cycle (T001-C002) is already tracked', cycle('T001-C002').Status === 'Scheduled');
snap('my-tasks-employee-a-daily', 'My_Tasks', { caption: 'Daily task closed with the pasted WhatsApp update; tomorrow\'s cycle shown as Upcoming', toast: t, width: 1550 });

setClock('2026-12-10T12:00:00+05:30');
step('Test 4', 'Same-day manager alert (hourly trigger)',
  'At the 12:00 hourly run, T003 (15-day) and T004 (30-day) are past their deadline + 30-min grace. The manager receives ONE digest email the same day, with the employees on cc.');
let m0 = mails();
ctx.checkAndEscalate();
note('Run result: ' + lastToast());
check('Exactly one manager email sent', mails() === m0 + 1);
check('Alert covers T003-C001 and T004-C001', /T003-C001/.test(svc.mailbox.at(-1).htmlBody) && /T004-C001/.test(svc.mailbox.at(-1).htmlBody));
check('"Manager Alert Sent" stamped in Cycles', cycle('T003-C001')['Manager Alert Sent'] && cycle('T004-C001')['Manager Alert Sent']);
snapMail('email-manager-alert', svc.mailbox.at(-1), 'Same-day pending alert received by the manager');
snap('manager-view-after-alert', 'Manager_View', { caption: 'Manager_View – team summary + open items awaiting acknowledgement', width: 1750 });

setClock('2026-12-10T12:30:00+05:30');
step('Test 8a', 'Re-run the automation – no duplicate emails or cycles',
  'The check is run three more times (as the hourly trigger would). Nothing new should be created or sent.');
m0 = mails(); const cyc0 = countRows('Cycles');
ctx.checkAndEscalate(); ctx.checkAndEscalate(); ctx.checkAndEscalate();
check('No additional emails after 3 re-runs', mails() === m0);
check('No duplicate cycles after 3 re-runs', countRows('Cycles') === cyc0);
snap('run-log', 'Run_Log', { caption: 'Run_Log – repeat runs show 0 new cycles / 0 alerts / 0 escalations', cols: 6, width: 1200 });

setClock('2026-12-10T15:00:00+05:30');
step('Test 5', 'Manager action & acknowledgement',
  'The manager speaks to Employee C, picks "Action taken" and ticks Acknowledge for T003 in Manager_View. Employee C then completes the task. The manager does NOT act on T004.');
t = managerAck('T003-C001', 'Followed up – employee completing');
note('Toast: ' + t);
check('Ack = Yes with Ack By / Ack At / Action recorded', cycle('T003-C001')['Manager Ack'] === 'Yes' && cycle('T003-C001')['Ack At'] && cycle('T003-C001')['Manager Action']);
snap('manager-view-acknowledged', 'Manager_View', { caption: 'Manager acknowledged T003 (tick + action); T004 still awaiting acknowledgement', toast: t, width: 1750 });
setClock('2026-12-10T16:00:00+05:30');
t = employeeComplete('Employee C', 'T003-C001', 'TKT-2001');
note('Employee C completes T003 → ' + t);
check('System knows the task was subsequently completed (Completed Late)', cycle('T003-C001').Status === 'Completed Late');
snap('manager-view-outcome', 'Manager_View', { caption: 'Alert history shows the manager ack AND the task outcome (Completed Late)', width: 1750 });

setClock('2026-12-11T05:00:00+05:30');
step('Test 6 + 7', 'Leadership escalation (manager did not acknowledge within 16 h)',
  'T004 was alerted at 12:00 Thursday; the manager acknowledgement SLA is 16 h. At the 05:00 Friday hourly run it is still unacknowledged and open, so it escalates to leadership (manager on cc) – exactly once.');
m0 = mails();
ctx.checkAndEscalate();
const esc1 = svc.mailbox.slice(m0).find(m => /ESCALATION/.test(m.subject));
check('Escalation email sent to leadership', esc1 && /founder@/.test(esc1.to));
check('Reason: manager did not acknowledge', cycle('T004-C001')['Escalation Reason'].includes('did not acknowledge'));
check('T003 (acknowledged + completed) NOT escalated', !cycle('T003-C001')['Escalated At']);
snapMail('email-leadership-escalation', esc1, 'Leadership escalation email (manager on cc)');
snap('manager-view-escalated', 'Manager_View', { caption: 'Escalated item highlighted dark red in Manager_View', width: 1750 });
m0 = mails();
setClock('2026-12-11T07:00:00+05:30');
ctx.checkAndEscalate(); ctx.checkAndEscalate();
check('Re-runs after escalation send nothing new (Test 8)', mails() === m0);

setClock('2026-12-11T10:15:00+05:30');
step('Test 3b', 'Daily task – phone form linked in the WhatsApp group',
  'Day 2: Employee A posts in WhatsApp, then submits the one-screen Google Form from the phone (link pinned in the group). The form also captures the verified Google email. A second accidental submission is ignored.');
ctx.createDailyForm();
note('Form created: ' + svc.forms[0].title + ' with fields ' + svc.forms[0].items.map(i => '"' + i.title + '"').join(', '));
const logB = countRows('Completion_Log');
submitDailyForm('Employee A', 'Daily Operations Update (WhatsApp group)', 'Ops update 11-Dec: 38 orders dispatched, 1 vendor delay flagged to procurement.', 'demo.owner+empa@gmail.com');
check('Form submission closed today\'s daily cycle', /^Completed/.test(cycle('T001-C002').Status) && /phone form/.test(cycle('T001-C002')['Completion Source']));
submitDailyForm('Employee A', 'Daily Operations Update (WhatsApp group)', 'Ops update 11-Dec (sent again by mistake)', 'demo.owner+empa@gmail.com');
check('Duplicate form submission ignored (one log row only)', countRows('Completion_Log') === logB + 1);
selectEmployee('Employee A');
snap('my-tasks-daily-form', 'My_Tasks', { caption: 'Day 2 daily task closed via phone form – source recorded; next day already scheduled', width: 1550 });
snap('completion-log', 'Completion_Log', { caption: 'Completion_Log – exactly one row per completed cycle, with who / when / proof / source', cols: 9, width: 1700 });

setClock('2026-12-11T12:00:00+05:30');
step('Final', 'End-of-demo state',
  'Final views after two simulated days: the manager sees every employee at a glance; every email is in Email_Log exactly once.');
ctx.checkAndEscalate();
snap('manager-view-final', 'Manager_View', { caption: 'Manager_View – final state', width: 1750 });
snap('email-log', 'Email_Log', { caption: 'Email_Log – one manager alert digest and one escalation; no repeats', cols: 7, width: 1700 });
snap('cycles-final', 'Cycles', { caption: 'Cycles – final register', cols: 23, width: 2600 });
selectEmployee('Employee D');
snap('my-tasks-employee-d', 'My_Tasks', { caption: 'Employee D\'s view – overdue 30-day task flagged "manager alerted"', width: 1550 });
snap('readme-tab', 'README', { caption: 'README tab inside the sheet', cols: 1, width: 1100, extraRows: 0 });
snap('test-cases-tab', 'Test_Cases', { caption: 'Test_Cases tab inside the sheet', cols: 5, width: 1450, extraRows: 0 });

// ════════════════════════ REPORT ════════════════════════
const passed = checks.filter(c => c.ok).length;
console.log('\n' + passed + '/' + checks.length + ' checks passed');
let html = '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Recurring Task Tracker – Local Demo</title><style>' + CSS +
  'body{padding:24px;max-width:1300px;margin:auto}h1{color:#1f3a5f}h2{color:#1f3a5f;border-bottom:2px solid #1f3a5f;padding-bottom:4px;margin-top:40px}' +
  '.k{font-size:12px;color:#5f6368}.log{background:#fff;border:1px solid #dadce0;padding:10px 14px;font-size:13px;line-height:1.6;font-family:monospace}' +
  'figure{margin:14px 0}figcaption{font-size:13px;color:#3c4043;margin:4px 0}iframe{width:100%;height:520px;border:1px solid #dadce0;background:#fff}' +
  '.sum{font-size:18px;background:' + (passed === checks.length ? '#d9ead3' : '#f4cccc') + ';padding:10px 14px;border-radius:6px;display:inline-block}</style></head><body>' +
  '<h1>Recurring Task Tracker – Local Working Demo</h1><p>The real <code>apps-script/Code.gs</code> executed against an in-memory Google Sheets emulator on a controlled clock (Thu 10 Dec → Fri 11 Dec 2026, IST).</p>' +
  '<p class="sum">' + passed + ' / ' + checks.length + ' automated checks passed</p>';
steps.forEach(s => {
  html += '<h2>' + esc(s.test) + ' — ' + esc(s.title) + '</h2><p class="k">🕒 ' + esc(s.clock) + ' IST</p><p>' + esc(s.text) + '</p>';
  if (s.logs.length) html += '<div class="log">' + s.logs.map(esc).join('<br>') + '</div>';
  s.snaps.forEach(x => { html += '<figure><figcaption>' + esc(x.caption) + ' — <a href="' + x.file + '" target="_blank">open</a></figcaption><iframe src="' + x.file + '" loading="lazy"></iframe></figure>'; });
});
fs.writeFileSync(path.join(OUT, 'index.html'), html + '</body></html>');
fs.writeFileSync(path.join(OUT, 'checks.json'), JSON.stringify({ passed, total: checks.length, checks }, null, 2));
console.log('Report: ' + path.join(OUT, 'index.html'));

// ════════════════════════ SCREENSHOTS ════════════════════════
(async () => {
  if (WANT_SHOTS) {
    const { chromium } = require('playwright');
    fs.mkdirSync(SHOTS, { recursive: true });
    const browser = await chromium.launch();
    const all = steps.flatMap(s => s.snaps);
    for (const x of all) {
      const pg = await browser.newPage({ viewport: { width: x.width, height: 600 }, deviceScaleFactor: 1.5 });
      await pg.goto('file://' + path.join(OUT, x.file));
      await pg.screenshot({ path: path.join(SHOTS, x.file.replace('.html', '.png')), fullPage: true });
      await pg.close();
    }
    await browser.close();
    console.log(all.length + ' screenshots → ' + SHOTS);
  }
  if (passed !== checks.length) process.exit(1);
})();
