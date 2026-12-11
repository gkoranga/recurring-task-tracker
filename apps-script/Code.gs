/**
 * ALLO INNOWARE – Recurring Task Tracker, Pending Reports & Escalation
 * ---------------------------------------------------------------------
 * HOW TO INSTALL
 *  1. Create a blank Google Sheet → Extensions ▸ Apps Script.
 *  2. Replace Code.gs with this file. (Optional: Project Settings ▸ show appsscript.json
 *     and paste the supplied appsscript.json so the time zone is Asia/Kolkata.)
 *  3. Run  setup()  once and accept the permissions.
 *  4. Reload the sheet → use the "Allo Tasks" menu.
 *
 * Design in one line:
 *  Task_Master (what recurs) → Cycles (one row per task-cycle, unique Cycle ID)
 *  → My_Tasks (employee's single place to see & close work) / daily phone form
 *  → hourly check → manager alert → manager acknowledgement → leadership escalation.
 */

// ───────────────────────────── constants ─────────────────────────────
const SH = {
  README: 'README', MY: 'My_Tasks', MGR: 'Manager_View', MASTER: 'Task_Master',
  CYCLES: 'Cycles', COMP_LOG: 'Completion_Log', EMAIL_LOG: 'Email_Log',
  RUN_LOG: 'Run_Log', CONFIG: 'Config', TESTS: 'Test_Cases'
};

// Cycles columns (0-based)
const C = {
  ID: 0, TASK_ID: 1, TASK: 2, EMP: 3, EMP_EMAIL: 4, NO: 5, OPENS: 6, DUE: 7, DEADLINE: 8,
  PROOF_TYPE: 9, STATUS: 10, PROOF: 11, DONE_BY: 12, DONE_AT: 13, SOURCE: 14, ALERT_AT: 15,
  ACK: 16, ACK_BY: 17, ACK_AT: 18, ACTION: 19, ESC_AT: 20, ESC_REASON: 21, UPDATED: 22
};
const CYCLE_HEADERS = ['Cycle ID', 'Task ID', 'Task', 'Employee', 'Employee Email', 'Cycle #',
  'Opens On', 'Due Date', 'Deadline', 'Proof Type', 'Status', 'Ticket ID / Proof', 'Completed By',
  'Completed At', 'Completion Source', 'Manager Alert Sent', 'Manager Ack', 'Ack By', 'Ack At',
  'Manager Action', 'Escalated At', 'Escalation Reason', 'Last Updated'];

// Task_Master columns (0-based)
const M = {
  ID: 0, TASK: 1, EMP: 2, EMAIL: 3, FREQ: 4, FIRST_DUE: 5, DUE_TIME: 6, PROOF_TYPE: 7,
  GRACE: 8, ACK_H: 9, ESC_H: 10, ACTIVE: 11, CUR: 12, CUR_STATUS: 13, LAST: 14
};
const MASTER_HEADERS = ['Task ID', 'Task', 'Assigned To', 'Employee Email', 'Frequency (days)',
  'First Due Date', 'Due Time (HH:mm)', 'Proof Type', 'Alert Grace (min)', 'Manager Ack SLA (hrs)',
  'Escalate if still open (hrs after due)', 'Active', 'Current Cycle (auto)', 'Current Status (auto)',
  'Last Completed (auto)'];

const OPEN = ['Pending', 'Overdue'];
const CLOSED = ['Completed', 'Completed Late', 'Waived'];
const PROOF_TICKET = 'Ticket ID';
const PROOF_DAILY = 'Daily Update';

const MY_HDR_ROW = 5;
const MY_HEADERS = ['Cycle ID', 'Task', 'Frequency', 'Due', 'Status', 'Proof Required',
  'Enter Ticket ID / Update text', 'Mark Done', 'System Message'];
const MGR_ACTIONS = ['Followed up – employee completing', 'Reassigned / helped employee',
  'Waive this cycle (not required)'];

const K = {
  MGR_NAME: 'Manager Name', MGR_EMAIL: 'Manager Email', LEAD_EMAILS: 'Leadership Emails',
  WORKDAYS: 'Working Days', SIM_NOW: 'Simulated Now', WEBAPP: 'Web App URL',
  FORM_URL: 'Daily Form URL', FORM_ID: 'Daily Form ID'
};
const DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

// ───────────────────────────── menu ─────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Allo Tasks')
    .addItem('▶ Run check now (cycles, alerts, escalations)', 'checkAndEscalate')
    .addItem('↻ Refresh views', 'refreshViews')
    .addSeparator()
    .addItem('⏩ Demo: advance clock +6 hours & run check', 'simAdvance6h')
    .addItem('⏩ Demo: advance clock +1 day & run check', 'simAdvance1d')
    .addItem('⏹ Demo: reset clock to real time', 'simReset')
    .addItem('♻ Demo: reload fresh demo data', 'resetDemo')
    .addSeparator()
    .addItem('📱 Create daily-update phone form', 'createDailyFormUi')
    .addItem('⚙ Setup / reinstall triggers', 'setup')
    .addToUi();
}

// ───────────────────────────── public entry points ─────────────────────────────
function setup() {
  ensureReady_(true);
  runEngine_(false, 'Setup');
  const url = ss_().getUrl();
  Logger.log('Setup complete. Spreadsheet: ' + url);
  alert_('Setup complete.\n\n1) Check Config: Manager & Leadership emails (defaulted to your address).\n' +
    '2) Open My_Tasks, pick an employee.\n3) Follow the Test_Cases sheet.\n\nHourly check and edit triggers are installed.' +
    '\n\nSpreadsheet: ' + url);
}

/**
 * Makes every entry point safe to run first: builds missing tabs, loads demo tasks
 * if Task_Master is empty and installs triggers if they are missing.
 * (Fixes "Cannot read properties of null (reading 'getRange')" when a function
 * other than setup() was run before setup.)
 */
function ensureReady_(force) {
  const ss = ss_();
  const missing = Object.keys(SH).some(k => !ss.getSheetByName(SH[k]));
  if (force || missing) {
    ss.setSpreadsheetTimeZone('Asia/Kolkata');
    buildSheets_();
  }
  if (loadTasks_().length === 0) writeDemoTasks_();
  const have = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  if (force || have.indexOf('checkAndEscalate') < 0 || have.indexOf('handleEdit') < 0) installTriggers_();
}

/** Hourly trigger + menu. Idempotent: safe to run any number of times. */
function checkAndEscalate() {
  const r = runEngine_(true, 'Check');
  toast_('New cycles: ' + r.created + ' | Manager alerts: ' + r.alerts + ' | Escalations: ' + r.escalations +
    (r.note ? ' | ' + r.note : ''));
}

function refreshViews() { runEngine_(false, 'Refresh'); toast_('Views refreshed'); }

function simAdvance6h() { simAdvance_(6); }
function simAdvance1d() { simAdvance_(24); }
function simReset() { setCfg_(K.SIM_NOW, ''); runEngine_(false, 'Clock reset'); toast_('Clock reset to real time'); }
function simAdvance_(hours) {
  const conf = cfg_();
  const base = isDate_(conf[K.SIM_NOW]) ? conf[K.SIM_NOW] : new Date();
  setCfg_(K.SIM_NOW, addHours_(base, hours));
  checkAndEscalate();
}

function resetDemo() {
  if (!confirm_('Reload demo data? This clears Cycles and all logs.')) return;
  [SH.CYCLES, SH.COMP_LOG, SH.EMAIL_LOG, SH.RUN_LOG].forEach(clearData_);
  writeDemoTasks_();
  setCfg_(K.SIM_NOW, '');
  runEngine_(false, 'Demo reset');
  toast_('Demo data reloaded');
}

// ───────────────────────────── engine ─────────────────────────────
function runEngine_(notify, source) {
  ensureReady_(false);
  return withLock_(() => {
    const now = getNow_(), conf = cfg_(), tasks = loadTasks_(), d = loadCycles_();
    const created = generateCycles_(d, tasks, now, conf);
    updateStatuses_(d, now);
    let res = { alerts: 0, escalations: 0, note: '' };
    if (notify) res = processAlerts_(d, tasks, now, conf);
    saveCycles_(d);
    refreshAll_(d, now, conf, tasks);
    getSh_(SH.RUN_LOG).appendRow([new Date(), now, created, res.alerts, res.escalations,
      source + (res.note ? ' | ' + res.note : '')]);
    return { created: created, alerts: res.alerts, escalations: res.escalations, note: res.note };
  });
}

/**
 * Recurrence: fixed calendar. Due(n) = FirstDue + (n-1)*Freq, moved to next working day.
 * Daily tasks: one cycle per working day.
 * Next cycle is created when the current one is closed (shows as Upcoming)
 * or when its due date has passed (the missed cycle stays Overdue).
 * Cycle ID is the unique key, so repeated runs never duplicate.
 */
function generateCycles_(d, tasks, now, conf) {
  const today = dayStart_(now);
  let created = 0;
  tasks.filter(t => t.active).forEach(t => {
    let last = lastCycle_(d, t.id);
    if (!last) {
      const due = nextWorkingDay_(t.firstDue, conf);
      const opens = t.freq === 1 ? due : addDays_(dayStart_(t.firstDue), -(t.freq - 1));
      last = addCycle_(d, t, 1, opens, due, now); created++;
    }
    let guard = 0;
    while (guard++ < 60) {
      const closed = CLOSED.indexOf(last[C.STATUS]) >= 0;
      const periodOver = today > dayStart_(last[C.DUE]);
      if (!closed && !periodOver) break;
      const n = Number(last[C.NO]) + 1;
      const id = cycleId_(t.id, n);
      if (d.idx[id] !== undefined) { last = d.rows[d.idx[id]]; continue; }
      const due = t.freq === 1
        ? nextWorkingDay_(addDays_(last[C.DUE], 1), conf)
        : nextWorkingDay_(addDays_(t.firstDue, (n - 1) * t.freq), conf);
      const opens = t.freq === 1 ? due : addDays_(dayStart_(last[C.DUE]), 1);
      last = addCycle_(d, t, n, opens, due, now); created++;
    }
  });
  return created;
}

function addCycle_(d, t, n, opens, due, now) {
  const r = new Array(CYCLE_HEADERS.length).fill('');
  r[C.ID] = cycleId_(t.id, n); r[C.TASK_ID] = t.id; r[C.TASK] = t.task; r[C.EMP] = t.emp;
  r[C.EMP_EMAIL] = t.email; r[C.NO] = n; r[C.OPENS] = dayStart_(opens); r[C.DUE] = dayStart_(due);
  r[C.DEADLINE] = deadline_(due, t.dueTime); r[C.PROOF_TYPE] = t.proofType;
  r[C.STATUS] = statusFor_(r, now); r[C.UPDATED] = now;
  d.idx[r[C.ID]] = d.rows.length; d.rows.push(r);
  return r;
}

function statusFor_(r, now) {
  if (CLOSED.indexOf(r[C.STATUS]) >= 0) return r[C.STATUS];
  if (now < dayStart_(r[C.OPENS])) return 'Scheduled';
  return now > r[C.DEADLINE] ? 'Overdue' : 'Pending';
}

function updateStatuses_(d, now) {
  d.rows.forEach(r => {
    const s = statusFor_(r, now);
    if (s !== r[C.STATUS]) { r[C.STATUS] = s; r[C.UPDATED] = now; }
  });
}

/** Single completion routine used by My_Tasks and the daily phone form. */
function completeCycle_(d, id, proof, byName, byEmail, source, now) {
  const i = d.idx[id];
  if (i === undefined) return { ok: false, msg: 'Cycle ' + id + ' not found.' };
  const r = d.rows[i];
  if (CLOSED.indexOf(r[C.STATUS]) >= 0)
    return { ok: false, msg: id + ' is already ' + r[C.STATUS] + ' (' + fmt_(r[C.DONE_AT]) + '). No duplicate entry created.' };
  if (now < dayStart_(r[C.OPENS]))
    return { ok: false, msg: 'This cycle opens on ' + fmt_(r[C.OPENS], 'dd-MMM') + ' – not due yet.' };
  proof = String(proof === null || proof === undefined ? '' : proof).trim();
  if (r[C.PROOF_TYPE] === PROOF_TICKET) {
    if (!/^[A-Za-z0-9][A-Za-z0-9\-_\/#.]{2,}$/.test(proof))
      return { ok: false, msg: 'Enter a valid Ticket ID (min 3 characters, no spaces).' };
    const dup = d.rows.find(x => x !== r && x[C.PROOF_TYPE] === PROOF_TICKET &&
      String(x[C.PROOF]).toUpperCase() === proof.toUpperCase());
    if (dup) return { ok: false, msg: 'Ticket ID ' + proof + ' was already used for ' + dup[C.ID] + '.' };
  } else if (proof.length < 15) {
    return { ok: false, msg: 'Paste the update you posted in the WhatsApp group (min 15 characters).' };
  }
  r[C.PROOF] = proof;
  r[C.DONE_BY] = byEmail ? byName + ' <' + byEmail + '>' : byName;
  r[C.DONE_AT] = now;
  r[C.SOURCE] = source;
  r[C.STATUS] = now > r[C.DEADLINE] ? 'Completed Late' : 'Completed';
  r[C.UPDATED] = now;
  appendCompletionLog_(r);
  return { ok: true, msg: '✓ ' + id + ' ' + r[C.STATUS] + '. Next cycle is tracked automatically.' };
}

/**
 * SLA (per task, from Task_Master):
 *  L1  Manager alert   : Overdue and now ≥ deadline + grace. One per cycle, one digest per run.
 *  L2a Leadership      : alerted, NOT acknowledged, now ≥ alert + Ack SLA.
 *  L2b Leadership      : acknowledged but still open, now ≥ max(deadline + Escalate hrs, alert + Ack SLA).
 *  No emails on non-working days (deferred to next working day). Each cycle: max 1 alert, max 1 escalation.
 */
function processAlerts_(d, tasks, now, conf) {
  const tmap = taskMap_(tasks);
  const res = { alerts: 0, escalations: 0, note: '' };
  if (!isWorkingDay_(now, conf)) { res.note = 'Non-working day – notifications deferred'; return res; }
  const alerts = [], escs = [];
  d.rows.forEach(r => {
    if (OPEN.indexOf(r[C.STATUS]) < 0) return;
    const t = tmap[r[C.TASK_ID]] || { grace: 30, ackH: 16, escH: 24 };
    const acked = r[C.ACK] === 'Yes';
    if (r[C.STATUS] === 'Overdue' && !r[C.ALERT_AT] && !acked) {
      if (now >= addHours_(r[C.DEADLINE], t.grace / 60)) alerts.push({ r: r, t: t });
      return; // never alert and escalate in the same run
    }
    if (r[C.ESC_AT] || !(r[C.ALERT_AT] || acked)) return;
    const ackDeadline = isDate_(r[C.ALERT_AT]) ? addHours_(r[C.ALERT_AT], t.ackH) : now;
    if (!acked && now >= ackDeadline) {
      escs.push({ r: r, t: t, why: 'Manager did not acknowledge within ' + t.ackH + 'h of the alert' });
    } else if (acked) {
      const escAt = new Date(Math.max(addHours_(r[C.DEADLINE], t.escH).getTime(), ackDeadline.getTime()));
      if (now >= escAt) escs.push({ r: r, t: t, why: 'Acknowledged by manager but task still open ' + t.escH + 'h+ after due' });
    }
  });
  if (alerts.length) {
    try {
      sendManagerAlert_(alerts, conf, now);
      alerts.forEach(a => { a.r[C.ALERT_AT] = now; a.r[C.UPDATED] = now; });
      res.alerts = alerts.length;
    } catch (e) { res.note += 'Manager email failed: ' + e.message + ' '; }
  }
  if (escs.length) {
    try {
      sendEscalation_(escs, conf, now);
      escs.forEach(x => { x.r[C.ESC_AT] = now; x.r[C.ESC_REASON] = x.why; x.r[C.UPDATED] = now; });
      res.escalations = escs.length;
    } catch (e) { res.note += 'Escalation email failed: ' + e.message; }
  }
  return res;
}

// ───────────────────────────── edits (single point of update) ─────────────────────────────
/** Installable onEdit trigger (installed by setup). */
function handleEdit(e) {
  if (!e || !e.range) return;
  const name = e.range.getSheet().getName();
  if (name === SH.MY) onMyTasksEdit_(e);
  else if (name === SH.MGR) onManagerEdit_(e);
}

function onMyTasksEdit_(e) {
  const rg = e.range, sh = rg.getSheet();
  if (rg.getRow() === 2 && rg.getColumn() === 2) { quickRefresh_(); return; }
  if (rg.getRow() <= MY_HDR_ROW || rg.getColumn() !== 8 || rg.getNumRows() > 1) return;
  const row = rg.getRow();
  const v = sh.getRange(row, 1, 1, 9).getValues()[0];
  if (v[7] !== true || !v[0]) return;
  const emp = String(sh.getRange('B2').getValue());
  const res = withLock_(() => {
    const now = getNow_(), conf = cfg_(), tasks = loadTasks_(), d = loadCycles_();
    const out = completeCycle_(d, v[0], v[6], emp, safeEmail_(), 'My_Tasks sheet', now);
    if (out.ok) {
      generateCycles_(d, tasks, now, conf); updateStatuses_(d, now);
      saveCycles_(d); refreshAll_(d, now, conf, tasks);
    }
    return out;
  });
  if (!res.ok) { rg.setValue(false); sh.getRange(row, 9).setValue('✗ ' + res.msg); }
  toast_(res.msg);
}

function onManagerEdit_(e) {
  const rg = e.range;
  if (rg.getNumRows() > 1) return;
  const col = rg.getColumn();
  if (col !== 7 && col !== 8) return;
  const p = PropertiesService.getScriptProperties();
  const s = Number(p.getProperty('MGR_LIST_START')), en = Number(p.getProperty('MGR_LIST_END'));
  const row = rg.getRow();
  if (!s || row < s || row > en) return;
  const v = rg.getSheet().getRange(row, 1, 1, 8).getValues()[0];
  if (!v[0]) return;
  if (col === 7 && v[6] !== true) { toast_('An acknowledgement cannot be removed once recorded.'); quickRefresh_(); return; }
  if (col === 8 && v[6] !== true) return; // action picked first – recorded when Acknowledge is ticked
  const res = acknowledge_(v[0], v[7] || MGR_ACTIONS[0], 'Manager_View');
  toast_(res.msg);
}

function acknowledge_(id, action, via) {
  return withLock_(() => {
    const now = getNow_(), conf = cfg_(), tasks = loadTasks_(), d = loadCycles_();
    const i = d.idx[id];
    if (i === undefined) return { ok: false, msg: 'Cycle ' + id + ' not found.' };
    const r = d.rows[i];
    let msg;
    if (r[C.ACK] === 'Yes') {
      if (action && action !== r[C.ACTION]) { r[C.ACTION] = action; msg = 'Action updated for ' + id + '.'; }
      else msg = id + ' was already acknowledged by ' + r[C.ACK_BY] + ' on ' + fmt_(r[C.ACK_AT]) + ' – nothing changed.';
    } else {
      r[C.ACK] = 'Yes';
      r[C.ACK_BY] = (safeEmail_() || conf[K.MGR_NAME] || 'Manager') + ' via ' + via;
      r[C.ACK_AT] = now; r[C.ACTION] = action;
      msg = 'Acknowledged ' + id + '.';
    }
    if (/^Waive/.test(action) && OPEN.indexOf(r[C.STATUS]) >= 0) {
      r[C.STATUS] = 'Waived'; msg += ' Cycle waived – it will not escalate.';
    }
    r[C.UPDATED] = now;
    msg += ' Task status: ' + r[C.STATUS] + '.';
    generateCycles_(d, tasks, now, conf); updateStatuses_(d, now);
    saveCycles_(d); refreshAll_(d, now, conf, tasks);
    return { ok: true, msg: msg };
  });
}

/** Optional 1-click acknowledgement from the email (Deploy ▸ New deployment ▸ Web app). */
function doGet(e) {
  const id = e && e.parameter ? e.parameter.id : '';
  const tok = e && e.parameter ? e.parameter.t : '';
  let msg;
  if (!id || tok !== ackToken_(id)) msg = 'Invalid or expired acknowledgement link.';
  else msg = acknowledge_(id, MGR_ACTIONS[0], 'email link').msg;
  return HtmlService.createHtmlOutput('<div style="font-family:Arial;padding:32px;max-width:560px">' +
    '<h2 style="color:#1f3a5f">Allo Task Tracker</h2><p style="font-size:15px">' + esc_(msg) + '</p>' +
    '<p style="color:#666">You can change the action taken in the Manager_View sheet.</p></div>');
}

// ───────────────────────────── daily task: phone form ─────────────────────────────
function createDailyFormUi() {
  const url = createDailyForm();
  alert_('Daily confirmation form created:\n' + url +
    '\n\nPin this link in the WhatsApp group description / add to phone home screen.');
}

function createDailyForm() {
  const tasks = loadTasks_().filter(t => t.proofType === PROOF_DAILY && t.active);
  if (!tasks.length) throw new Error('No active "Daily Update" tasks in Task_Master.');
  const form = FormApp.create('Daily Update – Done Confirmation');
  form.setDescription('Fill this right after posting the daily update in the WhatsApp group. ' +
    'Paste the same message you posted. Takes 15 seconds.');
  form.setCollectEmail(true);
  form.addListItem().setTitle('Your name').setChoiceValues(uniq_(tasks.map(t => t.emp))).setRequired(true);
  form.addListItem().setTitle('Task').setChoiceValues(uniq_(tasks.map(t => t.task))).setRequired(true);
  form.addParagraphTextItem().setTitle('Paste the update you posted in the WhatsApp group').setRequired(true);
  form.setConfirmationMessage('Recorded ✓ Your daily task is marked complete in the tracker.');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'handleDailyForm')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('handleDailyForm').forForm(form).onFormSubmit().create();
  setCfg_(K.FORM_URL, form.getPublishedUrl());
  setCfg_(K.FORM_ID, form.getId());
  quickRefresh_();
  return form.getPublishedUrl();
}

function handleDailyForm(e) {
  const resp = e.response, a = {};
  resp.getItemResponses().forEach(ir => { a[ir.getItem().getTitle()] = ir.getResponse(); });
  const emp = a['Your name'], task = a['Task'], text = a['Paste the update you posted in the WhatsApp group'];
  let email = '';
  try { email = resp.getRespondentEmail(); } catch (x) { /* not collected */ }
  withLock_(() => {
    const now = getNow_(), conf = cfg_(), tasks = loadTasks_(), d = loadCycles_();
    const today = dayStart_(now).getTime();
    const cands = d.rows.filter(r => r[C.EMP] === emp && r[C.TASK] === task && OPEN.indexOf(r[C.STATUS]) >= 0)
      .sort((x, y) => x[C.DEADLINE] - y[C.DEADLINE]);
    const target = cands.find(r => dayStart_(r[C.DUE]).getTime() === today) || cands[0];
    let note;
    if (!target) {
      note = 'Daily form from ' + emp + ' ignored – no open cycle (duplicate or early submission)';
    } else {
      const t = taskMap_(tasks)[target[C.TASK_ID]];
      const mismatch = email && t && t.email && email.toLowerCase() !== String(t.email).toLowerCase();
      const out = completeCycle_(d, target[C.ID], text, emp, email,
        'Daily phone form' + (mismatch ? ' (⚠ submitted from ' + email + ')' : ''), now);
      note = 'Daily form: ' + out.msg;
      generateCycles_(d, tasks, now, conf); updateStatuses_(d, now);
      saveCycles_(d); refreshAll_(d, now, conf, tasks);
    }
    getSh_(SH.RUN_LOG).appendRow([new Date(), now, '', '', '', note]);
  });
}

// ───────────────────────────── emails ─────────────────────────────
function sendManagerAlert_(items, conf, now) {
  const to = String(conf[K.MGR_EMAIL] || '').trim();
  if (!to) throw new Error('Manager Email is blank in Config');
  const cc = uniq_(items.map(a => a.r[C.EMP_EMAIL]).filter(String)).join(',');
  const web = String(conf[K.WEBAPP] || '').trim();
  const rows = items.map(a => [esc_(a.r[C.EMP]), esc_(a.r[C.TASK]), a.r[C.ID], fmt_(a.r[C.DEADLINE], 'dd-MMM HH:mm'),
    esc_(a.r[C.PROOF_TYPE]), fmt_(addHours_(now, a.t.ackH), 'dd-MMM HH:mm'),
    web ? '<a href="' + ackLink_(web, a.r[C.ID]) + '">Acknowledge</a>' : 'Tick in Manager_View']);
  const subject = '[Action needed] ' + items.length + ' recurring task(s) not completed – ' + fmt_(now, 'dd MMM yyyy');
  const html = '<div style="font-family:Arial;font-size:14px">' +
    '<p>Hi ' + esc_(conf[K.MGR_NAME] || 'Manager') + ',</p>' +
    '<p>The following recurring tasks crossed their deadline and are <b>still not completed</b>:</p>' +
    table_(['Employee', 'Task', 'Cycle', 'Was due', 'Proof needed', 'Acknowledge by', 'Ack'], rows) +
    '<p><b>What you need to do:</b> (1) speak to the employee and get the task closed, ' +
    '(2) acknowledge each item (link above or tick "Acknowledge" in the <i>Manager_View</i> tab) and pick the action taken. ' +
    'Items not acknowledged by the time shown are escalated to leadership automatically.</p>' +
    '<p style="color:#888">Employees are copied. This is an automated message – you will get only one alert per task cycle.</p></div>';
  mail_('Manager alert', to, cc, subject, html, items.map(a => a.r[C.ID]));
}

function sendEscalation_(items, conf, now) {
  const to = String(conf[K.LEAD_EMAILS] || '').trim();
  if (!to) throw new Error('Leadership Emails is blank in Config');
  const cc = String(conf[K.MGR_EMAIL] || '').trim();
  const rows = items.map(x => [esc_(x.r[C.EMP]), esc_(x.r[C.TASK]), x.r[C.ID], fmt_(x.r[C.DEADLINE], 'dd-MMM HH:mm'),
    Math.round((now - x.r[C.DEADLINE]) / 36e5) + ' h', fmt_(x.r[C.ALERT_AT], 'dd-MMM HH:mm'),
    x.r[C.ACK] === 'Yes' ? 'Yes – ' + fmt_(x.r[C.ACK_AT], 'dd-MMM HH:mm') + '<br>' + esc_(x.r[C.ACTION]) : '<b style="color:#c00">No</b>',
    esc_(x.why)]);
  const subject = '[ESCALATION] ' + items.length + ' recurring task(s) unresolved – ' + fmt_(now, 'dd MMM yyyy');
  const html = '<div style="font-family:Arial;font-size:14px"><p>Leadership team,</p>' +
    '<p>These recurring tasks breached the escalation SLA:</p>' +
    table_(['Employee', 'Task', 'Cycle', 'Was due', 'Overdue by', 'Manager alerted', 'Manager ack', 'Reason'], rows) +
    '<p>The manager is copied. Each cycle escalates only once; status stays live in the Manager_View tab.</p></div>';
  mail_('Leadership escalation', to, cc, subject, html, items.map(x => x.r[C.ID]));
}

function mail_(type, to, cc, subject, html, ids) {
  const opt = { to: to, subject: subject, htmlBody: html, name: 'Allo Task Tracker' };
  if (cc) opt.cc = cc;
  MailApp.sendEmail(opt);
  getSh_(SH.EMAIL_LOG).appendRow([new Date(), getNow_(), type, to, cc, subject, ids.join(', ')]);
}

function table_(headers, rows) {
  const th = 'background:#1f3a5f;color:#fff;padding:6px 10px;text-align:left;font-size:13px';
  const td = 'border:1px solid #ddd;padding:6px 10px;font-size:13px';
  return '<table style="border-collapse:collapse">' +
    '<tr>' + headers.map(h => '<th style="' + th + '">' + h + '</th>').join('') + '</tr>' +
    rows.map(r => '<tr>' + r.map(c => '<td style="' + td + '">' + c + '</td>').join('') + '</tr>').join('') +
    '</table>';
}

function ackToken_(id) {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('ACK_SECRET');
  if (!s) { s = Utilities.getUuid(); p.setProperty('ACK_SECRET', s); }
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(String(id), s)).slice(0, 20);
}
function ackLink_(base, id) { return base + '?id=' + encodeURIComponent(id) + '&t=' + ackToken_(id); }

// ───────────────────────────── views ─────────────────────────────
function refreshAll_(d, now, conf, tasks) {
  const tmap = taskMap_(tasks);
  refreshMyTasks_(d, now, conf, tmap);
  refreshManagerView_(d, now, conf, tasks);
  updateMasterSummary_(d, tasks);
}

function quickRefresh_() {
  withLock_(() => {
    const now = getNow_(), conf = cfg_(), tasks = loadTasks_(), d = loadCycles_();
    updateStatuses_(d, now); saveCycles_(d); refreshAll_(d, now, conf, tasks);
  });
}

function refreshMyTasks_(d, now, conf, tmap) {
  const sh = getSh_(SH.MY);
  const emp = String(sh.getRange('B2').getValue() || '').trim();
  const start = MY_HDR_ROW + 1;
  const keep = {};
  if (sh.getLastRow() >= start) {
    sh.getRange(start, 1, sh.getLastRow() - start + 1, 9).getValues().forEach(v => {
      if (v[0] && v[6] !== '' && v[7] === false) keep[v[0]] = v[6]; // preserve typed-but-not-submitted input
    });
  }
  const maxR = Math.max(sh.getMaxRows() - start + 1, 1);
  sh.getRange(start, 1, maxR, 9).clearContent().clearDataValidations().setBackground(null).setFontColor(null);
  const formUrl = String(conf[K.FORM_URL] || '');
  sh.getRange('D2').setValue('As of ' + fmt_(now) + (formUrl ? '   |   Daily phone form: ' + formUrl : ''));
  if (!emp) { sh.getRange(start, 1).setValue('Select your name in B2.'); return; }

  const mine = d.rows.filter(r => r[C.EMP] === emp);
  const open = mine.filter(r => OPEN.indexOf(r[C.STATUS]) >= 0).sort((a, b) => a[C.DEADLINE] - b[C.DEADLINE]);
  const sched = mine.filter(r => r[C.STATUS] === 'Scheduled').sort((a, b) => a[C.OPENS] - b[C.OPENS]);
  const recent = mine.filter(r => CLOSED.indexOf(r[C.STATUS]) >= 0 && isDate_(r[C.DONE_AT]) &&
    now - r[C.DONE_AT] < 3 * 864e5).sort((a, b) => b[C.DONE_AT] - a[C.DONE_AT]);

  const out = [], bg = [];
  const COLORS = { Overdue: '#f4cccc', Pending: '#fff2cc', Scheduled: '#efefef', Done: '#d9ead3' };
  open.forEach(r => {
    out.push([r[C.ID], r[C.TASK], freqLabel_(tmap[r[C.TASK_ID]]), fmt_(r[C.DEADLINE], 'dd-MMM HH:mm'), r[C.STATUS],
      proofHint_(r, formUrl), keep[r[C.ID]] || '', false,
      r[C.STATUS] === 'Overdue' ? '⚠ Overdue – complete now' + (r[C.ALERT_AT] ? ' (manager alerted)' : '')
        : 'Open – fill column G, then tick Mark Done']);
    bg.push(rowBg_(COLORS[r[C.STATUS]], true));
  });
  sched.forEach(r => {
    out.push([r[C.ID], r[C.TASK], freqLabel_(tmap[r[C.TASK_ID]]), fmt_(r[C.DEADLINE], 'dd-MMM HH:mm'), 'Upcoming',
      proofHint_(r, formUrl), '', '', 'Next cycle – opens ' + fmt_(r[C.OPENS], 'dd-MMM')]);
    bg.push(rowBg_(COLORS.Scheduled, false));
  });
  recent.forEach(r => {
    out.push([r[C.ID], r[C.TASK], freqLabel_(tmap[r[C.TASK_ID]]), fmt_(r[C.DEADLINE], 'dd-MMM HH:mm'), r[C.STATUS],
      r[C.PROOF_TYPE], r[C.PROOF], '', '✓ Done by ' + r[C.DONE_BY] + ' at ' + fmt_(r[C.DONE_AT])]);
    bg.push(rowBg_(COLORS.Done, false));
  });
  if (!out.length) { sh.getRange(start, 1).setValue('Nothing pending 🎉'); return; }
  const rg = sh.getRange(start, 1, out.length, 9);
  rg.setNumberFormat('@').setValues(out).setBackgrounds(bg).setWrap(true).setVerticalAlignment('middle');
  if (open.length) {
    const cb = sh.getRange(start, 8, open.length, 1);
    cb.setNumberFormat('General').insertCheckboxes();
    cb.setValues(open.map(() => [false]));
  }
}

function rowBg_(color, editable) {
  const a = new Array(9).fill(color);
  if (editable) { a[6] = '#ffffff'; a[7] = '#ffffff'; }
  return a;
}

function refreshManagerView_(d, now, conf, tasks) {
  const sh = getSh_(SH.MGR);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
  sh.clear();
  sh.getRange('A1').setValue('Manager View – Recurring Tasks').setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setValue('As of ' + fmt_(now) + '  |  After an alert email: follow up with the employee, ' +
    'choose "Action taken", then tick "Acknowledge". Unacknowledged alerts escalate to leadership automatically.');

  // 1) team summary
  const emps = uniq_(tasks.map(t => t.emp));
  const sum = emps.map(emp => {
    const mine = d.rows.filter(r => r[C.EMP] === emp);
    const isOpen = r => OPEN.indexOf(r[C.STATUS]) >= 0;
    const thisMonth = r => isDate_(r[C.DONE_AT]) && r[C.DONE_AT].getMonth() === now.getMonth() &&
      r[C.DONE_AT].getFullYear() === now.getFullYear();
    return [emp,
      mine.filter(isOpen).length,
      mine.filter(r => r[C.STATUS] === 'Overdue').length,
      mine.filter(r => isOpen(r) && r[C.ALERT_AT] && r[C.ACK] !== 'Yes').length,
      mine.filter(r => isOpen(r) && r[C.ESC_AT]).length,
      mine.filter(r => thisMonth(r) && r[C.STATUS] === 'Completed').length,
      mine.filter(r => thisMonth(r) && r[C.STATUS] === 'Completed Late').length];
  });
  hdr_(sh.getRange(4, 1, 1, 7).setValues([['Employee', 'Open', 'Overdue', 'Alerted – awaiting your ack',
    'Escalated (still open)', 'Done on time (month)', 'Done late (month)']]));
  if (sum.length) {
    sh.getRange(5, 1, sum.length, 7).setValues(sum);
    sum.forEach((s, i) => {
      if (s[2] > 0) sh.getRange(5 + i, 1, 1, 7).setBackground('#f4cccc');
      else if (s[1] > 0) sh.getRange(5 + i, 1, 1, 7).setBackground('#fff2cc');
      else sh.getRange(5 + i, 1, 1, 7).setBackground('#d9ead3');
    });
  }

  // 2) open items with acknowledgement
  let r0 = 5 + sum.length + 2;
  sh.getRange(r0, 1).setValue('Open items across the team (overdue first)').setFontWeight('bold').setFontSize(12);
  hdr_(sh.getRange(r0 + 1, 1, 1, 10).setValues([['Cycle ID', 'Employee', 'Task', 'Due', 'Status',
    'Manager Alert Sent', 'Acknowledge', 'Action taken', 'Acknowledged By / At', 'Escalated to Leadership']]));
  const items = d.rows.filter(r => OPEN.indexOf(r[C.STATUS]) >= 0)
    .sort((a, b) => (a[C.STATUS] === 'Overdue' ? 0 : 1) - (b[C.STATUS] === 'Overdue' ? 0 : 1) || a[C.DEADLINE] - b[C.DEADLINE]);
  const listStart = r0 + 2;
  if (items.length) {
    const vals = items.map(r => [r[C.ID], r[C.EMP], r[C.TASK], fmt_(r[C.DEADLINE], 'dd-MMM HH:mm'), r[C.STATUS],
      r[C.ALERT_AT] ? fmt_(r[C.ALERT_AT], 'dd-MMM HH:mm') : '—', '', r[C.ACTION] || '',
      r[C.ACK] === 'Yes' ? r[C.ACK_BY] + ' @ ' + fmt_(r[C.ACK_AT], 'dd-MMM HH:mm') : '',
      r[C.ESC_AT] ? fmt_(r[C.ESC_AT], 'dd-MMM HH:mm') + ' – ' + r[C.ESC_REASON] : '']);
    sh.getRange(listStart, 1, vals.length, 10).setValues(vals).setWrap(true);
    const ack = sh.getRange(listStart, 7, items.length, 1);
    ack.insertCheckboxes();
    ack.setValues(items.map(r => [r[C.ACK] === 'Yes']));
    sh.getRange(listStart, 8, items.length, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(MGR_ACTIONS, true).setAllowInvalid(false).build());
    items.forEach((r, i) => sh.getRange(listStart + i, 1, 1, 10)
      .setBackground(r[C.ESC_AT] ? '#ea9999' : r[C.STATUS] === 'Overdue' ? '#f4cccc' : '#fff2cc'));
    sh.getRange(listStart, 7, items.length, 2).setBackground('#ffffff');
  } else {
    sh.getRange(listStart, 1).setValue('No open items 🎉');
  }
  const p = PropertiesService.getScriptProperties();
  p.setProperty('MGR_LIST_START', String(listStart));
  p.setProperty('MGR_LIST_END', String(listStart + Math.max(items.length, 1) - 1));

  // 3) alert history – did the manager act, and was the task completed afterwards?
  const h0 = listStart + Math.max(items.length, 1) + 2;
  sh.getRange(h0, 1).setValue('Alert history – last 14 days (acknowledgement & outcome)').setFontWeight('bold').setFontSize(12);
  hdr_(sh.getRange(h0 + 1, 1, 1, 8).setValues([['Cycle ID', 'Employee', 'Task', 'Alert Sent', 'Manager Ack',
    'Action', 'Task Outcome', 'Escalated']]));
  const hist = d.rows.filter(r => isDate_(r[C.ALERT_AT]) && now - r[C.ALERT_AT] < 14 * 864e5)
    .sort((a, b) => b[C.ALERT_AT] - a[C.ALERT_AT]);
  if (hist.length) {
    sh.getRange(h0 + 2, 1, hist.length, 8).setValues(hist.map(r => [r[C.ID], r[C.EMP], r[C.TASK],
      fmt_(r[C.ALERT_AT], 'dd-MMM HH:mm'),
      r[C.ACK] === 'Yes' ? 'Yes – ' + fmt_(r[C.ACK_AT], 'dd-MMM HH:mm') : 'No',
      r[C.ACTION] || '',
      CLOSED.indexOf(r[C.STATUS]) >= 0 ? r[C.STATUS] + (isDate_(r[C.DONE_AT]) ? ' ' + fmt_(r[C.DONE_AT], 'dd-MMM HH:mm') : '') : 'Still open (' + r[C.STATUS] + ')',
      r[C.ESC_AT] ? fmt_(r[C.ESC_AT], 'dd-MMM HH:mm') : 'No'])).setWrap(true);
  } else {
    sh.getRange(h0 + 2, 1).setValue('No alerts in the last 14 days.');
  }
  [110, 110, 220, 110, 110, 130, 110, 220, 220, 260].forEach((w, i) => sh.setColumnWidth(i + 1, w));
}

function updateMasterSummary_(d, tasks) {
  const sh = getSh_(SH.MASTER);
  tasks.forEach(t => {
    const cyc = d.rows.filter(r => r[C.TASK_ID] === t.id).sort((a, b) => a[C.NO] - b[C.NO]);
    const cur = cyc.find(r => OPEN.indexOf(r[C.STATUS]) >= 0) || cyc.find(r => r[C.STATUS] === 'Scheduled');
    const done = cyc.filter(r => isDate_(r[C.DONE_AT])).map(r => r[C.DONE_AT].getTime());
    sh.getRange(t.row, M.CUR + 1, 1, 3).setValues([[
      cur ? cur[C.ID] + ' (due ' + fmt_(cur[C.DUE], 'dd-MMM') + ')' : '',
      cur ? cur[C.STATUS] : '',
      done.length ? new Date(Math.max.apply(null, done)) : '']]);
  });
}

// ───────────────────────────── data access ─────────────────────────────
function loadTasks_() {
  const sh = getSh_(SH.MASTER);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, MASTER_HEADERS.length).getValues().map((r, i) => ({
    row: i + 2, id: String(r[M.ID]).trim(), task: r[M.TASK], emp: String(r[M.EMP]).trim(), email: r[M.EMAIL],
    freq: Math.max(1, Math.round(Number(r[M.FREQ]) || 1)), firstDue: r[M.FIRST_DUE], dueTime: r[M.DUE_TIME],
    proofType: r[M.PROOF_TYPE] || PROOF_TICKET, grace: num_(r[M.GRACE], 30), ackH: num_(r[M.ACK_H], 16),
    escH: num_(r[M.ESC_H], 24), active: r[M.ACTIVE] === true || String(r[M.ACTIVE]).toUpperCase() === 'TRUE'
  })).filter(t => t.id && isDate_(t.firstDue));
}

function loadCycles_() {
  const sh = getSh_(SH.CYCLES);
  const last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, CYCLE_HEADERS.length).getValues().filter(r => r[C.ID]);
  const idx = {};
  rows.forEach((r, i) => { idx[r[C.ID]] = i; });
  return { sh: sh, rows: rows, idx: idx };
}

function saveCycles_(d) {
  if (!d.rows.length) return;
  d.sh.getRange(2, 1, d.rows.length, CYCLE_HEADERS.length).setValues(d.rows);
}

function lastCycle_(d, taskId) {
  let best = null;
  d.rows.forEach(r => { if (r[C.TASK_ID] === taskId && (!best || Number(r[C.NO]) > Number(best[C.NO]))) best = r; });
  return best;
}

function appendCompletionLog_(r) {
  const sh = getSh_(SH.COMP_LOG);
  const last = sh.getLastRow();
  if (last > 1 && sh.getRange(2, 2, last - 1, 1).getValues().some(v => v[0] === r[C.ID])) return; // never twice
  sh.appendRow([new Date(), r[C.ID], r[C.TASK], r[C.EMP], "'" + r[C.PROOF], r[C.DONE_BY], r[C.DONE_AT],
    r[C.STATUS] === 'Completed' ? 'On time' : 'Late', r[C.SOURCE]]);
}

function cfg_() {
  const v = getSh_(SH.CONFIG).getRange('A2:B20').getValues();
  const o = {};
  v.forEach(r => { if (r[0]) o[String(r[0]).trim()] = r[1]; });
  return o;
}

function setCfg_(key, val) {
  const sh = getSh_(SH.CONFIG);
  const keys = sh.getRange('A2:A20').getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === key) { sh.getRange(i + 2, 2).setValue(val); return; }
  }
}

// ───────────────────────────── setup helpers ─────────────────────────────
function buildSheets_() {
  const ss = ss_();
  const order = [SH.README, SH.MY, SH.MGR, SH.MASTER, SH.CYCLES, SH.COMP_LOG, SH.EMAIL_LOG, SH.RUN_LOG, SH.CONFIG, SH.TESTS];
  order.forEach((n, i) => {
    let sh = ss.getSheetByName(n);
    if (!sh) sh = ss.insertSheet(n, i);
  });
  const def = ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);

  // Task_Master
  const ms = getSh_(SH.MASTER);
  hdr_(ms.getRange(1, 1, 1, MASTER_HEADERS.length).setValues([MASTER_HEADERS]));
  ms.setFrozenRows(1);
  ms.getRange('F2:F').setNumberFormat('dd-MMM-yyyy');
  ms.getRange('G2:G').setNumberFormat('@');
  ms.getRange('O2:O').setNumberFormat('dd-MMM-yyyy HH:mm');
  ms.getRange('H2:H').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList([PROOF_TICKET, PROOF_DAILY], true).build());
  ms.getRange(1, M.CUR + 1, 1, 3).setBackground('#666666');
  ms.autoResizeColumns(1, MASTER_HEADERS.length);

  // Cycles
  const cs = getSh_(SH.CYCLES);
  hdr_(cs.getRange(1, 1, 1, CYCLE_HEADERS.length).setValues([CYCLE_HEADERS]));
  cs.setFrozenRows(1);
  [C.OPENS, C.DUE].forEach(c => cs.getRange(2, c + 1, cs.getMaxRows() - 1, 1).setNumberFormat('dd-MMM-yyyy'));
  [C.DEADLINE, C.DONE_AT, C.ALERT_AT, C.ACK_AT, C.ESC_AT, C.UPDATED]
    .forEach(c => cs.getRange(2, c + 1, cs.getMaxRows() - 1, 1).setNumberFormat('dd-MMM-yyyy HH:mm'));
  cs.getRange(2, C.PROOF + 1, cs.getMaxRows() - 1, 1).setNumberFormat('@');
  cs.getRange('A1').setNote('System register – maintained by the script. Do not edit by hand.');

  // Logs
  hdr_(getSh_(SH.COMP_LOG).getRange(1, 1, 1, 9).setValues([['Logged At', 'Cycle ID', 'Task', 'Employee',
    'Ticket ID / Proof', 'Completed By', 'Completed At (logical)', 'On Time?', 'Source']]));
  hdr_(getSh_(SH.EMAIL_LOG).getRange(1, 1, 1, 7).setValues([['Sent At (real)', 'Logical Now', 'Type', 'To', 'CC',
    'Subject', 'Cycle IDs']]));
  hdr_(getSh_(SH.RUN_LOG).getRange(1, 1, 1, 6).setValues([['Run At (real)', 'Logical Now', 'New Cycles',
    'Manager Alerts', 'Escalations', 'Source / Note']]));
  [SH.COMP_LOG, SH.EMAIL_LOG, SH.RUN_LOG].forEach(n => getSh_(n).setFrozenRows(1));

  // Config
  const cf = getSh_(SH.CONFIG);
  if (cf.getLastRow() < 2) {
    const me = safeEffective_();
    hdr_(cf.getRange('A1:C1').setValues([['Setting', 'Value', 'Notes']]));
    cf.getRange(2, 1, 8, 3).setValues([
      [K.MGR_NAME, 'Operations Manager', 'Used in emails'],
      [K.MGR_EMAIL, me, 'Receives same-day pending alerts'],
      [K.LEAD_EMAILS, me, 'Comma-separated. Receives escalations (manager cc)'],
      [K.WORKDAYS, 'Mon,Tue,Wed,Thu,Fri,Sat', 'Daily cycles & emails only on these days'],
      [K.SIM_NOW, '', 'DEMO ONLY. Blank = real time. Use menu ⏩ to move the clock for tests'],
      [K.WEBAPP, '', 'Optional: web-app URL for 1-click Acknowledge links in emails'],
      [K.FORM_URL, '', 'Filled automatically by "Create daily-update phone form"'],
      [K.FORM_ID, '', 'Filled automatically']
    ]);
    cf.getRange('B6').setNumberFormat('dd-MMM-yyyy HH:mm');
    cf.setColumnWidth(1, 200); cf.setColumnWidth(2, 320); cf.setColumnWidth(3, 460);
  }

  // My_Tasks
  const my = getSh_(SH.MY);
  my.getRange('A1').setValue('My Pending Tasks').setFontSize(16).setFontWeight('bold');
  my.getRange('A2').setValue('Employee ▸').setFontWeight('bold');
  my.getRange('B2').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(ms.getRange('C2:C200'), true).build()).setBackground('#fff2cc').setFontWeight('bold');
  my.getRange('A3:I3').merge().setValue('How to use: choose your name in B2. For each open task, do the work, then type the ' +
    'Ticket ID (portal tasks) or paste the exact update you posted in WhatsApp (daily task) in column G and tick "Mark Done". ' +
    'That single tick is the only update you make – logs, next cycle and manager view update automatically.')
    .setWrap(true).setBackground('#e8f0fe');
  my.setRowHeight(3, 48);
  hdr_(my.getRange(MY_HDR_ROW, 1, 1, 9).setValues([MY_HEADERS]));
  my.getRange(MY_HDR_ROW, 7, 1, 2).setBackground('#38761d');
  my.setFrozenRows(MY_HDR_ROW);
  [100, 230, 110, 110, 90, 190, 260, 80, 330].forEach((w, i) => my.setColumnWidth(i + 1, w));

  writeReadme_();
  writeTests_();
}

function writeDemoTasks_() {
  const sh = getSh_(SH.MASTER);
  const today = dayStart_(new Date());
  const me = safeEffective_();
  const em = tag => plus_(me, tag);
  const rows = [
    ['T001', 'Daily Operations Update (WhatsApp group)', 'Employee A', em('empa'), 1, today, '11:00', PROOF_DAILY, 30, 3, 6, true],
    ['T002', 'Portal Task A', 'Employee B', em('empb'), 7, addDays_(today, 1), '18:00', PROOF_TICKET, 30, 16, 24, true],
    ['T003', 'Portal Task B', 'Employee C', em('empc'), 15, addDays_(today, -1), '18:00', PROOF_TICKET, 30, 16, 24, true],
    ['T004', 'Portal Task C', 'Employee D', em('empd'), 30, addDays_(today, -2), '18:00', PROOF_TICKET, 30, 16, 24, true],
    ['T005', 'Vendor Ticket Review (extra test case)', 'Employee B', em('empb'), 7, addDays_(today, 3), '18:00', PROOF_TICKET, 30, 16, 24, true]
  ];
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, MASTER_HEADERS.length).clearContent().clearDataValidations();
  sh.getRange('G2:G').setNumberFormat('@');
  sh.getRange(2, 1, rows.length, 12).setValues(rows);
  sh.getRange(2, 12, rows.length, 1).insertCheckboxes();
  sh.getRange(2, 12, rows.length, 1).setValues(rows.map(() => [true]));
  sh.getRange('H2:H').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList([PROOF_TICKET, PROOF_DAILY], true).build());
  const my = getSh_(SH.MY);
  if (!my.getRange('B2').getValue()) my.getRange('B2').setValue('Employee B');
}

function installTriggers_() {
  const ss = ss_();
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['handleEdit', 'checkAndEscalate', 'onOpen'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('checkAndEscalate').timeBased().everyHours(1).create();
  // A standalone project gets no simple onOpen, so install one to show the "Allo Tasks" menu.
  if (PropertiesService.getScriptProperties().getProperty('STANDALONE') === '1')
    ScriptApp.newTrigger('onOpen').forSpreadsheet(ss).onOpen().create();
}

function clearData_(name) {
  const sh = getSh_(name);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
}

function writeReadme_() {
  const sh = getSh_(SH.README);
  sh.clear();
  const L = [
    ['ALLO INNOWARE – RECURRING TASK TRACKER (working prototype)', 'h1'],
    ['Flow: Task_Master defines what recurs → the engine creates one row per cycle in Cycles → employee closes the cycle from My_Tasks (or the daily phone form) → hourly check alerts the manager the same day → manager acknowledges → unresolved items escalate to leadership.', ''],
    ['SHEETS', 'h2'],
    ['My_Tasks – the ONLY sheet an employee uses. Pick your name, see open / overdue / upcoming tasks, enter Ticket ID or update text, tick Mark Done.', ''],
    ['Manager_View – team summary (open, overdue, awaiting ack, escalated), open items with Acknowledge tick + Action dropdown, and 14-day alert history showing whether each task was completed afterwards.', ''],
    ['Task_Master – recurring task definitions incl. frequency, due time, proof type and per-task SLA hours. Last 3 columns are auto-filled.', ''],
    ['Cycles – system register: one row per task cycle with completion, alert, acknowledgement and escalation timestamps. Written only by the script.', ''],
    ['Completion_Log / Email_Log / Run_Log – audit trail proving no duplicate completions, emails or cycles.', ''],
    ['Config – manager & leadership emails, working days, demo clock. Test_Cases – the 8 required tests with steps and expected results.', ''],
    ['RECURRENCE LOGIC', 'h2'],
    ['Fixed calendar schedule: Due(n) = First Due + (n − 1) × Frequency, moved to the next working day if it lands on a holiday. Late completion does not push the schedule out (no drift) and early completion does not pull it in.', ''],
    ['The next cycle is created automatically the moment the current one is completed (shown as Upcoming until it opens), or when the current cycle\'s due date passes even if incomplete (the missed cycle stays Overdue and keeps escalating – it is never silently overwritten).', ''],
    ['Daily tasks create one cycle per working day. Cycle ID = TaskID-C### is the unique key, so running the engine any number of times cannot duplicate a cycle.', ''],
    ['DAILY TASK COMPLETION – "Post, then paste"', 'h2'],
    ['1. Employee posts the daily update in the WhatsApp group as usual.  2. Copies that same message and pastes it into My_Tasks (column G + tick) or into the one-screen phone form linked/pinned in the WhatsApp group.  3. The system records who, when (vs. 11:00 cut-off), the exact text, and the source; closes today\'s cycle and opens tomorrow\'s.', ''],
    ['Why: zero extra writing (it is a copy-paste of work already done), the stored text is real proof the manager can match against the group, the form collects the Google account email so identity is verified, and a duplicate submission is ignored. Screenshots were rejected (heavy, not searchable); reading WhatsApp groups automatically needs a paid WhatsApp Business API integration – a possible later phase.', ''],
    ['SLA & ESCALATION TIMING (configurable per task in Task_Master)', 'h2'],
    ['Daily task: due 11:00 → manager alert from 11:30 (next hourly run, same day) → manager must acknowledge within 3 h → leadership if not acknowledged by then, or if acknowledged but still not done by 17:00 (due + 6 h).', ''],
    ['7/15/30-day portal task: due 18:00 on due date → manager alert from 18:30 (same evening) → acknowledge within 16 h (≈ 10:30–11:00 next working day) → leadership if not acknowledged by then, or if still open at due + 24 h (18:00 next day), whichever is later.', ''],
    ['Reasoning: the employee gets the whole working day; the manager hears the same day; the manager gets one working morning to act before leadership is involved; leadership only sees items where the manager loop itself failed or the task is a full day late.', ''],
    ['No spam: each cycle gets at most ONE manager alert and ONE leadership escalation (timestamps stamped in Cycles); one digest email per run, not one per task; no emails on non-working days (deferred to the next working day); completed or waived cycles drop out immediately; a script lock prevents two runs overlapping.', ''],
    ['MANAGER ACTION AFTER THE ALERT', 'h2'],
    ['Speak to the employee → choose "Action taken" (Followed up / Reassigned / Waive this cycle) → tick Acknowledge in Manager_View, or click the 1-click Acknowledge link in the email (when the web app is deployed). The system records ack by/at and the Alert History shows whether the task was completed afterwards.', ''],
    ['SETUP FOR THE EVALUATOR', 'h2'],
    ['Extensions ▸ Apps Script ▸ run setup() (already done in the shared copy) → set your email in Config → use the "Allo Tasks" menu. Demo employee emails use +aliases of the owner\'s address, so every email lands in one inbox. Use the ⏩ menu items to simulate time passing for Tests 4–6.', ''],
    ['Known limits: in consumer Gmail accounts Google may not reveal another editor\'s email to triggers, so "Completed By" uses the selected employee name (+ verified email when available, always via the form). MailApp quota ≈ 100 emails/day on free accounts.', '']
  ];
  sh.getRange(1, 1, L.length, 1).setValues(L.map(x => [x[0]])).setWrap(true).setVerticalAlignment('top');
  L.forEach((x, i) => {
    const c = sh.getRange(i + 1, 1);
    if (x[1] === 'h1') c.setFontSize(16).setFontWeight('bold').setFontColor('#1f3a5f');
    if (x[1] === 'h2') c.setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  });
  sh.setColumnWidth(1, 980);
}

function writeTests_() {
  const sh = getSh_(SH.TESTS);
  sh.clear();
  const rows = [
    ['Test', 'What it proves', 'Steps', 'Expected result', 'Observed / ✓'],
    ['1 Recurring cycle', 'Completing a 7/15/30-day cycle closes it and the next cycle appears automatically',
      'My_Tasks → B2 = Employee B → row T002-C001: type TKT-1001 in G → tick Mark Done.',
      'Cycles: T002-C001 = Completed with ticket, by, at. T002-C002 created (due +7 days, Upcoming). Task_Master "Current Cycle" moves to C002. Completion_Log +1 row.', ''],
    ['2 Single-point completion', 'Employee updates once; every other sheet follows',
      'Same as Test 1 (only one edit was made). Then B2 = Employee C, try TKT-1001 again on T003.',
      'No other sheet needs editing. Re-used ticket is rejected with a message (no duplicate proof).', ''],
    ['3 Daily task', '"Post, then paste" method for a task with no Ticket ID',
      'B2 = Employee A → paste the WhatsApp update text in G and tick. OR menu ▸ Create daily-update phone form → submit it. Submit the form a second time.',
      'T001 cycle for today = Completed / Completed Late with text + source. Tomorrow\'s cycle is Upcoming. Second submission is ignored (Run_Log note).', ''],
    ['4 Same-day manager alert', 'Overdue tasks trigger an email the same day',
      'Menu ▸ Run check now (T003 and T004 are already past due in the demo data; T001/T002 after their cut-off).',
      'One digest email to manager (employees cc). "Manager Alert Sent" stamped in Cycles; Email_Log +1.', ''],
    ['5 Manager acknowledgement', 'System knows the manager reviewed it and whether the task got done',
      'Manager_View → T003 row: pick Action taken, tick Acknowledge (or use the email link). Then complete T003 as Employee C.',
      'Cycles: Ack = Yes, Ack By/At, Action. Alert history shows "Yes – time" and the task outcome (Completed Late at …).', ''],
    ['6 Leadership escalation', 'Unacknowledged / unresolved items go to leadership automatically',
      'Leave T004 unacknowledged and incomplete. Menu ▸ ⏩ advance clock +1 day & run check.',
      'Leadership email for T004 with reason "Manager did not acknowledge within 16h". Escalated At stamped; Manager_View row turns dark red.', ''],
    ['7 Timing / SLA', 'Defined and configurable SLA', 'See README ▸ SLA section; values per task in Task_Master columns I–K.',
      'Alert = due + grace (same day); escalation = alert + ack SLA if no ack, or max(due + escalation hrs, ack deadline) if acked but open.', ''],
    ['8 No duplicates', 'Re-running never duplicates cycles, completions or emails',
      'Menu ▸ Run check now 3 times. Tick Mark Done again on an already completed item. Submit the daily form twice.',
      'Run_Log shows 0 new cycles / 0 alerts / 0 escalations on repeat runs; Email_Log unchanged; Completion_Log has one row per cycle; duplicate tick returns "already completed".', ''],
    ['Reset', 'Start the demo again', 'Menu ▸ ⏹ reset clock, then ♻ reload fresh demo data.', 'Clean demo state relative to today.', '']
  ];
  sh.getRange(1, 1, rows.length, 5).setValues(rows).setWrap(true).setVerticalAlignment('top');
  hdr_(sh.getRange(1, 1, 1, 5));
  [170, 260, 380, 420, 140].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
}

// ───────────────────────────── utilities ─────────────────────────────
/**
 * Works both as a container-bound script (Extensions ▸ Apps Script) and as a
 * standalone project (script.google.com): a standalone project creates its own
 * spreadsheet on first run and remembers it.
 */
function ss_() {
  const p = PropertiesService.getScriptProperties();
  let a = null;
  try { a = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { a = null; }
  if (a) {
    if (p.getProperty('SS_ID') !== a.getId()) p.setProperty('SS_ID', a.getId());
    return a;
  }
  const id = p.getProperty('SS_ID');
  if (id) return SpreadsheetApp.openById(id);
  const created = SpreadsheetApp.create('Allo – Recurring Task Tracker');
  p.setProperty('SS_ID', created.getId());
  p.setProperty('STANDALONE', '1');
  Logger.log('Standalone project: created spreadsheet ' + created.getUrl());
  return created;
}
function getSh_(n) {
  const ss = ss_();
  let sh = ss.getSheetByName(n);
  if (!sh && Object.keys(SH).some(k => SH[k] === n)) { buildSheets_(); sh = ss.getSheetByName(n); }
  return sh;
}
function withLock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(30000);
  try { return fn(); } finally { l.releaseLock(); }
}
function getNow_() {
  const v = cfg_()[K.SIM_NOW];
  return isDate_(v) ? new Date(v.getTime()) : new Date();
}
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime()); }
function dayStart_(d) { const x = new Date(d); x.setHours(0, 0, 0, 0); return x; }
function addDays_(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
function addHours_(d, h) { return new Date(new Date(d).getTime() + h * 36e5); }
function isWorkingDay_(d, conf) {
  const list = String(conf[K.WORKDAYS] || 'Mon,Tue,Wed,Thu,Fri,Sat').split(',').map(s => s.trim().slice(0, 3).toLowerCase());
  return list.indexOf(DOW[new Date(d).getDay()].toLowerCase()) >= 0;
}
function nextWorkingDay_(d, conf) {
  let x = dayStart_(d), g = 0;
  while (!isWorkingDay_(x, conf) && g++ < 14) x = addDays_(x, 1);
  return x;
}
function parseTime_(t) {
  if (isDate_(t)) return [t.getHours(), t.getMinutes()];
  const m = String(t || '18:00').match(/(\d{1,2}):(\d{2})/);
  return m ? [Number(m[1]), Number(m[2])] : [18, 0];
}
function deadline_(due, time) { const p = parseTime_(time); const x = dayStart_(due); x.setHours(p[0], p[1], 0, 0); return x; }
function cycleId_(taskId, n) { return taskId + '-C' + ('00' + n).slice(-3); }
function num_(v, def) { return (v === '' || v === null || isNaN(Number(v))) ? def : Number(v); }
function uniq_(a) { return a.filter((x, i) => x && a.indexOf(x) === i); }
function taskMap_(tasks) { const m = {}; tasks.forEach(t => { m[t.id] = t; }); return m; }
function freqLabel_(t) { return !t ? '' : (t.freq === 1 ? 'Daily' : 'Every ' + t.freq + ' days'); }
function proofHint_(r, formUrl) {
  return r[C.PROOF_TYPE] === PROOF_DAILY
    ? 'Paste the WhatsApp update text' + (formUrl ? ' (or use phone form)' : '')
    : 'Ticket ID from portal';
}
function fmt_(d, f) {
  if (!isDate_(d)) return d === undefined || d === null ? '' : String(d);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), f || 'dd-MMM-yyyy HH:mm');
}
function esc_(s) {
  return String(s === undefined || s === null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function plus_(email, tag) {
  if (!email || email.indexOf('@') < 0) return '';
  const p = email.split('@');
  return p[0] + '+' + tag + '@' + p[1];
}
function hdr_(rg) { return rg.setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff').setWrap(true); }
function safeEmail_() { try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; } }
function safeEffective_() { try { return Session.getEffectiveUser().getEmail() || ''; } catch (e) { return ''; } }
function toast_(m) { try { ss_().toast(m, 'Allo Tasks', 8); } catch (e) { /* no UI */ } }
function alert_(m) { try { SpreadsheetApp.getUi().alert(m); } catch (e) { Logger.log(m); } }
function confirm_(m) {
  try {
    const ui = SpreadsheetApp.getUi();
    return ui.alert(m, ui.ButtonSet.YES_NO) === ui.Button.YES;
  } catch (e) { return true; }
}
