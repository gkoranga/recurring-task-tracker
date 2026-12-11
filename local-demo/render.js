'use strict';
const { numToCol, isDate } = require('./gas-mock');

const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const p2 = n => String(n).padStart(2, '0');
function fmtDate(d, withTime) {
  const s = p2(d.getDate()) + '-' + MON[d.getMonth()] + '-' + d.getFullYear();
  return withTime ? s + ' ' + p2(d.getHours()) + ':' + p2(d.getMinutes()) : s;
}
function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

const CSS = `
*{box-sizing:border-box} body{margin:0;background:#f8f9fa;font-family:Arial,"Liberation Sans",Helvetica,sans-serif;color:#202124}
.app{background:#fff;border:1px solid #dadce0;display:inline-block;min-width:100%;position:relative}
.bar{display:flex;align-items:center;gap:10px;padding:10px 14px;border-bottom:1px solid #dadce0;background:#fff}
.logo{width:22px;height:28px;background:#0f9d58;border-radius:3px;position:relative}
.logo:after{content:"";position:absolute;left:5px;top:9px;width:12px;height:12px;border:2px solid #fff;border-radius:1px}
.title{font-size:17px}.sub{font-size:12px;color:#5f6368}
.menu{font-size:13px;color:#3c4043;display:flex;gap:16px;padding:4px 14px 8px;border-bottom:1px solid #dadce0}
.menu b{color:#0b57d0}
.clock{margin-left:auto;font-size:12px;background:#e8f0fe;color:#0b57d0;padding:4px 10px;border-radius:12px}
table.g{border-collapse:collapse;font-size:12.5px;table-layout:fixed}
table.g td,table.g th{border:1px solid #e2e3e3;padding:3px 6px;vertical-align:middle;overflow:hidden;white-space:nowrap;text-overflow:ellipsis;height:22px}
table.g td.w{white-space:normal;word-break:break-word}
table.g th{background:#f8f9fa;color:#5f6368;font-weight:normal;font-size:11px;text-align:center}
table.g th.rn{width:40px}
.cb{display:inline-block;width:14px;height:14px;border:2px solid #5f6368;border-radius:2px;vertical-align:middle}
.cb.on{background:#1a73e8;border-color:#1a73e8;position:relative}
.cb.on:after{content:"";position:absolute;left:3px;top:0px;width:4px;height:8px;border:solid #fff;border-width:0 2px 2px 0;transform:rotate(45deg)}
.dd:after{content:" ▾";color:#5f6368;float:right}
.tabs{display:flex;gap:2px;background:#f1f3f4;border-top:1px solid #dadce0;padding:0 10px;font-size:12.5px;flex-wrap:wrap}
.tabs span{padding:7px 12px;color:#3c4043}
.tabs span.on{background:#fff;color:#0b57d0;font-weight:bold;border-bottom:3px solid #0b57d0}
.toast{position:absolute;right:24px;top:70px;z-index:5;background:#323232;color:#fff;padding:12px 18px;border-radius:4px;font-size:13px;max-width:560px;box-shadow:0 2px 6px rgba(0,0,0,.3)}
.toast b{color:#8ab4f8;display:block;font-size:11px;margin-bottom:3px}
.callout{position:absolute;background:#ffeb3b;color:#000;font-size:12px;padding:4px 8px;border-radius:3px;font-weight:bold}
`;

function displayValue(c) {
  const v = c.v;
  if (c.checkbox && typeof v === 'boolean') return '<span class="cb' + (v ? ' on' : '') + '"></span>';
  if (isDate(v)) return esc(fmtDate(v, !c.fmt || /HH/.test(c.fmt)));
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return esc(v);
}

/** Render a mock Sheet as Google-Sheets-like HTML. */
function sheetHtml(ss, sheet, opts = {}) {
  const lastR = Math.max(opts.minRows || 0, Math.min(sheet.getLastRow() + (opts.extraRows ?? 2), opts.maxRows || 80));
  let lastC = opts.cols || 0;
  if (!lastC) for (const k in sheet.cells) { const [r, c] = k.split(',').map(Number); const x = sheet.cells[k]; if (r <= lastR && (x.v !== '' || x.bg)) lastC = Math.max(lastC, c); }
  lastC = Math.max(lastC, 1);
  const covered = {}, span = {};
  sheet.merges.forEach(m => { span[m.r + ',' + m.c] = m; for (let i = 0; i < m.nr; i++) for (let j = 0; j < m.nc; j++) if (i || j) covered[(m.r + i) + ',' + (m.c + j)] = 1; });
  let tw = 40; for (let c = 1; c <= lastC; c++) tw += (sheet.colWidths[c] || 100);
  let h = '<table class="g" style="width:' + tw + 'px"><colgroup><col style="width:40px">';
  for (let c = 1; c <= lastC; c++) h += '<col style="width:' + (sheet.colWidths[c] || 100) + 'px">';
  h += '</colgroup><tr><th class="rn"></th>';
  for (let c = 1; c <= lastC; c++) h += '<th>' + numToCol(c) + '</th>';
  h += '</tr>';
  for (let r = 1; r <= lastR; r++) {
    const rh = sheet.rowHeights[r];
    h += '<tr' + (rh ? ' style="height:' + rh + 'px"' : '') + '><th class="rn">' + r + '</th>';
    for (let c = 1; c <= lastC; c++) {
      if (covered[r + ',' + c]) continue;
      const x = sheet.peek(r, c);
      const m = span[r + ',' + c];
      let st = '', cls = [];
      if (x) {
        if (x.bg) st += 'background:' + x.bg + ';';
        if (x.bold) st += 'font-weight:bold;';
        if (x.size) st += 'font-size:' + x.size + 'px;';
        if (x.color) st += 'color:' + x.color + ';';
        if (x.wrap) cls.push('w');
        if (x.list && !x.checkbox) cls.push('dd');
        if (x.checkbox) st += 'text-align:center;';
      }
      const nxt = sheet.peek(r, c + 1);
      if (x && x.v !== '' && !x.wrap && !m && (!nxt || nxt.v === '')) st += 'overflow:visible;text-overflow:clip;position:relative;z-index:1;';
      h += '<td' + (m ? ' colspan="' + m.nc + '"' : '') + (cls.length ? ' class="' + cls.join(' ') + '"' : '') + (st ? ' style="' + st + '"' : '') + '>' + (x ? displayValue(x) : '') + '</td>';
    }
    h += '</tr>';
  }
  return h + '</table>';
}

function page(ss, sheetName, clockStr, opts = {}) {
  const sheet = ss.getSheetByName(sheetName);
  const tabs = ss.getSheets().map(s => '<span' + (s.name === sheetName ? ' class="on"' : '') + '>' + esc(s.name) + '</span>').join('');
  const toast = opts.toast ? '<div class="toast"><b>Allo Tasks</b>' + esc(opts.toast) + '</div>' : '';
  return '<!doctype html><html><head><meta charset="utf-8"><title>' + esc(sheetName) + '</title><style>' + CSS + '</style></head><body>' +
    '<div class="app"><div class="bar"><div class="logo"></div><div><div class="title">Allo Innoware – Recurring Task Tracker</div>' +
    '<div class="sub">Local demo · real Code.gs running on simulated Google Sheets</div></div>' +
    '<div class="clock">🕒 ' + esc(clockStr) + ' IST</div></div>' +
    '<div class="menu"><span>File</span><span>Edit</span><span>View</span><span>Insert</span><span>Format</span><span>Data</span><span>Extensions</span><b>Allo Tasks ▾</b></div>' +
    sheetHtml(ss, sheet, opts) + '<div class="tabs">' + tabs + '</div></div>' + toast + '</body></html>';
}

function emailPage(mail, clockStr) {
  return '<!doctype html><html><head><meta charset="utf-8"><title>Email</title><style>' + CSS +
    '.mail{background:#fff;margin:0;padding:22px 28px;border:1px solid #dadce0;min-height:100vh}.mh{font-size:21px;margin-bottom:14px}' +
    '.meta{font-size:13px;color:#5f6368;line-height:1.7;margin-bottom:16px;border-bottom:1px solid #eee;padding-bottom:12px}.meta b{color:#202124}' +
    '.av{display:inline-block;width:36px;height:36px;border-radius:50%;background:#1f3a5f;color:#fff;text-align:center;line-height:36px;margin-right:10px;vertical-align:middle;font-weight:bold}' +
    '</style></head><body><div class="mail"><div class="mh">' + esc(mail.subject) + '</div><div class="meta"><span class="av">A</span>' +
    '<b>' + esc(mail.name || 'Allo Task Tracker') + '</b> &lt;demo.owner@gmail.com&gt;<br>To: ' + esc(mail.to) + (mail.cc ? '<br>Cc: ' + esc(mail.cc) : '') +
    '<br>Sent: ' + esc(clockStr) + ' IST</div>' + mail.htmlBody + '</div></body></html>';
}

module.exports = { page, emailPage, fmtDate, CSS, esc };
