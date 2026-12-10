// Breakthrough Intake: receives answers from the intake website, writes one row per client
// into this Google Sheet, and emails a formatted report to the practitioner.
// Deploy: a standalone Apps Script project, Deploy > New deployment > Web app,
// Execute as: Me, Who has access: Anyone.

const REPORT_TO = 'alex@klarolaw.com';
const SITE_KEY = 'OD1TFoDfDsRiMXObbUU1sA';
const SHEET_ID = '1LCQ20ScYq6Ufq75W8lvoRXayotsCtB-dppfsO9X7bAk';
const SHEET_NAME = 'Responses';
const FIXED = ['Submitted', 'Last updated', 'Times sent', 'Client', 'Contact', 'Session date', 'Safety yes', 'Submission ID'];
const SAFETY = ['a1', 'a2', 'a3', 'a4', 'a5', 'a6', 'a7'];

function doGet() {
  return json_({ ok: true, service: 'breakthrough-intake' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const p = JSON.parse(e.postData.contents);
    if (p.key !== SITE_KEY) return json_({ ok: false, error: 'bad key' });
    const a = p.answers || {};
    const labels = (p.labels || []).filter(l => Array.isArray(l) && /^[a-z0-9]{1,8}$/.test(l[0])).slice(0, 200);
    const id = String(p.id || '').slice(0, 64);
    if (!id || !clean_(a.name)) return json_({ ok: false, error: 'missing name' });

    const sh = sheet_();
    const head = headers_(sh, labels);
    const col = {};
    head.forEach((h, i) => col[h] = i);
    const idCol = col['Submission ID'];
    const last = sh.getLastRow();
    let rowNum = 0, prev = null;
    if (last > 1) {
      const ids = sh.getRange(2, idCol + 1, last - 1, 1).getValues();
      const i = ids.findIndex(r => r[0] === id);
      if (i >= 0) { rowNum = i + 2; prev = sh.getRange(rowNum, 1, 1, head.length).getValues()[0]; }
    }
    const now = new Date();
    const yes = SAFETY.filter(k => a[k] === 'Yes').length;
    const row = new Array(head.length).fill('');
    if (prev) prev.forEach((v, i) => row[i] = v);
    row[col['Submitted']] = prev ? prev[col['Submitted']] : now;
    row[col['Last updated']] = now;
    row[col['Times sent']] = (prev ? Number(prev[col['Times sent']]) || 0 : 0) + 1;
    row[col['Client']] = clean_(a.name);
    row[col['Contact']] = clean_(a.contact);
    row[col['Session date']] = clean_(a.date);
    row[col['Safety yes']] = yes;
    row[col['Submission ID']] = id;
    labels.forEach(([k, sec, l]) => { row[col[sec + ' | ' + l]] = clean_(a[k]); });
    if (rowNum) sh.getRange(rowNum, 1, 1, head.length).setValues([row]);
    else sh.appendRow(row);

    sendReport_(a, labels, yes, !!prev, sh.getParent().getUrl());
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.getSheets()[0];
    sh.setName(SHEET_NAME);
  }
  return sh;
}

// Make sure every question has a column; new questions are added at the end.
function headers_(sh, labels) {
  const width = Math.max(sh.getLastColumn(), 1);
  let head = sh.getRange(1, 1, 1, width).getValues()[0].filter(String);
  if (!head.length) head = FIXED.slice();
  const want = labels.map(([k, sec, l]) => sec + ' | ' + l);
  want.forEach(h => { if (head.indexOf(h) < 0) head.push(h); });
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setWrap(true).setVerticalAlignment('top');
  sh.setFrozenRows(1);
  sh.setFrozenColumns(4);
  return head;
}

function clean_(v) {
  if (v === undefined || v === null) return '';
  let s = String(v).slice(0, 5000);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // keep answers from running as formulas
  return s;
}

function sendReport_(a, labels, yes, updated, sheetUrl) {
  const e = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const name = String(a.name || 'Client');
  const has = v => v !== undefined && v !== null && String(v).trim() !== '';
  let html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#13211e;max-width:720px">';
  html += '<h2 style="margin:0 0 4px">Intake: ' + e(name) + (updated ? ' (updated)' : '') + '</h2>';
  html += '<p style="color:#5a6b66;margin:0 0 16px">' + [a.contact, a.date ? 'Session ' + a.date : ''].filter(has).map(e).join(' · ') + '</p>';
  if (yes) {
    const qs = labels.filter(l => SAFETY.indexOf(l[0]) >= 0 && a[l[0]] === 'Yes').map(l => '<li>' + e(l[2]) + '</li>').join('');
    html += '<div style="background:#fbeae3;border-left:4px solid #b3431d;padding:10px 14px;margin:0 0 16px"><b>' + yes + ' yes in the safety screen.</b> Discuss before confirming the session; refer out where needed.<ul style="margin:6px 0 0 18px;padding:0">' + qs + '</ul></div>';
  }
  let sec = '';
  let table = null;
  const flush = () => { if (table) { html += table + '</table>'; table = null; } };
  labels.forEach(([k, s, l]) => {
    if (s !== sec) { flush(); sec = s; html += '<h3 style="margin:22px 0 6px;border-bottom:1px solid #dbe4e1;padding-bottom:4px">' + e(s) + '</h3>'; }
    if (!has(a[k])) return;
    if (/^e[vm]\d/.test(k)) {
      if (!table) table = '<table style="border-collapse:collapse;width:100%">';
      table += '<tr><td style="padding:3px 8px 3px 0;color:#5a6b66;width:45%">' + e(l) + '</td><td style="padding:3px 0">' + e(a[k]) + '</td></tr>';
    } else {
      flush();
      html += '<p style="margin:8px 0 2px;color:#5a6b66">' + e(l) + '</p><p style="margin:0 0 8px;white-space:pre-wrap">' + e(a[k]) + '</p>';
    }
  });
  flush();
  html += '<p style="color:#5a6b66;margin-top:24px">Blank questions are left out. All answers are also in the <a href="' + sheetUrl + '">responses sheet</a>.</p></div>';
  const subject = 'Intake' + (updated ? ' updated' : '') + ': ' + name + (a.date ? ' (session ' + a.date + ')' : '') + (yes ? ' [' + yes + ' safety yes]' : '');
  MailApp.sendEmail({ to: REPORT_TO, subject: subject, htmlBody: html, name: 'Breakthrough Intake' });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
