// Breakthrough Intake: receives answers from the intake website, writes one row per client
// into this Google Sheet, and emails a formatted report to the practitioner.
// Deploy: a standalone Apps Script project, Deploy > New deployment > Web app,
// Execute as: Me, Who has access: Anyone.

const REPORT_TO = 'alex@klarolaw.com,jr@onpeakenergy.com';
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
  const has = v => v !== undefined && v !== null && String(v).trim() !== '';
  const name = String(a.name || 'Client');
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const when = Utilities.formatDate(now, tz, 'MMMM d, yyyy h:mm a');
  const qs = labels.filter(l => l[0] !== 'name' && l[0] !== 'contact');

  // PDF: every question in order, blank ones marked
  let doc = '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,Helvetica,sans-serif;color:#13211e;font-size:11pt;line-height:1.45;margin:36px 44px}' +
    'h1{font-family:Georgia,serif;font-size:22pt;margin:0 0 4px;color:#0e6b5b}' +
    '.sub{color:#5a6b66;font-size:10pt;margin:0 0 18px}' +
    '.who{border-top:2px solid #0e6b5b;border-bottom:1px solid #dbe4e1;padding:10px 0;margin:0 0 18px}' +
    '.who td{padding:2px 18px 2px 0;font-size:10.5pt}.who .k{color:#5a6b66}' +
    '.q{margin:0 0 14px;page-break-inside:avoid}' +
    '.n{color:#0e6b5b;font-weight:bold}.qt{font-weight:bold;margin:0 0 4px}' +
    '.a{margin:0;padding:8px 10px;background:#f4f7f6;border-left:3px solid #0e6b5b;white-space:pre-wrap}' +
    '.blank{color:#8a9a95;font-style:italic;background:#fafafa;border-left-color:#dbe4e1}' +
    '.foot{margin-top:24px;color:#8a9a95;font-size:9pt}' +
    '</style></head><body>';
  doc += '<h1>Before the Session</h1><p class="sub">Client intake' + (updated ? ' (updated)' : '') + '</p>';
  doc += '<table class="who"><tr><td class="k">Client</td><td><b>' + e(name) + '</b></td></tr>' +
    '<tr><td class="k">Contact</td><td>' + (has(a.contact) ? e(a.contact) : '–') + '</td></tr>' +
    '<tr><td class="k">Submitted</td><td>' + e(when) + '</td></tr></table>';
  doc += '<div class="q"><p class="qt"><span class="n">1.</span> Explain the Four Requisites.</p><p class="a blank">Shown to the client; no answer field</p></div>';
  let n = 1;
  qs.forEach(([k, s, l]) => {
    n = /^p\d+$/.test(k) ? Number(k.slice(1)) : n + 1;
    doc += '<div class="q"><p class="qt"><span class="n">' + n + '.</span> ' + e(l) + '</p>' +
      (has(a[k]) ? '<p class="a">' + e(a[k]) + '</p>' : '<p class="a blank">No answer</p>') + '</div>';
  });
  doc += '<p class="foot">Confidential. Prepared from the client\'s own answers on the intake form.</p></body></html>';
  const fname = 'Intake - ' + name.replace(/[^A-Za-z0-9 ._-]/g, '').trim() + ' - ' + Utilities.formatDate(now, tz, 'yyyy-MM-dd') + '.pdf';
  const pdf = Utilities.newBlob(doc, 'text/html', 'intake.html').getAs(MimeType.PDF).setName(fname);

  // Email body: short summary, the full answers are in the PDF
  const answered = qs.filter(l => has(a[l[0]])).length;
  let html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#13211e;max-width:640px">';
  html += '<p><b>' + e(name) + '</b> ' + (updated ? 'updated their' : 'completed the') + ' Before the Session intake.</p>';
  html += '<p style="color:#5a6b66">' + [has(a.contact) ? e(a.contact) : '', answered + ' of ' + qs.length + ' questions answered', e(when)].filter(String).join(' · ') + '</p>';
  html += '<p>The full answers are in the attached PDF. They are also in the <a href="' + sheetUrl + '">responses sheet</a>.</p></div>';
  const subject = 'Intake' + (updated ? ' updated' : '') + ': ' + name;
  MailApp.sendEmail({ to: REPORT_TO, subject: subject, htmlBody: html, name: 'Breakthrough Intake', attachments: [pdf] });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
