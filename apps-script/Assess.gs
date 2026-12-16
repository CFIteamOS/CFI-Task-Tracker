/**
 * OKR assessment, end to end inside the tracker.
 *
 * Flow:
 *   1. Admin opens a quarter (sheet menu). Everyone in the cycle sees an
 *      "Assessment" tab with their OKRs for that quarter.
 *   2. The employee writes what they achieved against each OKR (and may give
 *      themselves a 1-5), saves a draft, then submits. Their manager gets an
 *      email.
 *   3. The manager (from the Master Employee List) sees their direct reports,
 *      reads each submitted self-assessment, gives each OKR a 1-5 and a
 *      comment, plus an overall 1-5, and submits. Submitting sends it to the
 *      employee, who then sees it (and can print it).
 *   4. Admin builds a report sheet any time.
 *
 * Who can see what, enforced here on the server:
 *   - an employee: only their own assessment; the manager's side only after
 *     the manager has submitted (drafts stay private);
 *   - a manager: only their direct reports (by the Master Employee List); an
 *     employee's draft stays hidden until the employee submits;
 *   - nobody else.
 * One row per person per quarter lives in the "Assessments" sheet.
 */

const ASSESS_SHEET = 'Assessments';
const ASSESS_HEADERS = ['Cycle', 'EmployeeEmail', 'EmployeeName', 'ManagerEmail',
  'SelfJSON', 'SelfStatus', 'SelfSubmittedAt', 'MgrJSON', 'MgrStatus', 'MgrSubmittedAt',
  'OverallRating', 'OverallComment', 'SnapshotJSON'];
const MAX_ASSESS_TEXT = 2000;

function assessQuarter_() {
  return PropertiesService.getScriptProperties().getProperty('ASSESS_QUARTER') || '';
}

// ---------- who is in the assessment pilot ----------

// Emails of everyone with AssessPilot ticked. Nobody else can see the
// assessment, be reviewed, or be emailed about it.
function assessPilotEmails_(ss) {
  const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
  const data = owners.getDataRange().getValues();
  const c = n => data[0].indexOf(n);
  const set = new Set();
  for (let i = 1; i < data.length; i++) {
    if (data[i][c('AssessPilot')] === true) {
      const e = String(data[i][c('Email')] || '').trim().toLowerCase();
      if (e) set.add(e);
    }
  }
  return set;
}

// Makes the AssessPilot column real checkboxes (unticked by default).
function ensureAssessPilotCheckboxes_() {
  const owners = ensureSheet_(getSpreadsheet_(), OWNERS_SHEET, OWNERS_HEADERS);
  const col = getHeaderRow_(owners).indexOf('AssessPilot') + 1;
  if (!col) return;
  owners.getRange(2, col, Math.max(owners.getLastRow() - 1, 200), 1).insertCheckboxes();
}

// ---------- admin menu ----------

function openAssessment() {
  const ui = SpreadsheetApp.getUi();
  const id = okrWorkbookId_();
  if (!id) { ui.alert('Set the OKR workbook first (Task Tracker > Set OKR workbook...).'); return; }
  let quarters = [];
  try { quarters = readOkrRows_(id).quarters; } catch (err) { ui.alert('Could not read the OKR workbook: ' + err.message); return; }
  const suggested = quarters[quarters.length - 1] || '';
  const res = ui.prompt('Open assessment', `Which quarter should people assess? OKR quarters found: ${quarters.join(', ')}.`, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const q = String(res.getResponseText() || '').trim() || suggested;
  if (quarters.indexOf(q) === -1) { ui.alert(`"${q}" is not a quarter in the workbook.`); return; }
  PropertiesService.getScriptProperties().setProperty('ASSESS_QUARTER', q);
  ensureAssessPilotCheckboxes_();
  ui.alert(`Assessment is open for ${q}, but only people with the AssessPilot box ticked in the Owners sheet can see it (nobody yet unless you tick your own row). Nobody has been emailed.`);
}

function closeAssessment() {
  PropertiesService.getScriptProperties().deleteProperty('ASSESS_QUARTER');
  SpreadsheetApp.getUi().alert('Assessment closed. Everything submitted is kept; people just can\'t edit any more.');
}

// Adds anyone from the Master Employee List who has no row in Owners yet
// (so they get a checklist link). They are NOT invited: Pilot stays unticked,
// so no welcome or reminder emails go to them until you tick it.
function addPeopleFromMaster() {
  const ui = SpreadsheetApp.getUi();
  const id = okrWorkbookId_();
  if (!id) { ui.alert('Set the OKR workbook first.'); return; }
  const ss = getSpreadsheet_();
  const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
  const header = getHeaderRow_(owners);
  const have = new Set(getColumnValues_(owners, 'Email').map(e => String(e).trim().toLowerCase()));
  let added = 0;
  readMasterList_(id).filter(m => m.included && m.email && !have.has(m.email)).forEach(m => {
    owners.appendRow(buildRowByHeaders_(header, { Name: m.name, Email: m.email, Token: Utilities.getUuid(), WelcomeSent: false, Pilot: false }));
    have.add(m.email);
    added++;
  });
  ensureAssessPilotCheckboxes_();
  ui.alert(added ? `Added ${added} people to Owners (people marked No for the cycle are skipped). They are not invited and not in the assessment pilot: tick Pilot / AssessPilot when you want that.` : 'Everyone in the cycle already has a row in Owners.');
}

// A flat, readable report plus a per-manager progress table.
function buildAssessmentReport() {
  const ui = SpreadsheetApp.getUi();
  const q = assessQuarter_();
  if (!q) { ui.alert('No assessment is open. Open one first.'); return; }
  const rep = assessmentReportData_(q);
  const ss = getSpreadsheet_();
  const write = (name, rows) => {
    const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
    sheet.clear();
    rows.forEach(r => sheet.appendRow(r));
    sheet.setFrozenRows(1);
  };
  write('Assessment Report', rep.detail);
  write('Assessment Progress', rep.progress);
  ui.alert(`Report built for ${q}: sheets "Assessment Report" and "Assessment Progress".`);
}

function assessmentReportData_(quarter) {
  const ss = getSpreadsheet_();
  const sheet = ensureSheet_(ss, ASSESS_SHEET, ASSESS_HEADERS);
  const data = sheet.getDataRange().getValues();
  const c = n => data[0].indexOf(n);
  const byEmail = {};
  for (let i = 1; i < data.length; i++) if (data[i][c('Cycle')] === quarter) byEmail[String(data[i][c('EmployeeEmail')]).toLowerCase()] = data[i];

  const pilotSet = assessPilotEmails_(ss);
  const master = readMasterList_(okrWorkbookId_()).filter(m => m.included && m.email && pilotSet.has(m.email));
  const detail = [['Cycle', 'Employee', 'Email', 'Manager', 'Manager email', 'OKR brand', 'OKR', 'Achievements (self)', 'Self rating', 'Manager rating', 'Manager comment', 'Overall rating', 'Overall comment', 'Self status', 'Manager status']];
  const mgr = {};
  master.forEach(m => {
    const row = byEmail[m.email];
    const selfStatus = (row && row[c('SelfStatus')]) || 'Not started';
    const mgrStatus = (row && row[c('MgrStatus')]) || 'Not started';
    const mg = mgr[m.managerName || '(no manager)'] || (mgr[m.managerName || '(no manager)'] = { n: 0, self: 0, mgr: 0 });
    mg.n++; if (selfStatus === 'Submitted') mg.self++; if (mgrStatus === 'Submitted') mg.mgr++;
    if (!row) { detail.push([quarter, m.name, m.email, m.managerName, m.managerEmail, '', '', '', '', '', '', '', '', selfStatus, mgrStatus]); return; }
    const snap = JSON.parse(row[c('SnapshotJSON')] || '[]');
    const self = JSON.parse(row[c('SelfJSON')] || '{}');
    const mj = JSON.parse(row[c('MgrJSON')] || '{}');
    const shown = mgrStatus === 'Submitted';
    (snap.length ? snap : [{ key: '', brand: '', objective: '(no OKRs)' }]).forEach((o, i) => {
      detail.push([quarter, m.name, m.email, m.managerName, m.managerEmail, o.brand, o.objective,
        (self[o.key] || {}).text || '', (self[o.key] || {}).rating || '',
        shown ? (mj[o.key] || {}).rating || '' : '', shown ? (mj[o.key] || {}).comment || '' : '',
        i === 0 && shown ? row[c('OverallRating')] : '', i === 0 && shown ? row[c('OverallComment')] : '',
        selfStatus, mgrStatus]);
    });
  });
  const progress = [['Manager', 'Direct reports', 'Self-assessments submitted', 'Manager reviews submitted']];
  Object.keys(mgr).sort().forEach(k => progress.push([k, mgr[k].n, mgr[k].self, mgr[k].mgr]));
  return { detail, progress };
}

// ---------- shared lookups ----------

function validRating_(v) {
  if (v === '' || v == null) return null;
  const n = Number(v);
  return Number.isInteger(n) && n >= 1 && n <= 5 ? n : undefined; // undefined = invalid
}

function cleanText_(v) {
  return String(v == null ? '' : v).trim().slice(0, MAX_ASSESS_TEXT);
}

// Who is calling, which quarter is open, and what the Master Employee List says.
function assessContext_(ss, token) {
  if (!token) return { error: 'Missing token' };
  const found = findOwnerByToken_(ss, token);
  if (!found) return { error: 'Invalid token' };
  const quarter = assessQuarter_();
  if (!quarter) return { error: 'No assessment is open right now' };
  const id = okrWorkbookId_();
  if (!id) return { error: 'No assessment is open right now' };
  let rows, master;
  try { rows = readOkrRows_(id).rows; master = readMasterList_(id); } catch (err) { return { error: 'Could not read the OKR workbook right now.' }; }
  const email = ownerEmailOf_(found);
  const pilot = assessPilotEmails_(ss);
  if (!email || !pilot.has(email)) return { error: 'No assessment is open right now' }; // not in the pilot: same answer as "closed"
  return { found, email, quarter, rows, master, pilot, me: master.find(m => m.email && m.email === email) || null };
}

function okrsFor_(rows, quarter, names) {
  return rows.filter(r => r.quarter === quarter && r.owners.some(o => names.indexOf(normName_(o)) !== -1));
}

function assessRowFor_(sheet, quarter, email) {
  const data = sheet.getDataRange().getValues();
  const c = n => data[0].indexOf(n);
  for (let i = 1; i < data.length; i++) {
    if (data[i][c('Cycle')] === quarter && String(data[i][c('EmployeeEmail')]).toLowerCase() === email) {
      const obj = {};
      data[0].forEach((h, j) => { obj[h] = data[i][j]; });
      return { idx: i + 1, obj };
    }
  }
  return null;
}

function writeAssessRow_(sheet, existing, fields) {
  const header = getHeaderRow_(sheet);
  if (!existing) { sheet.appendRow(buildRowByHeaders_(header, fields)); return; }
  Object.keys(fields).forEach(k => {
    const ci = header.indexOf(k);
    if (ci !== -1) sheet.getRange(existing.idx, ci + 1).setValue(fields[k]);
  });
}

function snapshotOf_(okrs) {
  return okrs.map(r => ({ key: r.key, brand: r.brand || 'Company-wide', bucket: r.bucket, objective: r.objective, initiatives: r.initiatives }));
}

function safeParse_(s, fallback) {
  try { return s ? JSON.parse(s) : fallback; } catch (err) { return fallback; }
}

function assessLink_(token, tab) {
  return `${getSiteBaseUrl_()}?token=${token}&tab=${tab}`;
}

function notifyEmail_(to, subject, lines, linkUrl) {
  if (!to) return;
  try {
    MailApp.sendEmail({
      to, subject,
      body: lines.join('\n\n') + (linkUrl ? `\n\n${linkUrl}` : ''),
      htmlBody: lines.map(l => `<p>${escapeHtml_(l)}</p>`).join('') + (linkUrl ? `<p><a href="${linkUrl}">Open it here</a></p>` : '')
    });
  } catch (err) { /* the save already happened */ }
}

function tokenOfEmail_(ss, email) {
  const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
  const data = owners.getDataRange().getValues();
  const c = n => data[0].indexOf(n);
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][c('Email')]).trim().toLowerCase() === email) return data[i][c('Token')] || '';
  }
  return '';
}

// ---------- what the checklist needs to know ----------

// Used by getTasks: is an assessment open, and does this person manage anyone?
function assessmentInfoFor_(found) {
  const quarter = assessQuarter_();
  const id = okrWorkbookId_();
  if (!quarter || !id) return { quarter: null, isManager: false };
  let isManager = false;
  try {
    const email = ownerEmailOf_(found);
    const pilot = assessPilotEmails_(getSpreadsheet_());
    if (!email || !pilot.has(email)) return { quarter: null, isManager: false };
    isManager = readMasterList_(id).some(m => m.included && pilot.has(m.email) && m.managerEmail === email);
  } catch (err) { return { quarter: null, isManager: false }; }
  return { quarter, isManager };
}

// ---------- employee side ----------

function getAssessment_(token) {
  const ss = getSpreadsheet_();
  const ctx = assessContext_(ss, token);
  if (ctx.error) return ctx;
  if (!ctx.me || !ctx.me.included) return { error: 'You are not part of this assessment cycle.' };

  const names = okrNamesFor_(ctx.found, ctx.master);
  const okrs = snapshotOf_(okrsFor_(ctx.rows, ctx.quarter, names));
  const sheet = ensureSheet_(ss, ASSESS_SHEET, ASSESS_HEADERS);
  const row = assessRowFor_(sheet, ctx.quarter, ctx.email);
  const o = row ? row.obj : {};
  const mgrDone = o.MgrStatus === 'Submitted';
  return {
    quarter: ctx.quarter, name: ctx.me.name, managerName: ctx.me.managerName,
    okrs,
    self: { items: safeParse_(o.SelfJSON, {}), status: o.SelfStatus || 'Draft', submittedAt: o.SelfSubmittedAt || null },
    manager: mgrDone ? { items: safeParse_(o.MgrJSON, {}), overallRating: o.OverallRating, overallComment: o.OverallComment, submittedAt: o.MgrSubmittedAt } : null,
    // what was assessed (so a result stays readable if the workbook changes later)
    snapshot: mgrDone ? safeParse_(o.SnapshotJSON, okrs) : null
  };
}

function saveSelfAssessment_(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const ctx = assessContext_(ss, payload.token);
    if (ctx.error) return ctx;
    if (!ctx.me || !ctx.me.included) return { error: 'You are not part of this assessment cycle.' };

    const okrs = okrsFor_(ctx.rows, ctx.quarter, okrNamesFor_(ctx.found, ctx.master));
    const keys = new Set(okrs.map(r => r.key));
    const sheet = ensureSheet_(ss, ASSESS_SHEET, ASSESS_HEADERS);
    const existing = assessRowFor_(sheet, ctx.quarter, ctx.email);
    if (existing && existing.obj.SelfStatus === 'Submitted') return { error: 'You have already submitted this.' };
    if (!Array.isArray(payload.items)) return { error: 'Missing fields' };

    const items = {};
    for (const it of payload.items) {
      if (!keys.has(it.key)) return { error: 'One of those OKRs is not yours for this quarter.' };
      const rating = validRating_(it.rating);
      if (rating === undefined) return { error: 'Ratings must be between 1 and 5.' };
      items[it.key] = { text: cleanText_(it.text), rating };
    }
    const submit = payload.submit === true;
    if (submit) {
      if (!okrs.length) return { error: 'You have no OKRs to assess for this quarter.' };
      const missing = okrs.filter(r => !(items[r.key] && items[r.key].text)).length;
      if (missing) return { error: `Please write your achievements for every OKR before submitting (${missing} still empty).` };
    }

    const fields = {
      Cycle: ctx.quarter, EmployeeEmail: ctx.email, EmployeeName: ctx.me.name, ManagerEmail: ctx.me.managerEmail,
      SelfJSON: JSON.stringify(items), SelfStatus: submit ? 'Submitted' : 'Draft',
      SnapshotJSON: JSON.stringify(snapshotOf_(okrs))
    };
    if (submit) fields.SelfSubmittedAt = now_();
    writeAssessRow_(sheet, existing, fields);

    if (submit && ctx.me.managerEmail && ctx.pilot.has(ctx.me.managerEmail)) {
      const mTok = tokenOfEmail_(ss, ctx.me.managerEmail);
      notifyEmail_(ctx.me.managerEmail, `${ctx.me.name} has submitted their ${ctx.quarter} assessment`,
        [`${ctx.me.name} has submitted their self-assessment for ${ctx.quarter}. It is ready for your review.`],
        mTok ? assessLink_(mTok, 'team-assessment') : '');
    }
    return { ok: true, status: fields.SelfStatus };
  } finally {
    lock.releaseLock();
  }
}

// ---------- manager side ----------

function reportsOf_(ctx) {
  // Only people in the assessment pilot can be reviewed, so nobody outside it is ever shown or emailed.
  return ctx.email ? ctx.master.filter(m => m.included && m.email && ctx.pilot.has(m.email) && m.managerEmail && m.managerEmail === ctx.email) : [];
}

function getTeamAssessments_(token) {
  const ss = getSpreadsheet_();
  const ctx = assessContext_(ss, token);
  if (ctx.error) return ctx;
  const reports = reportsOf_(ctx);
  if (!reports.length) return { error: 'You do not have any direct reports in this cycle.' };
  const sheet = ensureSheet_(ss, ASSESS_SHEET, ASSESS_HEADERS);
  const data = sheet.getDataRange().getValues();
  const c = n => data[0].indexOf(n);
  const byEmail = {};
  for (let i = 1; i < data.length; i++) if (data[i][c('Cycle')] === ctx.quarter) byEmail[String(data[i][c('EmployeeEmail')]).toLowerCase()] = data[i];
  return {
    quarter: ctx.quarter,
    reports: reports.map(m => {
      const row = byEmail[m.email];
      return {
        email: m.email, name: m.name,
        okrCount: okrsFor_(ctx.rows, ctx.quarter, [normName_(m.name)]).length,
        selfStatus: (row && row[c('SelfStatus')]) || 'Not started',
        managerStatus: (row && row[c('MgrStatus')]) || 'Not started'
      };
    }).sort((a, b) => a.name.localeCompare(b.name))
  };
}

function getReportAssessment_(token, employeeEmail) {
  const ss = getSpreadsheet_();
  const ctx = assessContext_(ss, token);
  if (ctx.error) return ctx;
  const emp = reportsOf_(ctx).find(m => m.email === String(employeeEmail || '').toLowerCase());
  if (!emp) return { error: 'That person is not one of your direct reports.' };

  const okrs = snapshotOf_(okrsFor_(ctx.rows, ctx.quarter, [normName_(emp.name)]));
  const sheet = ensureSheet_(ss, ASSESS_SHEET, ASSESS_HEADERS);
  const row = assessRowFor_(sheet, ctx.quarter, emp.email);
  const o = row ? row.obj : {};
  const selfSubmitted = o.SelfStatus === 'Submitted';
  return {
    quarter: ctx.quarter, name: emp.name, email: emp.email, okrs,
    self: selfSubmitted ? { items: safeParse_(o.SelfJSON, {}), submittedAt: o.SelfSubmittedAt } : null, // drafts stay private
    selfStatus: o.SelfStatus || 'Not started',
    manager: { items: safeParse_(o.MgrJSON, {}), overallRating: o.OverallRating || '', overallComment: o.OverallComment || '', status: o.MgrStatus || 'Draft' }
  };
}

function saveManagerAssessment_(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const ctx = assessContext_(ss, payload.token);
    if (ctx.error) return ctx;
    const emp = reportsOf_(ctx).find(m => m.email === String(payload.email || '').toLowerCase());
    if (!emp) return { error: 'That person is not one of your direct reports.' };

    const okrs = okrsFor_(ctx.rows, ctx.quarter, [normName_(emp.name)]);
    const keys = new Set(okrs.map(r => r.key));
    const sheet = ensureSheet_(ss, ASSESS_SHEET, ASSESS_HEADERS);
    const existing = assessRowFor_(sheet, ctx.quarter, emp.email);
    if (existing && existing.obj.MgrStatus === 'Submitted') return { error: 'You have already submitted this review.' };
    if (!Array.isArray(payload.items)) return { error: 'Missing fields' };

    const items = {};
    for (const it of payload.items) {
      if (!keys.has(it.key)) return { error: 'One of those OKRs does not belong to this person for this quarter.' };
      const rating = validRating_(it.rating);
      if (rating === undefined) return { error: 'Ratings must be between 1 and 5.' };
      items[it.key] = { rating, comment: cleanText_(it.comment) };
    }
    const overall = validRating_(payload.overallRating);
    if (overall === undefined) return { error: 'The overall rating must be between 1 and 5.' };

    const submit = payload.submit === true;
    if (submit) {
      if (okrs.some(r => !(items[r.key] && items[r.key].rating))) return { error: 'Please rate every OKR before submitting.' };
      if (!overall) return { error: 'Please give an overall rating before submitting.' };
    }

    const fields = {
      Cycle: ctx.quarter, EmployeeEmail: emp.email, EmployeeName: emp.name, ManagerEmail: ctx.email,
      MgrJSON: JSON.stringify(items), MgrStatus: submit ? 'Submitted' : 'Draft',
      OverallRating: overall || '', OverallComment: cleanText_(payload.overallComment),
      SnapshotJSON: JSON.stringify(snapshotOf_(okrs))
    };
    if (submit) fields.MgrSubmittedAt = now_();
    writeAssessRow_(sheet, existing, fields);

    if (submit) {
      const eTok = tokenOfEmail_(ss, emp.email);
      notifyEmail_(emp.email, `Your ${ctx.quarter} assessment is ready`,
        [`Hi ${emp.name}, your manager has completed your assessment for ${ctx.quarter}. You can see it on your checklist.`],
        eTok ? assessLink_(eTok, 'assessment') : '');
    }
    return { ok: true, status: fields.MgrStatus };
  } finally {
    lock.releaseLock();
  }
}
