/**
 * Working-day logic, how often reminders go out, and the month-end email.
 *
 * Everything that must never fire on a weekend goes through isWorkingDay_ here,
 * so "no reminders at weekends" is enforced in one place.
 */

// Indirection so tests can pretend it is a different day.
function now_() {
  return new Date();
}

// "7 days, excluding the weekend" is read as one working week = 5 working
// days. Change it without touching code: Project Settings > Script properties >
// REMINDER_EVERY_WORKING_DAYS (e.g. 1 for daily, 7 for seven working days).
const REMINDER_EVERY_WORKING_DAYS_DEFAULT = 5;

function reminderCadenceDays_() {
  const raw = PropertiesService.getScriptProperties().getProperty('REMINDER_EVERY_WORKING_DAYS');
  const n = Number(raw);
  return raw && n >= 1 ? Math.floor(n) : REMINDER_EVERY_WORKING_DAYS_DEFAULT;
}

// Calendar date in the script's timezone as [year, month, day]. All the maths
// below is done on that date alone, so it can't be thrown off by the time of day.
function ymdParts_(date) {
  return dayKey_(date).split('-').map(Number);
}

// 0 = Sunday ... 6 = Saturday, for the date as seen in the script's timezone.
function weekdayOf_(date) {
  const p = ymdParts_(date);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay();
}

function isWorkingDay_(date) {
  const w = weekdayOf_(date);
  return w >= 1 && w <= 5;
}

// How many working days lie after `from` up to and including `to`.
// Monday -> the next Monday is 5; Friday -> Monday is 1.
function workingDaysBetween_(from, to) {
  const a = ymdParts_(from);
  const b = ymdParts_(to);
  const end = Date.UTC(b[0], b[1] - 1, b[2]);
  let cur = Date.UTC(a[0], a[1] - 1, a[2]);
  let n = 0;
  for (;;) {
    cur += 86400000;
    if (cur > end) break;
    const w = new Date(cur).getUTCDay();
    if (w >= 1 && w <= 5) n++;
  }
  return n;
}

// True on the final working day of the month (e.g. Friday 30th when the 31st
// is a Saturday), so a month-end email never lands on a weekend.
function isLastWorkingDayOfMonth_(date) {
  if (!isWorkingDay_(date)) return false;
  const p = ymdParts_(date);
  let cur = Date.UTC(p[0], p[1] - 1, p[2]);
  for (;;) {
    cur += 86400000;
    const d = new Date(cur);
    if (d.getUTCMonth() !== p[1] - 1) return true; // ran off the end of the month
    const w = d.getUTCDay();
    if (w >= 1 && w <= 5) return false; // another working day still to come
  }
}

// ---------- month-end email ----------

// Runs daily (see setupAutomationTriggers) but only acts on the last working
// day of the month, and only once per month.
function sendMonthEndPrompt() {
  const today = now_();
  if (!isLastWorkingDayOfMonth_(today)) return;

  const monthKey = dayKey_(today).slice(0, 7);
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MONTH_END_SENT') === monthKey) return;

  sendMonthEndEmails_({ today });
  props.setProperty('MONTH_END_SENT', monthKey);
}

// Menu: sends the month-end email to YOU ONLY, so you can see exactly what
// people will get without anyone else receiving anything.
function previewMonthEndEmail() {
  const me = (Session.getEffectiveUser().getEmail() || '').toLowerCase();
  const sent = sendMonthEndEmails_({ today: now_(), onlyEmail: me });
  SpreadsheetApp.getUi().alert(sent.length
    ? 'Sent the month-end email to you only.'
    : 'Nothing sent: you need to be in the Owners sheet (Pilot ticked) and have at least one task.');
}

function capList_(items, max) {
  return { shown: items.slice(0, max), more: Math.max(0, items.length - max) };
}

// Lists every invited owner's tasks for the month and asks for PWS ideas.
// opts: { today, onlyEmail? }. Returns the names emailed.
function sendMonthEndEmails_(opts) {
  const ss = getSpreadsheet_();
  const tracker = ensureSheet_(ss, TRACKER_SHEET, TRACKER_HEADERS);
  const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
  const baseUrl = getSiteBaseUrl_();
  const monthKey = dayKey_(opts.today).slice(0, 7);

  const tData = tracker.getDataRange().getValues();
  const tc = n => tData[0].indexOf(n);
  const byOwner = {};
  for (let i = 1; i < tData.length; i++) {
    const owner = tData[i][tc('Owner')];
    if (!owner) continue;
    const status = tData[i][tc('Status')];
    const item = { id: tData[i][tc('TaskID')], task: tData[i][tc('Task')], meeting: tData[i][tc('Meeting')], status };
    const bucket = byOwner[owner] || (byOwner[owner] = { done: [], open: [] });
    if (status === STATUS.DONE) {
      const doneAt = tc('DoneAt') !== -1 && tData[i][tc('DoneAt')] ? tData[i][tc('DoneAt')] : tData[i][tc('Last Updated')];
      if (dayKey_(doneAt).slice(0, 7) === monthKey) bucket.done.push(item);
    } else {
      bucket.open.push(item);
    }
  }

  const oData = owners.getDataRange().getValues();
  const oc = n => oData[0].indexOf(n);
  const sent = [];

  for (let i = 1; i < oData.length; i++) {
    const name = oData[i][oc('Name')];
    const email = String(oData[i][oc('Email')] || '').trim();
    if (!name || !email || oData[i][oc('Pilot')] !== true) continue;
    if (opts.onlyEmail && email.toLowerCase() !== opts.onlyEmail) continue;
    const bucket = byOwner[name];
    if (!bucket || (!bucket.done.length && !bucket.open.length)) continue;

    let token = oData[i][oc('Token')];
    if (!token) {
      token = Utilities.getUuid();
      owners.getRange(i + 1, oc('Token') + 1).setValue(token);
    }

    const done = capList_(bucket.done, 15);
    const open = capList_(bucket.open, 25);
    const link = `${baseUrl}?token=${token}`;
    const pwsLink = `${baseUrl}?token=${token}&tab=pws`;
    const doneUrl = makeDoneUrl_(baseUrl, token);

    const line = it => `- [${it.id}] ${it.task}`;
    const text = `Hi ${name},\n\nIt's month-end. Here's where your tasks stand.\n\n` +
      `Done this month (${bucket.done.length}):\n${done.shown.map(line).join('\n') || '- none'}${done.more ? `\n...and ${done.more} more` : ''}\n\n` +
      `Still open (${bucket.open.length}):\n${open.shown.map(it => `${line(it)} (${it.status})`).join('\n') || '- none'}${open.more ? `\n...and ${open.more} more` : ''}\n\n` +
      `Is there a PWS you'd like us to set up? Add it on the PWS tab of your checklist (${pwsLink})\n\n` +
      `Your full checklist: ${link}`;

    const html = `<p>Hi ${escapeHtml_(name)},</p>` +
      `<p>It's month-end. Here's where your tasks stand.</p>` +
      `<p><strong>Done this month (${bucket.done.length})</strong></p>` +
      (done.shown.length ? buildItemsListHtml_(done.shown) : '<p>None yet.</p>') +
      (done.more ? `<p>...and ${done.more} more.</p>` : '') +
      `<p><strong>Still open (${bucket.open.length})</strong></p>` +
      (open.shown.length ? buildItemsListHtml_(open.shown, it => `${escapeHtml_(it.task)} (${escapeHtml_(it.status)})`, doneUrl, true) : '<p>Nothing open.</p>') +
      (open.more ? `<p>...and ${open.more} more.</p>` : '') +
      `<p><strong>Is there a PWS you'd like us to set up?</strong> Add it on the <a href="${pwsLink}">PWS tab</a> of your checklist.</p>` +
      `<p>Your full checklist: <a href="${link}">${escapeHtml_(link)}</a></p>`;

    MailApp.sendEmail({ to: email, subject: 'Your tasks this month, and any PWS you would like', body: text, htmlBody: html });
    sent.push(name);
  }
  return sent;
}
