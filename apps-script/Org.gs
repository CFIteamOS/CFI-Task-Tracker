/**
 * Organization view: what is happening across the company, built from the
 * whole MoM (actions, decisions, slide additions) plus how the tasks are
 * moving. Visible to everyone with a checklist link, read-only.
 *
 * It shows summaries and what got done, not a list of each person's open or
 * blocked tasks: those stay on the person's own checklist and their team tab.
 */

const MOM_NOTES_SHEET = 'MoM Notes';
const MOM_NOTES_HEADERS = ['MessageId', 'Meeting', 'MoM Date', 'Decisions', 'Slides', 'ActionCount'];
const ORG_RECENT_DAYS = 14;
const ORG_STALE_DAYS = 14;
const ORG_NOTES_DAYS = 45;

// The bullets under a "[Heading]" line of a MoM. Same tolerance as the actions
// parser: bold markup around the heading, wrapped bullets joined back up, and
// the section ends at the next [Heading] or at prose after a blank line.
function parseBulletSection_(body, headingName) {
  const lines = String(body || '').split('\n');
  const re = new RegExp('^[\\s*_]*\\[' + headingName + '\\][\\s*_:]*$', 'i');
  const start = lines.findIndex(l => re.test(l));
  if (start === -1) return [];
  const out = [];
  let sawBlank = false;
  for (let i = start + 1; i < lines.length; i++) {
    const raw = lines[i].replace(/\r$/, '');
    const t = raw.trim();
    if (!t) { sawBlank = true; continue; }
    if (/^[\s*_]*\[[^\]]+\][\s*_:]*$/.test(t)) break;       // next heading
    const bullet = /^[-*\u2022]\s+(.*)$/.exec(t);
    if (bullet) { out.push(bullet[1].trim()); sawBlank = false; continue; }
    if (sawBlank || !out.length || /^(thanks|thank you|regards|best|cheers)\b[\s!,.]*$/i.test(t)) break;                      // trailing prose such as "Thanks!"
    out[out.length - 1] += ' ' + t;                          // wrapped line
  }
  return out.filter(Boolean);
}

// Called by the scan with the message ids already stored; returns a row or null.
function momNotesRow_(message, meetingTitle, momDate, body, actionCount, seenIds) {
  const id = message.getId();
  if (seenIds.has(id)) return null;
  seenIds.add(id);
  const decisions = parseBulletSection_(body, 'Decisions');
  const slides = parseBulletSection_(body, 'Slide Additions');
  if (!decisions.length && !slides.length && !actionCount) return null;
  return [id, meetingTitle, momDate, decisions.join('\n'), slides.join('\n'), actionCount];
}

function loadMomNoteIds_(ss) {
  const sheet = ensureSheet_(ss, MOM_NOTES_SHEET, MOM_NOTES_HEADERS);
  const set = new Set();
  const v = sheet.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0]) set.add(String(v[i][0]));
  return set;
}

function appendMomNotes_(ss, rows) {
  if (!rows.length) return;
  const sheet = ensureSheet_(ss, MOM_NOTES_SHEET, MOM_NOTES_HEADERS);
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, MOM_NOTES_HEADERS.length).setValues(rows);
}

function daysAgoDate_(n) { return new Date(now_().getTime() - n * 86400000); }

// Pure: builds the view from plain rows so it can be tested without sheets.
// tasks: [{task, owner, status, doneAt, lastUpdated, momDate}], notes: [{meeting, date, decisions[], slides[], actionCount}]
function buildOrgView_(tasks, notes, teams) {
  const recentCut = daysAgoDate_(ORG_RECENT_DAYS), staleCut = daysAgoDate_(ORG_STALE_DAYS), notesCut = daysAgoDate_(ORG_NOTES_DAYS);
  const asDate = v => (v instanceof Date ? v : (v ? new Date(v) : null));
  const brands = {};
  const bucket = name => brands[name] || (brands[name] = { brand: name, open: 0, blocked: 0, stale: 0, doneRecent: 0, newRecent: 0 });
  const done = [];
  let open = 0, blocked = 0, stale = 0, doneRecent = 0, newRecent = 0;

  tasks.forEach(t => {
    const b = bucket(groupOfTask_(t.task, teams));
    const isDone = t.status === 'Done';
    const doneAt = asDate(t.doneAt) || asDate(t.lastUpdated);
    const created = asDate(t.momDate);
    if (created && created >= recentCut) { b.newRecent++; newRecent++; }
    if (isDone) {
      if (doneAt && doneAt >= recentCut) {
        b.doneRecent++; doneRecent++;
        done.push({ task: withoutTag_(t.task), brand: b.brand, owner: t.owner, doneAt });
      }
      return;
    }
    b.open++; open++;
    if (t.status === 'Blocked') { b.blocked++; blocked++; }
    const upd = asDate(t.lastUpdated) || created;
    if (upd && upd < staleCut) { b.stale++; stale++; }
  });

  const recentNotes = notes
    .filter(n => { const d = asDate(n.date); return d && d >= notesCut; })
    .sort((a, b) => asDate(b.date) - asDate(a.date))
    .map(n => ({ meeting: n.meeting, date: asDate(n.date).toISOString(), decisions: n.decisions, slides: n.slides, actionCount: n.actionCount }));

  return {
    days: ORG_RECENT_DAYS,
    totals: { open, blocked, stale, doneRecent, newRecent, meetings: recentNotes.filter(n => asDate(n.date) >= recentCut).length },
    brands: Object.keys(brands).map(k => brands[k]).filter(b => b.open || b.doneRecent || b.newRecent)
      .sort((a, b) => (b.open + b.doneRecent) - (a.open + a.doneRecent)),
    notes: recentNotes.slice(0, 20),
    done: done.sort((a, b) => b.doneAt - a.doneAt).slice(0, 25).map(d => ({ task: d.task, brand: d.brand, owner: d.owner, doneAt: d.doneAt.toISOString() }))
  };
}

function getOrgView_(token) {
  if (!token) return { error: 'Missing token' };
  const ss = getSpreadsheet_();
  if (!findOwnerByToken_(ss, token)) return { error: 'Invalid token' };

  const tracker = ensureSheet_(ss, TRACKER_SHEET, TRACKER_HEADERS);
  const v = tracker.getDataRange().getValues();
  const c = n => v[0].indexOf(n);
  const tasks = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][c('TaskID')]) continue;
    tasks.push({ task: String(v[i][c('Task')] || ''), owner: v[i][c('Owner')], status: v[i][c('Status')], doneAt: v[i][c('DoneAt')], lastUpdated: v[i][c('Last Updated')], momDate: v[i][c('MoM Date')] });
  }
  const nSheet = ensureSheet_(ss, MOM_NOTES_SHEET, MOM_NOTES_HEADERS);
  const nv = nSheet.getDataRange().getValues();
  const notes = [];
  for (let i = 1; i < nv.length; i++) {
    notes.push({ meeting: nv[i][1], date: nv[i][2], decisions: String(nv[i][3] || '').split('\n').filter(Boolean), slides: String(nv[i][4] || '').split('\n').filter(Boolean), actionCount: Number(nv[i][5]) || 0 });
  }
  return buildOrgView_(tasks, notes, loadTeams_(ss));
}
