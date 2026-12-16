/**
 * Team tabs (e.g. Krispy Kreme) and PWS requests.
 *
 * Teams: a sheet with one row per team and the bracket tags that route a task
 * to it, e.g.   KK | KK, Krispy Kreme   — so a task written "[KK] Open 3 kiosks"
 * belongs to the KK team with no migration, because that's already how MoM
 * tasks are written. A person is on a team if the team's name appears in their
 * Owners row, "Teams" column (comma-separated).
 *
 * Members can see every task of the team, add tasks for any member, and
 * reassign a team task to another member. Every call is checked on the server
 * against the caller's token, not just hidden in the page.
 */

const TEAMS_SHEET = 'Teams';
const TEAMS_HEADERS = ['Team', 'Tags'];
const PWS_SHEET = 'PWS';
const PWS_HEADERS = ['Timestamp', 'Name', 'Email', 'Topic', 'Notes', 'Source'];

function splitList_(s) {
  return String(s == null ? '' : s).split(/[,;\n]/).map(x => x.trim()).filter(Boolean);
}

// Reads the Teams sheet. A brand-new sheet gets a KK starter row to copy from.
function loadTeams_(ss) {
  const existed = !!ss.getSheetByName(TEAMS_SHEET);
  const sheet = ensureSheet_(ss, TEAMS_SHEET, TEAMS_HEADERS);
  if (!existed && sheet.getLastRow() < 2) sheet.appendRow(['KK', 'KK, Krispy Kreme']);

  const data = sheet.getDataRange().getValues();
  const nameCol = data[0].indexOf('Team');
  const tagsCol = data[0].indexOf('Tags');
  const teams = [];
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][nameCol] || '').trim();
    if (!name) continue;
    const tags = splitList_(data[i][tagsCol]);
    if (!tags.length) tags.push(name);
    teams.push({ name, nameLower: name.toLowerCase(), tags: tags.map(t => ({ display: t, lower: t.toLowerCase() })) });
  }
  return teams;
}

// "[KK] Open 3 kiosks" -> "KK"
function taskTagOf_(taskText) {
  const m = /^\s*\[([^\]]+)\]/.exec(String(taskText || ''));
  return m ? m[1].trim() : '';
}

function teamOfTask_(taskText, teams) {
  const tag = taskTagOf_(taskText).toLowerCase();
  if (!tag) return null;
  return teams.find(t => t.tags.some(x => x.lower === tag)) || null;
}

// Team names (as spelled in the Teams sheet) that a person's "Teams" cell lists.
function teamNamesFromCell_(cell, teams) {
  const wanted = splitList_(cell).map(s => s.toLowerCase());
  return teams.filter(t => wanted.indexOf(t.nameLower) !== -1).map(t => t.name);
}

// Who is calling, which team, and who is on it. Returns { error } unless the
// token is valid AND that person is a member of that team.
function teamContext_(ss, token, teamName) {
  if (!token || !teamName) return { error: 'Missing fields' };
  const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
  const data = owners.getDataRange().getValues();
  const c = n => data[0].indexOf(n);

  let me = null;
  for (let i = 1; i < data.length; i++) {
    if (data[i][c('Token')] === token) {
      me = { name: data[i][c('Name')], email: data[i][c('Email')] };
      break;
    }
  }
  if (!me) return { error: 'Invalid token' };

  const teams = loadTeams_(ss);
  const team = teams.find(t => t.nameLower === String(teamName).trim().toLowerCase());
  if (!team) return { error: 'Unknown team' };

  const members = [];
  for (let i = 1; i < data.length; i++) {
    const name = data[i][c('Name')];
    const email = data[i][c('Email')];
    if (!name || !email) continue;
    if (teamNamesFromCell_(data[i][c('Teams')], [team]).length) members.push({ name, email });
  }
  if (!members.some(m => m.name === me.name)) return { error: 'You are not a member of this team' };
  return { me, team, members, teams };
}

// ---------- team tab: read ----------

function getTeamView_(token, teamName) {
  const ss = getSpreadsheet_();
  const ctx = teamContext_(ss, token, teamName);
  if (ctx.error) return ctx;

  const tracker = ensureSheet_(ss, TRACKER_SHEET, TRACKER_HEADERS);
  const data = tracker.getDataRange().getValues();
  const c = n => data[0].indexOf(n);

  const tasks = [];
  for (let i = 1; i < data.length; i++) {
    const team = teamOfTask_(data[i][c('Task')], [ctx.team]);
    if (!team) continue;
    tasks.push({
      id: data[i][c('TaskID')],
      owner: data[i][c('Owner')],
      task: data[i][c('Task')],
      meeting: data[i][c('Meeting')],
      momDate: data[i][c('MoM Date')],
      status: data[i][c('Status')],
      revisedTimelineDate: data[i][c('Revised Timeline Date')]
    });
  }
  return {
    team: ctx.team.name,
    tag: ctx.team.tags[0].display,
    me: ctx.me.name,
    members: ctx.members.map(m => m.name).sort(),
    tasks
  };
}

// ---------- team tab: add and reassign ----------

function createTeamTask_(payload) {
  const { token, team: teamName } = payload;
  const task = String(payload.task || '').trim();
  if (!token || !teamName || !task) return { error: 'Missing fields' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const ctx = teamContext_(ss, token, teamName);
    if (ctx.error) return ctx;

    const assignee = ctx.members.find(m => m.name === (payload.ownerName || ctx.me.name));
    if (!assignee) return { error: 'You can only assign to members of this team' };

    // Make sure the task carries the team's tag, so it shows up on the team tab.
    const text = teamOfTask_(task, [ctx.team]) ? task : `[${ctx.team.tags[0].display}] ${task}`;

    const tracker = ensureSheet_(ss, TRACKER_SHEET, TRACKER_HEADERS);
    const row = buildTaskRow_(tracker, {
      owner: assignee.name,
      ownerEmail: assignee.email,
      task: text,
      meeting: `Added by ${ctx.me.name} (${ctx.team.name} team)`,
      notified: assignee.name === ctx.me.name, // adding one for yourself needs no email
      sourceKey: `team:${Utilities.getUuid()}`
    });
    tracker.appendRow(row);
    return { ok: true, id: row[getHeaderRow_(tracker).indexOf('TaskID')], task: text, owner: assignee.name };
  } finally {
    lock.releaseLock();
  }
}

function reassignTeamTask_(payload) {
  const { token, team: teamName, id, newOwnerName } = payload;
  if (!token || !teamName || !id || !newOwnerName) return { error: 'Missing fields' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const ctx = teamContext_(ss, token, teamName);
    if (ctx.error) return ctx;

    const target = ctx.members.find(m => m.name === newOwnerName);
    if (!target) return { error: 'You can only reassign to members of this team' };

    const tracker = ensureSheet_(ss, TRACKER_SHEET, TRACKER_HEADERS);
    const data = tracker.getDataRange().getValues();
    const c = n => data[0].indexOf(n);

    for (let i = 1; i < data.length; i++) {
      if (data[i][c('TaskID')] !== id) continue;
      if (!teamOfTask_(data[i][c('Task')], [ctx.team])) return { error: 'That task is not part of this team' };
      if (data[i][c('Owner')] === target.name) return { ok: true, unchanged: true };

      tracker.getRange(i + 1, c('Owner') + 1).setValue(target.name);
      tracker.getRange(i + 1, c('OwnerEmail') + 1).setValue(target.email);
      tracker.getRange(i + 1, c('Notified') + 1).setValue(false); // so the new owner is told
      tracker.getRange(i + 1, c('Reminder Count') + 1).setValue(0);
      tracker.getRange(i + 1, c('Last Updated') + 1).setValue(new Date());
      return { ok: true, owner: target.name };
    }
    return { error: 'Task not found' };
  } finally {
    lock.releaseLock();
  }
}

// ---------- PWS requests ----------

// Adds a request to the PWS sheet and lets the admin know.
function addPwsRequest_(ss, owner, topic, notes, source) {
  const sheet = ensureSheet_(ss, PWS_SHEET, PWS_HEADERS);
  const headerRow = getHeaderRow_(sheet);
  sheet.appendRow(buildRowByHeaders_(headerRow, {
    Timestamp: new Date(),
    Name: owner.name,
    Email: owner.email,
    Topic: topic,
    Notes: notes || '',
    Source: source
  }));
  notifyAdminOfPws_(owner, topic, notes, source);
}

function notifyAdminOfPws_(owner, topic, notes, source) {
  try {
    const admin = Session.getEffectiveUser().getEmail();
    if (!admin) return;
    const body = `${owner.name} would like a PWS:\n\n${topic}${notes ? `\n\n${notes}` : ''}\n\n(via ${source}; all requests are in the PWS sheet)`;
    MailApp.sendEmail({
      to: admin,
      subject: `New PWS request: ${topic}`,
      body,
      htmlBody: `<p><strong>${escapeHtml_(owner.name)}</strong> would like a PWS:</p><p>${escapeHtml_(topic)}</p>` +
        (notes ? `<p>${escapeHtml_(notes).replace(/\n/g, '<br>')}</p>` : '') +
        `<p style="color:#666;">via ${escapeHtml_(source)}; all requests are in the PWS sheet.</p>`
    });
  } catch (err) {
    // the request is saved either way
  }
}

function submitPws_(payload) {
  const { token } = payload;
  const topic = String(payload.topic || '').trim();
  const notes = String(payload.notes || '').trim();
  if (!token || !topic) return { error: 'Missing fields' };
  if (topic.length > 300 || notes.length > 2000) return { error: 'That is too long' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const found = findOwnerByToken_(ss, token);
    if (!found) return { error: 'Invalid token' };
    const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
    const email = owners.getRange(found.row, OWNERS_HEADERS.indexOf('Email') + 1).getValue();
    addPwsRequest_(ss, { name: found.name, email }, topic, notes, 'checklist');
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// A person's own PWS requests, newest first, so they can see theirs landed.
function getPwsForToken_(token) {
  if (!token) return { error: 'Missing token' };
  const ss = getSpreadsheet_();
  const found = findOwnerByToken_(ss, token);
  if (!found) return { error: 'Invalid token' };

  const sheet = ensureSheet_(ss, PWS_SHEET, PWS_HEADERS);
  const data = sheet.getDataRange().getValues();
  const c = n => data[0].indexOf(n);
  const requests = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][c('Name')] !== found.name) continue;
    requests.push({ timestamp: data[i][c('Timestamp')], topic: data[i][c('Topic')], notes: data[i][c('Notes')] });
  }
  requests.reverse();
  return { requests: requests.slice(0, 50) };
}
