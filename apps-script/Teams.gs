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

// ---------- weekly team digest ----------

// Every member of a team gets one email listing everything still open on
// that team, grouped by person, so nobody has to open the site to see where
// the team stands. Someone on two teams gets one email with a section per
// team. Their own tasks come first, with the one-tap status buttons; the
// teammates' tasks are shown for visibility only.
//
// Runs on a Monday trigger. Only invited people (Pilot ticked) receive it,
// and it never goes out on a weekend.
function sendTeamDigest() {
  if (!isWorkingDay_(now_())) return;
  sendTeamDigestEmails_({});
}

// Menu: shows exactly what the first team member would receive, but sends it
// to you only, so nobody else gets anything.
function previewTeamDigest() {
  const me = (Session.getEffectiveUser().getEmail() || '').toLowerCase();
  const sent = sendTeamDigestEmails_({ previewTo: me });
  SpreadsheetApp.getUi().alert(sent.length
    ? `Sent a preview to you (as it would look for ${sent[0]}).`
    : 'Nothing to preview: no invited (Pilot) member of any team has been set up yet. Add a team name in the Owners sheet, Teams column.');
}

// opts.previewTo: send only one email, to this address, built for the first
// eligible member. Returns the names emailed (or previewed as).
function sendTeamDigestEmails_(opts) {
  const ss = getSpreadsheet_();
  const teams = loadTeams_(ss);
  const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
  const tracker = ensureSheet_(ss, TRACKER_SHEET, TRACKER_HEADERS);
  const baseUrl = getSiteBaseUrl_();

  const tData = tracker.getDataRange().getValues();
  const tc = n => tData[0].indexOf(n);
  // team name -> owner name -> open tasks
  const byTeam = {};
  for (let i = 1; i < tData.length; i++) {
    const status = tData[i][tc('Status')];
    if (status === STATUS.DONE) continue;
    const team = teamOfTask_(tData[i][tc('Task')], teams);
    if (!team) continue;
    const owner = tData[i][tc('Owner')];
    const t = byTeam[team.name] || (byTeam[team.name] = {});
    (t[owner] || (t[owner] = [])).push({ id: tData[i][tc('TaskID')], task: tData[i][tc('Task')], meeting: tData[i][tc('Meeting')], status });
  }

  const oData = owners.getDataRange().getValues();
  const oc = n => oData[0].indexOf(n);
  const sent = [];
  const MAX_PER_TEAM = 60;

  for (let i = 1; i < oData.length; i++) {
    const name = oData[i][oc('Name')];
    const email = String(oData[i][oc('Email')] || '').trim();
    if (!name || !email || oData[i][oc('Pilot')] !== true) continue;
    const memberOf = teamNamesFromCell_(oc('Teams') === -1 ? '' : oData[i][oc('Teams')], teams);
    if (!memberOf.length) continue;
    if (opts.previewTo && sent.length) break;

    let token = oData[i][oc('Token')];
    if (!token) {
      token = Utilities.getUuid();
      owners.getRange(i + 1, oc('Token') + 1).setValue(token);
    }
    const link = `${baseUrl}?token=${token}`;
    const doneUrl = makeDoneUrl_(baseUrl, token);

    let text = `Hi ${name},\n\nHere's everything still open on your team${memberOf.length > 1 ? 's' : ''}.\n`;
    let html = `<p>Hi ${escapeHtml_(name)},</p><p>Here's everything still open on your team${memberOf.length > 1 ? 's' : ''}.</p>`;
    let total = 0;

    memberOf.forEach(teamName => {
      const people = byTeam[teamName] || {};
      const peopleNames = Object.keys(people).sort((a, b) => (a === name ? -1 : b === name ? 1 : a.localeCompare(b)));
      const count = peopleNames.reduce((n, p) => n + people[p].length, 0);
      total += count;
      text += `\n${teamName} (${count} open)\n`;
      html += `<h3 style="margin:18px 0 4px;">${escapeHtml_(teamName)} <span style="color:#888; font-weight:normal; font-size:0.8em;">${count} open</span></h3>`;
      if (!count) { text += '- Nothing open. Nice.\n'; html += '<p>Nothing open. Nice.</p>'; return; }

      let shown = 0, hidden = 0;
      peopleNames.forEach(p => {
        const items = people[p];
        const room = Math.max(0, MAX_PER_TEAM - shown);
        const list = items.slice(0, room);
        hidden += items.length - list.length;
        if (!list.length) return;
        shown += list.length;
        const mine = p === name;
        text += `${mine ? 'You' : p}:\n${list.map(it => plainItemLine_({ id: it.id, task: withoutTag_(it.task) }, ` (${it.status})`)).join('\n')}\n`;
        html += `<p style="margin:10px 0 2px;"><strong>${mine ? 'You' : escapeHtml_(p)}</strong></p>`;
        html += mine
          ? buildItemsListHtml_(list, it => `${escapeHtml_(withoutTag_(it.task))} (${escapeHtml_(it.status)})`, doneUrl, true)
          : '<ul style="margin:4px 0 12px; padding-left:20px;">' + list.map(it => `<li>${escapeHtml_(withoutTag_(it.task))} <span style="color:#888;">(${escapeHtml_(it.status)})</span></li>`).join('') + '</ul>';
      });
      if (hidden) { text += `...and ${hidden} more on the ${teamName} tab.\n`; html += `<p style="color:#888;">...and ${hidden} more on the ${escapeHtml_(teamName)} tab.</p>`; }
    });

    const tab = memberOf[0].toLowerCase();
    text += `\nOpen your checklist and team tab: ${link}&tab=${encodeURIComponent(tab)}`;
    html += `<p>Open your checklist and team tab: <a href="${link}&tab=${encodeURIComponent(tab)}">${escapeHtml_(link)}</a></p>`;

    MailApp.sendEmail({
      to: opts.previewTo || email,
      subject: `${opts.previewTo ? `[PREVIEW as ${name}] ` : ''}Your team this week: ${total} open`,
      body: text, htmlBody: html
    });
    sent.push(name);
  }
  return sent;
}

// ---------- teams taken from the OKR sheet ----------

// Short names the MoMs already use as bracket tags.
const TEAM_ABBREVIATIONS = { 'krispy kreme': 'KK', 'frozen bottle': 'FB', 'sharief bhai': 'SB', 'cakezone': 'CZ', 'eatfit': 'EF', 'millet express': 'ME' };
// OKR-sheet values that are groupings or labels rather than a team of people.
const NOT_A_TEAM = ['', 'all brands', 'others', 'overall group', 'general', 'company okrs', 'supervisory', 'business operations', 'dubai', 'row', 'all'];
// Teams that exist in practice but may have no OKR rows of their own.
const EXTRA_TEAMS = ['Quality'];

// Works out which teams the OKR sheet suggests that the Teams sheet doesn't
// have yet. Pure function: rows from readOkrRows_, existing teams from loadTeams_.
function suggestedTeams_(okrRows, existingTeams) {
  const names = [];
  okrRows.forEach(r => {
    specificBrands_(r.brand).forEach(b => names.push(b));
    if (r.broaderFunction) names.push(r.broaderFunction);
  });
  EXTRA_TEAMS.forEach(n => names.push(n));

  const taken = new Set();
  existingTeams.forEach(t => { taken.add(t.nameLower); t.tags.forEach(x => taken.add(x.lower)); });

  const out = [];
  const seen = new Set();
  names.forEach(raw => {
    const name = String(raw).replace(/\+\+/g, '').trim();
    const low = name.toLowerCase();
    if (NOT_A_TEAM.indexOf(low) !== -1 || seen.has(low)) return;
    const abbr = TEAM_ABBREVIATIONS[low] || (Object.keys(TEAM_ABBREVIATIONS).map(k => TEAM_ABBREVIATIONS[k]).indexOf(name) !== -1 ? name : '');
    const full = Object.keys(TEAM_ABBREVIATIONS).find(k => TEAM_ABBREVIATIONS[k].toLowerCase() === low);
    const teamName = abbr || name;
    const candidates = [name, abbr, full ? full : ''].filter(Boolean).map(s => s.toLowerCase());
    candidates.forEach(c => seen.add(c));
    if (candidates.some(c => taken.has(c))) return;
    const tags = [name].concat(abbr && abbr.toLowerCase() !== low ? [abbr] : []);
    out.push({ team: teamName, tags: Array.from(new Set(tags)).join(', ') });
    taken.add(teamName.toLowerCase());
  });
  return out;
}

// Menu: Task Tracker > Add teams from the OKR sheet...
// Shows what it would add and asks first. It only adds missing team rows; it
// never changes who is on a team.
function addTeamsFromOkrSheet() {
  const ui = SpreadsheetApp.getUi();
  const id = okrWorkbookId_();
  if (!id) { ui.alert('Set the OKR workbook first (Task Tracker > Set OKR workbook...).'); return; }
  const ss = getSpreadsheet_();
  const existing = loadTeams_(ss);
  let rows;
  try { rows = readOkrRows_(id).rows; } catch (err) { ui.alert('Could not read the OKR workbook: ' + err.message); return; }
  const toAdd = suggestedTeams_(rows, existing);
  if (!toAdd.length) { ui.alert('The Teams sheet already has every brand and function from the OKR sheet.'); return; }
  const list = toAdd.map(t => `${t.team}  (tags: ${t.tags})`).join('\n');
  const res = ui.alert('Add these teams?', `${toAdd.length} new team(s):\n\n${list}\n\nThis only adds rows to the Teams sheet. Put people on a team by typing its name in their Teams cell in Owners (comma-separated for several).`, ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;
  const sheet = ensureSheet_(ss, TEAMS_SHEET, TEAMS_HEADERS);
  toAdd.forEach(t => sheet.appendRow([t.team, t.tags]));
  ui.alert(`Added ${toAdd.length} team(s).`);
}

// ---------- fill people's teams from their OKRs ----------

// A brand or function name as the OKR sheet writes it -> the team (from the
// Teams sheet) it belongs to, matched on the team's name or any of its tags.
function teamForOkrLabel_(label, teams) {
  const raw = String(label || '').replace(/\+\+/g, '').trim().toLowerCase();
  if (!raw) return null;
  const abbr = (TEAM_ABBREVIATIONS[raw] || '').toLowerCase();
  return teams.find(t => t.nameLower === raw || t.tags.some(x => x.lower === raw) ||
    (abbr && (t.nameLower === abbr || t.tags.some(x => x.lower === abbr)))) || null;
}

// For each person whose Teams cell is EMPTY, the teams their OKRs point to,
// using the latest quarter that has OKRs: the brands of the OKRs they own, and
// the OKR's function. Only teams that exist in the Teams sheet are used.
// Pure: owners = [{ row, name, email, teamsCell }].
function suggestTeamMembership_(owners, okrRows, quarters, master, teams) {
  const latest = quarters[quarters.length - 1];
  const rows = okrRows.filter(r => r.quarter === latest);
  const out = [];
  owners.forEach(o => {
    if (String(o.teamsCell || '').trim()) return; // never touch a cell someone filled in
    const names = [normName_(o.name)];
    master.filter(m => m.email && m.email === o.email).forEach(m => names.push(normName_(m.name)));
    const found = new Set();
    rows.filter(r => r.owners.some(x => names.indexOf(normName_(x)) !== -1)).forEach(r => {
      specificBrands_(r.brand).concat([r.broaderFunction]).forEach(label => {
        const t = teamForOkrLabel_(label, teams);
        if (t) found.add(t.name);
      });
    });
    if (found.size) out.push({ row: o.row, name: o.name, teams: teams.map(t => t.name).filter(n => found.has(n)) });
  });
  return { quarter: latest, people: out };
}

// Menu: Task Tracker > Fill teams from OKRs...
function fillTeamsFromOkrs() {
  const ui = SpreadsheetApp.getUi();
  const id = okrWorkbookId_();
  if (!id) { ui.alert('Set the OKR workbook first (Task Tracker > Set OKR workbook...).'); return; }
  const ss = getSpreadsheet_();
  const teams = loadTeams_(ss);
  const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
  const data = owners.getDataRange().getValues();
  const c = n => data[0].indexOf(n);
  const list = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][c('Name')]) continue;
    list.push({ row: i + 1, name: data[i][c('Name')], email: String(data[i][c('Email')] || '').trim().toLowerCase(), teamsCell: data[i][c('Teams')] });
  }
  let okr, master = [];
  try { okr = readOkrRows_(id); master = readMasterList_(id); } catch (err) { ui.alert('Could not read the OKR workbook: ' + err.message); return; }
  const res = suggestTeamMembership_(list, okr.rows, okr.quarters, master, teams);
  if (!res.people.length) { ui.alert('Nothing to fill: everyone with OKRs already has teams, or their OKR brands/functions are not in the Teams sheet yet (try "Add teams from the OKR sheet" first).'); return; }
  const sample = res.people.slice(0, 15).map(p => `${p.name}: ${p.teams.join(', ')}`).join('\n');
  const ok = ui.alert('Fill teams?', `Based on ${res.quarter} OKRs, this fills ${res.people.length} empty Teams cell(s). Anyone who already has teams is left alone.\n\nFirst ${Math.min(15, res.people.length)}:\n${sample}\n\nFill them in?`, ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const col = c('Teams') + 1;
  res.people.forEach(p => owners.getRange(p.row, col).setValue(p.teams.join(', ')));
  ui.alert(`Filled ${res.people.length} people. You can edit any cell afterwards.`);
}
