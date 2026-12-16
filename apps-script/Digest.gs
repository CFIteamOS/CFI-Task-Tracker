/**
 * Drafts the "What got done" email from the tracker.
 *
 * It does not send anything: it saves a draft in the sender's Gmail, grouped
 * by brand / team the way the email is already written, so it can be edited
 * and sent. Each completed task is listed with its owner, followed by whatever
 * the owners wrote in the comments, and tasks still open but with fresh
 * comments are listed as progress notes.
 */

function stripBold_(text) {
  return String(text == null ? '' : text).replace(/\*\*/g, '').trim();
}

function shortText_(text, max) {
  const s = stripBold_(text).replace(/\s+/g, ' ');
  return s.length > max ? s.slice(0, max - 3) + '...' : s;
}

// Which section a task is listed under: its team if it belongs to one (so
// [KK] and [Krispy Kreme] both land under KK), otherwise its own bracket tag.
function groupOfTask_(taskText, teams) {
  const team = teamOfTask_(taskText, teams);
  if (team) return team.name;
  return taskTagOf_(taskText) || 'Other';
}

function withoutTag_(taskText) {
  return String(taskText || '').replace(/^\s*\[[^\]]+\]\s*/, '').trim();
}

// Builds the draft content for the last `days` days. Returns the grouped data
// plus the subject/text/html so callers (and tests) can see exactly what it made.
function buildWhatGotDone_(days) {
  const ss = getSpreadsheet_();
  const teams = loadTeams_(ss);
  const tracker = ensureSheet_(ss, TRACKER_SHEET, TRACKER_HEADERS);
  const commentsSheet = ensureSheet_(ss, COMMENTS_SHEET, COMMENTS_HEADERS);
  const today = now_();
  const since = new Date(today.getTime() - days * 86400000);

  const cData = commentsSheet.getDataRange().getValues();
  const cc = n => cData[0].indexOf(n);
  const commentsByTask = {};
  for (let i = 1; i < cData.length; i++) {
    const ts = cData[i][cc('Timestamp')];
    if (!(ts instanceof Date) || ts < since) continue;
    const id = cData[i][cc('TaskID')];
    (commentsByTask[id] || (commentsByTask[id] = [])).push({
      author: cData[i][cc('Author')], text: stripBold_(cData[i][cc('Text')]), ts
    });
  }

  const tData = tracker.getDataRange().getValues();
  const tc = n => tData[0].indexOf(n);
  const groups = {};
  const bucket = name => groups[name] || (groups[name] = { done: [], notes: [] });
  let doneCount = 0, noteCount = 0;

  for (let i = 1; i < tData.length; i++) {
    const id = tData[i][tc('TaskID')];
    const task = tData[i][tc('Task')];
    if (!id || !task) continue;
    const status = tData[i][tc('Status')];
    const owner = tData[i][tc('Owner')];
    const comments = commentsByTask[id] || [];

    if (status === STATUS.DONE) {
      const doneAt = tc('DoneAt') !== -1 && tData[i][tc('DoneAt')] ? tData[i][tc('DoneAt')] : tData[i][tc('Last Updated')];
      if (doneAt instanceof Date && doneAt >= since) {
        bucket(groupOfTask_(task, teams)).done.push({ task: withoutTag_(task), owner, comments });
        doneCount++;
      }
    } else if (comments.length) {
      bucket(groupOfTask_(task, teams)).notes.push({ task: withoutTag_(task), owner, comments });
      noteCount++;
    }
  }

  // Teams first (in the order of the Teams sheet), then other tags A-Z, "Other" last.
  const teamOrder = teams.map(t => t.name);
  const names = Object.keys(groups).sort((a, b) => {
    const ra = a === 'Other' ? 2 : teamOrder.indexOf(a) !== -1 ? 0 : 1;
    const rb = b === 'Other' ? 2 : teamOrder.indexOf(b) !== -1 ? 0 : 1;
    if (ra !== rb) return ra - rb;
    if (ra === 0) return teamOrder.indexOf(a) - teamOrder.indexOf(b);
    return a.localeCompare(b);
  });

  const tz = Session.getScriptTimeZone();
  const range = `${Utilities.formatDate(since, tz, 'd MMM')} to ${Utilities.formatDate(today, tz, 'd MMM')}`;
  const subject = `What got done | ${range}`;

  const commentLine = c => `${c.author}: ${shortText_(c.text, 400)}`;
  let text = 'Hi,\n\n';
  let html = '<p>Hi,</p>';

  if (!names.length) {
    text += `Nothing was marked done in the tracker between ${range}.\n`;
    html += `<p>Nothing was marked done in the tracker between ${escapeHtml_(range)}.</p>`;
  }

  names.forEach(name => {
    const g = groups[name];
    text += `${name}\n`;
    html += `<p><strong>${escapeHtml_(name)}</strong></p><ul>`;
    g.done.forEach(d => {
      text += `- ${d.task} (${d.owner})\n`;
      html += `<li>${escapeHtml_(d.task)} <span style="color:#666;">(${escapeHtml_(d.owner)})</span>`;
      if (d.comments.length) {
        html += '<ul>';
        d.comments.forEach(c => { text += `    ${commentLine(c)}\n`; html += `<li style="color:#444;">${escapeHtml_(commentLine(c))}</li>`; });
        html += '</ul>';
      }
      html += '</li>';
    });
    g.notes.forEach(n => {
      text += `- In progress: ${n.task} (${n.owner})\n`;
      html += `<li><em>In progress:</em> ${escapeHtml_(n.task)} <span style="color:#666;">(${escapeHtml_(n.owner)})</span><ul>`;
      n.comments.forEach(c => { text += `    ${commentLine(c)}\n`; html += `<li style="color:#444;">${escapeHtml_(commentLine(c))}</li>`; });
      html += '</ul></li>';
    });
    text += '\n';
    html += '</ul>';
  });

  text += 'Warm Regards,\nSanjana';
  html += '<p>Warm Regards,<br>Sanjana</p>';

  return { subject, text, html, groups: names, doneCount, noteCount };
}

// Saves the draft in the sender's own Drafts folder. Nothing is sent.
function draftWhatGotDone_(days) {
  const built = buildWhatGotDone_(days);
  const me = Session.getEffectiveUser().getEmail();
  GmailApp.createDraft(me, built.subject, built.text, { htmlBody: built.html });
  return built;
}

// Runs from a weekly trigger (no prompts): the last 7 days.
function draftWhatGotDoneWeekly() {
  draftWhatGotDone_(7);
}

// Menu: Task Tracker > Draft "What got done" email...
function draftWhatGotDoneFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Draft "What got done"', 'How many days back should it cover? (default 7)', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const n = parseInt(res.getResponseText(), 10);
  const days = n >= 1 && n <= 90 ? n : 7;
  const built = draftWhatGotDone_(days);
  ui.alert(`Draft saved in your Gmail Drafts: "${built.subject}".\n\n${built.doneCount} completed task(s) and ${built.noteCount} progress note(s), grouped by ${built.groups.join(', ') || 'nothing yet'}.\n\nNothing has been sent.`);
}
