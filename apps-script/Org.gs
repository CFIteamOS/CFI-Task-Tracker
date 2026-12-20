/**
 * Organization view: ideas that were floated in meetings, plus the decisions
 * and slide changes from the MoMs. Visible to everyone with a checklist link,
 * read-only. It never shows anyone's task lists.
 */

const MOM_NOTES_SHEET = 'MoM Notes';
const MOM_NOTES_HEADERS = ['MessageId', 'Meeting', 'MoM Date', 'Decisions', 'Slides', 'ActionCount'];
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

// Ideas that were floated in meetings. These are not in the MoM emails (a MoM
// only records decisions and actions), so they live in their own sheet, one
// row per idea: Date | Meeting | Brand | Idea | Context. They can be typed in
// by hand or pasted in; Brand may be blank for company-wide ideas.
const IDEAS_SHEET = 'Ideas';
const IDEAS_HEADERS = ['Date', 'Meeting', 'Brand', 'Idea', 'Context'];
const IDEAS_DAYS = 90;

// Pure: rows -> what the page shows. Newest first, recent ones only.
// ideas: [{date, meeting, brand, idea, context}], notes as saved by the scan.
function buildOrgView_(notes, ideas) {
  const asDate = v => (v instanceof Date ? v : (v ? new Date(v) : null));
  const ideaCut = daysAgoDate_(IDEAS_DAYS), notesCut = daysAgoDate_(ORG_NOTES_DAYS);
  const shownIdeas = ideas
    .filter(i => String(i.idea || '').trim() && (() => { const d = asDate(i.date); return !d || isNaN(d) || d >= ideaCut; })())
    .sort((a, b) => (asDate(b.date) || 0) - (asDate(a.date) || 0))
    .map(i => { const d = asDate(i.date); return { date: d && !isNaN(d) ? d.toISOString() : '', meeting: String(i.meeting || ''), brand: String(i.brand || '').trim() || 'Company-wide', idea: String(i.idea).trim(), context: String(i.context || '').trim() }; });
  const decisions = notes
    .filter(n => { const d = asDate(n.date); return d && d >= notesCut && (n.decisions.length || n.slides.length); })
    .sort((a, b) => asDate(b.date) - asDate(a.date))
    .slice(0, 15)
    .map(n => ({ meeting: n.meeting, date: asDate(n.date).toISOString(), decisions: n.decisions, slides: n.slides }));
  const brands = Array.from(new Set(shownIdeas.map(i => i.brand))).sort();
  return { ideas: shownIdeas, brands, decisions };
}

// For now only people in the AssessPilot group see it. To open it to everyone,
// make this return true.
function orgTabEnabledFor_(found) {
  const email = ownerEmailOf_(found);
  return !!email && assessPilotEmails_(getSpreadsheet_()).has(email);
}

function getOrgView_(token) {
  if (!token) return { error: 'Missing token' };
  const ss = getSpreadsheet_();
  const found = findOwnerByToken_(ss, token);
  if (!found) return { error: 'Invalid token' };
  if (!orgTabEnabledFor_(found)) return { error: 'Not available yet' };

  const nSheet = ensureSheet_(ss, MOM_NOTES_SHEET, MOM_NOTES_HEADERS);
  const nv = nSheet.getDataRange().getValues();
  const notes = [];
  for (let i = 1; i < nv.length; i++) {
    notes.push({ meeting: nv[i][1], date: nv[i][2], decisions: String(nv[i][3] || '').split('\n').filter(Boolean), slides: String(nv[i][4] || '').split('\n').filter(Boolean) });
  }
  const iSheet = ensureSheet_(ss, IDEAS_SHEET, IDEAS_HEADERS);
  const iv = iSheet.getDataRange().getValues();
  const ideas = [];
  for (let i = 1; i < iv.length; i++) ideas.push({ date: iv[i][0], meeting: iv[i][1], brand: iv[i][2], idea: iv[i][3], context: iv[i][4] });
  return buildOrgView_(notes, ideas);
}
