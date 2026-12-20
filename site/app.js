const STATUSES = ['Pending', 'In Progress', 'Blocked', 'Revised Timeline', 'Done'];

function badgeClass(status) {
  return 'badge ' + status.replace(/\s+/g, '-');
}

function formatDate(value) {
  if (!value) return '';
  const d = new Date(value);
  if (isNaN(d)) return '';
  return d.toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: 'numeric' });
}

function formatDateTime(value) {
  if (!value) return '';
  const d = new Date(value);
  if (isNaN(d)) return '';
  return d.toLocaleString(undefined, { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' });
}

async function callApi(params) {
  const url = new URL(API_URL);
  Object.entries(params).forEach(([k, v]) => url.searchParams.set(k, v));
  const res = await fetch(url.toString());
  return res.json();
}

async function postApi(body) {
  const res = await fetch(API_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(body)
  });
  return res.json();
}

function escapeHtml(str) {
  const div = document.createElement('div');
  div.textContent = str;
  return div.innerHTML;
}

// Comments are entered as plain text with **bold** markers and real line
// breaks (via the textarea) — this renders those two things as HTML without
// allowing any other markup through, since the raw text is escaped first.
function formatCommentText(text) {
  return escapeHtml(text)
    .replace(/\n/g, '<br>')
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>');
}

// Done sits below everything still in play; Blocked sits below even Done,
// since a blocked task needs the least day-to-day attention right now.
function statusRank(status) {
  if (status === 'Blocked') return 2;
  if (status === 'Done') return 1;
  return 0;
}

let expandedCommentsId = null;

function renderTask(task, token, onChange) {
  const row = document.createElement('div');
  row.className = 'card';

  const isDone = task.status === 'Done';
  row.innerHTML = `
    <div class="task-row">
      <input type="checkbox" ${isDone ? 'checked' : ''}>
      <div class="task-main">
        <div class="task-text ${isDone ? 'done' : ''}">${escapeHtml(task.task)}</div>
        <div class="task-meta">
          <span>${escapeHtml(task.meeting || '')}</span>
          <span class="sep">-</span>
          <span>${formatDate(task.momDate)}</span>
          <span class="sep">-</span>
          <span class="${badgeClass(task.status)}">${task.status}</span>
        </div>
        <div class="controls"></div>
        <button class="comments-toggle" style="margin-top:8px">Comments</button>
        <div class="comments-area" style="display:none; margin-top:10px"></div>
      </div>
    </div>
  `;

  const checkbox = row.querySelector('input[type="checkbox"]');
  const controls = row.querySelector('.controls');
  const commentsToggle = row.querySelector('.comments-toggle');
  const commentsArea = row.querySelector('.comments-area');

  function renderControls() {
    controls.innerHTML = '';
    if (checkbox.checked) return;

    const select = document.createElement('select');
    ['Pending', 'In Progress', 'Blocked', 'Revised Timeline', 'Done'].forEach(s => {
      const opt = document.createElement('option');
      opt.value = s;
      opt.textContent = s;
      if (s === task.status) opt.selected = true;
      select.appendChild(opt);
    });

    const dateInput = document.createElement('input');
    dateInput.type = 'date';
    dateInput.style.marginLeft = '8px';
    dateInput.style.display = select.value === 'Revised Timeline' ? 'inline-block' : 'none';
    if (task.revisedTimelineDate) {
      dateInput.value = new Date(task.revisedTimelineDate).toISOString().slice(0, 10);
    }

    select.addEventListener('change', async () => {
      dateInput.style.display = select.value === 'Revised Timeline' ? 'inline-block' : 'none';
      if (select.value !== 'Revised Timeline') {
        await update(select.value, null);
      }
    });
    dateInput.addEventListener('change', async () => {
      await update('Revised Timeline', dateInput.value);
    });

    controls.appendChild(select);
    controls.appendChild(dateInput);
  }

  async function update(status, revisedTimelineDate) {
    checkbox.disabled = true;
    const result = await postApi({ action: 'updateStatus', token, id: task.id, status, revisedTimelineDate });
    checkbox.disabled = false;
    if (result.error) {
      alert('Could not update task: ' + result.error);
      return;
    }
    task.status = status;
    if (revisedTimelineDate) task.revisedTimelineDate = revisedTimelineDate;
    onChange();
  }

  checkbox.addEventListener('change', async () => {
    await update(checkbox.checked ? 'Done' : 'Pending', null);
  });

  async function loadComments() {
    commentsArea.innerHTML = `
      <div class="comment-list">Loading...</div>
      <div class="comment-add">
        <div class="comment-add-toolbar">
          <button type="button" class="small-btn secondary comment-bold-btn" title="Bold the selected text"><strong>B</strong></button>
        </div>
        <textarea rows="2" placeholder="Add a comment - use **bold**, press Enter for a new line"></textarea>
        <button class="small-btn secondary comment-add-btn">Add</button>
      </div>
    `;
    const data = await postApi({ action: 'getComments', token, id: task.id });
    const list = commentsArea.querySelector('.comment-list');
    if (data.error) {
      list.innerHTML = `<div class="error">${escapeHtml(data.error)}</div>`;
      return;
    }
    list.innerHTML = data.comments.length
      ? data.comments.map(c => `
          <div class="comment-item" data-comment-id="${escapeHtml(c.id)}">
            <div class="comment-meta">
              <span>${escapeHtml(c.author)} - ${formatDateTime(c.timestamp)}</span>
              <button type="button" class="comment-delete-btn">Delete</button>
            </div>
            <div class="comment-text">${formatCommentText(c.text)}</div>
          </div>
        `).join('')
      : '<div class="empty" style="padding:8px 0">No comments yet.</div>';

    list.querySelectorAll('.comment-delete-btn').forEach(btn => {
      btn.addEventListener('click', async () => {
        if (!confirm('Delete this comment?')) return;
        const commentId = btn.closest('.comment-item').dataset.commentId;
        btn.disabled = true;
        const result = await postApi({ action: 'deleteComment', token, id: task.id, commentId });
        if (result.error) { alert(result.error); return; }
        loadComments();
      });
    });

    const textarea = commentsArea.querySelector('textarea');
    const boldBtn = commentsArea.querySelector('.comment-bold-btn');
    const addBtn = commentsArea.querySelector('.comment-add-btn');

    boldBtn.addEventListener('click', () => {
      const start = textarea.selectionStart;
      const end = textarea.selectionEnd;
      const value = textarea.value;
      const selected = value.slice(start, end) || 'bold text';
      textarea.value = value.slice(0, start) + '**' + selected + '**' + value.slice(end);
      textarea.focus();
      textarea.selectionStart = start + 2;
      textarea.selectionEnd = start + 2 + selected.length;
    });

    addBtn.addEventListener('click', async () => {
      const text = textarea.value.trim();
      if (!text) return;
      addBtn.disabled = true;
      const result = await postApi({ action: 'addComment', token, id: task.id, text });
      addBtn.disabled = false;
      if (result.error) { alert(result.error); return; }
      textarea.value = '';
      loadComments();
    });
  }

  commentsToggle.addEventListener('click', () => {
    const isOpen = commentsArea.style.display !== 'none';
    commentsArea.style.display = isOpen ? 'none' : 'block';
    if (!isOpen) loadComments();
  });

  renderControls();
  return row;
}

async function init() {
  const params = new URLSearchParams(window.location.search);
  const content = document.getElementById('content');
  const subtitle = document.getElementById('subtitle');
  const ownTaskForm = document.getElementById('ownTaskForm');

  // A Home Screen icon (Android/iOS "Add to Home Screen") always relaunches
  // the app's static start URL, which has no token in it — so remember the
  // last-used token here and fall back to it whenever the URL is missing one.
  const TOKEN_KEY = 'taskTrackerToken';
  let token = params.get('token');
  if (token) {
    localStorage.setItem(TOKEN_KEY, token);
  } else {
    token = localStorage.getItem(TOKEN_KEY);
  }

  if (!token) {
    subtitle.textContent = '';
    content.innerHTML = '<div class="error">No access token in the URL. Use the personal link from your email.</div>';
    return;
  }

  content.innerHTML = '<div class="loading">Loading your tasks...</div>';

  let data;
  try {
    data = await callApi({ action: 'getTasks', token });
  } catch (err) {
    subtitle.textContent = '';
    content.innerHTML = '<div class="error">Could not reach the server. Check your connection and try again.</div>';
    return;
  }

  if (data.error) {
    subtitle.textContent = '';
    content.innerHTML = `<div class="error">${escapeHtml(data.error)}</div>`;
    return;
  }

  ownTaskForm.style.display = 'flex';

  function rerender() {
    const total = data.tasks.length;
    const doneCount = data.tasks.filter(t => t.status === 'Done').length;
    const pct = total ? Math.round((doneCount / total) * 100) : 0;
    document.getElementById('progressFill').style.width = pct + '%';
    document.getElementById('progressLabel').textContent = total ? `${pct}% complete (${doneCount}/${total})` : '';

    subtitle.textContent = `${data.owner} - ${data.tasks.filter(t => t.status !== 'Done').length} open`;
    content.innerHTML = '';
    if (!data.tasks.length) {
      content.innerHTML = '<div class="empty">No action items yet.</div>';
      return;
    }
    const sorted = [...data.tasks].sort((a, b) => statusRank(a.status) - statusRank(b.status));
    sorted.forEach(task => content.appendChild(renderTask(task, token, rerender)));
  }

  rerender();
  setupTabs(data, token);

  document.getElementById('ownTaskBtn').addEventListener('click', async () => {
    const textInput = document.getElementById('ownTaskText');
    const text = textInput.value.trim();
    if (!text) return;
    const btn = document.getElementById('ownTaskBtn');
    btn.disabled = true;
    const result = await postApi({ action: 'createOwnTask', token, task: text });
    btn.disabled = false;
    if (result.error) {
      alert('Could not add task: ' + result.error);
      return;
    }
    data.tasks.push({
      id: result.id, task: text, meeting: 'Added by owner', momDate: new Date().toISOString(),
      status: 'Pending'
    });
    textInput.value = '';
    rerender();
  });
}

// ---------- tabs: My tasks | team tabs (e.g. KK) | PWS ----------

function setupTabs(data, token) {
  const nav = document.getElementById('tabs');
  const views = { mine: document.getElementById('viewMine'), team: document.getElementById('viewTeam'), pws: document.getElementById('viewPws'), okrs: document.getElementById('viewOkrs'), org: document.getElementById('viewOrg'), assess: document.getElementById('viewAssess'), mgr: document.getElementById('viewMgr') };
  const tabs = [{ key: 'mine', label: 'My tasks' }]
    .concat((data.teams || []).map(t => ({ key: 'team:' + t, label: t, team: t })))
    .concat(data.org ? [{ key: 'org', label: 'Organization' }] : [])
    .concat(data.okrs ? [{ key: 'okrs', label: 'OKRs' }] : [])
    .concat(data.assessment && data.assessment.quarter ? [{ key: 'assessment', label: 'Assessment' }] : [])
    .concat(data.assessment && data.assessment.quarter && data.assessment.isManager ? [{ key: 'team-assessment', label: 'Team assessment' }] : [])
    .concat([{ key: 'pws', label: 'PWS' }]);
  nav.style.display = 'flex';
  nav.innerHTML = '';

  const loaded = {};
  function show(key) {
    const tab = tabs.find(t => t.key === key) || tabs[0];
    nav.querySelectorAll('button').forEach(b => {
      const on = b.dataset.key === tab.key;
      b.classList.toggle('active', on);
      b.setAttribute('aria-selected', on ? 'true' : 'false');
    });
    views.mine.style.display = tab.key === 'mine' ? '' : 'none';
    views.team.style.display = tab.team ? '' : 'none';
    views.pws.style.display = tab.key === 'pws' ? '' : 'none';
    views.okrs.style.display = tab.key === 'okrs' ? '' : 'none';
    views.org.style.display = tab.key === 'org' ? '' : 'none';
    views.assess.style.display = tab.key === 'assessment' ? '' : 'none';
    views.mgr.style.display = tab.key === 'team-assessment' ? '' : 'none';
    document.getElementById('subtitle').style.display = tab.key === 'mine' ? '' : 'none';
    if (tab.team) renderTeamTab(views.team, token, tab.team);
    if (tab.key === 'pws') renderPwsTab(views.pws, token);
    // Tabs that were loaded in the last minute are shown as they are instead of refetching.
    const stale = v => !v._at || Date.now() - v._at > 60000;
    const load = (v, fn) => { if (stale(v)) { v._at = Date.now(); fn(); } };
    if (tab.key === 'org') load(views.org, () => renderOrgTab(views.org, token));
    if (tab.key === 'okrs') load(views.okrs, () => renderOkrsTab(views.okrs, token));
    if (tab.key === 'assessment') load(views.assess, () => renderAssessTab(views.assess, token));
    if (tab.key === 'team-assessment') load(views.mgr, () => renderMgrTab(views.mgr, token));
    const url = new URL(window.location.href);
    if (tab.key === 'mine') url.searchParams.delete('tab'); else url.searchParams.set('tab', tab.key.replace('team:', '').toLowerCase());
    history.replaceState(null, '', url);
  }

  tabs.forEach(t => {
    const b = document.createElement('button');
    b.type = 'button'; b.className = 'tab'; b.dataset.key = t.key; b.setAttribute('role', 'tab');
    b.textContent = t.label;
    b.addEventListener('click', () => show(t.key));
    nav.appendChild(b);
  });

  const want = (new URLSearchParams(window.location.search).get('tab') || '').toLowerCase();
  const match = tabs.find(t => t.key.replace('team:', '').toLowerCase() === want && want);
  show(match ? match.key : 'mine');
}

function el(tag, attrs, children) {
  const e = document.createElement(tag);
  Object.keys(attrs || {}).forEach(k => { if (k === 'text') e.textContent = attrs[k]; else e.setAttribute(k, attrs[k]); });
  (children || []).forEach(c => e.appendChild(c));
  return e;
}

async function renderTeamTab(root, token, teamName) {
  root.innerHTML = '<div class="loading">Loading ' + escapeHtml(teamName) + ' tasks...</div>';
  let view;
  try { view = await callApi({ action: 'getTeam', token, team: teamName }); }
  catch (err) { root.innerHTML = '<div class="error">Could not reach the server. Check your connection and try again.</div>'; return; }
  if (view.error) { root.innerHTML = '<div class="error">' + escapeHtml(view.error) + '</div>'; return; }

  function draw() {
    root.innerHTML = '';
    const open = view.tasks.filter(t => t.status !== 'Done').length;
    root.appendChild(el('p', { class: 'subtitle', text: view.team + ' team - ' + open + ' open, ' + view.members.length + ' members' }));

    // add a task
    const form = el('div', { class: 'own-task-form' });
    const input = el('input', { type: 'text', placeholder: 'Add a ' + view.team + ' task', 'aria-label': 'New team task' });
    const assignee = el('select', { 'aria-label': 'Assign to' });
    view.members.forEach(m => { const o = el('option', { value: m, text: m === view.me ? m + ' (me)' : m }); if (m === view.me) o.selected = true; assignee.appendChild(o); });
    const addBtn = el('button', { type: 'button', text: 'Add' });
    form.append(input, assignee, addBtn);
    root.appendChild(form);
    addBtn.addEventListener('click', async () => {
      const text = input.value.trim();
      if (!text) return;
      addBtn.disabled = true;
      const r = await postApi({ action: 'createTeamTask', token, team: view.team, task: text, ownerName: assignee.value });
      addBtn.disabled = false;
      if (r.error) { alert('Could not add task: ' + r.error); return; }
      view.tasks.push({ id: r.id, owner: r.owner, task: r.task, meeting: 'Added by ' + view.me, status: 'Pending' });
      draw();
    });

    // filter
    const filterBar = el('div', { class: 'team-filter' });
    const sel = el('select', { 'aria-label': 'Filter by owner' });
    sel.appendChild(el('option', { value: '', text: 'Everyone' }));
    view.members.forEach(m => sel.appendChild(el('option', { value: m, text: m })));
    sel.value = view.filterOwner || '';
    sel.addEventListener('change', () => { view.filterOwner = sel.value; draw(); });
    const showDone = el('label', {}, []);
    const cb = el('input', { type: 'checkbox' }); cb.checked = !!view.showDone;
    cb.addEventListener('change', () => { view.showDone = cb.checked; draw(); });
    showDone.append(cb, document.createTextNode(' Show done'));
    filterBar.append(sel, showDone);
    root.appendChild(filterBar);

    const list = view.tasks
      .filter(t => (view.showDone || t.status !== 'Done') && (!view.filterOwner || t.owner === view.filterOwner))
      .sort((a, b) => statusRank(a.status) - statusRank(b.status));
    if (!list.length) { root.appendChild(el('div', { class: 'empty', text: 'No tasks to show.' })); return; }

    list.forEach(t => {
      const card = el('div', { class: 'task team-task' + (t.status === 'Done' ? ' done' : '') });
      card.appendChild(el('div', { class: 'task-title', text: t.task }));
      card.appendChild(el('div', { class: 'task-meta', text: t.owner + ' - ' + t.status }));
      const re = el('select', { 'aria-label': 'Reassign ' + t.task });
      re.appendChild(el('option', { value: '', text: 'Reassign to...' }));
      view.members.filter(m => m !== t.owner).forEach(m => re.appendChild(el('option', { value: m, text: m })));
      re.addEventListener('change', async () => {
        if (!re.value) return;
        const to = re.value;
        re.disabled = true;
        const r = await postApi({ action: 'reassignTeamTask', token, team: view.team, id: t.id, newOwnerName: to });
        if (r.error) { alert('Could not reassign: ' + r.error); re.disabled = false; re.value = ''; return; }
        t.owner = to;
        draw();
      });
      card.appendChild(re);
      root.appendChild(card);
    });
  }
  draw();
}

function okrCard(o, mineName) {
  const card = el('div', { class: 'task okr-card' });
  const head = el('div', { class: 'okr-head' });
  if (o.bucket) head.appendChild(el('span', { class: 'okr-chip', text: o.bucket }));
  head.appendChild(el('span', { class: 'okr-chip okr-brand', text: o.brand }));
  card.appendChild(head);
  card.appendChild(el('div', { class: 'task-title okr-objective', text: o.objective }));
  if (o.initiatives.length) {
    const ul = el('ul', { class: 'okr-initiatives' });
    o.initiatives.forEach(i => ul.appendChild(el('li', { text: i })));
    card.appendChild(ul);
  }
  const bits = [];
  if (o.owners.length) bits.push('Owners: ' + o.owners.join(', '));
  if (bits.length) card.appendChild(el('div', { class: 'task-meta', text: bits.join('  -  ') }));
  return card;
}

async function renderOkrsTab(root, token, quarter) {
  root.innerHTML = '<div class="loading">Loading OKRs...</div>';
  let r;
  try { r = await callApi(Object.assign({ action: 'getOkrs', token }, quarter ? { quarter } : {})); }
  catch (err) { root.innerHTML = '<div class="error">Could not reach the server. Check your connection and try again.</div>'; return; }
  if (r.error) { root.innerHTML = '<div class="error">' + escapeHtml(r.error) + '</div>'; return; }

  root.innerHTML = '';
  // Every quarter comes by default (newest first); the picker narrows it down.
  const bar = el('div', { class: 'team-filter' });
  bar.appendChild(el('span', { text: 'Show' }));
  const sel = el('select', { 'aria-label': 'Quarter' });
  sel.appendChild(el('option', { value: '', text: 'All quarters' }));
  r.quarters.forEach(q => { const o = el('option', { value: q, text: q }); if (q === quarter) o.selected = true; sel.appendChild(o); });
  sel.addEventListener('change', () => renderOkrsTab(root, token, sel.value));
  bar.appendChild(sel);
  root.appendChild(bar);

  if (!r.sections.length) { root.appendChild(el('div', { class: 'empty', text: 'No OKRs are assigned to you yet.' })); return; }
  r.sections.forEach(sec => {
    root.appendChild(el('h2', { class: 'okr-quarter', text: sec.quarter }));
    root.appendChild(el('h3', { text: 'My OKRs' }));
    if (!sec.mine.length) root.appendChild(el('div', { class: 'empty', text: 'No OKRs are assigned to you for ' + sec.quarter + '.' }));
    sec.mine.forEach(o => root.appendChild(okrCard(o)));
    sec.brands.forEach(b => {
      root.appendChild(el('h3', { text: b.brand + ' - other OKRs' }));
      b.okrs.forEach(o => root.appendChild(okrCard(o)));
    });
  });
}

// ---------- organization view ----------

async function renderOrgTab(root, token) {
  root.innerHTML = '<div class="loading">Loading what is happening across the company...</div>';
  let d;
  try { d = await callApi({ action: 'getOrg', token }); }
  catch (err) { root.innerHTML = '<div class="error">Could not reach the server. Check your connection and try again.</div>'; return; }
  if (d.error) { root.innerHTML = '<div class="error">' + escapeHtml(d.error) + '</div>'; return; }
  root.innerHTML = '';
  const t = d.totals;

  root.appendChild(el('h2', { class: 'okr-quarter', text: 'Across the company' }));
  const stats = el('div', { class: 'org-stats' });
  [[t.meetings, 'meetings (last ' + d.days + ' days)'], [t.newRecent, 'new tasks (last ' + d.days + ' days)'], [t.doneRecent, 'done (last ' + d.days + ' days)'],
   [t.open, 'open now'], [t.blocked, 'blocked'], [t.stale, 'no update in 2+ weeks']].forEach(s => {
    const box = el('div', { class: 'org-stat' });
    box.appendChild(el('div', { class: 'org-stat-n', text: String(s[0]) }));
    box.appendChild(el('div', { class: 'org-stat-l', text: s[1] }));
    stats.appendChild(box);
  });
  root.appendChild(stats);

  root.appendChild(el('h3', { text: 'By brand and team' }));
  if (!d.brands.length) root.appendChild(el('div', { class: 'empty', text: 'Nothing yet.' }));
  d.brands.forEach(b => {
    const card = el('div', { class: 'task team-task' });
    card.appendChild(el('div', { class: 'task-title', text: b.brand }));
    card.appendChild(el('div', { class: 'task-meta', text: b.open + ' open - ' + b.doneRecent + ' done - ' + b.newRecent + ' new'
      + (b.blocked ? ' - ' + b.blocked + ' blocked' : '') + (b.stale ? ' - ' + b.stale + ' quiet for 2+ weeks' : '') }));
    root.appendChild(card);
  });

  root.appendChild(el('h3', { text: 'From the meetings' }));
  if (!d.notes.length) root.appendChild(el('div', { class: 'empty', text: 'No minutes recorded yet. They appear as new MoMs arrive.' }));
  d.notes.forEach(n => {
    const card = el('div', { class: 'task okr-card' });
    card.appendChild(el('div', { class: 'task-title', text: n.meeting }));
    card.appendChild(el('div', { class: 'task-meta', text: new Date(n.date).toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: 'numeric' }) + ' - ' + n.actionCount + ' action' + (n.actionCount === 1 ? '' : 's') }));
    const list = (label, items) => {
      if (!items.length) return;
      card.appendChild(el('div', { class: 'assess-label', text: label }));
      const ul = el('ul', { class: 'okr-initiatives' });
      items.forEach(i => ul.appendChild(el('li', { text: i })));
      card.appendChild(ul);
    };
    list('Decisions', n.decisions);
    list('Slide changes', n.slides);
    root.appendChild(card);
  });

  root.appendChild(el('h3', { text: 'Recently done' }));
  if (!d.done.length) root.appendChild(el('div', { class: 'empty', text: 'Nothing marked done in the last ' + d.days + ' days.' }));
  d.done.forEach(x => {
    const card = el('div', { class: 'task team-task' });
    card.appendChild(el('div', { class: 'task-title', text: x.task }));
    card.appendChild(el('div', { class: 'task-meta', text: x.brand + ' - ' + x.owner + ' - ' + new Date(x.doneAt).toLocaleDateString(undefined, { day: 'numeric', month: 'short' }) }));
    root.appendChild(card);
  });
}

// ---------- assessment ----------

function ratingSelect(value, label, disabled) {
  const s = el('select', { 'aria-label': label });
  s.appendChild(el('option', { value: '', text: 'Rating (1-5)' }));
  [1, 2, 3, 4, 5].forEach(n => { const o = el('option', { value: String(n), text: String(n) }); if (Number(value) === n) o.selected = true; s.appendChild(o); });
  if (disabled) s.disabled = true;
  return s;
}

function readOnlyBlock(label, text) {
  const d = el('div', { class: 'assess-ro' });
  d.appendChild(el('div', { class: 'assess-label', text: label }));
  d.appendChild(el('div', { class: 'assess-text', text: text || '-' }));
  return d;
}

function okrHeader(o) {
  const card = el('div', { class: 'task okr-card' });
  const head = el('div', { class: 'okr-head' });
  if (o.bucket) head.appendChild(el('span', { class: 'okr-chip', text: o.bucket }));
  head.appendChild(el('span', { class: 'okr-chip okr-brand', text: o.brand }));
  card.appendChild(head);
  card.appendChild(el('div', { class: 'task-title okr-objective', text: o.objective }));
  if (o.initiatives && o.initiatives.length) {
    const ul = el('ul', { class: 'okr-initiatives' });
    o.initiatives.forEach(i => ul.appendChild(el('li', { text: i })));
    card.appendChild(ul);
  }
  return card;
}

async function renderAssessTab(root, token) {
  root.innerHTML = '<div class="loading">Loading your assessment...</div>';
  let d;
  try { d = await callApi({ action: 'getAssessment', token }); }
  catch (err) { root.innerHTML = '<div class="error">Could not reach the server. Check your connection and try again.</div>'; return; }
  if (d.error) { root.innerHTML = '<div class="error">' + escapeHtml(d.error) + '</div>'; return; }

  root.innerHTML = '';
  const submitted = d.self.status === 'Submitted';
  const reviewed = !!d.manager;
  root.appendChild(el('h2', { class: 'okr-quarter', text: d.quarter + ' assessment' }));
  root.appendChild(el('p', { class: 'subtitle', text: reviewed
    ? 'Your manager has completed your review.'
    : submitted ? 'Submitted. Waiting for ' + (d.managerName || 'your manager') + ' to review it.'
    : 'Write what you achieved against each OKR, then submit. Your manager is ' + (d.managerName || 'not set') + '. You can save a draft and come back.' }));
  if (!d.okrs.length) { root.appendChild(el('div', { class: 'empty', text: 'You have no OKRs to assess for ' + d.quarter + '.' })); return; }

  const fields = {};
  d.okrs.forEach(o => {
    const card = okrHeader(o);
    const mine = d.self.items[o.key] || {};
    if (submitted) {
      card.appendChild(readOnlyBlock('Your achievements' + (mine.rating ? ' (self rating ' + mine.rating + '/5)' : ''), mine.text));
    } else {
      const ta = el('textarea', { rows: '4', maxlength: '2000', placeholder: 'What did you achieve against this OKR?', 'aria-label': 'Achievements' });
      ta.value = mine.text || '';
      const rs = ratingSelect(mine.rating, 'Self rating', false);
      card.appendChild(ta);
      const row = el('div', { class: 'assess-row' });
      row.append(el('span', { text: 'Self rating (optional)' }), rs);
      card.appendChild(row);
      fields[o.key] = { ta, rs };
    }
    if (reviewed) {
      const m = d.manager.items[o.key] || {};
      const box = el('div', { class: 'assess-manager' });
      box.appendChild(el('div', { class: 'assess-label', text: 'Manager rating: ' + (m.rating || '-') + ' / 5' }));
      if (m.comment) box.appendChild(el('div', { class: 'assess-text', text: m.comment }));
      card.appendChild(box);
    }
    root.appendChild(card);
  });

  if (reviewed) {
    const box = el('div', { class: 'task okr-card assess-overall' });
    box.appendChild(el('div', { class: 'assess-label', text: 'Overall rating' }));
    box.appendChild(el('div', { class: 'assess-big', text: d.manager.overallRating + ' / 5' }));
    if (d.manager.overallComment) box.appendChild(el('div', { class: 'assess-text', text: d.manager.overallComment }));
    root.appendChild(box);
    const pr = el('button', { type: 'button', class: 'small-btn secondary', text: 'Print / save as PDF' });
    pr.addEventListener('click', () => window.print());
    root.appendChild(pr);
  }
  if (submitted) return;

  const collect = () => d.okrs.map(o => ({ key: o.key, text: fields[o.key].ta.value, rating: fields[o.key].rs.value }));
  const bar = el('div', { class: 'assess-actions' });
  const save = el('button', { type: 'button', class: 'small-btn secondary', text: 'Save draft' });
  const send = el('button', { type: 'button', text: 'Submit to ' + (d.managerName || 'manager') });
  bar.append(save, send);
  root.appendChild(bar);
  const msg = el('div', { class: 'assess-msg', role: 'status' });
  root.appendChild(msg);
  const go = async (submit) => {
    if (submit && !confirm('Submit to your manager? You will not be able to change it afterwards.')) return;
    save.disabled = send.disabled = true;
    const r = await postApi({ action: 'saveSelfAssessment', token, items: collect(), submit });
    save.disabled = send.disabled = false;
    if (r.error) { msg.textContent = r.error; msg.className = 'assess-msg bad'; return; }
    if (submit) renderAssessTab(root, token); else { msg.textContent = 'Draft saved.'; msg.className = 'assess-msg'; }
  };
  save.addEventListener('click', () => go(false));
  send.addEventListener('click', () => go(true));
}

async function renderMgrTab(root, token, openEmail) {
  root.innerHTML = '<div class="loading">Loading your team...</div>';
  if (openEmail) return renderMgrDetail(root, token, openEmail);
  let t;
  try { t = await callApi({ action: 'getTeamAssessments', token }); }
  catch (err) { root.innerHTML = '<div class="error">Could not reach the server. Check your connection and try again.</div>'; return; }
  if (t.error) { root.innerHTML = '<div class="error">' + escapeHtml(t.error) + '</div>'; return; }
  root.innerHTML = '';
  root.appendChild(el('h2', { class: 'okr-quarter', text: t.quarter + ' - your team' }));
  const done = t.reports.filter(r => r.managerStatus === 'Submitted').length;
  root.appendChild(el('p', { class: 'subtitle', text: done + ' of ' + t.reports.length + ' reviews sent. Open someone to read their self-assessment and rate it.' }));
  t.reports.forEach(r => {
    const card = el('div', { class: 'task team-task' });
    card.appendChild(el('div', { class: 'task-title', text: r.name }));
    card.appendChild(el('div', { class: 'task-meta', text: r.okrCount + ' OKRs - self-assessment: ' + r.selfStatus + ' - your review: ' + r.managerStatus }));
    const b = el('button', { type: 'button', class: 'small-btn secondary', text: r.managerStatus === 'Submitted' ? 'View' : 'Review' });
    b.addEventListener('click', () => renderMgrTab(root, token, r.email));
    card.appendChild(b);
    root.appendChild(card);
  });
}

async function renderMgrDetail(root, token, email) {
  let d;
  try { d = await callApi({ action: 'getReportAssessment', token, email }); }
  catch (err) { root.innerHTML = '<div class="error">Could not reach the server.</div>'; return; }
  if (d.error) { root.innerHTML = '<div class="error">' + escapeHtml(d.error) + '</div>'; return; }
  root.innerHTML = '';
  const back = el('button', { type: 'button', class: 'small-btn secondary', text: 'Back to team' });
  back.addEventListener('click', () => renderMgrTab(root, token));
  root.appendChild(back);
  root.appendChild(el('h2', { class: 'okr-quarter', text: d.name + ' - ' + d.quarter }));
  const locked = d.manager.status === 'Submitted';
  root.appendChild(el('p', { class: 'subtitle', text: locked ? 'You have sent this review.'
    : d.self ? 'Read their achievements, then rate each OKR (1-5) and give an overall rating.'
    : 'They have not submitted their self-assessment yet. You can still prepare your review.' }));

  const fields = {};
  d.okrs.forEach(o => {
    const card = okrHeader(o);
    const s = d.self ? (d.self.items[o.key] || {}) : null;
    card.appendChild(readOnlyBlock('Their achievements' + (s && s.rating ? ' (self rating ' + s.rating + '/5)' : ''), s ? s.text : 'Not submitted yet'));
    const m = d.manager.items[o.key] || {};
    const rs = ratingSelect(m.rating, 'Your rating', locked);
    const ta = el('textarea', { rows: '3', maxlength: '2000', placeholder: 'Your comment (optional)', 'aria-label': 'Your comment' });
    ta.value = m.comment || ''; if (locked) ta.disabled = true;
    const row = el('div', { class: 'assess-row' });
    row.append(el('span', { text: 'Your rating' }), rs);
    card.append(row, ta);
    fields[o.key] = { rs, ta };
    root.appendChild(card);
  });

  const box = el('div', { class: 'task okr-card assess-overall' });
  box.appendChild(el('div', { class: 'assess-label', text: 'Overall' }));
  const ors = ratingSelect(d.manager.overallRating, 'Overall rating', locked);
  const ota = el('textarea', { rows: '3', maxlength: '2000', placeholder: 'Overall comment (optional)', 'aria-label': 'Overall comment' });
  ota.value = d.manager.overallComment || ''; if (locked) ota.disabled = true;
  box.append(ors, ota);
  root.appendChild(box);
  if (locked) return;

  const bar = el('div', { class: 'assess-actions' });
  const save = el('button', { type: 'button', class: 'small-btn secondary', text: 'Save draft' });
  const send = el('button', { type: 'button', text: 'Submit and send to ' + d.name });
  bar.append(save, send);
  root.appendChild(bar);
  const msg = el('div', { class: 'assess-msg', role: 'status' });
  root.appendChild(msg);
  const go = async (submit) => {
    if (submit && !confirm('Send this review to ' + d.name + '? They will see it straight away and you cannot change it afterwards.')) return;
    save.disabled = send.disabled = true;
    const r = await postApi({ action: 'saveManagerAssessment', token, email, submit,
      items: d.okrs.map(o => ({ key: o.key, rating: fields[o.key].rs.value, comment: fields[o.key].ta.value })),
      overallRating: ors.value, overallComment: ota.value });
    save.disabled = send.disabled = false;
    if (r.error) { msg.textContent = r.error; msg.className = 'assess-msg bad'; return; }
    if (submit) renderMgrTab(root, token); else { msg.textContent = 'Draft saved.'; msg.className = 'assess-msg'; }
  };
  save.addEventListener('click', () => go(false));
  send.addEventListener('click', () => go(true));
}

async function renderPwsTab(root, token) {
  root.innerHTML = '';
  root.appendChild(el('p', { class: 'subtitle', text: 'Tell us which PWS you would like to have.' }));
  const form = el('div', { class: 'pws-form' });
  const topic = el('input', { type: 'text', placeholder: 'PWS topic', maxlength: '300', 'aria-label': 'PWS topic' });
  const notes = el('textarea', { placeholder: 'Anything we should know (optional)', rows: '3', maxlength: '2000', 'aria-label': 'Notes' });
  const btn = el('button', { type: 'button', text: 'Submit' });
  form.append(topic, notes, btn);
  root.appendChild(form);
  const listBox = el('div', { class: 'pws-list' });
  root.appendChild(listBox);

  async function loadList() {
    let r;
    try { r = await callApi({ action: 'getPws', token }); } catch (err) { listBox.innerHTML = '<div class="error">Could not load your requests.</div>'; return; }
    listBox.innerHTML = '';
    if (r.error) { listBox.innerHTML = '<div class="error">' + escapeHtml(r.error) + '</div>'; return; }
    if (!r.requests.length) { listBox.appendChild(el('div', { class: 'empty', text: 'No requests yet.' })); return; }
    listBox.appendChild(el('h3', { text: 'Your requests' }));
    r.requests.forEach(q => {
      const card = el('div', { class: 'task' });
      card.appendChild(el('div', { class: 'task-title', text: q.topic }));
      if (q.notes) card.appendChild(el('div', { class: 'task-meta', text: q.notes }));
      listBox.appendChild(card);
    });
  }
  btn.addEventListener('click', async () => {
    const t = topic.value.trim();
    if (!t) return;
    btn.disabled = true;
    const r = await postApi({ action: 'submitPws', token, topic: t, notes: notes.value.trim() });
    btn.disabled = false;
    if (r.error) { alert('Could not submit: ' + r.error); return; }
    topic.value = ''; notes.value = '';
    loadList();
  });
  loadList();
}

initThemeToggle('themeToggle');
init();
