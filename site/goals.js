// Goals tab. Uses el(), callApi() and escapeHtml() from app.js.

const goalsSvg = (tag, attrs, children) => {
  const e = document.createElementNS('http://www.w3.org/2000/svg', tag);
  Object.keys(attrs || {}).forEach(k => { if (k === 'text') e.textContent = attrs[k]; else e.setAttribute(k, attrs[k]); });
  (children || []).forEach(c => e.appendChild(c));
  return e;
};

const goalsTone = p => p === null ? 'none' : p >= 0.97 ? 'good' : p >= 0.85 ? 'warn' : 'bad';
const goalsWord = p => p === null ? 'No sales data' : p >= 0.97 ? 'On track' : p >= 0.85 ? 'Slightly behind' : 'Behind';
const goalsPct = p => p === null ? '–' : Math.round(p * 100) + '%';
const goalsMoney = lakh => lakh === null ? '–' : lakh >= 100 ? '₹' + (lakh / 100).toFixed(1) + ' Cr' : '₹' + lakh.toFixed(1) + ' L';
const goalsMonthName = key => ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][Number(key.slice(5, 7)) - 1];

function goalsRing(pace, size) {
  const r = 42, c = 2 * Math.PI * r;
  const fill = pace === null ? 0 : Math.min(pace, 1) * c;
  return goalsSvg('svg', { viewBox: '0 0 100 100', width: size, height: size, class: 'g-ring g-' + goalsTone(pace), role: 'img', 'aria-label': goalsPct(pace) + ' of target to date' }, [
    goalsSvg('circle', { cx: 50, cy: 50, r, class: 'g-ring-track' }),
    goalsSvg('circle', { cx: 50, cy: 50, r, class: 'g-ring-fill', 'stroke-dasharray': fill + ' ' + c, transform: 'rotate(-90 50 50)' }),
    goalsSvg('text', { x: 50, y: 56, class: 'g-ring-text', text: goalsPct(pace) }),
  ]);
}

// One column per month: the outline is the month's target, the solid bar is sales.
function goalsColumns(series, height) {
  const max = Math.max(1, ...series.map(s => Math.max(s.target || 0, s.actual || 0)));
  const svg = goalsSvg('svg', { viewBox: '0 0 180 ' + (height + 18), class: 'g-columns', role: 'img', 'aria-label': 'Sales against target by month' });
  series.forEach((s, i) => {
    const x = 12 + i * 58;
    const h = v => (v / max) * height;
    if (s.target) svg.appendChild(goalsSvg('rect', { x, y: height - h(s.target), width: 40, height: h(s.target), class: 'g-col-target', rx: 3 }));
    if (s.actual !== null) {
      const tone = goalsTone(s.due ? s.actual / s.due : null);
      const bar = goalsSvg('rect', { x: x + 6, y: height - h(s.actual), width: 28, height: h(s.actual), class: 'g-col g-' + tone, rx: 3 });
      bar.appendChild(goalsSvg('title', { text: goalsMonthName(s.month) + ': ' + goalsMoney(s.actual) + ' of ' + goalsMoney(s.due) + ' due' }));
      svg.appendChild(bar);
    }
    // For the month in progress, mark how much of its target is due by now.
    if (s.due && s.target && s.due < s.target) svg.appendChild(goalsSvg('line', { x1: x - 3, x2: x + 43, y1: height - h(s.due), y2: height - h(s.due), class: 'g-col-due' }));
    svg.appendChild(goalsSvg('text', { x: x + 20, y: height + 13, class: 'g-col-label', text: goalsMonthName(s.month) }));
  });
  return svg;
}

function goalsFollow(t) {
  const bar = el('div', { class: 'g-follow' });
  const track = el('div', { class: 'g-track' });
  const fill = el('i');
  fill.style.width = (t.total ? Math.round(t.done / t.total * 100) : 0) + '%';
  track.appendChild(fill);
  bar.appendChild(el('div', { class: 'g-follow-label', text: t.total ? 'Follow-through: ' + t.done + ' of ' + t.total + ' tasks done' : 'No tasks tagged this quarter' }));
  bar.appendChild(track);
  return bar;
}

// Every issue across brands and cities, worst first.
function goalsAttention(brands) {
  const items = [];
  brands.forEach(b => {
    b.issues.forEach(i => items.push({ brand: b.name, city: '', weight: i.weight, text: i.text }));
    b.cities.forEach(c => c.issues.forEach(i => items.push({ brand: b.name, city: c.city, weight: i.weight, text: i.text })));
  });
  return items.sort((a, b) => b.weight - a.weight);
}

function goalsTrendChip(trend) {
  if (!trend) return el('span', { class: 'g-trend g-t-none', text: 'no trend yet' });
  const up = trend.change >= 0;
  const tone = trend.change <= -0.1 ? 'bad' : trend.change >= 0.05 ? 'good' : 'none';
  return el('span', { class: 'g-trend g-t-' + tone, text: (up ? '▲ ' : '▼ ') + goalsPct(Math.abs(trend.change)) + (trend.partial ? ' run rate vs ' : ' vs ') + trend.against });
}

// What was said: open tasks, then ideas.
function goalsTalk(g) {
  const box = el('div', { class: 'g-talk' });
  box.appendChild(el('h5', { text: 'Open tasks (' + g.open + ')' + (g.done ? ', ' + g.done + ' done' : '') }));
  if (!g.list.length) box.appendChild(el('div', { class: 'g-none-yet', text: 'No open tasks.' }));
  g.list.forEach(x => {
    const item = el('div', { class: 'g-task' + (x.status === 'Blocked' ? ' g-task-blocked' : '') });
    item.appendChild(el('div', { text: x.text }));
    item.appendChild(el('small', { text: x.owner + ' · ' + x.status + ' · ' + x.age + ' days old' }));
    box.appendChild(item);
  });
  if (g.open > g.list.length) box.appendChild(el('small', { text: 'Showing the ' + g.list.length + ' oldest.' }));
  if (g.ideas.length) {
    box.appendChild(el('h5', { text: 'Ideas floated (' + g.ideas.length + ')' }));
    g.ideas.forEach(i => {
      const item = el('div', { class: 'g-task g-idea' });
      item.appendChild(el('div', { text: i.text }));
      const meta = [i.context, i.meeting].filter(Boolean).join(' · ');
      if (meta) item.appendChild(el('small', { text: meta }));
      box.appendChild(item);
    });
  }
  return box;
}

function goalsCitySection(c, open) {
  const d = el('details', { class: 'g-city' + (c.issues.length ? ' g-city-issue' : '') });
  if (open) d.setAttribute('open', '');
  const s = el('summary');
  const line = el('div', { class: 'g-city-line' });
  line.appendChild(el('b', { text: c.city }));
  line.appendChild(el('span', { text: c.actual === null ? 'no sales data' : goalsMoney(c.actual) }));
  line.appendChild(el('span', { class: 'g-t-' + goalsTone(c.pace), text: c.target === null ? 'target not set' : goalsPct(c.pace) + ' of target' }));
  line.appendChild(goalsTrendChip(c.trend));
  const t = c.talk;
  line.appendChild(el('span', { class: 'g-count', text: t.open + ' open · ' + t.done + ' done · ' + t.ideas.length + (t.ideas.length === 1 ? ' idea' : ' ideas') }));
  s.appendChild(line);
  c.issues.forEach(i => s.appendChild(el('div', { class: 'g-issue', text: i.text })));
  d.append(s, goalsTalk(t));
  return d;
}

function goalsDetail(b, selectedCity) {
  const box = el('div', { class: 'g-detail' });
  const head = el('div', { class: 'g-detail-head' });
  head.appendChild(el('h3', { text: b.name }));
  head.appendChild(el('span', { class: 'g-chip g-' + goalsTone(b.pace), text: goalsWord(b.pace) }));
  box.appendChild(head);

  box.appendChild(el('h4', { text: 'By city' }));
  if (!b.cities.length) box.appendChild(el('div', { class: 'g-none-yet', text: 'No city sales, and no task or idea names a city.' }));
  b.cities.forEach(c => box.appendChild(goalsCitySection(c, c.city === selectedCity)));

  const g = b.general;
  box.appendChild(el('h4', { text: 'Brand-wide (no city named)' }));
  const d = el('details', { class: 'g-city' });
  if (!selectedCity) d.setAttribute('open', '');
  const s = el('summary');
  const line = el('div', { class: 'g-city-line g-line-wide' });
  line.appendChild(el('b', { text: 'All of ' + b.name }));
  line.appendChild(el('span', { class: 'g-count', text: g.open + ' open · ' + g.done + ' done · ' + g.ideas.length + (g.ideas.length === 1 ? ' idea' : ' ideas') }));
  s.appendChild(line);
  d.append(s, goalsTalk(g));
  box.appendChild(d);
  return box;
}

async function renderGoalsTab(root, token, quarter) {
  root.innerHTML = '<div class="loading">Loading goals...</div>';
  let d;
  try { d = await callApi(Object.assign({ action: 'getGoals', token }, quarter ? { quarter } : {})); }
  catch (err) { root.innerHTML = '<div class="error">Could not reach the server. Check your connection and try again.</div>'; return; }
  if (d.error) { root.innerHTML = '<div class="error">' + escapeHtml(d.error) + '</div>'; return; }
  drawGoals(root, token, d);
}

function drawGoals(root, token, d, selected, selectedCity, showAll) {
  root.innerHTML = '';

  const pills = el('div', { class: 'g-pills' });
  d.quarters.forEach(q => {
    const b = el('button', { type: 'button', class: 'g-pill' + (q === d.quarter ? ' on' : ''), text: q, 'aria-pressed': String(q === d.quarter) });
    b.addEventListener('click', () => renderGoalsTab(root, token, q));
    pills.appendChild(b);
  });
  root.appendChild(pills);

  if (!d.brands.length) { root.appendChild(el('div', { class: 'empty', text: 'No goals or tasks for ' + d.quarter + ' yet. Import the Goals sheet to see targets.' })); return; }

  const sold = d.brands.filter(b => b.pace !== null);
  const sum = f => d.brands.reduce((a, b) => a + f(b), 0);
  const actual = sold.reduce((a, b) => a + b.actual, 0), due = sold.reduce((a, b) => a + b.due, 0);
  const total = sum(b => b.tasks.total), done = sum(b => b.tasks.done);
  const orgSeries = d.months.map((month, i) => {
    const s = sold.map(b => b.series[i]).filter(x => x.actual !== null);
    const add = k => s.reduce((a, x) => a + (x[k] || 0), 0);
    return { month, target: sold.reduce((a, b) => a + (b.series[i].target || 0), 0), due: add('due') || null, actual: s.length ? add('actual') : null };
  });

  const hero = el('div', { class: 'g-hero' });
  const ring = el('div', { class: 'g-hero-ring' }, [goalsRing(due ? actual / due : null, 150)]);
  const words = el('div', { class: 'g-hero-words' });
  words.appendChild(el('div', { class: 'g-hero-title', text: d.quarter + ' · ' + goalsWord(due ? actual / due : null) }));
  words.appendChild(el('div', { class: 'g-hero-money', text: due ? goalsMoney(actual) + ' sold against ' + goalsMoney(due) + ' due' : 'No sales data for this quarter' }));
  words.appendChild(el('div', { class: 'g-hero-sub', text: total ? 'Follow-through: ' + Math.round(done / total * 100) + '% of ' + total + ' meeting tasks done' : 'No meeting tasks this quarter' }));
  if (d.asOf) words.appendChild(el('div', { class: 'g-hero-sub', text: 'Sales as of ' + new Date(d.asOf).toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: 'numeric' }) }));
  hero.append(ring, words, el('div', { class: 'g-hero-chart' }, [goalsColumns(orgSeries, 90)]));
  root.appendChild(hero);

  const redraw = (brand, city, all) => drawGoals(root, token, d, brand, city, all);
  const attention = goalsAttention(d.brands);
  if (attention.length) {
    root.appendChild(el('h3', { class: 'g-h', text: 'Issues found (' + attention.length + ')' }));
    const row = el('div', { class: 'g-attention' });
    attention.slice(0, showAll ? attention.length : 8).forEach(a => {
      const b = el('button', { type: 'button', class: 'g-alert' }, [el('b', { text: a.brand + (a.city ? ' · ' + a.city : '') }), el('span', { text: a.text })]);
      b.addEventListener('click', () => redraw(a.brand, a.city, showAll));
      row.appendChild(b);
    });
    root.appendChild(row);
    if (attention.length > 8 && !showAll) {
      const more = el('button', { type: 'button', class: 'g-pill g-more', text: 'Show all ' + attention.length });
      more.addEventListener('click', () => redraw(selected, selectedCity, true));
      root.appendChild(more);
    }
  }

  root.appendChild(el('h3', { class: 'g-h', text: 'Brands' }));
  const grid = el('div', { class: 'g-grid' });
  d.brands.forEach(b => {
    const card = el('button', { type: 'button', class: 'g-card g-edge-' + goalsTone(b.pace) + (b.name === selected ? ' on' : ''), 'aria-expanded': String(b.name === selected) });
    const top = el('div', { class: 'g-card-top' });
    const title = el('div');
    title.appendChild(el('div', { class: 'g-card-name', text: b.name }));
    title.appendChild(el('div', { class: 'g-card-money', text: b.actual === null ? 'Target ' + goalsMoney(b.target) : goalsMoney(b.actual) + ' of ' + goalsMoney(b.target) }));
    title.appendChild(el('span', { class: 'g-chip g-' + goalsTone(b.pace), text: goalsWord(b.pace) }));
    top.append(title, goalsRing(b.pace, 76));
    const flagged = b.cities.filter(c => c.issues.length).length;
    card.append(top, goalsColumns(b.series, 56), goalsFollow(b.tasks));
    card.appendChild(el('div', { class: 'g-follow-label', text: flagged ? flagged + (flagged === 1 ? ' city' : ' cities') + ' with issues' : 'No city issues found' }));
    card.addEventListener('click', () => redraw(b.name === selected ? '' : b.name, '', showAll));
    grid.appendChild(card);
  });
  root.appendChild(grid);

  const chosen = d.brands.filter(b => b.name === selected)[0];
  if (chosen) {
    const detail = goalsDetail(chosen, selectedCity);
    root.appendChild(detail);
    (detail.querySelector('details[open]') && selectedCity ? detail.querySelector('details[open]') : detail).scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
}
