// Goals tab: how each brand is doing against target, next to the follow-through
// on the tasks agreed in meetings.
//
// The numbers live in the "Goals" sheet (never in this code: the repo is
// public). One row per brand per month, plus optional city rows:
//   Brand | City | Month (yyyy-mm) | Target | Actual | AsOf (yyyy-mm-dd)
// Target and Actual are in Rs lakh. A blank Actual means "no data".
//
// Each brand is broken down by city: its sales, plus every task and idea that
// names the city, and the issues worked out from both.
//
// Only people ticked in the Owners "GoalsView" column can see the tab.

const GOALS_SHEET = 'Goals';
const GOALS_HEADERS = ['Brand', 'City', 'Month', 'Target', 'Actual', 'AsOf'];
const GOALS_STALE_DAYS = 45;
const GOALS_TASK_LIMIT = 40;

// Task tags such as [KK] or [Sharief Bhai] -> the brand name used in Goals.
const GOALS_BRAND_TAGS = [
  ['Olio', /^olio/i],
  ['Krispy Kreme', /^(kk|krispy)/i],
  ['Sharief Bhai', /^(sb|sharief|roz)/i],
  ['Nomad', /^nomad/i],
  ['CakeZone', /^(cz|cake ?zone)/i],
  ['Arambam', /^(me$|arambam|millet|mandi)/i],
  ['EatFit', /^(ef|eat ?fit)/i],
  ['Frozen Bottle', /^(fb|frozen)/i],
  ['Lubov', /^lubov/i],
];

function goalsViewerEmails_(ss) {
  const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
  const data = owners.getDataRange().getValues();
  const headers = data[0];
  const emailCol = headers.indexOf('Email'), flagCol = headers.indexOf('GoalsView');
  const out = new Set();
  for (let i = 1; i < data.length; i++) {
    if (data[i][flagCol] === true) out.add(String(data[i][emailCol] || '').trim().toLowerCase());
  }
  return out;
}

function goalsTabEnabledFor_(found) {
  const email = ownerEmailOf_(found);
  return !!email && goalsViewerEmails_(getSpreadsheet_()).has(email);
}

function goalsMonthKey_(v) {
  if (v instanceof Date) return v.getFullYear() + '-' + String(v.getMonth() + 1).padStart(2, '0');
  const m = String(v || '').trim().match(/^(\d{4})-(\d{1,2})/);
  return m ? m[1] + '-' + String(m[2]).padStart(2, '0') : '';
}

// Calendar quarters, named the way the OKR workbook names them.
function goalsQuarterOf_(monthKey) {
  const y = monthKey.slice(2, 4), q = Math.floor((Number(monthKey.slice(5, 7)) - 1) / 3);
  return ['JFM', 'AMJ', 'JAS', 'OND'][q] + "'" + y;
}

function goalsQuarterMonths_(quarter) {
  const q = ['JFM', 'AMJ', 'JAS', 'OND'].indexOf(quarter.slice(0, 3));
  const year = 2000 + Number(quarter.slice(4));
  return [1, 2, 3].map(n => year + '-' + String(q * 3 + n).padStart(2, '0'));
}

// How much of a month had passed on the "as of" date (0 to 1).
function goalsMonthShare_(monthKey, asOf) {
  if (!asOf) return 1;
  const asOfMonth = goalsMonthKey_(asOf);
  if (monthKey < asOfMonth) return 1;
  if (monthKey > asOfMonth) return 0;
  const days = new Date(asOf.getFullYear(), asOf.getMonth() + 1, 0).getDate();
  return asOf.getDate() / days;
}

function goalsNumber_(v) {
  if (v === '' || v === null || v === undefined) return null;
  const n = Number(String(v).replace(/,/g, ''));
  return isNaN(n) ? null : n;
}

function goalsBrandName_(tag) {
  const hit = GOALS_BRAND_TAGS.filter(b => b[1].test(String(tag || '').trim()))[0];
  return hit ? hit[0] : '';
}

function goalsBrandOfTask_(text) {
  const m = String(text || '').match(/^\s*\[([^\]]+)\]\s*/);
  if (!m) return { brand: '', text: String(text || '').trim() };
  return { brand: goalsBrandName_(m[1]), text: String(text).slice(m[0].length).trim() };
}

// City names as they are written in tasks -> the name used in the Goals sheet.
const GOALS_CITY_ALIASES = [
  ['Bengaluru', 'bengaluru|bangalore|blr'], ['Hyderabad', 'hyderabad|hyd'], ['Chennai', 'chennai|chn'],
  ['Pune', 'pune'], ['Mumbai', 'mumbai|bombay'], ['Delhi', 'delhi|ncr'], ['Gurugram', 'gurugram|gurgaon'],
  ['Noida', 'noida'], ['Kolkata', 'kolkata|calcutta'], ['Ahmedabad', 'ahmedabad|ahemadabad'],
  ['Mysore', 'mysore|mysuru'], ['Coimbatore', 'coimbatore'], ['Mangaluru', 'mangaluru|mangalore'],
  ['Kochi', 'kochi|cochin'], ['Jaipur', 'jaipur'], ['Chandigarh', 'chandigarh'], ['Goa', 'goa'],
  ['Vizag', 'vizag|visakhapatnam'], ['Lucknow', 'lucknow'], ['Indore', 'indore'], ['Guwahati', 'guwahati'],
];

// [[city, regex]]: the aliases above plus any other city named in the Goals sheet.
function goalsCityMatchers_(sheetCities) {
  const known = GOALS_CITY_ALIASES.map(a => a[0].toLowerCase());
  const extra = Array.from(new Set(sheetCities)).filter(c => known.indexOf(c.toLowerCase()) < 0)
    .map(c => [c, c.replace(/[^A-Za-z0-9 ]/g, '.')]);
  return GOALS_CITY_ALIASES.concat(extra).map(a => [a[0], new RegExp('\\b(' + a[1] + ')\\b', 'i')]);
}

// Pure: rows, tasks and ideas -> what the page shows for one quarter.
// rows: [{brand, city, month, target, actual, asOf}]
// tasks: [{text, owner, status, date, meeting}], ideas: [{date, brand, idea, context, meeting}]
// Each brand is split by city: its sales, and every task and idea that names the city.
function buildGoalsView_(rows, tasks, ideas, quarterWanted, today) {
  const clean = rows.map(r => ({
    brand: String(r.brand || '').trim(), city: String(r.city || '').trim(), month: goalsMonthKey_(r.month),
    target: goalsNumber_(r.target), actual: goalsNumber_(r.actual),
    asOf: r.asOf ? (r.asOf instanceof Date ? r.asOf : new Date(r.asOf)) : null,
  })).filter(r => r.brand && r.month);

  const asOfAll = clean.map(r => r.asOf).filter(d => d && !isNaN(d)).sort((a, b) => b - a)[0] || null;
  const quarters = Array.from(new Set(clean.map(r => goalsQuarterOf_(r.month))))
    .sort((a, b) => goalsQuarterMonths_(a)[0] < goalsQuarterMonths_(b)[0] ? -1 : 1);
  const current = goalsQuarterOf_(goalsMonthKey_(asOfAll || today));
  const quarter = quarters.indexOf(quarterWanted) >= 0 ? quarterWanted
    : (quarters.indexOf(current) >= 0 ? current : quarters[quarters.length - 1] || current);
  const months = goalsQuarterMonths_(quarter);
  const share = m => goalsMonthShare_(m, asOfAll);
  const monthName = m => ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][Number(m.slice(5, 7)) - 1];
  const pct = n => Math.round(n * 100) + '%';

  const qStart = new Date(months[0] + '-01T00:00:00');
  const qEnd = new Date(qStart.getFullYear(), qStart.getMonth() + 3, 1);
  const asDate = v => { const d = v ? (v instanceof Date ? v : new Date(v)) : null; return d && !isNaN(d) && d >= qStart && d < qEnd ? d : null; };
  const matchers = goalsCityMatchers_(clean.map(r => r.city).filter(Boolean));
  const citiesIn = text => matchers.filter(m => m[1].test(text)).map(m => m[0]);
  const age = d => Math.floor((today - d) / 86400000);

  const allTasks = tasks.map(t => {
    const b = goalsBrandOfTask_(t.text);
    return { brand: b.brand, text: b.text, owner: String(t.owner || '').trim() || 'Unassigned',
      status: String(t.status || '').trim() || 'Pending', date: asDate(t.date), cities: citiesIn(b.text + ' ' + (t.meeting || '')) };
  }).filter(t => t.text && t.brand && t.date);
  const allIdeas = (ideas || []).map(i => ({
    brand: goalsBrandName_(i.brand), text: String(i.idea || '').trim(), context: String(i.context || '').trim(),
    meeting: String(i.meeting || '').trim(), date: asDate(i.date),
    cities: citiesIn([i.idea, i.context, i.meeting].join(' ')),
  })).filter(i => i.text && i.brand && i.date);

  // Everything said about one city (or about the brand with no city named).
  const group = (taskList, ideaList) => {
    const open = taskList.filter(t => t.status !== 'Done').sort((a, b) => a.date - b.date);
    return {
      total: taskList.length, done: taskList.length - open.length, open: open.length,
      blocked: open.filter(t => t.status === 'Blocked').length,
      stale: open.filter(t => age(t.date) > GOALS_STALE_DAYS).length,
      unowned: open.filter(t => t.owner === 'Unassigned').length,
      list: open.slice(0, GOALS_TASK_LIMIT).map(t => ({ text: t.text, owner: t.owner, status: t.status, age: age(t.date) })),
      ideas: ideaList.slice(0, 15).map(i => ({ text: i.text, context: i.context, meeting: i.meeting })),
    };
  };

  // Latest month against the one before. A month in progress is scaled up to a full month.
  const trendOf = values => {
    const rates = months.map((m, i) => values[i] === null || !share(m) ? null : values[i] / share(m));
    let last = -1;
    rates.forEach((r, i) => { if (r !== null) last = i; });
    if (last < 1 || !rates[last - 1]) return null;
    return { change: rates[last] / rates[last - 1] - 1, against: monthName(months[last - 1]), partial: share(months[last]) < 1 };
  };

  const issuesOf = (pace, trend, g) => {
    const out = [], n = (count, one, many) => count + ' ' + (count === 1 ? one : many);
    if (pace !== null && pace < 0.85) out.push({ weight: 3 + (0.85 - pace), text: 'At ' + pct(pace) + ' of target to date' });
    if (trend && trend.change <= -0.1) out.push({ weight: 2 - trend.change, text: (trend.partial ? 'Sales run rate down ' : 'Sales down ') + pct(-trend.change) + ' on ' + trend.against + (g && !g.total && !g.ideas.length ? ', and no task or idea mentions it' : '') });
    if (g && g.blocked) out.push({ weight: 2, text: n(g.blocked, 'blocked task', 'blocked tasks') });
    if (g && g.stale >= 3) out.push({ weight: 1.5, text: g.stale + ' tasks open for over ' + GOALS_STALE_DAYS + ' days' });
    if (g && g.unowned) out.push({ weight: 1.2, text: n(g.unowned, 'open task has no owner', 'open tasks have no owner') });
    return out.sort((a, b) => b.weight - a.weight);
  };

  const names = Array.from(new Set(clean.filter(r => months.indexOf(r.month) >= 0).map(r => r.brand).concat(allTasks.map(t => t.brand))));
  const brands = names.map(name => {
    const mine = clean.filter(r => r.brand === name && months.indexOf(r.month) >= 0);
    const series = months.map(month => {
      const row = mine.filter(r => !r.city && r.month === month)[0];
      const target = row ? row.target : null, actual = row && share(month) > 0 ? row.actual : null;
      return { month, target, due: target === null ? null : target * share(month), actual };
    });
    const withData = series.filter(s => s.actual !== null && s.due);
    const sum = (list, key) => list.reduce((a, s) => a + (s[key] || 0), 0);
    const actual = withData.length ? sum(withData, 'actual') : null;
    const due = withData.length ? sum(withData, 'due') : null;
    const pace = due ? actual / due : null;

    const bt = allTasks.filter(t => t.brand === name), bi = allIdeas.filter(i => i.brand === name);
    const cityNames = Array.from(new Set(mine.filter(r => r.city).map(r => r.city)
      .concat(bt.reduce((a, t) => a.concat(t.cities), []), bi.reduce((a, i) => a.concat(i.cities), []))));
    const cities = cityNames.map(city => {
      const list = mine.filter(r => r.city === city);
      const values = months.map(m => { const r = list.filter(x => x.month === m)[0]; return r && share(m) > 0 ? r.actual : null; });
      const targeted = list.filter(r => r.target !== null && r.actual !== null && share(r.month) > 0);
      const cityDue = targeted.reduce((a, r) => a + r.target * share(r.month), 0);
      const cityPace = cityDue ? targeted.reduce((a, r) => a + r.actual, 0) / cityDue : null;
      const g = group(bt.filter(t => t.cities.indexOf(city) >= 0), bi.filter(i => i.cities.indexOf(city) >= 0));
      const trend = trendOf(values);
      return { city, months: values, actual: values.some(v => v !== null) ? values.reduce((a, v) => a + (v || 0), 0) : null,
        target: list.some(r => r.target !== null) ? list.reduce((a, r) => a + (r.target || 0), 0) : null,
        pace: cityPace, trend, issues: issuesOf(cityPace, trend, g), talk: g };
    }).sort((a, b) => ((b.issues[0] || {}).weight || 0) - ((a.issues[0] || {}).weight || 0) || (b.actual || 0) - (a.actual || 0));

    const general = group(bt.filter(t => !t.cities.length), bi.filter(i => !i.cities.length));
    return {
      name, series, actual, due, pace, cities, general,
      target: series.reduce((a, s) => a + (s.target || 0), 0) || null,
      issues: issuesOf(pace, null, null).concat(issuesOf(null, null, general)),
      tasks: { total: bt.length, done: bt.filter(t => t.status === 'Done').length },
    };
  }).sort((a, b) => (b.target || 0) - (a.target || 0));

  return { quarter, quarters, months, asOf: asOfAll ? asOfAll.toISOString() : '', brands };
}

function getGoals_(token, quarter) {
  if (!token) return { error: 'Missing token' };
  const ss = getSpreadsheet_();
  const found = findOwnerByToken_(ss, token);
  if (!found) return { error: 'Invalid token' };
  if (!goalsTabEnabledFor_(found)) return { error: 'Not available' };

  const read = (name, headers) => {
    const values = ensureSheet_(ss, name, headers).getDataRange().getValues();
    const head = values[0];
    return values.slice(1).map(row => head.reduce((o, h, i) => { o[h] = row[i]; return o; }, {}));
  };
  const rows = read(GOALS_SHEET, GOALS_HEADERS).map(r => ({ brand: r.Brand, city: r.City, month: r.Month, target: r.Target, actual: r.Actual, asOf: r.AsOf }));
  const tasks = read(TRACKER_SHEET, TRACKER_HEADERS).map(r => ({ text: r.Task, owner: r.Owner, status: r.Status, date: r['MoM Date'], meeting: r.Meeting }));
  const ideas = read(IDEAS_SHEET, IDEAS_HEADERS).map(r => ({ date: r.Date, brand: r.Brand, idea: r.Idea, context: r.Context, meeting: r.Meeting }));
  return buildGoalsView_(rows, tasks, ideas, quarter, new Date());
}

// Menu: creates the Goals sheet and the GoalsView tick boxes.
function setUpGoals() {
  const ss = getSpreadsheet_();
  ensureSheet_(ss, GOALS_SHEET, GOALS_HEADERS);
  const owners = ensureSheet_(ss, OWNERS_SHEET, OWNERS_HEADERS);
  const col = getHeaderRow_(owners).indexOf('GoalsView') + 1;
  if (owners.getLastRow() > 1) owners.getRange(2, col, owners.getLastRow() - 1, 1).insertCheckboxes();
  SpreadsheetApp.getUi().alert('Goals is set up.\n\n1. Tick "GoalsView" on your own row in Owners.\n2. Fill the Goals sheet (import the CSV).');
}
