/**
 * OKRs tab (read-only).
 *
 * Reads the "OKR Master Sheet" tab of the PMS OKR workbook live, so that
 * workbook stays the single source of truth and nothing is copied or goes
 * stale. A person sees:
 *   - My OKRs: every row where they are listed as an Owner, and
 *   - Brand OKRs: the other OKRs of the brands those rows belong to.
 * They can't browse other brands, so what each person sees is scoped to their
 * own work.
 *
 * The workbook's ID is a Script Property (OKR_SHEET_ID), set from the sheet
 * menu, never written into the code. People are matched to Owner columns by
 * full name (case and spacing ignored) - no guessing.
 */

const OKR_TAB_NAME = 'OKR Master Sheet';
const QUARTER_MONTH_GROUPS = ['JFM', 'AMJ', 'JAS', 'OND'];

// The OKRs tab is part of the pilot: only people with AssessPilot ticked see it.
function okrTabEnabledFor_(found) {
  if (!okrWorkbookId_()) return false;
  const email = ownerEmailOf_(found);
  return !!email && assessPilotEmails_(getSpreadsheet_()).has(email);
}

function okrWorkbookId_() {
  return PropertiesService.getScriptProperties().getProperty('OKR_SHEET_ID');
}

// Menu: Task Tracker > Set OKR workbook...
function setOkrWorkbook() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('OKR workbook', 'Paste the link (or ID) of the PMS OKR workbook. Leave empty to switch the OKRs tab off.', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const text = String(res.getResponseText() || '').trim();
  const props = PropertiesService.getScriptProperties();
  if (!text) { props.deleteProperty('OKR_SHEET_ID'); ui.alert('OKRs tab switched off.'); return; }
  const m = /\/d\/([a-zA-Z0-9_-]+)/.exec(text);
  const id = m ? m[1] : text;
  try {
    const read = readOkrRows_(id);
    props.setProperty('OKR_SHEET_ID', id);
    ui.alert(`Connected. Found ${read.rows.length} OKR rows across ${read.quarters.length} quarter(s): ${read.quarters.join(', ')}.`);
  } catch (err) {
    ui.alert('Could not read that workbook: ' + err.message);
  }
}

function normName_(s) {
  return String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ' ').trim();
}

// The quarter containing `date`, in the workbook's own style, e.g. JFM'27.
function quarterLabelFor_(date) {
  const p = ymdParts_(date);
  return `${QUARTER_MONTH_GROUPS[Math.floor((p[1] - 1) / 3)]}'${String(p[0]).slice(2)}`;
}

// Calendar order of a label like OND'26, for sorting quarters.
function quarterOrder_(label) {
  const m = /^([A-Z]{3})'(\d\d)$/.exec(String(label || ''));
  if (!m) return -1;
  return Number(m[2]) * 4 + Math.max(0, QUARTER_MONTH_GROUPS.indexOf(m[1]));
}

// Opening the OKR workbook is slow (a big separate spreadsheet), and every page
// load and tab click needs it. Keep the parsed result for 10 minutes; edits to
// the OKR sheet show up within that time. Split into chunks because one cache
// entry is limited to 100KB.
const OKR_CACHE_SECONDS = 600;
function cachedJson_(key, loader) {
  if (typeof CacheService === 'undefined') return loader();
  const cache = CacheService.getScriptCache();
  try {
    const n = Number(cache.get(key + ':n'));
    if (n > 0) {
      const parts = [];
      for (let i = 0; i < n; i++) parts.push(cache.get(key + ':' + i));
      if (parts.every(p => p !== null && p !== undefined)) return JSON.parse(parts.join(''));
    }
  } catch (err) { /* fall through to a fresh read */ }
  const value = loader();
  try {
    const text = JSON.stringify(value), size = 90000, put = {};
    let n = 0;
    for (let i = 0; i < text.length; i += size) put[key + ':' + (n++)] = text.slice(i, i + size);
    put[key + ':n'] = String(n);
    cache.putAll(put, OKR_CACHE_SECONDS);
  } catch (err) { /* too big or cache unavailable: just skip caching */ }
  return value;
}

// Reads the master tab by header name (row 1 holds column numbers, row 2 the
// headers). Returns { rows, quarters } where each row is plain data.
function readOkrRows_(workbookId) {
  return cachedJson_('okrrows:' + workbookId, () => readOkrRowsUncached_(workbookId));
}

function readOkrRowsUncached_(workbookId) {
  const wb = SpreadsheetApp.openById(workbookId);
  const sheet = wb.getSheetByName(OKR_TAB_NAME);
  if (!sheet) throw new Error(`no tab named "${OKR_TAB_NAME}"`);
  const values = sheet.getDataRange().getValues();

  let headerIdx = -1;
  for (let i = 0; i < Math.min(values.length, 6); i++) {
    if (values[i].indexOf('Quarter') !== -1 && values[i].indexOf('Brand') !== -1) { headerIdx = i; break; }
  }
  if (headerIdx === -1) throw new Error('could not find the Quarter / Brand header row');
  const h = values[headerIdx];
  const col = n => h.indexOf(n);
  const ownerCols = [];
  h.forEach((name, i) => { if (/^Owner \d+$/.test(String(name))) ownerCols.push(i); });

  const rows = [];
  for (let i = headerIdx + 1; i < values.length; i++) {
    const r = values[i];
    const quarter = String(r[col('Quarter')] || '').trim();
    const objective = String(r[col('Objective')] || '').trim();
    if (!quarter || !objective) continue;
    const owners = ownerCols.map(c => String(r[c] || '').trim()).filter(Boolean);
    const brandCell = String(r[col('Brand')] || '').trim();
    rows.push({
      key: okrKey_(quarter, brandCell, objective),
      quarter,
      brand: String(r[col('Brand')] || '').trim(),
      bucket: String(r[col('Objective/Function Bucket')] || '').trim(),
      objective,
      initiatives: String(r[col('Initiatives')] || '').split('\n')
        .map(s => s.replace(/^\s*(?:[-*•]|\d+[.)])\s*/, '').trim()).filter(Boolean),
      broaderOwner: String(r[col('Broader Owner')] || '').trim(),
      broaderFunction: String(r[col('Broader Function')] || '').trim(),
      owners
    });
  }
  const quarters = Array.from(new Set(rows.map(r => r.quarter))).sort((a, b) => quarterOrder_(a) - quarterOrder_(b));
  return { rows, quarters };
}

// Brand cells are often lists ("Olio, Krispy Kreme") or company-wide labels
// ("All brands", "Others", "Overall Group") or blank. Only real, specific
// brands can group OKRs under a heading; company-wide ones appear only in
// the owner's own list, never as a brand section everyone is dumped into.
const COMPANY_WIDE_BRANDS = ['', 'general', 'all brands', 'others', 'overall group', 'all'];

function specificBrands_(brandCell) {
  return String(brandCell || '').split(',').map(s => s.trim())
    .filter(b => COMPANY_WIDE_BRANDS.indexOf(b.toLowerCase()) === -1);
}

function okrPublic_(r) {
  return { key: r.key, bucket: r.bucket, brand: r.brand || 'Company-wide', objective: r.objective,
    initiatives: r.initiatives, owners: r.owners };
}

// A stable id for an OKR row, so an assessment keeps pointing at the same OKR
// even if rows move around in the workbook. (Editing the objective text itself
// makes it a different OKR; the assessment keeps its own snapshot of the text.)
function okrKey_(quarter, brand, objective) {
  const s = normName_(quarter + '|' + brand + '|' + objective);
  let h = 5381;
  for (let i = 0; i < s.length; i++) h = ((h * 33) ^ s.charCodeAt(i)) >>> 0;
  return 'k' + h.toString(36);
}

function ownerEmailOf_(found) {
  const idx = getHeaderRow_(found.sheet).indexOf('Email');
  return idx === -1 ? '' : String(found.sheet.getRange(found.row, idx + 1).getValue() || '').trim().toLowerCase();
}

// Reads the Master Employee List tab of the same workbook: who everyone is,
// who their manager is, and whether they are in this cycle.
function readMasterList_(workbookId) {
  return cachedJson_('master:' + workbookId, () => readMasterListUncached_(workbookId));
}

function readMasterListUncached_(workbookId) {
  const wb = SpreadsheetApp.openById(workbookId);
  const sheet = wb.getSheetByName('Master Employee List_Raw Data');
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  let hi = -1;
  for (let i = 0; i < Math.min(values.length, 10); i++) {
    const cells = values[i].map(x => String(x).trim());
    if (cells.indexOf('Employee Email') !== -1 && cells.indexOf('Manager Email') !== -1) { hi = i; break; }
  }
  if (hi === -1) return [];
  const h = values[hi].map(x => String(x).trim());
  const c = n => h.indexOf(n);
  const email = v => { const s = String(v || '').trim().toLowerCase(); return s.indexOf('@') !== -1 ? s : ''; };
  const out = [];
  for (let i = hi + 1; i < values.length; i++) {
    const r = values[i];
    const name = String(r[c('Employee Name')] || '').trim();
    if (!name) continue;
    out.push({
      name,
      email: email(r[c('Employee Email')]),
      managerName: String(r[c('Manager Name')] || '').trim(),
      managerEmail: email(r[c('Manager Email')]),
      l2Email: email(r[c('L2 Manager Email')]),
      included: String(r[c('To be included in the cycle?')] || '').trim().toLowerCase() !== 'no'
    });
  }
  return out;
}

// All the names this person goes by in the OKR sheet: the tracker name, plus
// the name the Master Employee List has against their email (matched by email,
// so a spelling difference between the two systems doesn't hide their OKRs).
function okrNamesFor_(found, master) {
  const names = [normName_(found.name)];
  const email = ownerEmailOf_(found);
  if (email) master.filter(m => m.email === email).forEach(m => names.push(normName_(m.name)));
  return names;
}

function okrSection_(rows, quarter, names) {
  const inQuarter = rows.filter(r => r.quarter === quarter);
  const mine = inQuarter.filter(r => r.owners.some(o => names.indexOf(normName_(o)) !== -1));
  const myBrands = Array.from(new Set([].concat(...mine.map(r => specificBrands_(r.brand)))));
  const mineSet = new Set(mine);
  const brands = myBrands.map(b => ({
    brand: b,
    okrs: inQuarter.filter(r => !mineSet.has(r) && specificBrands_(r.brand).indexOf(b) !== -1).map(okrPublic_)
  })).filter(b => b.okrs.length);
  return { quarter, mine: mine.map(okrPublic_), brands };
}

// GET getOkrs&token=..   Every quarter the person has OKRs in, newest first.
// (&quarter=.. limits it to one.)
function getOkrsForToken_(token, quarterWanted) {
  if (!token) return { error: 'Missing token' };
  const ss = getSpreadsheet_();
  const found = findOwnerByToken_(ss, token);
  if (!found) return { error: 'Invalid token' };
  const id = okrWorkbookId_();
  if (!id || !okrTabEnabledFor_(found)) return { error: 'OKRs are not switched on yet' };

  let data, master = [];
  try { data = readOkrRows_(id); } catch (err) { return { error: 'Could not read the OKR workbook right now.' }; }
  try { master = readMasterList_(id); } catch (err) { /* names fall back to the tracker name */ }

  const names = okrNamesFor_(found, master);
  const quarters = data.quarters.slice().reverse(); // newest first
  const wanted = quarterWanted && quarters.indexOf(quarterWanted) !== -1 ? [quarterWanted] : quarters;
  const sections = wanted.map(q => okrSection_(data.rows, q, names)).filter(s => s.mine.length || s.brands.length);
  return { quarters, sections };
}
