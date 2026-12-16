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

// Reads the master tab by header name (row 1 holds column numbers, row 2 the
// headers). Returns { rows, quarters } where each row is plain data.
function readOkrRows_(workbookId) {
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
    rows.push({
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
  return { bucket: r.bucket, brand: r.brand || 'Company-wide', objective: r.objective, initiatives: r.initiatives,
    broaderOwner: r.broaderOwner, broaderFunction: r.broaderFunction, owners: r.owners };
}

// GET getOkrs&token=..&quarter=..  (quarter optional)
function getOkrsForToken_(token, quarterWanted) {
  if (!token) return { error: 'Missing token' };
  const ss = getSpreadsheet_();
  const found = findOwnerByToken_(ss, token);
  if (!found) return { error: 'Invalid token' };
  const id = okrWorkbookId_();
  if (!id) return { error: 'OKRs are not switched on yet' };

  let data;
  try { data = readOkrRows_(id); } catch (err) { return { error: 'Could not read the OKR workbook right now.' }; }

  // Default quarter: the current one if it has OKRs, else the latest that does.
  const current = quarterLabelFor_(now_());
  const quarter = data.quarters.indexOf(quarterWanted) !== -1 ? quarterWanted
    : data.quarters.indexOf(current) !== -1 ? current
    : data.quarters[data.quarters.length - 1] || current;

  const me = normName_(found.name);
  const inQuarter = data.rows.filter(r => r.quarter === quarter);
  const mine = inQuarter.filter(r => r.owners.some(o => normName_(o) === me));
  const myBrands = Array.from(new Set([].concat(...mine.map(r => specificBrands_(r.brand)))));
  const mineSet = new Set(mine);
  const brands = myBrands.map(b => ({
    brand: b,
    okrs: inQuarter.filter(r => !mineSet.has(r) && specificBrands_(r.brand).indexOf(b) !== -1).map(okrPublic_)
  })).filter(b => b.okrs.length);

  return { quarter, quarters: data.quarters, mine: mine.map(okrPublic_), brands };
}
