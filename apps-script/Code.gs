/**
 * Omar Workspace – Google Sheet backend (Keturah PMC)
 *
 * 1. Create a Google Sheet named "Omar Workspace".
 * 2. Extensions > Apps Script, replace Code.gs with this file, save.
 * 3. Run setup() once (approve the permissions) – this creates the "Apps" tab with the starting apps.
 * 4. Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone". Copy the /exec link.
 * 5. Paste that link into config.js in the omar-workspace repository.
 */

const SHEET = 'Apps';
const HEAD = ['id', 'name', 'cat', 'url', 'desc', 'pinned', 'updated'];

function setup() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) sh = ss.insertSheet(SHEET);
  if (sh.getLastRow() > 1) return; // already set up – never overwrite
  const now = Date.now();
  const rows = [
    ['ketrepo', 'Keturah Repository', 'Keturah Reserve', 'https://aihub08famrepo.github.io/keturah-home/', 'Controlled source for drawings, correspondence, transmittals and approvals.', true, now],
    ['ketkpi', 'Keturah Reserve KPI', 'Keturah Reserve', 'https://aihub08famrepo.github.io/keturah-kpi/', 'Project KPI dashboard.', true, now],
    ['ketstake', 'Keturah Reserve Stakeholders', 'Keturah Reserve', 'https://aihub08famrepo.github.io/keturah-stakeholders/', 'Client, consultant and engineer contacts.', false, now],
    ['ketmonthly', 'Keturah Monthly Report', 'Keturah Reserve', 'https://ladyg08lee-cyber.github.io/keturah-monthly-report/', '', false, now],
    ['kethandover', 'Handover 1 Live app', 'Keturah Reserve', 'https://ladyg08lee-cyber.github.io/keturah-tracker/', '', false, now],
    ['procore', 'Procore', 'Project Systems', 'https://app.procore.com', 'Submittals, commitments, change orders and project folders.', true, now],
    ['iconnect', 'iconnect', 'Project Systems', 'https://iconnect.mag.ae', 'MAG project management system.', false, now],
    ['docusign', 'Docusign', 'Approvals', 'https://account.docusign.com', 'Documents for signature.', true, now],
    ['crmpay', 'CRM payment approvals', 'Approvals', 'https://fam-crm.com', '', false, now],
    ['famcrm', 'fam CRM', 'Company', 'https://fam-crm.com', '', false, now]
  ];
  sh.clear();
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  sh.getRange(2, 1, rows.length, HEAD.length).setValues(rows);
  sh.setFrozenRows(1);
}

function sheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
  if (!sh) throw new Error('Run setup() first');
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function readAll_() {
  const v = sheet_().getDataRange().getValues();
  const head = v.shift();
  return v.filter(r => r[0] !== '').map(r => {
    const o = {};
    head.forEach((h, i) => o[h] = r[i]);
    o.pinned = o.pinned === true || String(o.pinned).toUpperCase() === 'TRUE';
    o.updated = Number(o.updated) || 0;
    return o;
  });
}

function doGet() {
  try { return out_({ ok: true, apps: readAll_() }); }
  catch (e) { return out_({ ok: false, error: String(e.message || e) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents);
    const sh = sheet_();
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]));
    if (body.action === 'save') {
      const a = body.app || {};
      const url = String(a.url || '');
      if (!a.id || !a.name || !a.cat || !/^https:\/\//i.test(url)) throw new Error('Missing name, category or https link');
      const row = [String(a.id), String(a.name).slice(0, 80), String(a.cat).slice(0, 60), url, String(a.desc || '').slice(0, 160), !!a.pinned, Date.now()];
      const i = ids.indexOf(String(a.id));
      if (i > 0) sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
      else sh.appendRow(row);
      return out_({ ok: true });
    }
    if (body.action === 'delete') {
      const i = ids.indexOf(String(body.id));
      if (i > 0) sh.deleteRow(i + 1);
      return out_({ ok: true });
    }
    throw new Error('Unknown action');
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
