/**
 * Site Bills - backend (Google Apps Script, bound to a Google Sheet)
 *
 * SETUP
 * 1. Google Sheet ekak hadala: Extensions > Apps Script. Me file eka paste karanna.
 * 2. Project Settings > Script properties walata add karanna:
 *      TEAM_PIN          (supervisors lata denna PIN eka, digits 6k wage)
 *      ADMIN_PIN         (owner ge PIN eka, TEAM_PIN ekata wenas wenna ona)
 *      ANTHROPIC_API_KEY (console.anthropic.com eken)
 * 3. Editor eke "setup" function eka Run karala permissions Allow karanna (eka parak witharai).
 * 4. Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone > Deploy.
 *    Ena "/exec" URL eka index.html eke API_URL ekata danna.
 * 5. Code eka wenas kala nam: Deploy > Manage deployments > Edit > Version: New version > Deploy.
 */

const HEAD = ['id', 'ts', 'date', 'amount', 'shop', 'site', 'room', 'cat', 'note', 'photoId', 'by', 'transcript'];
const CATS = ['Cement / Sand / Bricks', 'Steel', 'Timber', 'Electrical', 'Plumbing', 'Tiles / Paint', 'Hardware', 'Labour', 'Transport', 'Other'];
const MODEL = 'claude-sonnet-5-5';
const FOLDER = 'SiteBills Photos';
const AI_DAILY_LIMIT = 400;      // max AI auto-fill calls per day (cost safety)
const MAX_FAILS = 15;            // wrong PIN tries allowed per 10 minutes
const UUID_RE = /^[0-9a-fA-F-]{16,64}$/;

const props_ = () => PropertiesService.getScriptProperties();
const ss_ = () => SpreadsheetApp.getActiveSpreadsheet();
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const str_ = (v, n) => String(v == null ? '' : v).trim().slice(0, n);

function sheet_(name, head) {
  let s = ss_().getSheetByName(name);
  if (!s) {
    s = ss_().insertSheet(name);
    if (head) s.appendRow(head);
    if (name === 'Bills') s.getRange('B:C').setNumberFormat('@'); // ts and date stay plain text
  }
  return s;
}
function bump_() { props_().setProperty('VER', String(Date.now())); }

/** Run this once from the editor to create sheets/folder and grant permissions. */
function setup() {
  sheet_('Bills', HEAD);
  sheet_('Sites', ['name']);
  const it = DriveApp.getFoldersByName(FOLDER);
  if (!it.hasNext()) DriveApp.createFolder(FOLDER);
  UrlFetchApp.fetch('https://api.anthropic.com/', { muteHttpExceptions: true }); // triggers the external-request permission
  const p = props_();
  const missing = ['TEAM_PIN', 'ADMIN_PIN', 'ANTHROPIC_API_KEY'].filter(k => !p.getProperty(k));
  Logger.log(missing.length ? 'Setup ok, but Script properties still missing: ' + missing.join(', ') : 'Setup ok. Dan Deploy karanna.');
}

function doGet() { return out_({ ok: true, msg: 'Site Bills API' }); }

function authRole_(pin) {
  const p = props_();
  const admin = p.getProperty('ADMIN_PIN'), team = p.getProperty('TEAM_PIN');
  if (!pin) return '';
  if (admin && pin === admin) return 'admin';
  if (team && pin === team) return 'user';
  return '';
}

function doPost(e) {
  try {
    const r = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const cache = CacheService.getScriptCache();
    const fails = Number(cache.get('fails') || 0);
    if (fails >= MAX_FAILS) return out_({ ok: false, error: 'Godak waradi PIN. Minutes 10k inna.' });
    const role = authRole_(String(r.pin || ''));
    if (!role) { cache.put('fails', String(fails + 1), 600); return out_({ ok: false, error: 'auth' }); }
    const name = str_(r.name, 40);
    if (!name) return out_({ ok: false, error: 'Name eka ona' });

    switch (r.action) {
      case 'login': return out_({ ok: true, role: role });
      case 'list': return out_(list_(r, role));
      case 'add': return out_(withLock_(() => add_(r, name)));
      case 'delete': return out_(withLock_(() => delete_(r, name, role)));
      case 'addSite':
        if (role !== 'admin') return out_({ ok: false, error: 'Admin witharai site add karanna puluwan' });
        return out_(withLock_(() => addSite_(r)));
      case 'parse': return out_(parse_(r));
      default: return out_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function sites_() {
  const s = sheet_('Sites', ['name']);
  return s.getDataRange().getValues().slice(1).map(r => str_(r[0], 40)).filter(Boolean);
}

function list_(r, role) {
  const ver = props_().getProperty('VER') || '0';
  if (r.v && r.v === ver) return { ok: true, same: true, v: ver };
  const s = sheet_('Bills', HEAD);
  const tz = ss_().getSpreadsheetTimeZone();
  const rows = s.getDataRange().getValues().slice(1);
  const bills = rows.filter(x => x[0]).map(x => ({
    id: String(x[0]),
    ts: x[1] instanceof Date ? x[1].toISOString() : String(x[1]),
    date: x[2] instanceof Date ? Utilities.formatDate(x[2], tz, 'yyyy-MM-dd') : String(x[2]),
    amount: Number(x[3]) || 0, shop: String(x[4]), site: String(x[5]), room: String(x[6]), cat: String(x[7]),
    note: String(x[8]), photoId: String(x[9]), by: String(x[10]), transcript: String(x[11])
  }));
  bills.sort((a, b) => (b.date + b.ts).localeCompare(a.date + a.ts));
  return { ok: true, v: ver, role: role, sites: sites_(), bills: bills };
}

function add_(r, name) {
  const b = r.bill || {};
  const amount = Number(b.amount);
  if (!isFinite(amount) || amount <= 0 || amount > 1e9) return { ok: false, error: 'Amount eka waradi' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(b.date || ''))) return { ok: false, error: 'Date eka waradi' };
  if (sites_().indexOf(str_(b.site, 40)) < 0) return { ok: false, error: 'Site eka waradi. Aye select karanna.' };

  // Retry-safe: the app sends its own id; if that bill is already saved, do not save it twice.
  const id = UUID_RE.test(String(b.cid || '')) ? String(b.cid) : Utilities.getUuid();
  const sh = sheet_('Bills', HEAD);
  const last = sh.getLastRow();
  if (last > 1 && sh.getRange(2, 1, last - 1, 1).getValues().some(x => String(x[0]) === id)) return { ok: true, id: id, duplicate: true };

  let photoId = '';
  if (r.photo) {
    const m = String(r.photo).match(/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+\/=]+)$/);
    if (!m) return { ok: false, error: 'Photo format eka waradi' };
    const ext = m[1] === 'jpeg' ? 'jpg' : m[1];
    const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), 'image/' + m[1], 'bill-' + b.date + '-' + id.slice(0, 8) + '.' + ext);
    const it = DriveApp.getFoldersByName(FOLDER);
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER);
    const file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* domain may block link sharing */ }
    photoId = file.getId();
  }
  sh.appendRow([id, new Date().toISOString(), b.date, Math.round(amount * 100) / 100, str_(b.shop, 60), str_(b.site, 40),
    str_(b.room, 40) || 'General', CATS.indexOf(b.cat) >= 0 ? b.cat : 'Other', str_(b.note, 200), photoId, name, str_(b.transcript, 1500)]);
  bump_();
  return { ok: true, id: id };
}

function delete_(r, name, role) {
  const s = sheet_('Bills', HEAD);
  const rows = s.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(r.id)) {
      if (role !== 'admin' && String(rows[i][10]) !== name) return { ok: false, error: 'Oyage bill walata witharai delete karanna puluwan' };
      const pid = String(rows[i][9]);
      s.deleteRow(i + 1);
      if (pid) { try { DriveApp.getFileById(pid).setTrashed(true); } catch (e) { /* photo already gone */ } }
      bump_();
      return { ok: true };
    }
  }
  return { ok: false, error: 'Bill eka hamba una na' };
}

function addSite_(r) {
  const n = str_(r.site, 40);
  if (!n) return { ok: false, error: 'Site name eka ona' };
  if (sites_().indexOf(n) >= 0) return { ok: false, error: 'Me site eka thiyenawa' };
  sheet_('Sites', ['name']).appendRow([n]);
  bump_();
  return { ok: true };
}

function aiBudget_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = props_(), day = Utilities.formatDate(new Date(), 'UTC', 'yyyy-MM-dd');
    const used = p.getProperty('AI_DAY') === day ? Number(p.getProperty('AI_N') || 0) : 0;
    if (used >= AI_DAILY_LIMIT) return false;
    p.setProperties({ AI_DAY: day, AI_N: String(used + 1) });
    return true;
  } finally { lock.releaseLock(); }
}

function parse_(r) {
  const key = props_().getProperty('ANTHROPIC_API_KEY');
  if (!key) return { ok: false, error: 'ANTHROPIC_API_KEY set karala na' };
  const text = str_(r.text, 1500);
  const image = r.image ? String(r.image).replace(/^data:image\/\w+;base64,/, '') : '';
  if (!text && !image) return { ok: false, error: 'Photo ekak ho text ekak ona' };
  if (image && !/^[A-Za-z0-9+\/=]+$/.test(image)) return { ok: false, error: 'Photo format eka waradi' };
  if (!aiBudget_()) return { ok: false, error: 'Ada dawase AI limit eka iwarai. Manual danna.' };
  const siteList = sites_();
  const content = [];
  if (image) content.push({ type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: image } });
  content.push({ type: 'text', text:
    'Extract one construction-site expense for a Sri Lankan contractor. Input is a bill photo and/or spoken text (Sinhala, English or mixed). ' +
    'Reply with ONLY a JSON object, no markdown: {"amount": number|null, "shop": string, "site": string, "room": string, "cat": string, "note": string}. ' +
    'amount = total payable in LKR (convert spoken Sinhala numbers, e.g. "අටතිස්දහසයි" = 38000). site must be exactly one of ' + JSON.stringify(siteList) + ' or "". ' +
    'cat must be exactly one of ' + JSON.stringify(CATS) + '. room = room/area mentioned (e.g. Kitchen, Bathroom) else "". ' +
    'shop = shop name from the bill if visible else "". note = short summary of the items bought, in the language of the input.' +
    (text ? '\nSpoken text: ' + text : '') });
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: MODEL, max_tokens: 1000, messages: [{ role: 'user', content: content }] })
  });
  const code = res.getResponseCode();
  if (code === 401) return { ok: false, error: 'API key eka waradi' };
  if (code === 402 || code === 429) return { ok: false, error: 'API credits iwarai ho limit eka giya (' + code + ')' };
  if (code !== 200) return { ok: false, error: 'AI error ' + code };
  const data = JSON.parse(res.getContentText());
  const raw = ((data.content || []).filter(c => c.type === 'text')[0] || {}).text || '';
  const m = raw.match(/\{[\s\S]*\}/);
  if (!m) return { ok: false, error: 'AI answer eka kiyawanna beri una' };
  let j;
  try { j = JSON.parse(m[0]); } catch (e) { return { ok: false, error: 'AI answer eka kiyawanna beri una' }; }
  const amount = Number(j.amount);
  return {
    ok: true,
    result: {
      amount: isFinite(amount) && amount > 0 ? amount : null,
      shop: str_(j.shop, 60), site: siteList.indexOf(j.site) >= 0 ? j.site : '',
      room: str_(j.room, 40), cat: CATS.indexOf(j.cat) >= 0 ? j.cat : 'Other', note: str_(j.note, 200)
    }
  };
}
