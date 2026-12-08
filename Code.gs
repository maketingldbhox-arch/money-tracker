/**
 * ຈົດລາຍຮັບ-ລາຍຈ່າຍ — Google Apps Script back-end
 * ຖານຂໍ້ມູນ: Google Sheets (ສ້າງແຜ່ນງານໃຫ້ເອງອັດຕະໂນມັດ)
 * AI: Gemini API (ຕັ້ງ GEMINI_API_KEY ໃນ Project Settings › Script Properties)
 */

const SHEET_TX = 'Transactions';
const SHEET_SET = 'Settings';
const SHEET_RULES = 'Rules';
const TX_HEAD = ['id', 'date', 'time', 'type', 'category', 'amount', 'currency', 'rate', 'amount_lak', 'note', 'ref', 'source', 'counterparty', 'created_at'];
const SET_DEFAULT = { rate_THB: 650, rate_USD: 21800, rate_CNY: 3000, owner_name: '' };
const CURRENCIES = ['LAK', 'THB', 'USD', 'CNY'];

const EXP_CATS = {
  coffee: 'ກາເຟ', breakfast: 'ອາຫານເຊົ້າ', lunch: 'ອາຫານສວາຍ', dinner: 'ອາຫານຄ່ຳ', snack: 'ເຂົ້າໜົມ - ເຄື່ອງດື່ມ',
  market: 'ອອກຕະຫຼາດ', fuel: 'ນ້ຳມັນລົດ', border: 'ຄ່າຜ່ານແດນ ຕມ', shipping: 'ຄ່າຂົນສົ່ງ - ພັດສະດຸ', hair: 'ຕັດຜົມ',
  cosmetic: 'ເຄື່ອງສຳອາງ', health: 'ສຸຂະພາບ', water: 'ຄ່ານ້ຳປະປາ', power: 'ຄ່າໄຟຟ້າ', internet: 'ຄ່າອິນເຕີເນັດບ້ານ', subs: 'ຄ່າສະມາຊິກລາຍເດືອນ', ai_sub: 'ຄ່າບໍລິການ AI ລາຍເດືອນ', garbage: 'ຄ່າຂີ້ເຫຍື້ອ',
  online: 'Shopping Online', topup: 'ຕື່ມເງິນໂທລະສັບ', general: 'ໃຊ້ຈ່າຍທົ່ວໄປ', other: 'ອື່ນໆ'
};
const INC_CATS = {
  salary: 'ເງິນເດືອນ', side: 'ລາຍຮັບເສີມ', bonus: 'ໂບນັດ', interest: 'ດອກເບ້ຍ', gift: 'ຂອງຂວັນ',
  pass: 'ເງິນຜ່ານມື (ບໍ່ນັບເປັນລາຍຮັບ)', other_inc: 'ລາຍຮັບອື່ນໆ'
};

/* ---------- Web app ---------- */
/* ---------- JSON API for the GitHub Pages front-end ----------
 * POST body (text/plain): {"token":"...","fn":"getInit","args":[...]}
 * Set APP_TOKEN in Project Settings › Script Properties.
 */
const API_FUNCS = { getInit: getInit, addTx: addTx, addTxBatch: addTxBatch, deleteTx: deleteTx, updateTx: updateTx, saveSettings: saveSettings, saveRule: saveRule, readSlip: readSlip, aiReport: aiReport, notif: notif };

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, app: 'money-tracker-api' });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const token = PropertiesService.getScriptProperties().getProperty('APP_TOKEN');
    if (!token || req.token !== token) return json_({ ok: false, error: 'ລະຫັດເຂົ້າໃຊ້ບໍ່ຖືກຕ້ອງ', ask: '⚠️ ລະຫັດເຂົ້າໃຊ້ໃນ Shortcut ບໍ່ຖືກຕ້ອງ', msg: '⚠️ ລະຫັດເຂົ້າໃຊ້ໃນ Shortcut ບໍ່ຖືກຕ້ອງ', found: false });
    const fn = API_FUNCS[req.fn];
    if (!fn) return json_({ ok: false, error: 'Unknown function: ' + req.fn });
    // Apple Shortcuts sends named fields: {"token","fn":"notif","text","save"}
    const args = Array.isArray(req.args) ? req.args : (req.fn === 'notif' ? [req.text, req.save] : []);
    const data = fn.apply(null, args);
    const out = { ok: true, data: data };
    if (req.fn === 'notif' && data) { out.ask = data.ask; out.msg = data.msg; out.found = data.found; }
    return json_(out);
  } catch (err) {
    const msg = String((err && err.message) || err);
    return json_({ ok: false, error: msg, ask: '⚠️ ' + msg, msg: '⚠️ ' + msg, found: false });
  }
}

/* ---------- Sheet helpers ---------- */
const DEFAULT_SHEET_ID = '1raaJf_koTVPNnmwxK1blFaN7X__Xa5W24vRIVIi8hi0'; // Google Sheet "ຈົດລາຍຮັບ-ລາຍຈ່າຍ (Data)"

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID') || DEFAULT_SHEET_ID;
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name, head) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#021e3a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:Z').setNumberFormat('@');
  }
  return sh;
}

function txSheet_() { return sheet_(SHEET_TX, TX_HEAD); }

function readRows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  return sh.getRange(2, 1, last - 1, head.length).getDisplayValues().map(function (r) {
    const o = {};
    head.forEach(function (h, i) { o[h] = r[i]; });
    return o;
  });
}

function getSettings_() {
  const sh = sheet_(SHEET_SET, ['key', 'value']);
  const out = Object.assign({}, SET_DEFAULT);
  readRows_(sh).forEach(function (r) { if (r.key) out[r.key] = r.value; });
  ['rate_THB', 'rate_USD', 'rate_CNY'].forEach(function (k) { out[k] = Number(out[k]) || SET_DEFAULT[k]; });
  return out;
}

function rateOf_(cur, settings) {
  if (cur === 'LAK') return 1;
  return Number(settings['rate_' + cur]) || SET_DEFAULT['rate_' + cur] || 1;
}

function cleanTx_(t, settings) {
  const type = t.type === 'inc' ? 'inc' : 'exp';
  const cats = type === 'inc' ? INC_CATS : EXP_CATS;
  const category = cats[t.category] ? t.category : (type === 'inc' ? 'other_inc' : 'other');
  const currency = CURRENCIES.indexOf(t.currency) >= 0 ? t.currency : 'LAK';
  const amount = Math.abs(Number(t.amount) || 0);
  if (!amount) throw new Error('ຈຳນວນເງິນຕ້ອງຫຼາຍກວ່າ 0');
  const rate = rateOf_(currency, settings);
  const date = /^\d{4}-\d{2}-\d{2}$/.test(t.date || '') ? t.date : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const time = /^\d{2}:\d{2}$/.test(t.time || '') ? t.time : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm');
  return {
    id: Utilities.getUuid(), date: date, time: time, type: type, category: category,
    amount: String(amount), currency: currency, rate: String(rate), amount_lak: String(Math.round(amount * rate)),
    note: String(t.note || '').slice(0, 300), ref: String(t.ref || '').slice(0, 80), source: t.source === 'slip' || t.source === 'notif' ? t.source : 'manual',
    counterparty: String(t.counterparty || '').slice(0, 120), created_at: new Date().toISOString()
  };
}


/* Column E (category) is stored in Lao in the sheet; the app still works with ids. */
const CAT_LAO = Object.assign({}, EXP_CATS, INC_CATS, { online: 'ຊື້ເຄື່ອງອອນລາຍ', pass: 'ເງິນຜ່ານມື' });
const CAT_ID_BY_NAME = (function () {
  const m = {};
  [EXP_CATS, INC_CATS, CAT_LAO].forEach(function (src) { Object.keys(src).forEach(function (k) { m[String(src[k]).trim()] = k; m[k] = k; }); });
  m['Shopping Online'] = 'online';
  return m;
})();
function catToLao_(id) { return CAT_LAO[id] || id; }
function catToId_(v) { const k = String(v || '').trim(); return CAT_ID_BY_NAME[k] || k; }
function migrateCatsToLao_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('CAT_LAO_V1')) return;
  const sh = txSheet_(); const last = sh.getLastRow();
  if (last >= 2) {
    const col = TX_HEAD.indexOf('category') + 1;
    const rg = sh.getRange(2, col, last - 1, 1); const vals = rg.getDisplayValues();
    let changed = false;
    const out = vals.map(function (r) { const lao = catToLao_(catToId_(r[0])); if (lao !== r[0]) changed = true; return [lao]; });
    if (changed) rg.setValues(out);
  }
  props.setProperty('CAT_LAO_V1', '1');
}

function toRow_(o) { return TX_HEAD.map(function (h) { if (h === 'category') return catToLao_(o[h]); return o[h] === undefined ? '' : o[h]; }); }

/* ---------- API (called by google.script.run) ---------- */
function getInit() {
  const props = PropertiesService.getScriptProperties();
  return {
    tx: (function () { try { migrateCatsToLao_(); } catch (e) {} return readRows_(txSheet_()).map(function (r) { r.category = catToId_(r.category); return r; }); })(),
    settings: getSettings_(),
    rules: readRows_(sheet_(SHEET_RULES, ['match', 'type', 'category'])),
    aiKey: !!props.getProperty('GEMINI_API_KEY'),
    sheetUrl: ss_().getUrl(),
    demo: false
  };
}

function addTx(t) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const o = cleanTx_(t, getSettings_());
    txSheet_().appendRow(toRow_(o));
    return o;
  } finally { lock.releaseLock(); }
}

function addTxBatch(list) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const settings = getSettings_();
    const sh = txSheet_();
    const refs = {};
    readRows_(sh).forEach(function (r) { if (r.ref) refs[r.ref] = true; });
    const saved = [];
    let skipped = 0;
    (list || []).forEach(function (t) {
      if (t.ref && refs[t.ref]) { skipped++; return; }
      const o = cleanTx_(t, settings);
      if (o.ref) refs[o.ref] = true;
      saved.push(o);
    });
    if (saved.length) sh.getRange(sh.getLastRow() + 1, 1, saved.length, TX_HEAD.length).setValues(saved.map(toRow_));
    return { saved: saved, skipped: skipped };
  } finally { lock.releaseLock(); }
}

function updateTx(id, t) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = txSheet_();
    const last = sh.getLastRow();
    if (last < 2) throw new Error('ບໍ່ພົບລາຍການ');
    const ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
    let row = -1;
    for (let i = 0; i < ids.length; i++) { if (ids[i][0] === id) { row = i + 2; break; } }
    if (row < 0) throw new Error('ບໍ່ພົບລາຍການ (ອາດຖືກລຶບແລ້ວ)');
    const vals = sh.getRange(row, 1, 1, TX_HEAD.length).getDisplayValues()[0];
    const old = {};
    TX_HEAD.forEach(function (h, i) { old[h] = vals[i]; });
    const o = cleanTx_(t, getSettings_());
    if (o.currency === old.currency && Number(old.rate) > 0) {
      o.rate = String(Number(old.rate));
      o.amount_lak = String(Math.round(Number(o.amount) * Number(old.rate)));
    }
    o.id = id;
    o.created_at = old.created_at || o.created_at;
    o.ref = old.ref || '';
    o.source = old.source || 'manual';
    o.counterparty = old.counterparty || '';
    sh.getRange(row, 1, 1, TX_HEAD.length).setValues([toRow_(o)]);
    return o;
  } finally { lock.releaseLock(); }
}

function deleteTx(id) {
  const sh = txSheet_();
  const last = sh.getLastRow();
  if (last < 2) return false;
  const ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (ids[i][0] === id) { sh.deleteRow(i + 2); return true; }
  }
  return false;
}

function saveSettings(obj) {
  const sh = sheet_(SHEET_SET, ['key', 'value']);
  const cur = getSettings_();
  Object.keys(SET_DEFAULT).forEach(function (k) { if (obj && obj[k] !== undefined) cur[k] = obj[k]; });
  const rows = Object.keys(SET_DEFAULT).map(function (k) { return [k, String(cur[k])]; });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
  return getSettings_();
}

function saveRule(rule) {
  if (!rule || !rule.match) return readRows_(sheet_(SHEET_RULES, ['match', 'type', 'category']));
  const sh = sheet_(SHEET_RULES, ['match', 'type', 'category']);
  const rows = readRows_(sh);
  const key = String(rule.match).trim().toUpperCase();
  const idx = rows.findIndex(function (r) { return String(r.match).toUpperCase() === key; });
  const row = [key, rule.type === 'inc' ? 'inc' : 'exp', String(rule.category || '')];
  if (idx >= 0) sh.getRange(idx + 2, 1, 1, 3).setValues([row]);
  else sh.appendRow(row);
  return readRows_(sh);
}


/* ---------- Apple Shortcuts: bank notification → transaction ----------
 * notif(text, save)
 *   text: the notification text (from a screenshot read by iOS, or an SMS)
 *   save: false → only read it and return a question for the pop-up; true → save it
 * The parser leans on what iOS reads reliably (digits, + / −, LAK/THB/USD/CNY, Latin letters),
 * because iOS cannot read Lao script.
 */
const NOTIF_CUR = { LAK: 'LAK', KIP: 'LAK', THB: 'THB', BAHT: 'THB', USD: 'USD', CNY: 'CNY', RMB: 'CNY' };
const NOTIF_SYM = { LAK: '₭', THB: '฿', USD: '$', CNY: '¥' };
const NOTIF_NAME = { LAK: 'ກີບ', THB: 'ບາດ', USD: 'ໂດລາ', CNY: 'ຢວນ' };
const NOTIF_WORDS = [
  ['fuel', ['ນ້ຳມັນ', 'PETROL', 'FUEL', 'PTT', 'GAS STATION']], ['power', ['ໄຟຟ້າ', 'ELECTRICITE', 'ELECTRIC', 'EDL']],
  ['water', ['ນ້ຳປະປາ', 'NAM PAPA', 'NAMPAPA', 'WATER']], ['garbage', ['ຂີ້ເຫຍື້ອ', 'GARBAGE', 'WASTE']],
  ['internet', ['INTERNET', 'FIBER', 'FTTH', 'WIFI']], ['ai_sub', ['ANTHROPIC', 'CLAUDE', 'OPENAI', 'CHATGPT', 'GEMINI', 'MIDJOURNEY', 'PERPLEXITY', 'CURSOR']],
  ['subs', ['NETFLIX', 'SPOTIFY', 'YOUTUBE', 'ICLOUD', 'APPLE.COM', 'CANVA', 'SUBSCRIPTION']], ['topup', ['TOPUP', 'TOP UP', 'TOP-UP', 'UNITEL', 'LAOTEL', 'ETL', 'BEST TELECOM']],
  ['coffee', ['CAFE', 'COFFEE', 'AMAZON', 'ກາເຟ']], ['market', ['MARKET', 'MART', 'ຕະຫຼາດ']], ['shipping', ['EXPRESS', 'LOGISTIC', 'ANOUSITH', 'MIXAY', 'HAL ', 'DELIVERY']],
  ['health', ['PHARMACY', 'CLINIC', 'HOSPITAL']], ['online', ['SHOPEE', 'LAZADA', 'TIKTOK', 'TAOBAO', 'ALIBABA', 'TEMU']],
  ['salary', ['SALARY', 'PAYROLL', 'ເງິນເດືອນ']], ['interest', ['INTEREST', 'ດອກເບ້ຍ']]
];
const NOTIF_OUT_WORDS = /(ຊຳລະ|ຊໍາລະ|ຖອນ|ໂອນອອກ|ຈ່າຍ|ชำระ|ซำละ|ชำละ|ถอน|โอนออก|จ่าย|DEBIT|PAID|PAYMENT|WITHDRAW|TRANSFER OUT|PURCHASE)/i;
const NOTIF_IN_WORDS = /(ຮັບເງິນ|ເງິນເຂົ້າ|ໂອນເຂົ້າ|ฮับเงิน|รับเงิน|เงินเข้า|โอนเข้า|CREDIT(?!\s*CARD)|RECEIVED|DEPOSIT|TRANSFER IN)/i;
const NOTIF_BAL = /(BAL|BALANCE|AVAIL|ຍອດເຫຼືອ|ຍອດຄົງເຫຼືອ|ຄົງເຫຼືອ|คงเหลือ|ยอดเงิน|余额)\s*[:：]?\s*$/i;

function notifNum_(s) {
  const t = String(s).replace(/\s/g, '');
  let m = t.match(/^(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d{1,2}))?$/);          // 290,000.00
  if (m) return parseFloat(m[1].replace(/,/g, '') + '.' + (m[2] || '0'));
  m = t.match(/^(\d{1,3}(?:\.\d{3})+)(?:,(\d{1,2}))?$/);                   // 290.000,00
  if (m) return parseFloat(m[1].replace(/\./g, '') + '.' + (m[2] || '0'));
  return 0;
}

/* finds every "−290,000.00 LAK" / "LAK 290,000" in the text */
function notifParse_(text, nowMs) {
  const raw = String(text || '').replace(/\r/g, '').replace(/[‐‑‒–—−﹣－]/g, '-');
  const lines = raw.split('\n').map(function (l) { return l.replace(/\s+/g, ' ').trim(); }).filter(String);
  const all = lines.join('\n');
  const tz = Session.getScriptTimeZone();
  const NUM = '(\\d{1,3}(?:[,.]\\d{3})+(?:[.,]\\d{1,2})?|\\d+(?:[.,]\\d{1,2})?)';
  const CODE = '(LAK|KIP|THB|BAHT|USD|CNY|RMB)';
  const reAfter = new RegExp('([+-]?)\\s*' + NUM + '\\s*' + CODE + '\\b', 'gi');
  const reBefore = new RegExp('\\b' + CODE + '\\s*([+-]?)\\s*' + NUM, 'gi');
  const hits = [];
  lines.forEach(function (l, li) {
    let m;
    reAfter.lastIndex = 0;
    while ((m = reAfter.exec(l))) hits.push({ li: li, at: m.index, sign: m[1], amount: notifNum_(m[2]), cur: NOTIF_CUR[m[3].toUpperCase()], pre: l.slice(0, m.index) });
    reBefore.lastIndex = 0;
    while ((m = reBefore.exec(l))) {
      const dupe = hits.some(function (h) { return h.li === li && Math.abs(h.at - m.index) < m[0].length + 2; });
      if (!dupe) hits.push({ li: li, at: m.index, sign: m[2], amount: notifNum_(m[3]), cur: NOTIF_CUR[m[1].toUpperCase()], pre: l.slice(0, m.index) });
    }
  });
  const FEE = /(ຄ່າທຳນຽມ|ຄ່າທໍານຽມ|ค่าธรรมเนียม|FEE|CHARGE)\s*[:：]?\s*$/i;
  const sorted = hits.filter(function (h) { return h.amount > 0 && !NOTIF_BAL.test(h.pre) && !FEE.test(h.pre) && !(h.li > 0 && NOTIF_BAL.test(lines[h.li - 1]) && !h.pre.trim()); })
    .sort(function (a, b) { return a.li - b.li || a.at - b.at; });
  // one transaction per notification: a second, unsigned figure right under an amount is a fee or similar
  const tx = [];
  sorted.forEach(function (h) { const last = tx[tx.length - 1]; if (last && h.li - last.li <= 2 && !h.sign) return; tx.push(h); });
  const items = [];
  tx.forEach(function (h, i) {
    const next = tx[i + 1] ? tx[i + 1].li : lines.length;
    const prevEnd = i > 0 ? tx[i - 1].li + 1 : 0;
    const before = lines.slice(Math.max(prevEnd, h.li - 3), h.li + 1).join('\n');
    const after = lines.slice(h.li, Math.min(next, h.li + 6)).join('\n');
    let type = '', why = '';
    if (h.sign === '-') { type = 'exp'; why = 'ມີເຄື່ອງໝາຍ −'; }
    else if (h.sign === '+') { type = 'inc'; why = 'ມີເຄື່ອງໝາຍ +'; }
    else if (NOTIF_IN_WORDS.test(before)) { type = 'inc'; why = 'ຄຳວ່າ ຮັບເງິນ'; }
    else if (NOTIF_OUT_WORDS.test(before)) { type = 'exp'; why = 'ຄຳວ່າ ຊຳລະ / ຈ່າຍ'; }
    else { type = 'exp'; why = 'ບໍ່ພົບເຄື່ອງໝາຍ — ຖືວ່າເງິນອອກ'; }
    // reference & who: "FQR26342XN3C0318*MANITH TH..."
    let ref = '', who = '', note = '';
    const dm = after.match(/\b([A-Z]{2,5}\d[A-Z0-9]{7,})\s*[*\/|]\s*([^\n]+)/) || after.match(/\b([A-Z]{2,5}\d[A-Z0-9]{7,})\b([^\n]*)/);
    if (dm) {
      ref = dm[1];
      who = String(dm[2] || '').replace(/(\.\.\.|…)+\s*$/, '').replace(/^[\s*:|\/-]+|[\s*:|\/-]+$/g, '').trim();
    }
    if (!who) {
      const tm = after.match(/(?:to|from|ໄປຫາ|ຈາກ|ถึง|จาก)\s*[:：]?\s*([A-Z][A-Z .'&-]{3,})/i);
      if (tm) who = tm[1].trim();
    }
    if (who && /[^\x00-\x7F]/.test(who) && !/[A-Z]{3}/.test(who)) { note = who; who = ''; }
    // when: a date/time in the text, or "11 นาทีที่แล้ว", or now
    let when = null;
    const ctx = lines.slice(Math.max(prevEnd, h.li - 3), Math.min(next, h.li + 6)).join('\n');
    let dm2 = ctx.match(/(\d{1,2})[\/.-](\d{1,2})[\/.-](20\d{2})[ ,T]*(\d{1,2}):(\d{2})/) ;
    if (dm2) when = new Date(+dm2[3], +dm2[2] - 1, +dm2[1], +dm2[4], +dm2[5]);
    if (!when) { dm2 = ctx.match(/(20\d{2})[\/.-](\d{1,2})[\/.-](\d{1,2})[ ,T]*(\d{1,2}):(\d{2})/); if (dm2) when = new Date(+dm2[1], +dm2[2] - 1, +dm2[3], +dm2[4], +dm2[5]); }
    if (!when) {
      const rm = ctx.match(/(\d{1,3})\s*(นาที|ນາທີ|min|m\b)/i), hm = ctx.match(/(\d{1,2})\s*(ชั่วโมง|ชม|ຊົ່ວໂມງ|hour|hr|h\b)/i);
      if (rm) when = new Date(nowMs - Number(rm[1]) * 60000);
      else if (hm) when = new Date(nowMs - Number(hm[1]) * 3600000);
    }
    if (!when || isNaN(when.getTime()) || when.getTime() > nowMs + 3600000) when = new Date(nowMs);
    items.push({
      li: h.li, type: type, why: why, amount: h.amount, currency: h.cur, ref: ref, counterparty: who.slice(0, 120), note: note,
      date: Utilities.formatDate(when, tz, 'yyyy-MM-dd'), time: Utilities.formatDate(when, tz, 'HH:mm'), whenMs: when.getTime()
    });
  });
  // the same notification read twice (two screenshots, banner + centre) → keep one
  const seen = {};
  return items.filter(function (it) {
    const k = it.ref ? 'r:' + it.ref : 'a:' + [it.type, it.amount, it.currency, it.counterparty].join('|');
    if (seen[k]) return false; seen[k] = true; return true;
  });
}

function notifCat_(it, rows, rules) {
  const ids = it.type === 'inc' ? INC_CATS : EXP_CATS, fallback = it.type === 'inc' ? 'other_inc' : 'other';
  const hay = (it.counterparty + ' ' + it.note + ' ' + it.ref).toUpperCase();
  const who = it.counterparty.toUpperCase();
  const rule = (rules || []).filter(function (r) { return r.match && hay.indexOf(String(r.match).toUpperCase()) >= 0 && (r.type === 'inc' ? 'inc' : 'exp') === it.type && ids[r.category]; })[0];
  if (rule) return rule.category;
  if (who) {
    const cnt = {}; let best = '';
    rows.forEach(function (r) {
      const cat = catToId_(r.category);
      if ((r.type === 'inc' ? 'inc' : 'exp') === it.type && String(r.counterparty || '').toUpperCase().trim() === who && cat !== fallback && ids[cat]) {
        cnt[cat] = (cnt[cat] || 0) + 1; if (!best || cnt[cat] > cnt[best]) best = cat;
      }
    });
    if (best) return best;
  }
  for (let i = 0; i < NOTIF_WORDS.length; i++) {
    const w = NOTIF_WORDS[i];
    if (ids[w[0]] && w[1].some(function (k) { return hay.indexOf(k.toUpperCase()) >= 0; })) return w[0];
  }
  return fallback;
}

function notifFmt_(n, cur) {
  const dec = cur === 'LAK' ? 0 : 2;
  const s = Number(n).toFixed(dec).split('.');
  const out = s[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (dec && s[1] !== '00' ? '.' + s[1] : '');
  return out + ' ' + NOTIF_NAME[cur];
}

function notif(text, save) {
  save = save === true || save === 1 || /^(1|true|yes|save|ບັນທຶກ)$/i.test(String(save || '').trim());
  const nowMs = Date.now();
  const found = notifParse_(text, nowMs);
  if (!found.length) {
    return { found: false, count: 0, items: [], ask: 'ບໍ່ພົບລາຍການເງິນໃນໜ້າຈໍນີ້\n(ໃຫ້ເປີດແຈ້ງເຕືອນຂອງທະນາຄານໃຫ້ເຫັນຈຳນວນເງິນ ແລ້ວລອງໃໝ່)', msg: 'ບໍ່ໄດ້ບັນທຶກ: ບໍ່ພົບຈຳນວນເງິນ' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = txSheet_();
    const rows = readRows_(sh);
    const rules = readRows_(sheet_(SHEET_RULES, ['match', 'type', 'category']));
    const refs = {};
    rows.forEach(function (r) { if (r.ref) refs[String(r.ref).toUpperCase()] = true; });
    const isDup = function (it) {
      if (it.ref) return !!refs[it.ref.toUpperCase()];
      return rows.some(function (r) {
        if (r.source !== 'notif' || Number(r.amount) !== it.amount || r.currency !== it.currency || r.type !== it.type) return false;
        const t = new Date(r.created_at).getTime();
        return Math.abs(t - nowMs) < 20 * 60000;
      });
    };
    const fresh = [], dups = [];
    found.forEach(function (it) { it.category = notifCat_(it, rows, rules); (isDup(it) ? dups : fresh).push(it); });
    const line = function (it) {
      return (it.type === 'exp' ? '−' : '+') + notifFmt_(it.amount, it.currency) + ' · ' + catToLao_(it.category) +
        (it.counterparty ? '\n   ' + it.counterparty : '') + '\n   ' + it.time + (it.ref ? ' · ' + it.ref : '');
    };
    if (!fresh.length) {
      return { found: false, count: 0, items: [], dups: dups.length, ask: 'ລາຍການນີ້ບັນທຶກໄວ້ແລ້ວ ✓\n' + dups.map(line).join('\n'), msg: 'ບໍ່ໄດ້ບັນທຶກຊ້ຳ: ລາຍການນີ້ມີແລ້ວ' };
    }
    const nExp = fresh.filter(function (x) { return x.type === 'exp'; }).length, nInc = fresh.length - nExp;
    const head = fresh.length === 1 ? (nExp ? 'ບັນທຶກລາຍຈ່າຍນີ້ບໍ່?' : 'ບັນທຶກລາຍຮັບນີ້ບໍ່?') : 'ບັນທຶກ ' + fresh.length + ' ລາຍການນີ້ບໍ່?';
    const ask = head + '\n' + fresh.map(line).join('\n') + (dups.length ? '\n(ຂ້າມ ' + dups.length + ' ລາຍການທີ່ບັນທຶກແລ້ວ)' : '');
    if (!save) return { found: true, count: fresh.length, items: fresh, dups: dups.length, ask: ask, msg: '' };
    const settings = getSettings_();
    const saved = fresh.map(function (it) {
      return cleanTx_({ type: it.type, category: it.category, amount: it.amount, currency: it.currency, date: it.date, time: it.time, note: it.note, ref: it.ref, counterparty: it.counterparty, source: 'notif' }, settings);
    });
    sh.getRange(sh.getLastRow() + 1, 1, saved.length, TX_HEAD.length).setValues(saved.map(toRow_));
    const msg = '✓ ບັນທຶກແລ້ວ ' + (saved.length > 1 ? saved.length + ' ລາຍການ: ' : '') +
      fresh.map(function (it) { return (it.type === 'exp' ? '−' : '+') + notifFmt_(it.amount, it.currency) + ' · ' + catToLao_(it.category); }).join(', ');
    return { found: true, count: saved.length, saved: saved, dups: dups.length, ask: ask, msg: msg };
  } finally { lock.releaseLock(); }
}

/* ---------- Gemini ---------- */
function gemini_(parts, asJson) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('ຍັງບໍ່ໄດ້ຕັ້ງ GEMINI_API_KEY ໃນ Script Properties');
  const models = [props.getProperty('GEMINI_MODEL'), 'gemini-flash-latest', 'gemini-2.5-flash'].filter(function (m) { return !!m; });
  const body = {
    contents: [{ role: 'user', parts: parts }],
    generationConfig: asJson ? { responseMimeType: 'application/json', temperature: 0.1 } : { temperature: 0.4 }
  };
  let lastErr = '';
  for (let i = 0; i < models.length; i++) {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent';
    const res = UrlFetchApp.fetch(url, {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key },
      payload: JSON.stringify(body), muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    let data = {};
    try { data = JSON.parse(res.getContentText()); } catch (e) { }
    if (code === 200) {
      const c = data.candidates && data.candidates[0];
      return c && c.content && c.content.parts ? c.content.parts.map(function (p) { return p.text || ''; }).join('') : '';
    }
    lastErr = (data.error && data.error.message) || ('Gemini error ' + code);
    if (code !== 404 && code !== 400) break; // ລອງໂມເດວຖັດໄປສະເພາະເມື່ອຊື່ໂມເດວໃຊ້ບໍ່ໄດ້
  }
  throw new Error(lastErr);
}

function parseJson_(text) {
  const t = String(text || '').replace(/^```(?:json)?/i, '').replace(/```$/, '').trim();
  return JSON.parse(t);
}

function readSlip(b64, mime, ownerName) {
  const expList = Object.keys(EXP_CATS).map(function (k) { return k + ' = ' + EXP_CATS[k]; }).join('; ');
  const incList = Object.keys(INC_CATS).map(function (k) { return k + ' = ' + INC_CATS[k]; }).join('; ');
  const prompt = [
    'You read one screenshot of a Lao/Thai bank transfer slip or card payment notice. The app user owns the account.',
    ownerName ? ('The account owner name is: ' + ownerName + '.') : '',
    'Return ONLY a JSON object with these keys:',
    'amount (number, no commas), currency (LAK, THB, USD or CNY; ₭/kip/ກີບ=LAK, ฿/บาท/ບາດ=THB, $=USD, ¥/元/RMB=CNY),',
    'amount_color ("red", "green" or "other": the color of the main amount text),',
    'direction ("out" if the owner paid/sent money, "in" if the owner received money, "unknown"),',
    'date ("YYYY-MM-DD"), time ("HH:mm"), counterparty (the merchant or other person, NOT the owner),',
    'memo (description/purpose text exactly as written), ref (reference, transaction or approval number),',
    'suggested_type ("exp" or "inc": red amount means exp, green means inc; if color is other, use direction),',
    'suggested_category (exactly one id. For exp choose from: ' + expList + '. For inc choose from: ' + incList + '),',
    'reason_lo (one short sentence in Lao: what this payment looks like, then ask the user which category it is).',
    'Use "" for anything not visible and 0 if no amount.'
  ].join('\n');
  const text = gemini_([{ text: prompt }, { inline_data: { mime_type: mime || 'image/jpeg', data: b64 } }], true);
  const o = parseJson_(text);
  o.amount = Math.abs(Number(String(o.amount || 0).replace(/,/g, ''))) || 0;
  if (CURRENCIES.indexOf(o.currency) < 0) o.currency = 'LAK';
  o.suggested_type = o.suggested_type === 'inc' ? 'inc' : 'exp';
  const cats = o.suggested_type === 'inc' ? INC_CATS : EXP_CATS;
  if (!cats[o.suggested_category]) o.suggested_category = o.suggested_type === 'inc' ? 'other_inc' : 'other';
  return o;
}

function aiReport(summary, question) {
  const prompt = [
    'ເຈົ້າເປັນຜູ້ຊ່ວຍການເງິນສ່ວນຕົວ ຕອບເປັນພາສາລາວທີ່ອ່ານງ່າຍ ສັ້ນ ກະທັດຮັດ.',
    'ໃຊ້ສະເພາະຕົວເລກທີ່ມີໃນຂໍ້ມູນ ຫ້າມແຕ່ງຕົວເລກຂຶ້ນເອງ. ຈຳນວນເງິນເປັນກີບ (₭). ລາຍການ "ເງິນຜ່ານມື" ບໍ່ນັບເປັນລາຍຮັບ.',
    'ຂໍ້ມູນ (JSON): ' + JSON.stringify(summary),
    question
      ? ('ຄຳຖາມຂອງຜູ້ໃຊ້: ' + String(question).slice(0, 500) + '\nຕອບຄຳຖາມນີ້ໂດຍກົງ ບໍ່ເກີນ 6 ແຖວ.')
      : 'ຂຽນລາຍງານປະຈຳເດືອນ ມີ 4 ຫົວຂໍ້: ສະຫຼຸບ, ບັນຫາທີ່ພົບ (ໝວດທີ່ໃຊ້ຫຼາຍ ຫຼື ເພີ່ມຂຶ້ນຈາກເດືອນກ່ອນ), ສິ່ງທີ່ເຮັດໄດ້ດີ, ຄຳແນະນຳ 3 ຂໍ້ທີ່ເຮັດໄດ້ຈິງ. ໃຊ້ **ຕົວໜາ** ສຳລັບຫົວຂໍ້ ແລະ "- " ສຳລັບລາຍການ.'
  ].join('\n');
  return gemini_([{ text: prompt }], false);
}

/* ---------- ໃຊ້ຄັ້ງທຳອິດ: ກົດ Run ຟັງຊັນນີ້ເພື່ອສ້າງແຜ່ນງານ ---------- */
function setup() {
  txSheet_();
  sheet_(SHEET_RULES, ['match', 'type', 'category']);
  saveSettings({});
  return 'OK';
}
