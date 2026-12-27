const VERSION = 15; // must match Index.html
// Only needed if this script was NOT opened from inside your Google Sheet.
const SHEET_ID = 'PASTE_YOUR_ID_HERE';
let BOOK, ZONE, CACHE = null;
const ss = () => BOOK || (BOOK = SpreadsheetApp.getActive() || SpreadsheetApp.openById(SHEET_ID));
const zone = () => ZONE || (ZONE = ss().getSpreadsheetTimeZone());
const sheet = n => ss().getSheetByName(n);
const read = n => sheet(n).getDataRange().getValues().map((v, i) => ({row: i + 1, v})).slice(1).filter(r => r.v[0] !== '');
const rows = n => !CACHE ? read(n) : CACHE[n] || (CACHE[n] = read(n));
const fmt = (d, f) => Utilities.formatDate(d, zone(), f);
const ym = d => d instanceof Date ? fmt(d, 'yyyy-MM') : String(d);
const safe = s => String(s || '').trim().replace(/^=/, "'=");
const months = () => [...new Set(rows('Budget').map(r => ym(r.v[0])))].sort();

function doGet() {
  setup(); // creates any missing tabs on first visit
  return HtmlService.createHtmlOutputFromFile('Index').setTitle(settings().title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function getData(month) {
  SpreadsheetApp.flush();
  CACHE = {};
  try { return build(month); } finally { CACHE = null; }
}
function build(month) {
  const all = months(), now = fmt(new Date(), 'yyyy-MM');
  month = month || (all.includes(now) || !all.length ? now : all[all.length - 1]);
  const iv = investments(), ms = [...new Set(iv.map(x => x.m))].filter(m => m <= month).sort();
  const total = m => iv.filter(x => x.m === m).reduce((a, x) => a + x.amount, 0);
  const from = ms[ms.length - 1];
  return {settings: settings(), ...options(), version: VERSION, month, months: [...new Set([...all, month])].sort(), invFrom: from, inv: iv.filter(x => x.m === from),
    history: ms.slice(-6).map(m => [m, total(m)]),
    recap: recap([...all.filter(m => m <= month)].slice(-6)),
    items: rows('Budget').filter(r => ym(r.v[0]) === month)
      .map(r => ({row: r.row, type: String(r.v[1]), name: String(r.v[2]), pic: String(r.v[3]), planned: +r.v[4], usual: +r.v[5] || 0})),
    tx: rows('Transactions').filter(r => r.v[0] instanceof Date && ym(r.v[0]) === month).sort((a, b) => b.v[0] - a.v[0] || b.row - a.row)
      .map(r => ({row: r.row, iso: fmt(r.v[0], 'yyyy-MM-dd'), date: fmt(r.v[0], 'd MMM'), type: String(r.v[1]), cat: String(r.v[2]), amount: Number(r.v[3]) || 0, pic: String(r.v[4]), note: String(r.v[5] || '')}))};
}
let OP = null;
function locked(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try {
    const cache = OP && CacheService.getUserCache();
    if (cache && cache.get(OP.id)) return getData(OP.month);
    const result = fn();
    SpreadsheetApp.flush();
    if (cache) cache.put(OP.id, '1', 21600);
    return result;
  } finally { l.releaseLock(); }
}
function applyChange(op) {
  const changes = {addEntry, editEntry, deleteEntry, saveItem, setSkip, deleteItem, saveInvestment, deleteInvestment};
  OP = op;
  return changes[op.fn](...op.args);
}
function addEntry(e) {
  return locked(() => {
    const date = Utilities.parseDate(e.date + ' 12:00', ss().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
    sheet('Transactions').appendRow([date, e.type, e.cat, Number(e.amount), e.pic, safe(e.note)]);
    return getData(e.date.slice(0, 7));
  });
}
// Finds an entry by its contents, so it still works if rows have moved
function findEntry(t) {
  const list = rows('Transactions').filter(r => r.v[0] instanceof Date && fmt(r.v[0], 'yyyy-MM-dd') === t.iso &&
    String(r.v[1]) === String(t.type) && String(r.v[2]) === String(t.cat) && Number(r.v[3]) === Number(t.amount) && String(r.v[4]) === String(t.pic));
  const hit = list.find(r => r.row === t.row) || list[0];
  return hit ? hit.row : 0;
}
function deleteEntry(t, month) {
  return locked(() => {
    const row = findEntry(t), sh = sheet('Transactions');
    if (row) {
      // Sheets refuses to delete the last unfrozen row, so empty it instead
      try { sh.deleteRow(row); } catch (err) { sh.getRange(row, 1, 1, 6).clearContent(); }
    }
    return getData(month);
  });
}
function saveItem(i) {
  return locked(() => {
    const sh = sheet('Budget'), row = i.row || sh.getLastRow() + 1;
    if (i.row && String(sh.getRange(row, 3).getValue()) !== String(i.old)) throw new Error('The sheet changed. Reopen the app.');
    sh.getRange(row, 1).setNumberFormat('@');
    const planned = Number(i.planned) || 0, usual = !planned && i.row ? sh.getRange(row, 6).getValue() : '';
    sh.getRange(row, 1, 1, 6).setValues([[i.month, i.type, safe(i.name), i.pic, planned, usual]]);
    if (i.meta) saveOptions(safe(i.name), i.meta);
    if (i.row && String(i.old) !== i.name.trim())
      rows('Transactions').filter(r => r.v[0] instanceof Date && ym(r.v[0]) === i.month && r.v[1] === i.type && String(r.v[2]) === String(i.old))
        .forEach(r => sheet('Transactions').getRange(r.row, 3).setValue(safe(i.name)));
    return getData(i.month);
  });
}
function newMonth() {
  return locked(() => {
    const last = months().pop();
    if (!last) return getData();
    const [y, m] = last.split('-').map(Number);
    const next = m === 12 ? (y + 1) + '-01' : y + '-' + String(m + 1).padStart(2, '0');
    const copy = rows('Budget').filter(r => ym(r.v[0]) === last).map(r => [next, r.v[1], r.v[2], r.v[3], +r.v[5] || r.v[4]]);
    const sh = sheet('Budget'), start = sh.getLastRow() + 1;
    sh.getRange(start, 1, copy.length, 1).setNumberFormat('@');
    sh.getRange(start, 1, copy.length, 5).setValues(copy);
    return getData(next);
  });
}
const investments = () => rows('Investments').map(r => ({row: r.row, m: ym(r.v[0]), name: String(r.v[1]), amount: +r.v[2] || 0}));
function addRow(month, name, amount) {
  const sh = sheet('Investments'), row = sh.getLastRow() + 1;
  sh.getRange(row, 1).setNumberFormat('@');
  sh.getRange(row, 1, 1, 3).setValues([[month, name, amount]]);
}
function saveInvestment(i) {
  return locked(() => {
    let iv = investments();
    if (!iv.some(x => x.m === i.month)) {
      const from = iv.map(x => x.m).filter(m => m < i.month).sort().pop();
      iv.filter(x => x.m === from).forEach(x => addRow(i.month, x.name, x.amount));
      SpreadsheetApp.flush();
      iv = investments();
    }
    const hit = iv.find(x => x.m === i.month && x.name === i.old);
    if (hit) sheet('Investments').getRange(hit.row, 2, 1, 2).setValues([[safe(i.name), Number(i.amount) || 0]]);
    else addRow(i.month, safe(i.name), Number(i.amount) || 0);
    return getData(i.month);
  });
}
function deleteItem(i) {
  return locked(() => {
    const sh = sheet('Budget'), v = sh.getRange(i.row, 1, 1, 3).getValues()[0];
    if (ym(v[0]) !== i.month || String(v[2]) !== String(i.old)) throw new Error('The sheet changed. Reopen the app.');
    sh.deleteRow(i.row);
    return getData(i.month);
  });
}
function deleteInvestment(i) {
  return locked(() => {
    let iv = investments();
    const from = iv.map(x => x.m).filter(m => m <= i.month).sort().pop();
    const list = iv.filter(x => x.m === from);
    if (list.length < 2) throw new Error('This is your only account. Set its balance to 0 instead.');
    if (from !== i.month) {
      list.filter(x => x.name !== i.old).forEach(x => addRow(i.month, x.name, x.amount));
    } else {
      const hit = list.find(x => x.name === i.old);
      if (hit) sheet('Investments').deleteRow(hit.row);
    }
    return getData(i.month);
  });
}
function setSkip(i) {
  return locked(() => {
    const sh = sheet('Budget'), v = sh.getRange(i.row, 1, 1, 6).getValues()[0];
    if (ym(v[0]) !== i.month || String(v[2]) !== String(i.old)) throw new Error('The sheet changed. Reopen the app.');
    sh.getRange(1, 6).setValue('Usual (skipped)');
    const pair = i.skip ? [0, +v[4] || +v[5] || 0] : [+v[5] || 0, ''];
    sh.getRange(i.row, 5, 1, 2).setValues([pair]);
    return getData(i.month);
  });
}
function editEntry(t, e) {
  return locked(() => {
    const sh = sheet('Transactions'), row = findEntry(t);
    if (!row) throw new Error('The sheet changed. Reopen the app.');
    const date = Utilities.parseDate(e.date + ' 12:00', ss().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
    sh.getRange(row, 1, 1, 6).setValues([[date, e.type, e.cat, Number(e.amount), e.pic, safe(e.note)]]);
    return getData(e.date.slice(0, 7));
  });
}
function recap(list) {
  const budget = rows('Budget'), tx = rows('Transactions').filter(r => r.v[0] instanceof Date);
  return list.map(m => [m,
    tx.filter(r => r.v[1] === 'Expense' && ym(r.v[0]) === m).reduce((a, r) => a + (+r.v[3] || 0), 0),
    budget.filter(r => r.v[1] === 'Expense' && ym(r.v[0]) === m).reduce((a, r) => a + (+r.v[4] || 0), 0),
    tx.filter(r => r.v[1] === 'Income' && ym(r.v[0]) === m).reduce((a, r) => a + (+r.v[3] || 0), 0)]);
}
function options() {
  const meta = {};
  if (sheet('Items')) rows('Items').forEach(({v}) => meta[v[0]] = {icon: String(v[1])});
  return {meta};
}
function saveOptions(name, m) {
  let sh = sheet('Items');
  if (!sh) { sh = ss().insertSheet('Items'); sh.getRange(1, 1, 1, 2).setValues([['Item', 'Icon']]); }
  const hit = rows('Items').find(r => String(r.v[0]) === name);
  sh.getRange(hit ? hit.row : sh.getLastRow() + 1, 1, 1, 2).setValues([[name, m.icon]]);
}

const DEFAULTS = {title: 'Family Budget', members: 'Person 1, Person 2', currency: '$', locale: 'en-US', color: '#e2b48f', bg: '#153a37', font: 'classic'};
function settings() {
  const s = {...DEFAULTS};
  const sh = sheet('Settings');
  if (!sh) throw new Error('Run the setup function first.');
  sh.getDataRange().getValues().slice(1).forEach(([k, v]) => { if (k in s && v !== '') s[k] = String(v); });
  return s;
}
function saveSettings(s, month) {
  return locked(() => {
    sheet('Settings').getRange(2, 1, Object.keys(DEFAULTS).length, 2)
      .setValues(Object.keys(DEFAULTS).map(k => [k, safe(s[k]) || DEFAULTS[k]]));
    return getData(month);
  });
}
// Run once from the Apps Script editor. It only creates tabs that are missing.
function setup() {
  const month = Utilities.formatDate(new Date(), zone(), 'yyyy-MM');
  const make = (name, head, data, textColumn) => {
    if (sheet(name)) return;
    const sh = ss().insertSheet(name);
    if (textColumn) sh.getRange('A:A').setNumberFormat('@');
    const all = [head, ...data];
    sh.getRange(1, 1, all.length, head.length).setValues(all);
    sh.setFrozenRows(1);
  };
  make('Budget', ['Month', 'Type', 'Item', 'PIC', 'Planned', 'Usual (skipped)'],
    [['Income', 'Salary'], ['Expense', 'Food'], ['Expense', 'Transport'], ['Expense', 'Rent'], ['Expense', 'Saving & Investment']]
      .map(([type, name]) => [month, type, name, '', 0, '']), true);
  make('Transactions', ['Date', 'Type', 'Category', 'Amount', 'PIC', 'Note'], []);
  make('Investments', ['Month', 'Account', 'Amount'], [], true);
  make('Settings', ['Setting', 'Value'], Object.entries(DEFAULTS));
}
