const VERSION = 24; // must match Index.html
// Only needed if this script was NOT opened from inside your Google Sheet.
const SHEET_ID = 'PASTE_YOUR_ID_HERE';
let BOOK, ZONE, CACHE = null;
const ss = () => BOOK || (BOOK = SpreadsheetApp.getActive() || SpreadsheetApp.openById(SHEET_ID));
const zone = () => ZONE || (ZONE = ss().getSpreadsheetTimeZone());
const sheet = n => ss().getSheetByName(n);
const read = n => sheet(n).getDataRange().getValues().map((v, i) => ({row: i + 1, v})).slice(1).filter(r => r.v[0] !== '');
const rows = n => !CACHE ? read(n) : CACHE[n] || (CACHE[n] = read(n));
const fmt = (d, f) => Utilities.formatDate(d, zone(), f);
const MONTHS = new Map();
const ym = d => {
  if (!(d instanceof Date)) return String(d);
  const t = d.getTime();
  if (!MONTHS.has(t)) MONTHS.set(t, fmt(d, 'yyyy-MM'));
  return MONTHS.get(t);
};
const safe = s => String(s || '').trim().replace(/^=/, "'=");
const months = () => [...new Set(rows('Budget').map(r => ym(r.v[0])))].sort();

function doGet() {
  setup(); // creates any missing tabs on first visit
  const theme = JSON.stringify(settings()).replace(/</g, '\\u003c');
  const page = HtmlService.createHtmlOutputFromFile('Index').getContent().replace('/*THEME*/null', () => theme);
  return HtmlService.createHtmlOutput(page).setTitle(settings().title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function getData(month) {
  SpreadsheetApp.flush();
  CACHE = {};
  try { return build(month); } finally { CACHE = null; }
}
// every record gets a permanent ID (same columns as v23), written only when one is missing
function ensureIds() {
  [['Budget', 7], ['Transactions', 7], ['Investments', 8]].forEach(([name, col]) => {
    const list = rows(name), missing = list.filter(r => !r.v[col - 1]);
    if (!missing.length) return;
    const sh = sheet(name);
    sh.getRange(1, col).setValue('ID');
    missing.forEach(r => { const id = Utilities.getUuid(); sh.getRange(r.row, col).setValue(id); r.v[col - 1] = id; });
  });
}
function build(month) {
  ensureIds();
  const all = months(), now = fmt(new Date(), 'yyyy-MM');
  month = month || all[all.length - 1] || now;
  const iv = investments(), ms = [...new Set(iv.map(x => x.m))].filter(m => m <= month).sort();
  const total = m => iv.filter(x => x.m === m).reduce((a, x) => a + x.amount, 0);
  const from = ms[ms.length - 1];
  return {settings: settings(), ...options(), version: VERSION, month, months: [...new Set([...all, month])].sort(), invFrom: from, inv: iv.filter(x => x.m === from),
    history: ms.slice(-6).map(m => [m, total(m)]),
    recap: recap([...all.filter(m => m <= month)].slice(-6)),
    items: rows('Budget').filter(r => ym(r.v[0]) === month)
      .map(r => ({id: String(r.v[6] || ''), row: r.row, type: String(r.v[1]), name: String(r.v[2]), pic: String(r.v[3]), planned: +r.v[4], usual: +r.v[5] || 0})),
    tx: rows('Transactions').filter(r => r.v[0] instanceof Date && ym(r.v[0]) === month).sort((a, b) => b.v[0] - a.v[0] || b.row - a.row)
      .map(r => ({id: String(r.v[6] || ''), row: r.row, iso: fmt(r.v[0], 'yyyy-MM-dd'), date: fmt(r.v[0], 'd MMM'), type: String(r.v[1]), cat: String(r.v[2]), amount: Number(r.v[3]) || 0, pic: String(r.v[4]), note: String(r.v[5] || '')}))};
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
  if (!op || !Object.prototype.hasOwnProperty.call(changes, op.fn) || !Array.isArray(op.args)) throw new Error('Invalid change');
  validateChange_(op);
  OP = op;
  return changes[op.fn](...op.args);
}
function addEntry(e) {
  return locked(() => {
    // the record's ID is the change's ID, so a retry can never add it twice
    if (OP && rows('Transactions').some(r => r.v[6] === OP.id)) return getData(e.date.slice(0, 7));
    const date = Utilities.parseDate(e.date + ' 12:00', ss().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
    sheet('Transactions').appendRow([date, e.type, e.cat, Number(e.amount), e.pic, safe(e.note), OP ? OP.id : Utilities.getUuid()]);
    return getData(e.date.slice(0, 7));
  });
}
// Finds an entry by its contents, so it still works if rows have moved
function findEntry(t) {
  const same = v => v[0] instanceof Date && fmt(v[0], 'yyyy-MM-dd') === t.iso && String(v[1]) === String(t.type) &&
    String(v[2]) === String(t.cat) && Number(v[3]) === Number(t.amount) && String(v[4]) === String(t.pic) && String(v[5] || '') === String(t.note || '');
  if (!t.id) { const old = rows('Transactions').find(r => same(r.v)); return old ? old.row : 0; }
  const hit = rows('Transactions').find(r => String(r.v[6]) === t.id);
  if (!hit) return 0;
  if (!same(hit.v)) throw new Error('This entry was changed on another device. Reopen it and try again.');
  return hit.row;
}
function budgetRow(i) {
  const hit = rows('Budget').find(r => i.id ? String(r.v[6]) === i.id : r.row === i.row);
  const now = hit && [String(hit.v[1]), String(hit.v[2]), String(hit.v[3]), +hit.v[4], +hit.v[5] || 0];
  if (!hit || ym(hit.v[0]) !== i.month || String(hit.v[2]) !== String(i.old) || (i.before && i.before.some((v, k) => String(v) !== String(now[k]))))
    throw new Error('This budget item was changed on another device. Reopen it and try again.');
  return hit.row;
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
    const sh = sheet('Budget');
    if (!i.row && OP && rows('Budget').some(r => r.v[6] === OP.id)) return getData(i.month);
    const row = i.row ? budgetRow(i) : sh.getLastRow() + 1;
    if (i.row && String(sh.getRange(row, 3).getValue()) !== String(i.old)) throw new Error('The sheet changed. Reopen the app.');
    sh.getRange(row, 1).setNumberFormat('@');
    const planned = Number(i.planned) || 0, usual = !planned && i.row ? sh.getRange(row, 6).getValue() : '';
    sh.getRange(row, 1, 1, 6).setValues([[i.month, i.type, safe(i.name), i.pic, planned, usual]]);
    if (!i.row) sh.getRange(row, 7).setValue(OP ? OP.id : Utilities.getUuid());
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
    sh.getRange(start, 7, copy.length, 1).setValues(copy.map(() => [Utilities.getUuid()]));
    return getData(next);
  });
}
const investments = () => rows('Investments').map(r => ({id: String(r.v[7] || ''), row: r.row, m: ym(r.v[0]), name: String(r.v[1]), amount: +r.v[2] || 0,
  type: String(r.v[3] || ''), symbol: String(r.v[4] || ''), units: +r.v[5] || 0, cost: +r.v[6] || 0}));
function addRow(month, x) {
  const sh = sheet('Investments'), row = sh.getLastRow() + 1;
  sh.getRange(row, 1).setNumberFormat('@');
  sh.getRange(1, 7).setValue('Amount paid');
  sh.getRange(row, 1, 1, 8).setValues([[month, x.name, x.amount, x.type || '', x.symbol || '', x.units || '', x.cost || '', x.id || Utilities.getUuid()]]);
}
// copies the latest earlier balances into this month, once
function carry(month) {
  const iv = investments();
  if (iv.some(x => x.m === month)) return;
  const from = iv.map(x => x.m).filter(m => m < month).sort().pop();
  iv.filter(x => x.m === from).forEach(x => addRow(month, x));
  SpreadsheetApp.flush();
}
function saveInvestment(i) {
  return locked(() => {
    carry(i.month);
    const hit = investments().find(x => x.m === i.month && (i.id ? x.id === i.id : x.name === i.old));
    if (i.id && !hit) throw new Error('This account was changed on another device. Reopen it and try again.');
    const x = {name: safe(i.name), amount: Number(i.amount) || 0, type: i.type || '', symbol: safe(i.symbol).toUpperCase(), units: Number(i.units) || 0, cost: Number(i.cost) || 0};
    if (investments().some(v => v.m === i.month && v.name === x.name && (!hit || v.row !== hit.row))) throw new Error('You already have an account with this name.');
    if (!hit) addRow(i.month, x);
    else {
      sheet('Investments').getRange(1, 7).setValue('Amount paid');
      sheet('Investments').getRange(hit.row, 2, 1, 6).setValues([[x.name, x.amount, x.type, x.symbol, x.units || '', x.cost || '']]);
    }
    return getData(i.month);
  });
}
function deleteItem(i) {
  return locked(() => {
    sheet('Budget').deleteRow(budgetRow(i));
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
      list.filter(x => i.id ? x.id !== i.id : x.name !== i.old).forEach(x => addRow(i.month, x));
    } else {
      const hit = list.find(x => i.id ? x.id === i.id : x.name === i.old);
      if (hit) sheet('Investments').deleteRow(hit.row);
    }
    return getData(i.month);
  });
}
function setSkip(i) {
  return locked(() => {
    const sh = sheet('Budget'), row = budgetRow(i), v = sh.getRange(row, 1, 1, 6).getValues()[0];
    if (ym(v[0]) !== i.month || String(v[2]) !== String(i.old)) throw new Error('The sheet changed. Reopen the app.');
    sh.getRange(1, 6).setValue('Usual (skipped)');
    const pair = i.skip ? [0, +v[4] || +v[5] || 0] : [+v[5] || 0, ''];
    sh.getRange(row, 5, 1, 2).setValues([pair]);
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
  if (sheet('Items')) rows('Items').forEach(({v}) => meta[v[0]] = {icon: String(v[1]), due: Number(v[2]) || 0});
  return {meta};
}
function saveOptions(name, m) {
  let sh = sheet('Items');
  if (!sh) { sh = ss().insertSheet('Items'); sh.getRange(1, 1, 1, 2).setValues([['Item', 'Icon']]); }
  const hit = rows('Items').find(r => String(r.v[0]) === name);
  sh.getRange(1, 3).setValue('Due day');
  sh.getRange(hit ? hit.row : sh.getLastRow() + 1, 1, 1, 3).setValues([[name, m.icon, m.due || '']]);
}

const DEFAULTS = {title: 'Family Budget', members: 'Person 1, Person 2', currency: '$', locale: 'en-US', color: '#e2b48f', bg: 'auto', font: 'classic'};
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
// ---- live prices: stocks, crypto and currencies from Google Finance, gold from gold-api.com
const CODES = {Rp: 'IDR', '$': 'USD', '€': 'EUR', '£': 'GBP', '¥': 'JPY', '₹': 'INR', RM: 'MYR', 'S$': 'SGD', A$: 'AUD'};
function currencyCode() {
  const c = typeof settings === 'function' ? settings().currency : 'Rp';
  return CODES[c] || (/^[A-Z]{3}$/.test(c) ? c : 'IDR');
}
// Google Finance only works as a sheet formula, so each price gets one cell in the Prices tab
function cellPrice(key, formula) {
  let sh = sheet('Prices');
  if (!sh) { sh = ss().insertSheet('Prices'); sh.getRange(1, 1, 1, 2).setValues([['Symbol', 'Price']]); }
  let hit = rows('Prices').find(r => r.v[0] === key);
  const row = hit ? hit.row : sh.getLastRow() + 1;
  if (!hit) sh.getRange(row, 1, 1, 2).setValues([[key, formula]]);
  for (let n = 0; n < 4; n++) {
    SpreadsheetApp.flush();
    const v = sh.getRange(row, 2).getValue();
    if (typeof v === 'number' && v > 0) return v;
    Utilities.sleep(1000);
  }
  return 0;
}
function fx(from, to) {
  return from === to ? 1 : cellPrice(from + to, '=GOOGLEFINANCE("CURRENCY:' + from + to + '")');
}
function goldGram(code) {
  const cache = CacheService.getScriptCache();
  let usd = +cache.get('XAU');
  if (!usd) {
    usd = +JSON.parse(UrlFetchApp.fetch('https://api.gold-api.com/price/XAU').getContentText()).price;
    if (usd > 0) cache.put('XAU', String(usd), 600);
  }
  return usd / 31.1034768 * fx('USD', code);
}
// Indonesian mutual funds: daily NAV from the community dataset github.com/risan/reksadana-id
let FUNDS;
function funds() {
  if (!FUNDS) {
    const csv = Utilities.parseCsv(UrlFetchApp.fetch('https://raw.githubusercontent.com/risan/reksadana-id/main/data/bibit/funds.csv').getContentText());
    const col = n => csv[0].indexOf(n);
    FUNDS = csv.slice(1).map(r => ({code: r[col('symbol')], name: r[col('name')], currency: r[col('currency')] || 'IDR',
      tradeable: r[col('tradeable')] === '1', date: r[col('nav_date')], nav: +r[col('nav')] || 0}));
  }
  return FUNDS;
}
function searchFunds(text) {
  const words = String(text).toLowerCase().split(/\s+/).filter(Boolean);
  return funds().filter(f => f.code.toLowerCase() === words[0] || words.every(w => f.name.toLowerCase().includes(w)))
    .sort((a, b) => b.tradeable - a.tradeable || String(b.date).localeCompare(a.date)).slice(0, 15);
}
// Deposits and bonds: amount plus simple interest after tax. Stored as "rate|tax|start date"
function withInterest(x) {
  const [rate, tax, start] = x.symbol.split('|');
  const days = Math.max(0, (new Date() - Utilities.parseDate(start, zone(), 'yyyy-MM-dd')) / 864e5);
  return x.units * (1 + (+rate / 100) * (days / 365) * (1 - (+tax || 0) / 100));
}
function unitPrice(x, code) {
  if (x.type === 'gold') return goldGram(code);
  const s = x.symbol;
  if (!/^[A-Z0-9.:_-]{1,20}$/.test(s)) return 0;
  if (x.type === 'crypto' || x.type === 'currency') return fx(s, code);
  const q = 'GOOGLEFINANCE("' + s + '"';
  return cellPrice(s + ' in ' + code, '=' + q + ')*IF(' + q + ',"currency")="' + code + '",1,GOOGLEFINANCE("CURRENCY:"&' + q + ',"currency")&"' + code + '"))');
}
// a fund's latest price, remembered for an hour so the large price file is rarely downloaded
function fund(code) {
  const cache = CacheService.getScriptCache(), hit = cache.get('F' + code);
  if (hit) return JSON.parse(hit);
  const f = funds().find(f => f.code === code);
  if (f) cache.put('F' + code, JSON.stringify(f), 3600);
  return f;
}
// Updates this month's values only, so past months stay as they were
function refreshPrices(month) {
  const now = fmt(new Date(), 'yyyy-MM');
  month = month || now;
  const failed = [], values = {}, prices = {};
  if (month === now) {
    const all = investments(), ms = all.map(x => x.m).filter(m => m <= month).sort(), from = ms[ms.length - 1];
    const list = all.filter(x => x.m === from && x.type && x.units), code = list.length ? currencyCode() : '';
    list.forEach(x => {
      let value = 0;
      try {
        if (x.type === 'deposit' || x.type === 'bond') value = withInterest(x);
        else {
          let price = 0, date = '';
          if (x.type === 'fund') {
            const f = fund(x.symbol);
            if (f) { price = f.nav * fx(f.currency, code); date = f.date; }
          } else price = unitPrice(x, code);
          value = price * x.units;
          if (price) prices[x.name] = {price, date};
        }
      } catch (e) { console.warn(x.name + ': ' + e); }
      if (value > 0) values[x.name] = {value: Math.round(value), key: x.type + x.symbol + x.units};
      else failed.push(x.name);
    });
  }
  return locked(() => {
    if (Object.keys(values).length) {
      carry(month);
      investments().filter(x => x.m === month && values[x.name] && values[x.name].key === x.type + x.symbol + x.units && values[x.name].value !== x.amount)
        .forEach(x => sheet('Investments').getRange(x.row, 3).setValue(values[x.name].value));
    }
    return {...getData(month), failed, prices, checked: fmt(new Date(), 'HH:mm')};
  });
}
function validateChange_(op) {
  const [x,y]=op.args;
  const text=(v,max=200)=>typeof v==='string' && v.length<=max && !/^\s*=/.test(v);
  const num=(v,min=0)=>v!=='' && v!==null && Number.isFinite(Number(v)) && Number(v)>=min && Number(v)<=1e15;
  const month=m=>typeof m==='string' && /^\d{4}-(0[1-9]|1[0-2])$/.test(m);
  const type=t=>['Income','Expense'].includes(t);
  const date=d=>typeof d==='string' && /^\d{4}-\d{2}-\d{2}$/.test(d) && !isNaN(Date.parse(d)) && new Date(d).toISOString().slice(0,10)===d;
  const entry=e=>e && date(e.date) && type(e.type) && text(e.cat) && e.cat.trim() && num(e.amount,0.000001) && text(e.pic) && text(e.note,2000);
  let ok=!!x && month(op.month);
  if(op.fn==='addEntry') ok=ok && entry(x);
  else if(op.fn==='editEntry') ok=ok && !!x.id && entry(y);
  else if(op.fn==='deleteEntry') ok=ok && !!x.id;
  else if(op.fn==='saveItem') ok=ok && month(x.month) && type(x.type) && text(x.name) && x.name.trim() && text(x.pic) && num(x.planned) && (!x.row||!!x.id) && (!x.meta || (text(x.meta.icon) && num(x.meta.due) && +x.meta.due<=31));
  else if(op.fn==='saveInvestment') ok=ok && month(x.month) && text(x.name) && x.name.trim() && num(x.amount) && num(x.units||0) && num(x.cost||0) && text(x.symbol||'') && ['', 'fund','deposit','bond','stock','gold','crypto','currency'].includes(x.type);
  else ok=ok && month(x.month) && !!x.id;
  if(!ok) throw new Error('Invalid financial data. Check your inputs.');
}
