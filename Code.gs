/**
 * Money Discipline Tracker: Apps Script backend for SK's phone app.
 * Paste this whole file into Extensions > Apps Script of the "Money Discipline Tracker" sheet.
 *
 * First time:
 *   1. Run setupApp once (approve access). The Execution log shows your APP KEY.
 *   2. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *   3. Paste the /exec URL and the app key into the phone app.
 * Voice with Gemini (optional): Project Settings (gear) > Script Properties > Add property
 *   GEMINI_KEY = your Gemini API key (the free one from aistudio.google.com; never turn on billing).
 *   Optional GEMINI_MODEL to force a model. Run testGemini once to check it works.
 * After code changes: Deploy > Manage deployments > pencil on the active one > Version: New version.
 * (A brand new deployment gives a new URL, which the phone app would not know.)
 */
const CODE_VERSION = '1.8.0';

const S = {
  tx: 'Transactions', budget: 'Budget', loans: 'Loans', card: 'Credit Card',
  assets: 'Assets & Net Worth', log: 'Net Worth Log', settings: 'Settings', dash: 'Dashboard', goals: 'Goals'
};
const TX_COLS = 8;          // A Date, B Type, C Category, D Amount, E Mode, F Note, G Entry ID, H Logged at
const TX_FOR = 11;          // K Counts for month (yyyy-mm, optional): an EMI paid early for next month, salary for next month
const ym_ = v => v instanceof Date ? Utilities.formatDate(v, tz_(), 'yyyy-MM') : (/^\d{4}-\d{2}$/.test(String(v || '').trim()) ? String(v).trim() : '');
const FIRST = 5;            // first data row on Budget, Loans, Credit Card and Assets
const TX_MONTHS_SENT = 4;   // months of entries sent to the phone (older months arrive as totals)

/* ======================= setup ======================= */
function setupApp() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('APP_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 24); p.setProperty('APP_KEY', k); }
  const n = backfillIds();
  ensureTriggers_();
  Logger.log('APP KEY: ' + k);
  Logger.log('Code version ' + CODE_VERSION + ' · IDs added to ' + n + ' old rows · monthly snapshot trigger on');
}
/** Gives every Transactions row an Entry ID, so the app can edit and delete it. Safe to run any time. */
function backfillIds() {
  const sh = sheet_(S.tx), last = lastRow_(sh);
  if (last < 2) return 0;
  const rg = sh.getRange(2, 1, last - 1, 7), v = rg.getValues();
  let n = 0;
  const ids = v.map(r => { if (r[0] !== '' && !r[6]) { n++; return ['t' + uid_()]; } return [r[6]]; });
  if (n) sh.getRange(2, 7, ids.length, 1).setValues(ids);
  return n;
}
function ensureTriggers_() {
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'autoSnapshot'))
    ScriptApp.newTrigger('autoSnapshot').timeBased().onMonthDay(1).atHour(7).create();
}
/** Runs on the 1st of each month: saves net worth for the month that just ended. */
function autoSnapshot() {
  const d = new Date(); d.setDate(0);
  withLock_(() => snapshot_(Utilities.formatDate(d, tz_(), 'yyyy-MM')));
}
/** Run from the editor to see what the app receives. */
function testAll() { Logger.log(JSON.stringify(data_()).slice(0, 4000)); }

/* ======================= web API ======================= */
function doGet() { return out_({ ok: true, app: 'money', version: CODE_VERSION, note: 'POST JSON with your key to use the API' }); }

function doPost(e) {
  let b = {};
  try { b = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return out_({ ok: false, error: 'Bad JSON' }); }
  const key = PropertiesService.getScriptProperties().getProperty('APP_KEY');
  if (!key || b.key !== key) return out_({ ok: false, error: 'Wrong app key. Check it in ⚙︎ (run setupApp to see it).' });
  try {
    switch (b.action) {
      case 'ping': return out_({ ok: true, version: CODE_VERSION });
      case 'all': withLock_(backfillIds); return out_(Object.assign({ ok: true }, data_()));
      case 'batch': {
        const results = withLock_(() => (backfillIds(), (b.ops || []).map(op => {
          try { return { id: op.id, ok: true, res: apply_(op) }; }
          catch (err) { return { id: op.id, ok: false, error: String(err.message || err) }; }
        })));
        SpreadsheetApp.flush();
        return out_(Object.assign({ ok: true, results: results }, data_()));
      }
      case 'voice': return out_(Object.assign({ ok: true }, voice_(b)));
      case 'add': { // one-step logging, e.g. from an iOS Shortcut: {key, action:'add', amount, category, mode?, type?, note?, date?}
        const op = { action: 'addTxn', cid: 't' + uid_(), date: b.date, type: b.type || 'Expense', category: b.category, amount: b.amount, mode: b.mode || 'UPI', note: b.note || 'Shortcut' };
        withLock_(() => apply_(op));
        SpreadsheetApp.flush();
        return out_({ ok: true, message: shortcutMsg_(op) });
      }
      default: {
        if (!b.action) throw new Error('No action');
        const res = withLock_(() => apply_(b));
        SpreadsheetApp.flush();
        return out_({ ok: true, res: res });
      }
    }
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
}

/* ======================= operations ======================= */
function apply_(op) {
  switch (op.action) {
    case 'addTxn': return addTxn_(op);
    case 'editTxn': return editTxn_(op);
    case 'deleteTxn': return deleteTxn_(op);
    case 'setAsset': return setAsset_(op);
    case 'setBudget': return setBudget_(op);
    case 'delBudget': return delBudget_(op);
    case 'delAsset': return delAsset_(op);
    case 'setLoan': return setLoan_(op);
    case 'delLoan': return delLoan_(op);
    case 'setCard': return setCard_(op);
    case 'delCard': return delCard_(op);
    case 'addList': if (op.list !== 'income' || !op.value) throw new Error('Unknown list'); listAdd_('H', String(op.value)); return { added: op.value };
    case 'setSetting': return setSetting_(op);
    case 'snapshot': return snapshot_(op.month || Utilities.formatDate(new Date(), tz_(), 'yyyy-MM'));
    default: throw new Error('Unknown action ' + op.action);
  }
}
function addTxn_(op) {
  const sh = sheet_(S.tx);
  if (!op.cid) throw new Error('Missing entry id');
  if (findRow_(sh, 7, 2, op.cid)) return { dup: true };          // already saved: the phone retried
  const amt = Number(op.amount);
  if (!(amt > 0)) throw new Error('Amount must be more than 0');
  const types = list_('D');
  if (types.indexOf(op.type) < 0) throw new Error('Unknown type ' + op.type);
  if (!op.category) throw new Error('Pick a category');
  const r = lastRow_(sh) + 1;
  if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);
  const at = op.at ? new Date(op.at) : null;   // when it was logged on the phone (voice or tap), even if it synced later
  sh.getRange(r, 1, 1, TX_COLS).setValues([[serial_(op.date), op.type, op.category, round2_(amt), op.mode || '', op.note || '', op.cid, at && !isNaN(at) ? at : new Date()]]);
  if (ym_(op.forM)) sh.getRange(r, TX_FOR).setValue("'" + ym_(op.forM));
  return { row: r };
}
function editTxn_(op) {
  const sh = sheet_(S.tx), r = findRow_(sh, 7, 2, op.cid);
  if (!r) throw new Error('Entry not found in the sheet (it may have been deleted there)');
  const f = op.fields || {}, cur = sh.getRange(r, 1, 1, 6).getValues()[0];
  if (f.date) cur[0] = serial_(f.date);
  if (f.type) cur[1] = f.type;
  if (f.category) cur[2] = f.category;
  if (f.amount != null) { if (!(Number(f.amount) > 0)) throw new Error('Amount must be more than 0'); cur[3] = round2_(f.amount); }
  if (f.mode != null) cur[4] = f.mode;
  if (f.note != null) cur[5] = f.note;
  sh.getRange(r, 1, 1, 6).setValues([cur]);
  if (f.forM != null) sh.getRange(r, TX_FOR).setValue(ym_(f.forM) ? "'" + ym_(f.forM) : '');
  return { row: r };
}
function deleteTxn_(op) {
  const sh = sheet_(S.tx), r = findRow_(sh, 7, 2, op.cid);
  if (r) sh.deleteRow(r);
  return { deleted: !!r };
}
function setAsset_(op) {
  const sh = sheet_(S.assets);
  let r = findRow_(sh, 1, FIRST, op.name);
  if (op.rename && op.rename !== op.name) {
    const r2 = findRow_(sh, 1, FIRST, op.rename);
    if (r && r2) throw new Error(op.rename + ' is already in your accounts');
    if (r) { sh.getRange(r, 1).setValue(op.rename); renameIn_(4, 'Savings', op.name, op.rename); listRename_('J', op.name, op.rename); }
    else r = r2;
    op.name = op.rename;
  }
  if (!r) { r = Math.max(lastRowIn_(sh, 1, FIRST) + 1, FIRST); sh.getRange(r, 1, 1, 2).setValues([[op.name, op.type || 'Other']]); }
  if (op.type != null) sh.getRange(r, 2).setValue(op.type);
  if (op.note != null) sh.getRange(r, 5).setValue(op.note);
  if (op.value != null && op.value !== '') sh.getRange(r, 3, 1, 2).setValues([[round2_(op.value), serial_(op.date)]]);
  return { row: r };
}
/* Assets share rows with the summary block (G:H), so rows are never deleted here: the list in A:E moves up instead */
function delAsset_(op) {
  const sh = sheet_(S.assets), r = findRow_(sh, 1, FIRST, op.name);
  if (!r) return { gone: true };
  const last = lastRowIn_(sh, 1, FIRST);
  if (last > r) sh.getRange(r, 1, last - r, 5).setValues(sh.getRange(r + 1, 1, last - r, 5).getValues());
  sh.getRange(last, 1, 1, 5).clearContent();
  listRemove_('J', op.name);
  return { deleted: r };
}
function setBudget_(op) {
  const sh = sheet_(S.budget);
  let r = findRow_(sh, 1, FIRST, op.cat);
  if (op.rename && op.rename !== op.cat) {
    const r2 = findRow_(sh, 1, FIRST, op.rename);
    if (r && r2) throw new Error(op.rename + ' is already a category');
    if (r) { sh.getRange(r, 1).setValue(op.rename); renameIn_(3, 'Expense', op.cat, op.rename); }
    else r = r2;                                   // already renamed (the phone retried)
    op.cat = op.rename;
  }
  if (!r) {
    r = Math.max(lastRowIn_(sh, 1, FIRST) + 1, FIRST);
    sh.getRange(FIRST, 4, 1, 4).copyTo(sh.getRange(r, 4, 1, 4));   // Spent, Left, % used, Status formulas
    sh.getRange(r, 1).setValue(op.cat);
  }
  if (op.limit != null) sh.getRange(r, 3).setValue(round2_(op.limit));
  if (op.kind) sh.getRange(r, 2).setValue(op.kind);
  return { row: r };
}
/* remove a category from the budget; past entries keep its name */
function delBudget_(op) {
  const sh = sheet_(S.budget), r = findRow_(sh, 1, FIRST, op.cat);
  if (!r) return { gone: true };
  if (lastRowIn_(sh, 1, FIRST) <= FIRST) sh.getRange(r, 1, 1, 3).clearContent();   // keep the formulas of the last row
  else sh.deleteRow(r);
  return { deleted: r };
}
function setLoan_(op) {
  const sh = sheet_(S.loans);
  let r = findRow_(sh, 1, FIRST, op.name);
  if (op.rename && op.rename !== op.name) {
    const r2 = findRow_(sh, 1, FIRST, op.rename);
    if (r && r2) throw new Error(op.rename + ' is already a loan');
    if (r) { sh.getRange(r, 1).setValue(op.rename); renameIn_(3, 'EMI', op.name, op.rename); }
    else r = r2;
    op.name = op.rename;
  }
  if (!r) {
    r = Math.max(lastRowIn_(sh, 1, FIRST) + 1, FIRST);
    sh.getRange(FIRST, 8, 1, 5).copyTo(sh.getRange(r, 8, 1, 5));   // paid, left, outstanding, this month, last EMI month
    sh.getRange(r, 1).setValue(op.name);
  }
  const f = op.fields || {}, col = { purpose: 2, principal: 3, rate: 4, emi: 5, day: 6, leftStart: 7, first: 13, type: 14 };
  Object.keys(col).forEach(k => { if (f[k] !== undefined && f[k] !== null) sh.getRange(r, col[k]).setValue(f[k] === '' ? '' : k === 'purpose' || k === 'type' ? f[k] : k === 'first' ? "'" + ym_(f[k]) : Number(f[k])); });
  return { row: r };
}
function delLoan_(op) { return delRow_(S.loans, op.name, 7); }
function setCard_(op) {
  const sh = sheet_(S.card);
  let r = findRow_(sh, 1, FIRST, op.name);
  if (op.rename && op.rename !== op.name) {
    const r2 = findRow_(sh, 1, FIRST, op.rename);
    if (r && r2) throw new Error(op.rename + ' is already a card');
    if (r) {   /* the card's name is also its payment method: move spends, bill payments and the method list with it */
      sh.getRange(r, 1).setValue(op.rename); renameIn_(3, 'Card Payment', op.name, op.rename); renameIn_(5, 'Expense', op.name, op.rename); listRename_('F', op.name, op.rename);
    } else r = r2;
    op.name = op.rename;
  }
  if (!r) {
    r = Math.max(lastRowIn_(sh, 1, FIRST) + 1, FIRST);
    sh.getRange(FIRST, 6, 1, 6).copyTo(sh.getRange(r, 6, 1, 6));
    sh.getRange(r, 1).setValue(op.name);
    listAdd_('F', op.name);                         // so it can be picked as "Paid with"
  }
  const f = op.fields || {}, col = { limit: 2, stmtDay: 3, dueDay: 4, opening: 5 };
  Object.keys(col).forEach(k => { if (f[k] !== undefined && f[k] !== null) sh.getRange(r, col[k]).setValue(f[k] === '' ? '' : Number(f[k])); });
  return { row: r };
}
function delCard_(op) { const res = delRow_(S.card, op.name, 5); listRemove_('F', op.name); return res; }
/* delete a row; the last row is only cleared so its formulas stay for the next one */
function delRow_(tab, name, inputCols) {
  const sh = sheet_(tab), r = findRow_(sh, 1, FIRST, name);
  if (!r) return { gone: true };
  if (lastRowIn_(sh, 1, FIRST) <= FIRST) sh.getRange(r, 1, 1, inputCols).clearContent(); else sh.deleteRow(r);
  return { deleted: r };
}
/* rename a category (col 3) or payment method (col 5) in past entries of one type */
function renameIn_(col, type, from, to) {
  const sh = sheet_(S.tx), n = lastRow_(sh); if (n < 2) return 0;
  const types = sh.getRange(2, 2, n - 1, 1).getValues(), rg = sh.getRange(2, col, n - 1, 1), v = rg.getValues(); let c = 0;
  v.forEach((x, i) => { if (types[i][0] === type && String(x[0]) === from) { x[0] = to; c++; } });
  if (c) rg.setValues(v);
  return c;
}
/* the dropdown lists on Settings (rows 6-30) */
function listVals_(col) { return sheet_(S.settings).getRange(col + '6:' + col + '30').getValues().map(r => String(r[0])); }
function listWrite_(col, vals) { const v = vals.filter(Boolean).slice(0, 25); while (v.length < 25) v.push(''); sheet_(S.settings).getRange(col + '6:' + col + '30').setValues(v.map(x => [x])); }
function listRename_(col, from, to) { const v = listVals_(col), i = v.indexOf(from); if (i >= 0 && v.indexOf(to) < 0) { v[i] = to; listWrite_(col, v); } }
function listAdd_(col, x) { const v = listVals_(col); if (v.indexOf(x) < 0) { v.push(x); listWrite_(col, v.filter(Boolean)); } }
function listRemove_(col, x) { const v = listVals_(col); if (v.indexOf(x) >= 0) listWrite_(col, v.filter(y => y !== x)); }
/** Salary and targets, edited from the app. Rows match the Settings tab (B6:B14). */
const SETTING_ROWS = { income: 6, start: 7, savingsTarget: 8, wantsCap: 9, maxUtil: 10, maxEmi: 11, efMonths: 12, logTarget: 13, warn: 14 };
function setSetting_(op) {
  const r = SETTING_ROWS[op.key]; if (!r) throw new Error('Unknown setting ' + op.key);
  const v = op.key === 'start' ? serial_(op.value) : Number(op.value);
  if (op.key !== 'start' && !(v >= 0)) throw new Error('Enter a number');
  sheet_(S.settings).getRange(r, 2).setValue(v);
  return { key: op.key };
}
function snapshot_(month) {
  SpreadsheetApp.flush();
  const a = sheet_(S.assets).getRange('H5:H8').getValues().map(x => Number(x[0]) || 0);
  const sh = sheet_(S.log);
  let r = findRow_(sh, 1, 2, month);
  if (!r) r = lastRowIn_(sh, 1, 2) + 1;
  sh.getRange(r, 1, 1, 6).setValues([["'" + month, a[0], a[1], a[2], a[3], new Date()]]);
  return { month: month, netWorth: a[3] };
}

/* ======================= what the phone receives ======================= */
function data_() {
  const zone = tz_(), now = new Date();
  const fd = d => (d instanceof Date) ? Utilities.formatDate(d, zone, 'yyyy-MM-dd') : (d ? String(d) : '');
  const num = x => (x === '' || x === null || isNaN(Number(x))) ? null : Number(x);

  const st = sheet_(S.settings).getRange('B6:B14').getValues().map(r => r[0]);
  const settings = { income: num(st[0]) || 0, start: fd(st[1]), savingsTarget: num(st[2]) || 0, wantsCap: num(st[3]) || 0, maxUtil: num(st[4]) || 0,
    maxEmi: num(st[5]) || 0, efMonths: num(st[6]) || 0, logTarget: num(st[7]) || 0, warn: num(st[8]) || 0.8 };
  const lists = { types: list_('D'), modes: list_('F'), income: list_('H'), savings: list_('J') };

  const budget = rows_(S.budget, 3).map(r => ({ cat: String(r[0]), kind: r[1] === 'Need' ? 'Need' : 'Want', limit: num(r[2]) || 0 }));
  const loans = rows_(S.loans, 14).map(r => ({ name: String(r[0]), purpose: r[1], principal: num(r[2]), rate: num(r[3]), emi: num(r[4]) || 0, day: num(r[5]),
    leftStart: num(r[6]) || 0, paid: num(r[7]) || 0, left: num(r[8]) || 0, outstanding: num(r[9]) || 0, thisMonth: r[10], lastMonth: r[11], first: ym_(r[12]), type: String(r[13] || '') }));
  const cards = rows_(S.card, 11).map(r => ({ name: String(r[0]), limit: num(r[1]), stmtDay: num(r[2]), dueDay: num(r[3]), opening: num(r[4]),
    spent: num(r[5]) || 0, paid: num(r[6]) || 0, outstanding: num(r[7]) || 0 }));
  const assets = rows_(S.assets, 6).map(r => ({ name: String(r[0]), type: r[1], value: num(r[2]), updated: fd(r[3]), note: r[4], added: num(r[5]) || 0 }));

  const lsh = sheet_(S.log), ll = lastRowIn_(lsh, 1, 2);
  const log = ll >= 2 ? lsh.getRange(2, 1, ll - 1, 5).getValues().filter(r => r[0] !== '').map(r => ({
    month: (r[0] instanceof Date) ? Utilities.formatDate(r[0], zone, 'yyyy-MM') : String(r[0]), assets: num(r[1]) || 0, loans: num(r[2]) || 0, card: num(r[3]) || 0, nw: num(r[4]) || 0 })) : [];

  const tsh = sheet_(S.tx), tl = lastRow_(tsh);
  const cut = new Date(now.getFullYear(), now.getMonth() - (TX_MONTHS_SENT - 1), 1);
  const cutKey = Utilities.formatDate(cut, zone, 'yyyy-MM-dd');
  const txns = [], months = {};
  if (tl >= 2) tsh.getRange(2, 1, tl - 1, TX_FOR).getValues().forEach(r => {
    if (r[0] === '' || !r[6]) return;
    const d = fd(r[0]), forM = ym_(r[TX_FOR - 1]), m = forM || d.slice(0, 7), a = Number(r[3]) || 0;
    const t = months[m] || (months[m] = { Income: 0, Expense: 0, EMI: 0, 'Card Payment': 0, Savings: 0, n: 0 });
    t[r[1]] = (t[r[1]] || 0) + a; t.n++;
    if (d >= cutKey || m >= cutKey.slice(0, 7)) txns.push({ id: String(r[6]), date: d, type: r[1], cat: String(r[2]), amt: a, mode: r[4], note: r[5], at: r[7] instanceof Date ? Utilities.formatDate(r[7], zone, 'HH:mm') : '', forM: forM });
  });

  return { version: CODE_VERSION, today: fd(now), sheetUrl: SpreadsheetApp.getActive().getUrl(), settings, lists, budget, loans, cards, assets, log, txns, months, since: cutKey };
}

/* ======================= voice with Gemini =======================
   The phone records a short WAV; Gemini hears it and fills one entry using this sheet's own
   categories, loans, cards and payment methods. The key stays here in Script Properties. */
const GEMINI_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-flash-lite-latest', 'gemini-2.5-flash-lite'];
function voice_(b) {
  const props = PropertiesService.getScriptProperties(), key = props.getProperty('GEMINI_KEY');
  if (!key) throw new Error('NO_GEMINI_KEY: add GEMINI_KEY in Apps Script > Project Settings > Script Properties');
  if (!b.audio && !b.text) throw new Error('Nothing to understand');
  const zone = tz_(), today = /^\d{4}-\d{2}-\d{2}$/.test(b.today || '') ? b.today : Utilities.formatDate(new Date(), zone, 'yyyy-MM-dd');
  const num = x => Number(x) || 0;
  const lists = {
    Expense: rows_(S.budget, 2).map(r => String(r[0]) + ' (' + r[1] + ')'),
    Income: list_('H'), Savings: list_('J'),
    EMI: rows_(S.loans, 9).filter(r => num(r[8]) > 0).map(r => String(r[0]) + ' (EMI ' + num(r[4]) + ')'),
    'Card Payment': rows_(S.card, 1).map(r => String(r[0]))
  };
  const modes = list_('F');
  const prompt = [
    'You turn a short spoken note about money into entries for an Indian personal finance tracker.',
    'ONE ENTRY PER AMOUNT: if several amounts are said ("520 for miscellaneous and 280 for breakfast"), return one entry for each, in the order said.',
    'Never add amounts together and never move an amount to another item. Copy each amount exactly as spoken.',
    'Only one entry if they name several things but one total ("Swiggy and Zomato 500" = one entry of 500).',
    'A date or payment method said once for the whole note ("yesterday", "on card") applies to every entry unless one says otherwise.',
    'Today is ' + today + ' (India time). Amounts are Indian rupees. The speaker uses Indian English and may mix in Indian-language words.',
    'type: Expense = spending; Income = money received (salary, bonus, refund, cashback, interest); Savings = money put into savings or investments;',
    'EMI = a loan instalment; Card Payment = paying the credit card bill (not new spending).',
    'amount: a number in rupees ("1.5k" = 1500, "two thousand five hundred" = 2500, "1 lakh" = 100000). If no amount is said: for EMI use that loan\'s EMI, otherwise 0.',
    'category: copy exactly one name from the list for the chosen type (without the part in brackets), or "" if none clearly fits. Map shops and apps sensibly',
    '(Swiggy/Zomato/restaurant -> food; petrol/Uber/Ola -> transport; DMart/BigBasket/milk -> groceries; Jio/Airtel/electricity -> bills).',
    'mode: exactly one of ' + JSON.stringify(modes) + ' if they said how they paid ("card" = Credit Card, GPay/PhonePe/Paytm = UPI), else "".',
    'Never use Credit Card for Income, EMI or Card Payment, and never Cash for EMI or Card Payment.',
    'date: YYYY-MM-DD. Today unless they say otherwise ("yesterday", a weekday, a date). Never after today.',
    'note: 1 to 4 words naming the shop or item (e.g. "Swiggy dinner"), or "".',
    'transcript: exactly what was said, once, for the whole note.',
    'Lists by type: ' + JSON.stringify(lists)
  ].join('\n');
  const parts = [{ text: prompt }];
  if (b.audio) parts.push({ inline_data: { mime_type: b.mime || 'audio/wav', data: b.audio } });
  else parts.push({ text: 'What was said: ' + String(b.text).slice(0, 300) });
  const item = { type: 'OBJECT', properties: {
    type: { type: 'STRING', enum: ['Expense', 'Income', 'Savings', 'EMI', 'Card Payment'] },
    amount: { type: 'NUMBER' }, category: { type: 'STRING' }, mode: { type: 'STRING' }, date: { type: 'STRING' }, note: { type: 'STRING' } },
    required: ['type', 'amount', 'category', 'mode', 'date', 'note'] };
  const schema = { type: 'OBJECT', properties: { transcript: { type: 'STRING' }, entries: { type: 'ARRAY', items: item, minItems: 1, maxItems: 10 } },
    required: ['transcript', 'entries'] };
  const body = JSON.stringify({ contents: [{ role: 'user', parts: parts }], generationConfig: { temperature: 0, responseMimeType: 'application/json', responseSchema: schema } });
  const forced = props.getProperty('GEMINI_MODEL'), models = forced ? [forced].concat(GEMINI_MODELS) : GEMINI_MODELS;
  const t0 = Date.now(); let lastErr = '';
  for (const m of models) {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent', {
      method: 'post', contentType: 'application/json', payload: body, muteHttpExceptions: true, headers: { 'x-goog-api-key': key } });
    const code = res.getResponseCode(), txt = res.getContentText();
    if (code === 404 || (code === 400 && /not found|not supported/i.test(txt))) { lastErr = m + ' unavailable'; continue; }
    if (code === 429) throw new Error('Gemini\'s free limit is used up for now. Try again in a minute.');
    if (code === 400 && /API key/i.test(txt)) throw new Error('The GEMINI_KEY in Script Properties is not valid.');
    if (code !== 200) { lastErr = 'Gemini error ' + code; continue; }
    const j = JSON.parse(txt), p = (((j.candidates || [])[0] || {}).content || {}).parts || [];
    const out = JSON.parse((p.find(x => x.text) || {}).text || '{}');
    const entries = (out.entries || []).slice(0, 10).map(e => ({ type: e.type, amount: e.amount, category: e.category, mode: e.mode, date: e.date, note: e.note }));
    return { transcript: out.transcript || '', entries: entries, entry: entries[0] || {},   // entry: for app versions before 2.8
      model: m, secs: Math.round((Date.now() - t0) / 100) / 10 };
  }
  throw new Error('Gemini did not answer (' + lastErr + ')');
}
/** Run from the editor after adding GEMINI_KEY: shows what Gemini makes of a sentence. */
function testGemini() {
  Logger.log(JSON.stringify(voice_({ text: 'spent 320 on swiggy using card yesterday' })));
  Logger.log(JSON.stringify(voice_({ text: '520 for miscellaneous and 280 for breakfast' })));
}

/* ======================= helpers ======================= */
function shortcutMsg_(op) {
  SpreadsheetApp.flush();
  const b = rows_(S.budget, 5).find(r => String(r[0]) === op.category);
  return 'Logged ₹' + Number(op.amount).toLocaleString('en-IN') + ' to ' + op.category + (b ? '. ₹' + Math.round(Number(b[4]) || 0).toLocaleString('en-IN') + ' left there this month.' : '.');
}
function sheet_(n) { const s = SpreadsheetApp.getActive().getSheetByName(n); if (!s) throw new Error('Tab "' + n + '" is missing'); return s; }
function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'Asia/Kolkata'; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function round2_(x) { return Math.round(Number(x) * 100) / 100; }
function withLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(30000); try { return fn(); } finally { l.releaseLock(); } }
/** yyyy-mm-dd -> sheet date serial, so no time zone can shift the day. Blank = today. */
function serial_(s) {
  let y, m, d;
  const mt = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (mt) { y = +mt[1]; m = +mt[2]; d = +mt[3]; }
  else { const t = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd').split('-'); y = +t[0]; m = +t[1]; d = +t[2]; }
  return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;
}
/** last row with something in column A (array formulas in other columns don't count) */
function lastRow_(sh) { return lastRowIn_(sh, 1, 1); }
function lastRowIn_(sh, col, from) {
  const n = sh.getLastRow(); if (n < from) return from - 1;
  const v = sh.getRange(from, col, n - from + 1, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][0] !== '' && v[i][0] !== null) return from + i;
  return from - 1;
}
function findRow_(sh, col, from, val) {
  const n = lastRowIn_(sh, col, from); if (n < from) return 0;
  const v = sh.getRange(from, col, n - from + 1, 1).getValues(), s = String(val);
  for (let i = 0; i < v.length; i++) {
    const c = v[i][0] instanceof Date ? Utilities.formatDate(v[i][0], tz_(), 'yyyy-MM') : String(v[i][0]);
    if (c === s) return from + i;
  }
  return 0;
}
function rows_(name, width) {
  const sh = sheet_(name), n = lastRowIn_(sh, 1, FIRST);
  if (n < FIRST) return [];
  return sh.getRange(FIRST, 1, n - FIRST + 1, width).getValues().filter(r => r[0] !== '');
}
function list_(col) {
  const v = sheet_(S.settings).getRange(col + '6:' + col + '30').getValues();
  return v.map(r => String(r[0]).trim()).filter(Boolean);
}
