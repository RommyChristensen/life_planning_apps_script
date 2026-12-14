/**
 * My Budget: Google Apps Script backend.
 *
 * Works with these tabs in the bound spreadsheet:
 *   Categories   : Group | Category | Type (Income/Saving/Expense) | Order | Active
 *   Budget       : Month (yyyy-MM, text) | Category | Planned
 *   Transactions : ID | Date | Month (yyyy-MM, text) | Category | Amount | Note | Created | Account | Limit month
 *                  (Account is "Card" for credit card purchases, blank for the BCA account.
 *                   Limit month is only used on Income rows: the month whose spending limit the
 *                   income adds to (yyyy-MM), or "none". Blank on an income row = its own month.)
 *   Pockets      : Pocket | Account (A/B) | Kind (Saving/Spending) | Categories (comma separated) |
 *                  Opening balance | Starts on | Active | Balance now (written by this script)
 *
 * Pocket moves are Transactions rows with the pocket's name in column J and the BCA reference
 * number in column K (so an email is never imported twice):
 *   - money into a savings pocket: a Saving-type category (counts as savings toward the limit)
 *   - money into a spending pocket: "Pocket Top-up" (Transfer, not counted)
 *   - money out of any pocket to the main account: "Pocket Withdrawal" (Transfer, not income and
 *     not spending; the spending itself is counted when it is paid from the main account)
 *   - "Pocket Adjustment" (Transfer, signed amount): makes a balance match BCA (interest etc.)
 *   Credit Card  : settings in A:B (Card name, Limit, Statement day, Due day, Tracking starts,
 *                  Balance owed at start, Of which already billed); the summary and bill list
 *                  below them are rewritten by this script.
 *
 *   Categories column F "Behavior" (optional): Fixed, Variable or One-off. Blank = a default from the
 *                  category name (bills are Fixed, Apartment/gifts are One-off, the rest Variable).
 *   Forecast     : settings in A:B (Main account balance, Balance as of, Salary day) for the Report screen.
 *
 * Category types: Income, Saving, Expense count toward the month's totals. Transfer (used for
 * "Credit Card Payment") moves money without being spending, so it is left out of every total.
 */

const TAB = { CAT: 'Categories', BUD: 'Budget', TX: 'Transactions', CARD: 'Credit Card', POCKET: 'Pockets', FCST: 'Forecast' };
const TYPES = ['Income', 'Saving', 'Expense', 'Transfer'];
const CARD_PAY = 'Credit Card Payment';
const CARD_ACCT = 'Card';
const TX_COLS = 11;
const POCKET_IN = 'Pocket Top-up', POCKET_OUT = 'Pocket Withdrawal', POCKET_ADJ = 'Pocket Adjustment';
const LIMIT_NONE = 'none';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('My Budget')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)   // lets the home-screen launcher show the app full screen
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('My Budget').addItem('Refresh credit card', 'refreshCard').addToUi();
}

/* ----------------------------- Read ----------------------------- */

/** Everything the app needs for one month. */
function getData(month) {
  month = month || currentMonth_();
  checkMonth_(month);
  const categories = getCategories_();
  const months = new Set([currentMonth_(), month]);

  const budget = {};
  rows_(TAB.BUD, 3).forEach(r => {
    const m = monthKey_(r[0]);
    if (!m || !r[1]) return;
    months.add(m);
    if (m === month) budget[r[1]] = (budget[r[1]] || 0) + num_(r[2]);
  });

  const tx = [];
  const txRows = rows_(TAB.TX, TX_COLS);
  const useCount = {};
  txRows.forEach((r, i) => {
    if (!r[0]) return;
    const date = dateKey_(r[1]);
    const m = monthKey_(r[2]) || date.slice(0, 7);
    const cat = String(r[3]);
    months.add(m);
    if (i >= txRows.length - 150) useCount[cat] = (useCount[cat] || 0) + 1;
    if (m === month) {
      tx.push({ id: String(r[0]), date: date, category: cat, amount: num_(r[4]), note: String(r[5] || ''),
        account: String(r[7] || '') === CARD_ACCT ? CARD_ACCT : '', limitMonth: limitMonthKey_(r[8]),
        pocket: String(r[9] || '').trim() });
    }
  });
  tx.sort((a, b) => b.date.localeCompare(a.date) || 0);

  const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  const set = cardSettings_();
  const card = set ? cardForClient_(set, computeCard_(set, txRows, today)) : null;
  const pockets = pocketsData_(categories, txRows), forecast = forecastSummary_(categories, txRows, today);
  return {
    card: card,
    limit: limitFor_(month, categories, txRows, budget),
    pockets: pockets,
    forecast: forecast,
    game: gameSummary_(categories, txRows, today, card, pockets, forecast),
    month: month,
    today: today,
    months: Array.from(months).sort(),
    categories: categories,
    budget: budget,
    tx: tx,
    recent: Object.keys(useCount).sort((a, b) => useCount[b] - useCount[a]).slice(0, 12)
  };
}

/** Planned amounts for one month, as {category: amount}. Used by "Copy last month". */
function getMonthBudget(month) {
  checkMonth_(month);
  const out = {};
  rows_(TAB.BUD, 3).forEach(r => {
    if (monthKey_(r[0]) === month && r[1]) out[r[1]] = (out[r[1]] || 0) + num_(r[2]);
  });
  return out;
}

/* ---------------------------- Transactions ---------------------------- */

function saveTransaction(t) {
  const c = validateTx_(t);
  return withLock_(() => {
    const s = sheet_(TAB.TX);
    ensureTxCols_(s);
    const month = c.date.slice(0, 7);
    let rowIdx, created = new Date(), ref = '';
    if (c.id) {
      rowIdx = findRowById_(s, c.id);
      if (rowIdx < 0) throw new Error('That transaction no longer exists.');
      created = s.getRange(rowIdx, 7).getValue() || created;
      ref = String(s.getRange(rowIdx, 11).getValue() || '');
    } else {
      c.id = Utilities.getUuid().slice(0, 8);
      rowIdx = s.getLastRow() + 1;
    }
    s.getRange(rowIdx, 1).setNumberFormat('@');
    s.getRange(rowIdx, 3).setNumberFormat('@');
    s.getRange(rowIdx, 9).setNumberFormat('@');
    s.getRange(rowIdx, 11).setNumberFormat('@');
    s.getRange(rowIdx, 1, 1, TX_COLS).setValues([[c.id, parseDate_(c.date), month, c.category, c.amount, c.note, created, c.account, c.limitMonth, c.pocket, ref]]);
    refreshCard_();
    refreshPockets_();
    return getData(month);
  });
}

function deleteTransaction(id, month) {
  return withLock_(() => {
    const s = sheet_(TAB.TX);
    const rowIdx = findRowById_(s, String(id));
    if (rowIdx > 0) s.deleteRow(rowIdx);
    refreshCard_();
    refreshPockets_();
    return getData(month);
  });
}

/* ------------------------------ Budget ------------------------------ */

/** Replace all planned amounts for a month. amounts = {category: number}. */
function saveBudget(month, amounts) {
  checkMonth_(month);
  amounts = amounts || {};
  return withLock_(() => {
    const s = sheet_(TAB.BUD);
    const order = {};
    getCategories_().forEach(c => (order[c.name] = c.order));
    const keep = rows_(TAB.BUD, 3)
      .filter(r => r[1] && monthKey_(r[0]) !== month)
      .map(r => [monthKey_(r[0]), String(r[1]), num_(r[2])]);
    const add = Object.keys(amounts)
      .filter(k => num_(amounts[k]) > 0)
      .map(k => [month, k, Math.round(num_(amounts[k]))]);
    const all = keep.concat(add).sort((a, b) =>
      a[0].localeCompare(b[0]) || (order[a[1]] || 999) - (order[b[1]] || 999));

    const last = s.getLastRow();
    if (last > 1) s.getRange(2, 1, last - 1, 3).clearContent();
    if (all.length) {
      s.getRange(2, 1, all.length, 1).setNumberFormat('@');
      s.getRange(2, 3, all.length, 1).setNumberFormat('#,##0');
      s.getRange(2, 1, all.length, 3).setValues(all);
    }
    return getData(month);
  });
}

/* ---------------------------- Categories ---------------------------- */

/** Add a category, or edit one when c.oldName is given (renames carry over to Budget and Transactions). */
function saveCategory(c, month) {
  const name = String(c.name || '').trim();
  const group = String(c.group || '').trim();
  if (!name) throw new Error('Category name is required.');
  if (!group) throw new Error('Group is required.');
  if (TYPES.indexOf(c.type) < 0) throw new Error('Type must be Income, Saving, Expense or Transfer.');

  return withLock_(() => {
    const cats = getCategories_();
    const oldName = c.oldName ? String(c.oldName) : '';
    if (cats.some(x => x.name.toLowerCase() === name.toLowerCase() && x.name !== oldName)) {
      throw new Error('A category named "' + name + '" already exists.');
    }
    if (oldName) {
      const cur = cats.find(x => x.name === oldName);
      if (!cur) throw new Error('Category not found.');
      const moved = cur.group !== group;
      cur.name = name; cur.group = group; cur.type = c.type;
      if (behaviorKey_(c.behavior)) { cur.behavior = behaviorKey_(c.behavior); cur.behaviorSet = true; }
      if (moved) placeInGroup_(cats, cur);
      if (oldName !== name) renameEverywhere_(oldName, name);
    } else {
      const b = behaviorKey_(c.behavior);
      placeInGroup_(cats, { group: group, name: name, type: c.type, active: true, behavior: b || defaultBehavior_(name), behaviorSet: !!b });
    }
    writeCategories_(cats);
    return getData(month);
  });
}

function setCategoryActive(name, active, month) {
  return withLock_(() => {
    const cats = getCategories_();
    const cur = cats.find(x => x.name === name);
    if (!cur) throw new Error('Category not found.');
    cur.active = !!active;
    writeCategories_(cats);
    return getData(month);
  });
}

/* ---------------------------- Credit card ---------------------------- */
/*
 * How the card is counted:
 *  - A card purchase (Account = Card) is spending on the day it happens, in its own category.
 *  - It lands on the statement that closes on the next statement day (a purchase on the
 *    statement day itself is on that day's statement). That statement is due on the due day.
 *  - A "Credit Card Payment" (type Transfer) is never spending. It pays the oldest unpaid
 *    statement first, then the next, so a bill paid in several pieces is handled.
 *  - Only purchases and payments on or after "Tracking starts" count; the balance owed on that
 *    day is entered once as "Balance owed at start".
 *  - Owed = starting balance + card purchases - card payments. Available = limit - owed.
 */

const CARD_SUMMARY_ROW = 10;
const CARD_BILLS_ROW = 14;

/** Reads the Credit Card tab. Returns null (card features off) until it is filled in. */
function cardSettings_() {
  const s = SpreadsheetApp.getActive().getSheetByName(TAB.CARD);
  if (!s || s.getLastRow() < 2) return null;
  const vals = s.getRange(1, 1, Math.min(s.getLastRow(), CARD_SUMMARY_ROW - 1), 2).getValues();
  const get = label => {
    const r = vals.find(x => String(x[0]).trim().toLowerCase() === label);
    return r ? r[1] : '';
  };
  const limit = num_(get('limit'));
  const start = dateKey_(get('tracking starts'));
  if (!(limit > 0) || !/^\d{4}-\d{2}-\d{2}$/.test(start)) return null;
  const day = v => Math.min(31, Math.max(1, Math.round(num_(v)) || 1));
  const billed = get('of which already billed');
  return {
    sheet: s,
    name: String(get('card name') || 'Credit card').trim(),
    limit: limit,
    stmtDay: day(get('statement day')),
    dueDay: day(get('due day')),
    start: start,
    opening: num_(get('balance owed at start')),
    openingBilled: billed === '' || billed === null ? null : num_(billed)
  };
}

/** Bills, balance and payment matching, from all Transactions rows. */
function computeCard_(set, txRows, today) {
  const S = set.stmtDay, bills = {};
  const bill = st => bills[st] || (bills[st] = {
    statement: st, from: addDays_(prevStatement_(st, S), 1), due: dueFor_(st, S, set.dueDay),
    opening: 0, purchases: 0, paid: 0, items: [], payments: []
  });

  if (set.opening > 0) {
    // What was owed on the start day: the part already on a statement goes on the latest
    // statement; the rest goes on the statement that is still open.
    const open = statementFor_(set.start, S);
    const billed = set.openingBilled === null ? set.opening : Math.min(set.openingBilled, set.opening);
    if (billed > 0) bill(prevStatement_(open, S)).opening += billed;
    if (set.opening - billed > 0) bill(open).opening += set.opening - billed;
  }

  const payments = [];
  let purchased = 0;
  txRows.forEach(r => {
    if (!r[0]) return;
    const date = dateKey_(r[1]);
    if (date < set.start) return;
    const amount = num_(r[4]);
    const t = { id: String(r[0]), date: date, category: String(r[3]), amount: amount, note: String(r[5] || '') };
    if (String(r[7] || '') === CARD_ACCT) {
      const b = bill(statementFor_(date, S));
      b.purchases += amount; b.items.push(t); purchased += amount;
    } else if (t.category === CARD_PAY) {
      payments.push(t);
    }
  });

  // Oldest statement first; each payment, in date order, pays off what is left on it.
  const list = Object.keys(bills).sort().map(k => bills[k]);
  payments.sort((a, b) => a.date.localeCompare(b.date) || a.id.localeCompare(b.id));
  let paidTotal = 0, credit = 0;
  payments.forEach(p => {
    paidTotal += p.amount;
    let left = p.amount;
    for (let i = 0; i < list.length && left > 0; i++) {
      const b = list[i], due = b.opening + b.purchases - b.paid;
      if (due <= 0) continue;
      const a = Math.min(due, left);
      b.paid += a; left -= a;
      b.payments.push({ id: p.id, date: p.date, amount: a, of: p.amount, note: p.note });
    }
    credit += left;
  });

  list.forEach(b => {
    b.total = b.opening + b.purchases;
    b.left = b.total - b.paid;
    b.status = b.left <= 0 ? 'Paid'
      : b.statement > today ? 'Running'
      : today > b.due ? 'Overdue'
      : b.paid > 0 ? 'Partly paid' : 'Unpaid';
    b.items.sort((x, y) => y.date.localeCompare(x.date));
  });

  const owed = set.opening + purchased - paidTotal;
  return {
    owed: owed, available: set.limit - owed, credit: credit,
    bills: list.filter(b => b.total > 0 || b.payments.length).reverse()
  };
}

function cardForClient_(set, c) {
  return {
    name: set.name, limit: set.limit, start: set.start, stmtDay: set.stmtDay, dueDay: set.dueDay,
    owed: c.owed, available: c.available, credit: c.credit,
    bills: c.bills.map(b => ({
      statement: b.statement, from: b.from, due: b.due, opening: b.opening, purchases: b.purchases,
      total: b.total, paid: b.paid, left: b.left, status: b.status, items: b.items, payments: b.payments
    }))
  };
}

/** Rewrites the summary and bill list on the Credit Card tab. Safe to run any time. */
function refreshCard() { withLock_(refreshCard_); }
function refreshCard_() {
  const set = cardSettings_();
  if (!set) return;
  const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  const c = computeCard_(set, rows_(TAB.TX, TX_COLS), today);
  const s = set.sheet;
  s.getRange(CARD_SUMMARY_ROW, 1, 3, 2).setValues([
    ['Owed now', c.owed],
    ['Available limit', c.available],
    ['Updated', new Date()]
  ]);
  s.getRange(CARD_SUMMARY_ROW, 2, 2, 1).setNumberFormat('#,##0');
  s.getRange(CARD_SUMMARY_ROW + 2, 2).setNumberFormat('yyyy-mm-dd hh:mm');

  const head = ['Statement date', 'Purchases from', 'Due date', 'Owed at start', 'Purchases', 'Paid', 'Left to pay', 'Status'];
  const rows = c.bills.map(b => [b.statement, b.from, b.due, b.opening, b.purchases, b.paid, Math.max(0, b.left), b.status]);
  if (s.getMaxColumns() < head.length) s.insertColumnsAfter(s.getMaxColumns(), head.length - s.getMaxColumns());
  const last = s.getLastRow();
  if (last >= CARD_BILLS_ROW) s.getRange(CARD_BILLS_ROW, 1, last - CARD_BILLS_ROW + 1, head.length).clearContent();
  s.getRange(CARD_BILLS_ROW, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) {
    const r = s.getRange(CARD_BILLS_ROW + 1, 1, rows.length, head.length);
    s.getRange(CARD_BILLS_ROW + 1, 1, rows.length, 3).setNumberFormat('@');
    s.getRange(CARD_BILLS_ROW + 1, 4, rows.length, 4).setNumberFormat('#,##0');
    r.setValues(rows);
  }
}

/* Date helpers on 'yyyy-MM-dd' strings (no time zones involved). Days past month end clamp. */
function ymd_(y, m, d) {
  const first = new Date(Date.UTC(y, m - 1, 1));
  y = first.getUTCFullYear(); m = first.getUTCMonth() + 1;
  const lastDay = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return y + '-' + String(m).padStart(2, '0') + '-' + String(Math.min(d, lastDay)).padStart(2, '0');
}
function addDays_(date, n) {
  const p = date.split('-').map(Number), t = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n));
  return t.toISOString().slice(0, 10);
}
/** The statement a purchase on this date lands on. */
function statementFor_(date, S) {
  const p = date.split('-').map(Number), here = ymd_(p[0], p[1], S);
  return date <= here ? here : ymd_(p[0], p[1] + 1, S);
}
function prevStatement_(st, S) { const p = st.split('-').map(Number); return ymd_(p[0], p[1] - 1, S); }
function dueFor_(st, S, D) { const p = st.split('-').map(Number); return D > S ? ymd_(p[0], p[1], D) : ymd_(p[0], p[1] + 1, D); }

/* ------------------------------ Pockets ------------------------------ */

/** The Pockets tab as a list of definitions. Empty (feature off) if the tab is missing or has no pockets. */
function pocketDefs_() {
  const s = SpreadsheetApp.getActive().getSheetByName(TAB.POCKET);
  if (!s || s.getLastRow() < 2) return [];
  return rows_(TAB.POCKET, 7).map((r, i) => ({
    row: i + 2,
    name: String(r[0]).trim(),
    account: String(r[1]).trim(),
    kind: String(r[2]).trim().toLowerCase().indexOf('sav') === 0 ? 'Saving' : 'Spending',
    categories: String(r[3]).split(',').map(x => x.trim()).filter(Boolean),
    opening: Math.round(num_(r[4])),
    startsOn: dateKey_(r[5]),
    active: !(r[6] === false || String(r[6]).toUpperCase() === 'FALSE')
  })).filter(p => p.name);
}

/**
 * Balance of each pocket: opening + money in - money out (+ signed adjustments), counting only rows
 * dated on or after the pocket's "Starts on". Also the list of withdrawals to the main account.
 */
function computePockets_(defs, txRows, cats) {
  const type = {}, by = {};
  cats.forEach(c => (type[c.name] = c.type));
  defs.forEach(d => (by[d.name] = { in: 0, out: 0, adj: 0 }));
  const withdrawals = [];
  txRows.forEach(r => {
    if (!r[0]) return;
    const name = String(r[9] || '').trim(), p = by[name], d = defs.find(x => x.name === name);
    if (!p) return;
    const date = dateKey_(r[1]);
    if (d.startsOn && date < d.startsOn) return;
    const cat = String(r[3]), amount = num_(r[4]);
    if (cat === POCKET_OUT) {
      p.out += amount;
      withdrawals.push({ id: String(r[0]), date: date, pocket: name, amount: amount, note: String(r[5] || '') });
    } else if (cat === POCKET_ADJ) p.adj += amount;
    else if (cat === POCKET_IN || type[cat] === 'Saving') p.in += amount;
  });
  const list = defs.map(d => {
    const p = by[d.name], balance = Math.round(d.opening + p.in + p.adj - p.out);
    return { name: d.name, account: d.account, kind: d.kind, categories: d.categories, opening: d.opening,
      startsOn: d.startsOn, active: d.active, balance: balance, negative: balance < 0, row: d.row };
  });
  withdrawals.sort((a, b) => b.date.localeCompare(a.date));
  return { list: list, withdrawals: withdrawals };
}

function pocketsData_(cats, txRows) {
  const defs = pocketDefs_();
  if (!defs.length) return null;
  const c = computePockets_(defs, txRows, cats), sum = k => c.list.filter(p => p.active && p.kind === k).reduce((s, p) => s + p.balance, 0);
  return {
    list: c.list.map(p => ({ name: p.name, account: p.account, kind: p.kind, categories: p.categories, opening: p.opening,
      startsOn: p.startsOn, active: p.active, balance: p.balance, negative: p.negative })),
    total: { saving: sum('Saving'), spending: sum('Spending') },
    withdrawals: c.withdrawals
  };
}

/** Writes each pocket's current balance into the "Balance now" column of the Pockets tab. */
function refreshPockets_() {
  const defs = pocketDefs_();
  if (!defs.length) return;
  const s = sheet_(TAB.POCKET);
  if (s.getMaxColumns() < 8) s.insertColumnsAfter(s.getMaxColumns(), 8 - s.getMaxColumns());
  if (!s.getRange(1, 8).getValue()) s.getRange(1, 8).setValue('Balance now');
  const c = computePockets_(defs, rows_(TAB.TX, TX_COLS), getCategories_());
  c.list.forEach(p => s.getRange(p.row, 8).setValue(p.balance));
  s.getRange(2, 8, defs[defs.length - 1].row - 1, 1).setNumberFormat('#,##0');
}
function refreshPockets() { withLock_(refreshPockets_); }

/** "Match BCA balance": records the difference between the app's balance and the real one. Not spending. */
function matchPocketBalance(name, actual, month) {
  return withLock_(() => {
    const defs = pocketDefs_(), d = defs.find(x => x.name === name);
    if (!d) throw new Error('Pocket not found.');
    const cats = getCategories_();
    if (!cats.some(c => c.name === POCKET_ADJ)) throw new Error('Add the "' + POCKET_ADJ + '" category (type Transfer) first.');
    const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
    if (d.startsOn && today < d.startsOn) throw new Error('Tracking for ' + name + ' starts on ' + d.startsOn + '.');
    const cur = computePockets_(defs, rows_(TAB.TX, TX_COLS), cats).list.find(p => p.name === name).balance;
    const diff = Math.round(num_(actual)) - cur;
    if (diff !== 0) {
      const s = sheet_(TAB.TX);
      ensureTxCols_(s);
      const rowIdx = s.getLastRow() + 1;
      s.getRange(rowIdx, 1).setNumberFormat('@');
      s.getRange(rowIdx, 3).setNumberFormat('@');
      s.getRange(rowIdx, 1, 1, TX_COLS).setValues([[Utilities.getUuid().slice(0, 8), parseDate_(today), today.slice(0, 7),
        POCKET_ADJ, diff, 'Match BCA balance', new Date(), '', '', name, '']]);
    }
    refreshPockets_();
    gameEvent_('matches');
    return getData(month);
  });
}

/* BCA pocket emails ("Tambah Dana Poket Berhasil" / "Pindahkan Poket Berhasil") */

const MAIL_MONTHS = { jan:1, feb:2, mar:3, apr:4, mei:5, may:5, jun:6, jul:7, agu:8, aug:8, sep:9, okt:10, oct:10, nov:11, des:12, dec:12 };

/** Reads the plain-text body of a BCA pocket email. Returns {ref, date, direction, pocket, amount} or null. */
function parsePocketMail_(text) {
  const f = {};
  String(text || '').split('\n').forEach(l => {
    const m = l.match(/^\|\s*([^|]+?)\s*\|\s*:\s*\|\s*(.*?)\s*\|\s*$/);
    if (m) f[m[1]] = m[2];
  });
  const status = f['Status'] || '';
  const dir = /Tambah Dana Poket/i.test(status) ? 'in' : /Pindahkan Poket/i.test(status) ? 'out' : '';
  const pocket = (dir === 'in' ? f['Poket Tujuan'] : f['Poket Sumber'] || '').replace(/&amp;/g, '&').trim();
  const d = String(f['Tanggal Transaksi'] || '').match(/(\d{1,2})\s+([A-Za-z]{3})[a-z]*\s+(\d{4})/);
  const mon = d ? MAIL_MONTHS[d[2].toLowerCase()] : 0;
  const amount = Math.round(parseFloat(String(f['Nominal'] || '').replace(/[^\d.]/g, '')));
  const ref = String(f['Nomor Referensi'] || '').trim();
  if (!dir || !pocket || !mon || !(amount > 0) || !ref) return null;
  return { ref: ref, date: d[3] + '-' + String(mon).padStart(2, '0') + '-' + String(d[1]).padStart(2, '0'),
    direction: dir, pocket: pocket, amount: amount };
}

const norm_ = s => String(s || '').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim().toLowerCase();

/**
 * Turns parsed pocket moves into Transactions rows. Skips a reference that is already in the sheet
 * (or earlier in the batch), an unknown pocket, and anything dated before the pocket's start.
 */
function pocketMoveRows_(moves, defs, cats, existingRefs) {
  const seen = {}, rows = [], skipped = [], type = {};
  existingRefs.forEach(r => (seen[r] = true));
  cats.forEach(c => (type[c.name] = c.type));
  (moves || []).forEach(m => {
    const skip = why => skipped.push({ ref: m && m.ref, reason: why });
    if (!m || !m.ref || !/^\d{4}-\d{2}-\d{2}$/.test(String(m.date)) || !(num_(m.amount) > 0)) return skip('incomplete');
    if (seen[m.ref]) return skip('duplicate');
    const d = defs.find(x => norm_(x.name) === norm_(m.pocket));
    if (!d) return skip('unknown pocket');
    if (d.startsOn && m.date < d.startsOn) return skip('before start date');
    let cat;
    if (m.direction === 'out') cat = POCKET_OUT;
    else if (m.direction === 'in') {
      cat = d.kind === 'Saving' ? d.categories.find(c => type[c] === 'Saving') : POCKET_IN;
      if (!cat) return skip('no Saving category linked to ' + d.name);
    } else return skip('unknown direction');
    if (!cats.some(c => c.name === cat)) return skip('missing category ' + cat);
    seen[m.ref] = true;
    rows.push([Utilities.getUuid().slice(0, 8), parseDate_(m.date), m.date.slice(0, 7), cat, Math.round(num_(m.amount)),
      String(m.note || 'BCA pocket').slice(0, 200), new Date(), '', '', d.name, String(m.ref)]);
  });
  return { rows: rows, skipped: skipped };
}

/** Adds pocket moves (from parsePocketMail_) to Transactions, skipping references already there. */
function importPocketMoves(moves) {
  return withLock_(() => {
    const s = sheet_(TAB.TX);
    ensureTxCols_(s);
    const existing = rows_(TAB.TX, TX_COLS).map(r => String(r[10] || '').trim()).filter(Boolean);
    const out = pocketMoveRows_(moves, pocketDefs_(), getCategories_(), existing);
    if (out.rows.length) {
      const first = s.getLastRow() + 1;
      s.getRange(first, 1, out.rows.length, 1).setNumberFormat('@');
      s.getRange(first, 3, out.rows.length, 1).setNumberFormat('@');
      s.getRange(first, 11, out.rows.length, 1).setNumberFormat('@');
      s.getRange(first, 1, out.rows.length, TX_COLS).setValues(out.rows);
    }
    refreshPockets_();
    return { added: out.rows.length, skipped: out.skipped };
  });
}

/* ------------------------------ Report & forecast ------------------------------ */
/*
 * Everyday spending = Expense rows in Variable categories, minus single big items (>= 500.000 and at
 * least 8x that category's usual amount), which are shown as one-off. Fixed and One-off categories are
 * reported separately. Income, Saving, Transfer, pocket moves, card payments and the old "Credit Card
 * Debt" rows are never part of spending averages. Card purchases count on the day they were made.
 *
 * Forecast = main BCA balance now - card bills due before the next salary - unpaid Fixed budget lines
 * this month - expected everyday spending until the day before salary. Balance now = the balance you
 * entered + cash moves logged since (rows created after the entry and dated on or after it).
 */
const OUTLIER_MIN = 500000, OUTLIER_TIMES = 8, MONTH_DAYS = 30.4;
const REPORT_WINDOWS = { '4w': 28, '8w': 56, all: 0 };
const LEGACY_CARD_DEBT = 'Credit Card Debt';

function diffDays_(a, b) {
  const pa = a.split('-').map(Number), pb = b.split('-').map(Number);
  return Math.round((Date.UTC(pa[0], pa[1] - 1, pa[2]) - Date.UTC(pb[0], pb[1] - 1, pb[2])) / 864e5);
}
function weekday_(d) { const p = d.split('-').map(Number); return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay(); }
function median_(a) {
  if (!a.length) return 0;
  const b = a.slice().sort((x, y) => x - y), m = b.length >> 1;
  return b.length % 2 ? b[m] : (b[m - 1] + b[m]) / 2;
}

/** Expense rows that count as spending, each tagged fixed / variable / oneoff. */
function spendingRows_(cats, txRows) {
  const by = {};
  cats.forEach(c => (by[c.name] = c));
  const rows = [], amounts = {};
  txRows.forEach(r => {
    if (!r[0]) return;
    const name = String(r[3]), c = by[name];
    if ((c ? c.type : 'Expense') !== 'Expense' || name === LEGACY_CARD_DEBT) return;
    const amount = num_(r[4]);
    if (!(amount > 0)) return;
    rows.push({ id: String(r[0]), date: dateKey_(r[1]), category: name, amount: amount, note: String(r[5] || ''),
      account: String(r[7] || '') === CARD_ACCT ? CARD_ACCT : '', behavior: c ? c.behavior : 'Variable' });
    (amounts[name] = amounts[name] || []).push(amount);
  });
  const med = {};
  Object.keys(amounts).forEach(k => (med[k] = median_(amounts[k])));
  rows.forEach(x => {
    x.kind = x.behavior === 'Fixed' ? 'fixed' : x.behavior === 'One-off' ? 'oneoff'
      : (x.amount >= OUTLIER_MIN && x.amount >= OUTLIER_TIMES * med[x.category]) ? 'oneoff' : 'variable';
    x.why = x.kind === 'oneoff' ? (x.behavior === 'One-off' ? 'category' : 'large') : '';
  });
  return rows;
}

function getReport(windowKey) {
  const key = REPORT_WINDOWS.hasOwnProperty(windowKey) ? windowKey : '8w';
  const cats = getCategories_(), txRows = rows_(TAB.TX, TX_COLS);
  const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  const rep = computeReport_(cats, txRows, today, key);
  rep.forecast = computeForecast_(rep, cats, txRows, today);
  return rep;
}

function computeReport_(cats, txRows, today, key) {
  const all = spendingRows_(cats, txRows), last = addDays_(today, -1);
  const past = all.filter(x => x.date <= last);
  const out = { today: today, window: key, days: 0, from: '', to: last, confidence: 'low', empty: true };
  if (!past.length) return out;
  const first = past.reduce((m, x) => x.date < m ? x.date : m, past[0].date);
  const span = REPORT_WINDOWS[key];
  const from = span ? (addDays_(last, 1 - span) > first ? addDays_(last, 1 - span) : first) : first;
  const days = diffDays_(last, from) + 1;
  if (days < 1) return out;
  const inWin = past.filter(x => x.date >= from);

  const dayTotal = {};
  for (let i = 0; i < days; i++) dayTotal[addDays_(from, i)] = 0;
  const catTot = { variable: {}, fixed: {} }, oneoff = [];
  let ev = 0, fx = 0, oo = 0;
  inWin.forEach(x => {
    if (x.kind === 'variable') { ev += x.amount; dayTotal[x.date] += x.amount; catTot.variable[x.category] = (catTot.variable[x.category] || 0) + x.amount; }
    else if (x.kind === 'fixed') { fx += x.amount; catTot.fixed[x.category] = (catTot.fixed[x.category] || 0) + x.amount; }
    else { oo += x.amount; oneoff.push({ id: x.id, date: x.date, category: x.category, amount: x.amount, note: x.note, why: x.why }); }
  });
  const vals = Object.keys(dayTotal).map(d => dayTotal[d]);
  const avg = ev / days, sd = Math.sqrt(vals.reduce((a, v) => a + (v - avg) * (v - avg), 0) / days);
  const list = o => Object.keys(o).map(n => ({ name: n, total: o[n], perDay: o[n] / days, perMonth: o[n] / days * MONTH_DAYS }))
    .sort((a, b) => b.total - a.total);
  const wd = [0, 0, 0, 0, 0, 0, 0], wn = [0, 0, 0, 0, 0, 0, 0];
  Object.keys(dayTotal).forEach(d => { const w = weekday_(d); wd[w] += dayTotal[d]; wn[w]++; });

  // Calendar months and Monday-to-Sunday weeks over all history up to yesterday.
  const months = {}, weeks = {};
  past.forEach(x => {
    const m = x.date.slice(0, 7), mm = months[m] || (months[m] = { month: m, everyday: 0, fixed: 0, oneoff: 0 });
    mm[x.kind === 'variable' ? 'everyday' : x.kind] += x.amount;
    if (x.kind === 'variable') {
      const w = addDays_(x.date, -((weekday_(x.date) + 6) % 7));
      weeks[w] = (weeks[w] || 0) + x.amount;
    }
  });
  const monthList = Object.keys(months).sort().map(m => {
    const mm = months[m];
    mm.partial = first > m + '-01' || last < ymd_(+m.slice(0, 4), +m.slice(5, 7), 31);
    return mm;
  });
  const weekList = Object.keys(weeks).sort().slice(-10).map(w => ({ start: w, everyday: weeks[w],
    partial: w < first || addDays_(w, 6) > last }));
  out.empty = false;
  out.from = from; out.days = days;
  out.confidence = days < 30 ? 'low' : days < 90 ? 'fair' : 'good';
  out.everyday = { total: ev, perDay: avg, perWeek: avg * 7, perMonth: avg * MONTH_DAYS, sd: sd, byCategory: list(catTot.variable) };
  out.fixed = { total: fx, perMonth: fx / days * MONTH_DAYS, byCategory: list(catTot.fixed) };
  out.oneoff = { total: oo, items: oneoff.sort((a, b) => b.date.localeCompare(a.date)) };
  out.weekday = wd.map((t, i) => ({ day: i, avg: wn[i] ? t / wn[i] : 0 }));
  out.months = monthList;
  out.weeks = weekList;
  return out;
}

function forecastSettings_() {
  const s = SpreadsheetApp.getActive().getSheetByName(TAB.FCST);
  if (!s) return null;
  const n = Math.max(s.getLastRow(), 1), vals = n > 0 ? s.getRange(1, 1, Math.min(n, 12), 2).getValues() : [];
  const find = label => vals.findIndex(x => String(x[0]).trim().toLowerCase() === label);
  const val = label => { const i = find(label); return i < 0 ? '' : vals[i][1]; };
  const bal = val('main account balance'), at = val('balance as of');
  const day = Math.round(num_(val('salary day')));
  return { sheet: s, rowOf: label => find(label) + 1,
    balance: bal === '' || bal === null ? null : num_(bal),
    asOf: at instanceof Date ? at.getTime() : (typeof at === 'string' && at ? millis_(at) : 0),
    salaryDay: day >= 1 && day <= 31 ? day : 28 };
}

/** A Created cell as milliseconds: a real date, or text like "2026-12-12 19:50". */
function millis_(v) {
  if (v instanceof Date) return v.getTime();
  const m = String(v || '').match(/^(\d{4})-(\d{1,2})-(\d{1,2})[ T]+(\d{1,2}):(\d{2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]).getTime() : 0;
}

/** Change in the main account from rows logged after the balance was entered. */
function cashSince_(txRows, cats, asOf, tz) {
  const by = {};
  cats.forEach(c => (by[c.name] = c.type));
  const asOfDate = Utilities.formatDate(new Date(asOf), tz, 'yyyy-MM-dd');
  let d = 0;
  txRows.forEach(r => {
    if (!r[0] || !(millis_(r[6]) > asOf) || dateKey_(r[1]) < asOfDate) return;
    const name = String(r[3]), type = by[name] || 'Expense', a = num_(r[4]);
    if (type === 'Income') d += a;
    else if (type === 'Saving') d -= a;
    else if (type === 'Expense') { if (String(r[7] || '') !== CARD_ACCT) d -= a; }
    else if (name === CARD_PAY || name === POCKET_IN) d -= a;
    else if (name === POCKET_OUT) d += a;
  });
  return d;
}

function nextSalary_(today, day) {
  const p = today.split('-').map(Number), here = ymd_(p[0], p[1], day);
  return today <= here ? here : ymd_(p[0], p[1] + 1, day);
}

function computeForecast_(rep, cats, txRows, today) {
  const set = forecastSettings_();
  if (!set) return { ready: false, reason: 'tab' };
  const salaryDate = nextSalary_(today, set.salaryDay), daysLeft = diffDays_(salaryDate, today);
  const base = { ready: false, salaryDay: set.salaryDay, salaryDate: salaryDate, daysLeft: daysLeft };
  if (set.balance === null || !set.asOf) return Object.assign(base, { reason: 'balance' });
  if (rep.empty) return Object.assign(base, { reason: 'data' });

  const tz = tz_(), since = cashSince_(txRows, cats, set.asOf, tz), balanceNow = Math.round(set.balance + since);

  // Card bills that fall due before the salary (anything unpaid, including overdue).
  const bills = [];
  const card = cardSettings_();
  if (card) computeCard_(card, txRows, today).bills.forEach(b => {
    if (b.left > 0 && b.due <= salaryDate) bills.push({ label: 'Card bill', statement: b.statement, due: b.due, amount: Math.round(b.left) });
  });

  // Budgeted Fixed bills (and planned savings, optional) not yet paid in the months this period touches.
  const months = [];
  for (let i = 0; i < daysLeft; i++) { const m = addDays_(today, i).slice(0, 7); if (months.indexOf(m) < 0) months.push(m); }
  const planned = {}, spent = {};
  rows_(TAB.BUD, 3).forEach(r => { const m = monthKey_(r[0]); if (months.indexOf(m) >= 0 && r[1]) planned[m + '|' + r[1]] = (planned[m + '|' + r[1]] || 0) + num_(r[2]); });
  txRows.forEach(r => {
    if (!r[0]) return;
    const m = monthKey_(r[2]) || dateKey_(r[1]).slice(0, 7);
    if (months.indexOf(m) >= 0) spent[m + '|' + r[3]] = (spent[m + '|' + r[3]] || 0) + num_(r[4]);
  });
  const lines = [];
  months.forEach(m => cats.forEach(c => {
    const isFixed = c.type === 'Expense' && c.behavior === 'Fixed', isSaving = c.type === 'Saving';
    if (!isFixed && !isSaving) return;
    const left = (planned[m + '|' + c.name] || 0) - (spent[m + '|' + c.name] || 0);
    if (left > 0) lines.push({ category: c.name, month: m, amount: Math.round(left), kind: isFixed ? 'fixed' : 'saving', include: isFixed });
  }));

  // Everyday spending: today's share is what the average still leaves for today.
  const todayVar = spendingRows_(cats, txRows).filter(x => x.date === today && x.kind === 'variable').reduce((a, x) => a + x.amount, 0);
  const avg = rep.everyday.perDay, sd = rep.everyday.sd, n = daysLeft;
  const typical = n ? Math.max(0, avg * n - todayVar) : 0;
  const busy = n ? Math.max(typical, avg * n + 1.28 * sd * Math.sqrt(n) - todayVar) : 0;
  const f = {
    ready: true, salaryDay: set.salaryDay, salaryDate: salaryDate, daysLeft: daysLeft,
    balance: { entered: Math.round(set.balance), asOf: Utilities.formatDate(new Date(set.asOf), tz, 'yyyy-MM-dd HH:mm'), since: Math.round(since), now: balanceNow },
    bills: bills, lines: lines,
    everyday: { perDay: Math.round(avg), days: n, todaySpent: Math.round(todayVar), typical: Math.round(typical), busy: Math.round(busy) },
    confidence: rep.confidence, basedOnDays: rep.days
  };
  Object.assign(f, forecastResult_(f));
  return f;
}

/** Verdict and end-of-period balances from the forecast parts, with the default line selection. */
function forecastResult_(f) {
  const bills = f.bills.reduce((a, b) => a + b.amount, 0), lines = f.lines.filter(l => l.include).reduce((a, l) => a + l.amount, 0);
  const typical = f.balance.now - bills - lines - f.everyday.typical, busy = f.balance.now - bills - lines - f.everyday.busy;
  return { endTypical: Math.round(typical), endBusy: Math.round(busy),
    verdict: busy >= 0 ? 'safe' : typical >= 0 ? 'tight' : 'short',
    perDayAllowance: f.daysLeft ? Math.round((f.balance.now - bills - lines) / f.daysLeft) : 0 };
}

/** Small version for the Home screen. Never lets a report problem break the rest of the app. */
function forecastSummary_(cats, txRows, today) {
  try {
    const f = computeForecast_(computeReport_(cats, txRows, today, '8w'), cats, txRows, today);
    if (!f.ready) return { ready: false, reason: f.reason, salaryDate: f.salaryDate, daysLeft: f.daysLeft };
    return { ready: true, verdict: f.verdict, endTypical: f.endTypical, endBusy: f.endBusy, salaryDate: f.salaryDate, daysLeft: f.daysLeft };
  } catch (e) { return null; }
}

/** The balance you see in BCA right now (main account only). Needs the Forecast tab. */
function saveBalance(amount, windowKey) {
  const a = Math.round(num_(amount));
  if (!/\d/.test(String(amount)) || !(a >= 0)) throw new Error('Type the balance you see in BCA.');
  return withLock_(() => {
    const set = forecastSettings_();
    if (!set) throw new Error('Add the "Forecast" tab first (see the README).');
    const r1 = set.rowOf('main account balance'), r2 = set.rowOf('balance as of');
    if (!r1 || !r2) throw new Error('The Forecast tab needs the rows "Main account balance" and "Balance as of".');
    set.sheet.getRange(r1, 2).setValue(a);
    set.sheet.getRange(r2, 2).setValue(new Date());
    gameEvent_('matches');
    return getReport(windowKey);
  });
}

function saveSalaryDay(day, windowKey) {
  const d = Math.round(num_(day));
  if (!(d >= 1 && d <= 31)) throw new Error('Salary day must be 1 to 31.');
  return withLock_(() => {
    const set = forecastSettings_();
    if (!set) throw new Error('Add the "Forecast" tab first (see the README).');
    const r = set.rowOf('salary day');
    if (!r) throw new Error('The Forecast tab needs a "Salary day" row.');
    set.sheet.getRange(r, 2).setValue(d);
    return getReport(windowKey);
  });
}

/* ------------------------------ Game: XP, streak, missions, badges ------------------------------ */
/* Everything is worked out from the Transactions, Budget and Pockets tabs, so it cannot be faked by
 * editing a counter. The only things stored (in Script properties, not the sheet) are the "nothing spent"
 * check-in days, the days a BCA balance was matched, and which badges have already been shown. */

const GAME_KEY = 'game_v1';
const XP = { logDay: 10, checkIn: 5, sameDay: 5, underDay: 10, saveDay: 20, saveStep: 10, saveStepAmt: 250000, saveCap: 40,
  boss: 100, bill: 50 };
const WEEK_MISSIONS = [
  { id: 'log', title: 'Log 5 days this week', goal: 5, xp: 30 },
  { id: 'under', title: 'Stay under your daily allowance 4 times', goal: 4, xp: 40 },
  { id: 'save', title: 'Put Rp 500.000 into savings', goal: 500000, xp: 60, unit: 'rp' },
  { id: 'match', title: 'Match your BCA balance in the app', goal: 1, xp: 25 }
];
const LEVEL_NAMES = [[10, 'Money Master'], [7, 'Cash Captain'], [5, 'Budget Ranger'], [3, 'Penny Pincher'], [1, 'Rookie']];
const levelCost_ = n => 200 + 100 * (n - 1);

const BADGE_DEFS = [
  { id: 'first_blood', group: 'Logging', name: 'First Blood', desc: '1st transaction', hint: 'Log any transaction', goal: 1 },
  { id: 'hot_streak', group: 'Logging', name: 'Hot Streak', desc: '7 days in a row', hint: 'Log or check in 7 days running', goal: 7 },
  { id: 'unstoppable', group: 'Logging', name: 'Unstoppable', desc: '30-day streak', hint: 'Keep the streak alive for 30 days', goal: 30 },
  { id: 'century', group: 'Logging', name: 'Century', desc: '100 transactions', hint: 'Log 100 transactions', goal: 100 },
  { id: 'first_stash', group: 'Saving', name: 'First Stash', desc: '1st saving', hint: 'Log a saving', goal: 1 },
  { id: 'big_saver', group: 'Saving', name: 'Big Saver', desc: 'Save Rp 5 juta', hint: 'Save Rp 5.000.000 in total', goal: 5000000, unit: 'rp' },
  { id: 'pocket_hero', group: 'Saving', name: 'Pocket Hero', desc: 'All pockets funded', hint: 'Every active pocket above Rp 0', goal: 1 },
  { id: 'boss_slayer', group: 'Control', name: 'Boss Slayer', desc: 'Month under budget', hint: 'Finish a month with spending at or under the plan', goal: 1 },
  { id: 'bullseye', group: 'Control', name: 'Bullseye', desc: 'Balance matched', hint: 'Match a BCA balance or save your balance', goal: 1 },
  { id: 'card_tamer', group: 'Control', name: 'Card Tamer', desc: 'Pay 3 card bills in full', hint: 'Pay card bills until they show Paid', goal: 3 },
  { id: 'payday_safe', group: 'Control', name: 'Payday Safe', desc: 'Reach salary day safe', hint: 'See "Should last until salary" on the Report', goal: 1 },
  { id: 'clean_sweep', group: 'Control', name: 'Clean Sweep', desc: 'No-spend week', hint: '7 days in a row with no everyday spending', goal: 7 }
];

function gameStore_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(GAME_KEY) || '{}') || {}; } catch (e) { return {}; }
}
function gameSave_(g) { PropertiesService.getScriptProperties().setProperty(GAME_KEY, JSON.stringify(g)); }

/** Remember that something happened today ('matches' = a BCA balance was matched or saved). */
function gameEvent_(kind) {
  try {
    const g = gameStore_(), today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'), a = g[kind] || [];
    if (a.indexOf(today) < 0) { a.push(today); g[kind] = a.slice(-150); gameSave_(g); }
  } catch (e) { /* the game never blocks real work */ }
}

const isVariable_ = c => !!c && c.type === 'Expense' && c.behavior === 'Variable' && c.name !== LEGACY_CARD_DEBT;
const weekStart_ = d => addDays_(d, -((weekday_(d) + 6) % 7));

/** What each day holds: hand-logged rows, everyday spending, savings. Rows imported with a reference don't count as logging. */
function gameScan_(cats, txRows, today) {
  const info = {};
  cats.forEach(c => (info[c.name] = c));
  const days = {}, monthExp = {};
  let count = 0, saved = 0, savedRows = 0;
  txRows.forEach(r => {
    if (!r[0]) return;
    const date = dateKey_(r[1]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || date > today) return;
    const name = String(r[3]), c = info[name], type = c ? c.type : 'Expense', amt = num_(r[4]);
    const d = days[date] || (days[date] = { n: 0, variable: 0, saving: 0, same: false });
    if (type !== 'Transfer') count++;
    if (type !== 'Transfer' && !String(r[10] || '').trim()) {
      d.n++;
      if (dateKey_(r[6]) === date) d.same = true;
    }
    if (isVariable_(c || { type: 'Expense', behavior: 'Variable', name: name })) d.variable += amt;
    if (type === 'Saving') { d.saving += amt; saved += amt; savedRows++; }
    if (type === 'Expense' && name !== LEGACY_CARD_DEBT) monthExp[date.slice(0, 7)] = (monthExp[date.slice(0, 7)] || 0) + amt;
  });
  const plan = {};
  rows_(TAB.BUD, 3).forEach(r => {
    const m = monthKey_(r[0]), c = info[String(r[1])];
    if (!m || !c || c.type !== 'Expense') return;
    const p = plan[m] || (plan[m] = { expense: 0, variable: 0 });
    p.expense += num_(r[2]);
    if (isVariable_(c)) p.variable += num_(r[2]);
  });
  return { days: days, monthExp: monthExp, plan: plan, count: count, saved: saved, savedRows: savedRows };
}

/** Planned everyday money per day for the month a date falls in, or 0 when there's no plan. */
function allowanceFor_(scan, date) {
  const m = date.slice(0, 7), p = scan.plan[m], parts = m.split('-').map(Number);
  return p && p.variable > 0 ? Math.round(p.variable / new Date(Date.UTC(parts[0], parts[1], 0)).getUTCDate()) : 0;
}

function computeGame_(cats, txRows, today, ctx) {
  ctx = ctx || {};
  const store = ctx.store || {}, scan = gameScan_(cats, txRows, today), days = scan.days;
  const active = {};
  Object.keys(days).forEach(d => { if (days[d].n > 0) active[d] = 'log'; });
  (store.checkin || []).forEach(d => { if (d <= today && !active[d]) active[d] = 'rest'; });
  const dates = Object.keys(active).sort();

  // Streaks: consecutive active days. It stays alive through today if yesterday was active.
  let best = 0, run = 0, prev = null, sweepBest = 0, sweep = 0;
  dates.forEach(d => {
    const next = !!prev && addDays_(prev, 1) === d, quiet = !(days[d] && days[d].variable > 0);
    run = next ? run + 1 : 1; best = Math.max(best, run);
    sweep = quiet ? (next ? sweep + 1 : 1) : 0;
    sweepBest = Math.max(sweepBest, sweep);
    prev = d;
  });
  let cur = 0, at = active[today] ? today : addDays_(today, -1);
  while (active[at]) { cur++; at = addDays_(at, -1); }

  // XP from days
  let xp = 0;
  const under = {};
  dates.forEach(d => {
    const day = days[d];
    xp += active[d] === 'log' ? XP.logDay : XP.checkIn;
    if (day && day.same) xp += XP.sameDay;
    const al = allowanceFor_(scan, d);
    if (al > 0 && (day ? day.variable : 0) <= al) { xp += XP.underDay; under[d] = true; }
    if (day && day.saving > 0) xp += XP.saveDay + Math.min(XP.saveCap, Math.floor(day.saving / XP.saveStepAmt) * XP.saveStep);
  });

  // Weekly missions, for every week since the first active day.
  const matches = store.matches || [];
  const weekOf = ws => {
    const we = addDays_(ws, 6), inWeek = d => d >= ws && d <= we;
    const logged = dates.filter(inWeek).length, unders = Object.keys(under).filter(inWeek).length;
    const saved = Object.keys(days).filter(inWeek).reduce((s, d) => s + days[d].saving, 0);
    const matched = matches.some(inWeek) ? 1 : 0, cur = { log: logged, under: unders, save: saved, match: matched };
    return { start: ws, end: we, missions: WEEK_MISSIONS.map(m => ({ id: m.id, title: m.title, goal: m.goal, xp: m.xp, unit: m.unit || '',
      cur: Math.min(cur[m.id], m.goal), done: cur[m.id] >= m.goal })) };
  };
  const thisWeek = weekOf(weekStart_(today));
  if (dates.length) for (let ws = weekStart_(dates[0]); ws <= thisWeek.start; ws = addDays_(ws, 7)) {
    weekOf(ws).missions.forEach(m => { if (m.done) xp += m.xp; });
  }

  // Monthly boss: a finished month with spending at or under the plan.
  const thisMonth = today.slice(0, 7);
  let wins = 0;
  Object.keys(scan.plan).forEach(m => {
    if (m < thisMonth && scan.plan[m].expense > 0 && scan.monthExp[m] !== undefined && scan.monthExp[m] <= scan.plan[m].expense) wins++;
  });
  xp += wins * XP.boss;
  const paidBills = ctx.card ? ctx.card.bills.filter(b => b.status === 'Paid').length : 0;
  xp += paidBills * XP.bill;

  // Level
  let lvl = 1, left = xp;
  while (left >= levelCost_(lvl)) { left -= levelCost_(lvl); lvl++; }
  const level = { n: lvl, name: LEVEL_NAMES.find(l => lvl >= l[0])[1], into: left, need: levelCost_(lvl) };

  // Badges
  const P = ctx.pockets, act = P ? P.list.filter(p => p.active) : [];
  const f = ctx.forecast;
  const curs = {
    first_blood: Math.min(scan.count, 1), hot_streak: best, unstoppable: best, century: scan.count,
    first_stash: Math.min(scan.savedRows, 1), big_saver: scan.saved,
    pocket_hero: act.length && act.every(p => p.balance > 0) ? 1 : 0,
    boss_slayer: wins, bullseye: matches.length ? 1 : 0, card_tamer: paidBills,
    payday_safe: f && f.ready && f.verdict === 'safe' ? 1 : 0, clean_sweep: sweepBest
  };
  const earned = store.earned || {};
  const badges = BADGE_DEFS.map(b => {
    const done = curs[b.id] >= b.goal || earned[b.id] !== undefined;
    return { id: b.id, group: b.group, name: b.name, desc: b.desc, hint: b.hint, unit: b.unit || '', goal: b.goal,
      cur: done ? b.goal : Math.min(curs[b.id], b.goal), done: done, on: earned[b.id] || '' };
  });

  // Week calendar and today's missions
  const spentToday = days[today] ? days[today].variable : 0, al = allowanceFor_(scan, today), ws = weekStart_(today);
  const cal = [0, 1, 2, 3, 4, 5, 6].map(i => {
    const d = addDays_(ws, i), day = days[d];
    const state = d > today ? 'future' : active[d] ? (day && day.variable > 0 ? 'log' : 'rest') : d === today ? 'today' : 'miss';
    return { d: d, state: state };
  });
  return {
    xp: xp, level: level, wins: wins,
    streak: { cur: cur, best: best, loggedToday: !!active[today], week: cal },
    today: { allowance: al, spent: spentToday, logged: !!active[today], under: al > 0 && spentToday <= al,
      missions: [
        { id: 'log', title: "Log today's spending", done: !!active[today], xp: XP.logDay },
        { id: 'under', title: al ? 'Everyday spending under ' + Math.round(al / 1000) + 'k' : 'Everyday spending under your allowance', done: !!active[today] && al > 0 && spentToday <= al,
          cur: spentToday, goal: al, over: al > 0 && spentToday > al, xp: XP.underDay }
      ] },
    week: thisWeek,
    badges: badges, earned: badges.filter(b => b.done).length
  };
}

/** Adds what is new since the player last looked (fresh badges, a level up), and remembers it. */
function gameSummary_(cats, txRows, today, card, pockets, forecast) {
  try {
    const store = gameStore_();
    const g = computeGame_(cats, txRows, today, { store: store, card: card, pockets: pockets, forecast: forecast });
    const doneIds = g.badges.filter(b => b.done).map(b => b.id);
    let dirty = false;
    if (!store.seen) { store.seen = doneIds.slice(); store.earned = store.earned || {}; doneIds.forEach(id => (store.earned[id] = store.earned[id] || '')); store.lvl = g.level.n; dirty = true; }
    store.earned = store.earned || {};
    doneIds.forEach(id => { if (store.earned[id] === undefined) { store.earned[id] = today; dirty = true; } });
    g.badges.forEach(b => { b.on = store.earned[b.id] || ''; });
    g.fresh = doneIds.filter(id => store.seen.indexOf(id) < 0);
    g.levelUp = g.level.n > (store.lvl || 1) ? g.level.n : 0;
    if (dirty) gameSave_(store);
    return g;
  } catch (e) { return null; }
}

/** The player has seen these badges and this level pop up. */
function ackGame(ids, level) {
  const g = gameStore_();
  g.seen = (g.seen || []).concat((ids || []).filter(id => (g.seen || []).indexOf(id) < 0));
  if (level && level > (g.lvl || 1)) g.lvl = level;
  gameSave_(g);
  return true;
}

/** "Nothing spent today": keeps the streak alive without adding a made-up transaction. */
function checkIn(month) {
  return withLock_(() => {
    const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'), cats = getCategories_(), rowsAll = rows_(TAB.TX, TX_COLS);
    const day = gameScan_(cats, rowsAll, today).days[today];
    if (day && day.variable > 0) throw new Error('You already logged everyday spending today.');
    gameEvent_('checkin');
    return getData(month);
  });
}

/* ------------------------------ Helpers ------------------------------ */

function getCategories_() {
  return rows_(TAB.CAT, 6)
    .filter(r => String(r[1]).trim())
    .map((r, i) => {
      const name = String(r[1]).trim(), set = behaviorKey_(r[5]);
      return {
        group: String(r[0]).trim() || 'Other',
        name: name,
        type: TYPES.indexOf(String(r[2]).trim()) >= 0 ? String(r[2]).trim() : 'Expense',
        order: Number(r[3]) || 1000 + i,
        active: r[4] === true || String(r[4]).toUpperCase() === 'TRUE',
        behavior: set || defaultBehavior_(name),
        behaviorSet: !!set
      };
    })
    .sort((a, b) => a.order - b.order);
}

/* ---- Behavior: how a category counts in the Report. Fixed = regular bills, One-off = rare big items,
 * Variable = everyday spending (the only one that feeds the daily average). ---- */
const BEHAVIORS = ['Fixed', 'Variable', 'One-off'];
const FIXED_DEFAULT = ['Internet', 'Electricity', 'IPL', 'Vehicle Payments', 'Claude', 'Youtube', 'Mama', 'Health Insurance',
  'Insurance Mama', 'Student Loan', 'Other Loan', 'Alimony/Child Support', 'Federal Taxes', 'State/Local Taxes', 'Other Obligation',
  'Newspaper', 'Magazines', 'Dues/Memberships', 'Other Subscription', 'Laravel'];
const ONEOFF_DEFAULT = ['Apartment', 'Gifts Given', 'Charitable Donations', 'Religious Donations', 'Vacation/Travel', 'Ke Sby', 'Doctor/Dentist'];
function behaviorKey_(v) {
  const t = String(v || '').trim().toLowerCase().replace(/[\s_]/g, '');
  return t === 'fixed' ? 'Fixed' : t === 'variable' ? 'Variable' : (t === 'one-off' || t === 'oneoff') ? 'One-off' : '';
}
function defaultBehavior_(name) {
  return FIXED_DEFAULT.indexOf(name) >= 0 ? 'Fixed' : ONEOFF_DEFAULT.indexOf(name) >= 0 ? 'One-off' : 'Variable';
}

/** Remove cat from the list (if present) and insert it after the last item of its group. */
function placeInGroup_(cats, cat) {
  const i = cats.indexOf(cat);
  if (i >= 0) cats.splice(i, 1);
  let at = -1;
  cats.forEach((x, idx) => { if (x.group === cat.group) at = idx; });
  cats.splice(at >= 0 ? at + 1 : cats.length, 0, cat);
}

function writeCategories_(cats) {
  const s = sheet_(TAB.CAT);
  if (s.getMaxColumns() < 6) s.insertColumnsAfter(s.getMaxColumns(), 6 - s.getMaxColumns());
  if (!s.getRange(1, 6).getValue()) s.getRange(1, 6).setValue('Behavior');
  const last = s.getLastRow();
  if (last > 1) s.getRange(2, 1, last - 1, 6).clearContent();
  if (!cats.length) return;
  s.getRange(2, 1, cats.length, 6).setValues(cats.map((c, i) => [c.group, c.name, c.type, i + 1, !!c.active, c.behaviorSet ? c.behavior : '']));
}

function renameEverywhere_(oldName, newName) {
  [[TAB.BUD, 2], [TAB.TX, 4]].forEach(([tab, col]) => {
    const s = sheet_(tab);
    const n = s.getLastRow();
    if (n < 2) return;
    s.getRange(2, col, n - 1, 1).createTextFinder(oldName).matchEntireCell(true).matchCase(true).replaceAllWith(newName);
  });
}

function validateTx_(t) {
  t = t || {};
  const amount = Math.round(num_(t.amount));
  if (!(amount > 0)) throw new Error('Amount must be more than 0.');
  const date = String(t.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Pick a valid date.');
  const category = String(t.category || '');
  const cat = getCategories_().find(c => c.name === category);
  if (!cat) throw new Error('Pick a category.');
  // Only spending can go on the card; income, savings and bill payments always go through BCA.
  const account = t.account === CARD_ACCT && cat.type === 'Expense' ? CARD_ACCT : '';
  if (account && !cardSettings_()) throw new Error('Set up the Credit Card tab first.');
  // Only income can add to a month's spending limit.
  const lm = String(t.limitMonth || '').trim();
  const limitMonth = cat.type === 'Income' && (lm === LIMIT_NONE || /^\d{4}-\d{2}$/.test(lm)) ? lm : '';
  // A pocket goes on savings deposits (optional) and on pocket top-ups and withdrawals (required).
  const needsPocket = category === POCKET_IN || category === POCKET_OUT;
  let pocket = '';
  if (needsPocket || cat.type === 'Saving') {
    const pk = String(t.pocket || '').trim();
    if (pk) {
      if (!pocketDefs_().some(p => p.name === pk)) throw new Error('Unknown pocket "' + pk + '".');
      pocket = pk;
    } else if (needsPocket) throw new Error('Pick a pocket.');
  }
  return { id: t.id ? String(t.id) : '', amount: amount, date: date, category: category,
    note: String(t.note || '').slice(0, 200), account: account, limitMonth: limitMonth, pocket: pocket };
}

function findRowById_(s, id) {
  const n = s.getLastRow();
  if (n < 2) return -1;
  const ids = s.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return -1;
}

/** Reads cols columns from row 2 down; columns the tab doesn't have yet come back blank. */
function rows_(tab, cols) {
  const s = sheet_(tab);
  const n = s.getLastRow();
  if (n < 2) return [];
  const have = Math.min(cols, s.getMaxColumns());
  const out = s.getRange(2, 1, n - 1, have).getValues();
  if (have < cols) out.forEach(r => { while (r.length < cols) r.push(''); });
  return out;
}

/** Adds the Account, Limit month, Pocket and Ref columns to Transactions if the tab doesn't have them yet. */
function ensureTxCols_(s) {
  if (s.getMaxColumns() < TX_COLS) s.insertColumnsAfter(s.getMaxColumns(), TX_COLS - s.getMaxColumns());
  [[8, 'Account'], [9, 'Limit month'], [10, 'Pocket'], [11, 'Ref']].forEach(h => {
    if (!s.getRange(1, h[0]).getValue()) s.getRange(1, h[0]).setValue(h[1]);
  });
}

/**
 * The spending limit for a month: the income that was entered as counting toward it.
 *  - An income row counts toward its "Limit month"; blank means the month it was received in;
 *    "none" means it adds to no month's limit (refunds, transfers from savings).
 *  - A month with no income counted, from before the first month that has any, uses the planned
 *    income in the Budget tab instead (source "plan"). Later months with none have no limit yet.
 */
function limitFor_(month, cats, txRows, budget) {
  const type = {};
  cats.forEach(c => (type[c.name] = c.type));
  const counted = {}, items = [];
  txRows.forEach(r => {
    if (!r[0] || type[String(r[3])] !== 'Income') return;
    const lm = limitMonthKey_(r[8]);
    if (lm === LIMIT_NONE) return;
    const date = dateKey_(r[1]);
    const m = /^\d{4}-\d{2}$/.test(lm) ? lm : (monthKey_(r[2]) || date.slice(0, 7));
    const amount = num_(r[4]);
    counted[m] = (counted[m] || 0) + amount;
    if (m === month) items.push({ id: String(r[0]), date: date, category: String(r[3]), amount: amount });
  });
  if (counted[month] !== undefined) {
    items.sort((a, b) => a.date.localeCompare(b.date));
    return { month: month, amount: counted[month], source: 'income', items: items };
  }
  const first = Object.keys(counted).sort()[0];
  if (!first || month < first) {
    const planned = cats.filter(c => c.type === 'Income').reduce((sum, c) => sum + (budget[c.name] || 0), 0);
    if (planned > 0) return { month: month, amount: planned, source: 'plan', items: [] };
  }
  return { month: month, amount: 0, source: 'none', items: [] };
}

function sheet_(name) {
  const s = SpreadsheetApp.getActive().getSheetByName(name);
  if (!s) throw new Error('Missing tab "' + name + '" in the spreadsheet.');
  return s;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }
function currentMonth_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM'); }
function checkMonth_(m) { if (!/^\d{4}-\d{2}$/.test(String(m))) throw new Error('Bad month: ' + m); }

/** Limit month cell as 'yyyy-MM' or 'none'. Sheets turns a hand-typed 2026-12 into a date, so accept that too. */
function limitMonthKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM');
  if (isSerial_(v)) return serialDate_(Number(v)).slice(0, 7);
  return String(v || '').trim();
}

/** A sheet date serial (days since 1899-12-30) as 'yyyy-MM-dd'. Imported rows can hold the plain number, e.g. 46296. */
function serialDate_(n) { return new Date(Date.UTC(1899, 11, 30) + Math.floor(n) * 864e5).toISOString().slice(0, 10); }
const isSerial_ = v => (typeof v === 'number' && v > 20000 && v < 80000) || (typeof v === 'string' && /^\d{5}(\.\d+)?$/.test(v.trim()));

function monthKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM');
  if (isSerial_(v)) return serialDate_(Number(v)).slice(0, 7);
  return String(v || '').trim();
}
/** A date cell as 'yyyy-MM-dd': a real date, a serial number (46296), or text ('2026-10-01'). */
function dateKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  if (isSerial_(v)) return serialDate_(Number(v));
  return String(v || '').trim();
}
/** Noon avoids the date shifting a day when the script and sheet time zones differ. */
function parseDate_(s) {
  const p = s.split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2], 12);
}
function num_(v) {
  if (typeof v === 'number') return v;
  return Number(String(v || '').replace(/[^\d-]/g, '')) || 0;
}
