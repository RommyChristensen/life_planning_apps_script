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
 * Category types: Income, Saving, Expense count toward the month's totals. Transfer (used for
 * "Credit Card Payment") moves money without being spending, so it is left out of every total.
 */

const TAB = { CAT: 'Categories', BUD: 'Budget', TX: 'Transactions', CARD: 'Credit Card', POCKET: 'Pockets' };
const TYPES = ['Income', 'Saving', 'Expense', 'Transfer'];
const CARD_PAY = 'Credit Card Payment';
const CARD_ACCT = 'Card';
const TX_COLS = 11;
const POCKET_IN = 'Pocket Top-up', POCKET_OUT = 'Pocket Withdrawal', POCKET_ADJ = 'Pocket Adjustment';
const LIMIT_NONE = 'none';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('My Budget')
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
  return {
    card: set ? cardForClient_(set, computeCard_(set, txRows, today)) : null,
    limit: limitFor_(month, categories, txRows, budget),
    pockets: pocketsData_(categories, txRows),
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
      if (moved) placeInGroup_(cats, cur);
      if (oldName !== name) renameEverywhere_(oldName, name);
    } else {
      placeInGroup_(cats, { group: group, name: name, type: c.type, active: true });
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

/* ------------------------------ Helpers ------------------------------ */

function getCategories_() {
  return rows_(TAB.CAT, 5)
    .filter(r => String(r[1]).trim())
    .map((r, i) => ({
      group: String(r[0]).trim() || 'Other',
      name: String(r[1]).trim(),
      type: TYPES.indexOf(String(r[2]).trim()) >= 0 ? String(r[2]).trim() : 'Expense',
      order: Number(r[3]) || 1000 + i,
      active: r[4] === true || String(r[4]).toUpperCase() === 'TRUE'
    }))
    .sort((a, b) => a.order - b.order);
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
  const last = s.getLastRow();
  if (last > 1) s.getRange(2, 1, last - 1, 5).clearContent();
  if (!cats.length) return;
  s.getRange(2, 1, cats.length, 5).setValues(cats.map((c, i) => [c.group, c.name, c.type, i + 1, !!c.active]));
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
  if (typeof v === 'number' && v > 20000) return Utilities.formatDate(new Date(Math.round((v - 25569) * 864e5) + 12 * 36e5), 'UTC', 'yyyy-MM');
  return String(v || '').trim();
}

function monthKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM');
  return String(v || '').trim();
}
function dateKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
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
