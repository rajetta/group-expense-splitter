const SUMMARY_SHEET = 'Summary & Settlements';
const EXPENSES_SHEET = 'Expenses';
const MAX_PARTICIPANTS = 14;
const PEOPLE_RANGE = 'B10:G23'; // Name, paid, share, net, status, family.
const NAMES_RANGE = 'B10:B23';
const FAMILY_RANGE = 'G10:G23'; // "Smith", or "Smith (pays)" for the family's payer.
const PAYS_SUFFIX = ' (pays)';
const FIRST_EXPENSE_ROW = 3;
const LAST_EXPENSE_ROW = 502; // The sheet's formulas stop here.
const INPUT_COLUMNS = 5 + MAX_PARTICIPANTS; // A:E details, then one checkbox per person.
const CATEGORIES = ['Food & Dining', 'Lodging', 'Transport', 'Groceries', 'Activities', 'Other'];

const MIN_PASSCODE_LENGTH = 8;
const MAX_FAILED_ATTEMPTS = 30;
const FAILED_WINDOW_SECONDS = 600;

const PAGE_URL = 'https://rajetta.github.io/group-expense-splitter/';
const MAX_GROUPS = 30;

// Id of the group this request is for. Empty means the original group, whose sheet
// holds this script. Others are stored as script properties: GROUP_<id> = {name, sheetId, passcode}.
let currentGroup = '';
let currentBook = null;

// The page is hosted separately and calls this script as a JSON API.
// The passcode lives in Project Settings > Script properties > PASSCODE.
const ACTIONS = {
  getAppData: () => getAppData(),
  addParticipant: args => addParticipant(args[0]),
  removeParticipant: args => removeParticipant(args[0]),
  addExpense: args => addExpense(args[0] || {}),
  deleteExpense: args => deleteExpense(args[0]),
  recordSettlement: args => recordSettlement(args[0], args[1], args[2], args[3]),
  saveFamily: args => saveFamily(args[0] || {}),
  removeFamily: args => removeFamily(args[0]),
  createGroup: args => createGroup(args[0] || {})
};

function doGet() {
  return json_({ ok: true, service: 'Group Expense Splitter' });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    currentGroup = String(req.group || '');
    const group = currentGroup ? readGroup_(currentGroup) : null;
    if (currentGroup && !group) {
      return json_({ ok: false, code: 'NO_GROUP', error: 'This group link is not valid. Check the link.' });
    }
    const denied = checkPasscode_(req.passcode, group);
    if (denied) return json_(denied);
    if (!Object.prototype.hasOwnProperty.call(ACTIONS, req.action)) throw new Error('Unknown action.');
    const args = Array.isArray(req.args) ? req.args : [];
    return json_({ ok: true, data: ACTIONS[req.action](args) });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  }
}

// Returns null when the passcode is right, otherwise the error response.
function checkPasscode_(given, group) {
  const expected = (group ? group.passcode : PropertiesService.getScriptProperties().getProperty('PASSCODE')) || '';
  const attemptsKey = 'failedAttempts' + currentGroup;
  if (expected.length < MIN_PASSCODE_LENGTH) {
    return { ok: false, code: 'NOT_CONFIGURED', error: 'The passcode has not been set up yet.' };
  }
  const cache = CacheService.getScriptCache();
  const failures = Number(cache.get(attemptsKey)) || 0;
  if (failures >= MAX_FAILED_ATTEMPTS) {
    return { ok: false, code: 'LOCKED', error: 'Too many wrong passcodes. Try again in 10 minutes.' };
  }
  if (String(given || '') === expected) return null;
  cache.put(attemptsKey, String(failures + 1), FAILED_WINDOW_SECONDS);
  return { ok: false, code: 'BAD_PASSCODE', error: 'Wrong passcode.' };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Stops typed text from being stored as a live spreadsheet formula.
function requirePlainText_(text) {
  if (/^[=+]/.test(text)) throw new Error('Text cannot start with = or +.');
  return text;
}

function book_() {
  if (!currentGroup) return SpreadsheetApp.getActiveSpreadsheet();
  if (!currentBook) {
    try {
      currentBook = SpreadsheetApp.openById(readGroup_(currentGroup).sheetId);
    } catch (e) {
      throw new Error('Could not open this group\'s sheet. It may have been deleted from Google Drive.');
    }
  }
  return currentBook;
}

function readGroup_(id) {
  if (!/^[a-z0-9]{10,24}$/.test(id)) return null;
  const saved = PropertiesService.getScriptProperties().getProperty('GROUP_' + id);
  return saved ? JSON.parse(saved) : null;
}

// Makes a new sheet from the blank template. The page picks the id, so a retry
// after a lost reply returns the same group instead of making a second one.
function createGroup(payload) {
  if (currentGroup) throw new Error('New groups can only be made from the original group.');
  const id = String(payload.id || '');
  const name = String(payload.name || '').trim();
  const passcode = String(payload.passcode || '');

  if (!/^[a-z0-9]{10,24}$/.test(id)) throw new Error('Reload the page and try again.');
  if (!name) throw new Error('Enter a group name.');
  requirePlainText_(name);
  if (name.length > 60) throw new Error('Group name must be 60 characters or fewer.');
  if (passcode.length < MIN_PASSCODE_LENGTH) {
    throw new Error('The passcode needs at least ' + MIN_PASSCODE_LENGTH + ' characters.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const existing = readGroup_(id);
    if (existing) return { id: id, name: existing.name };

    const props = PropertiesService.getScriptProperties();
    if (props.getKeys().filter(k => k.startsWith('GROUP_')).length >= MAX_GROUPS) {
      throw new Error('The limit of ' + MAX_GROUPS + ' groups has been reached.');
    }
    let template;
    try {
      template = SpreadsheetApp.openById(props.getProperty('TEMPLATE_ID'));
    } catch (e) {
      throw new Error('The blank template sheet is missing. Restore it from the Google Drive trash.');
    }

    const book = template.copy(name);
    const summarySheet = book.getSheetByName(SUMMARY_SHEET);
    summarySheet.getRange('B2').setValue(name);
    summarySheet.getRange('B3').setValue('App link: ' + PAGE_URL + '?g=' + id);
    SpreadsheetApp.flush();
    props.setProperty('GROUP_' + id, JSON.stringify({ name: name, sheetId: book.getId(), passcode: passcode }));
    return { id: id, name: name };
  } finally {
    lock.releaseLock();
  }
}

function readExpenseRows_(ss) {
  return ss.getSheetByName(EXPENSES_SHEET)
    .getRange(FIRST_EXPENSE_ROW, 1, LAST_EXPENSE_ROW - FIRST_EXPENSE_ROW + 1, INPUT_COLUMNS).getValues();
}

// Pass expenseRows when they were already read, to save a slow second read.
function getAppData(expenseRows) {
  const ss = book_();
  const summarySheet = ss.getSheetByName(SUMMARY_SHEET);

  const rawPeople = summarySheet.getRange(PEOPLE_RANGE).getValues();
  const participants = [];
  const slots = [];

  rawPeople.forEach((row, idx) => {
    const name = String(row[0] || '').trim();
    slots.push(name);
    if (name) {
      participants.push({
        slot: idx,
        name: name,
        paid: round2_(Number(row[1]) || 0),
        share: round2_(Number(row[2]) || 0),
        net: round2_(Number(row[3]) || 0),
        status: String(row[4] || 'Settled'),
        family: parseFamily_(row[5]).name,
        paysForFamily: parseFamily_(row[5]).pays
      });
    }
  });

  const families = buildFamilies_(participants);
  const expRange = expenseRows || readExpenseRows_(ss);
  const expenses = [];
  let totalSpend = 0;
  let expenseCount = 0;

  expRange.forEach((row, idx) => {
    const desc = String(row[1] || '').trim();
    const amount = Number(row[4]) || 0;
    if (!desc && amount === 0) return;

    const isSettlement = desc.startsWith('Settlement:');
    if (!isSettlement) {
      totalSpend += amount;
      expenseCount++;
    }

    const splitWith = [];
    for (let i = 0; i < MAX_PARTICIPANTS; i++) {
      if (row[5 + i] === true && slots[i]) {
        splitWith.push(slots[i]);
      }
    }

    expenses.push({
      rowNumber: idx + 3,
      date: formatDate_(row[0]),
      description: desc,
      category: isSettlement ? 'Settlement' : String(row[2] || 'Other'),
      paidBy: String(row[3] || ''),
      amount: round2_(amount),
      splitWith: splitWith,
      isSettlement: isSettlement
    });
  });

  expenses.reverse();

  return {
    title: ss.getName(),
    canCreateGroups: !currentGroup,
    categories: CATEGORIES,
    maxParticipants: MAX_PARTICIPANTS,
    participants: participants,
    families: families,
    settlements: computeSimplifiedSettlements_(settlingUnits_(participants, families)),
    expenses: expenses,
    stats: {
      totalSpend: round2_(totalSpend),
      expenseCount: expenseCount,
      activePeople: participants.length,
      avgPerPerson: participants.length ? round2_(totalSpend / participants.length) : 0
    }
  };
}

function addParticipant(rawName) {
  const name = String(rawName || '').trim();
  if (!name) throw new Error('Please enter a name.');
  requirePlainText_(name);
  if (name.length > 30) throw new Error('Name must be 30 characters or fewer.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = book_();
    const summarySheet = ss.getSheetByName(SUMMARY_SHEET);
    const values = summarySheet.getRange(NAMES_RANGE).getValues().flat().map(v => String(v || '').trim());

    if (values.some(v => v.toLowerCase() === name.toLowerCase())) {
      throw new Error(name + ' is already in the group.');
    }

    const emptyIdx = values.findIndex(v => v === '');
    if (emptyIdx === -1) {
      throw new Error('All ' + MAX_PARTICIPANTS + ' participant slots are full.');
    }

    summarySheet.getRange(10 + emptyIdx, 2).setValue(name);
    SpreadsheetApp.flush();
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

// Only clears the name cell. Anyone used in an expense must stay, because the
// sheet's balance formulas depend on their name and split column.
function removeParticipant(rawName) {
  const name = String(rawName || '').trim();
  if (!name) throw new Error('Choose someone to remove.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = book_();
    const summarySheet = ss.getSheetByName(SUMMARY_SHEET);
    const slot = summarySheet.getRange(NAMES_RANGE).getValues().flat()
      .findIndex(v => String(v || '').trim() === name);
    if (slot === -1) throw new Error(name + ' is not in the group.');

    const count = getAppData().expenses
      .filter(e => e.paidBy.trim() === name || e.splitWith.includes(name)).length;
    if (count > 0) {
      throw new Error(name + ' is in ' + count + ' history ' + (count === 1 ? 'entry' : 'entries') +
        '. Delete ' + (count === 1 ? 'it' : 'those') + ' first.');
    }

    summarySheet.getRange(10 + slot, 2).clearContent();
    summarySheet.getRange(10 + slot, 7).clearContent();
    SpreadsheetApp.flush();
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function addExpense(payload) {
  const desc = String(payload.description || '').trim();
  const category = String(payload.category || 'Other').trim();
  const paidBy = String(payload.paidBy || '').trim();
  const amount = parseFloat(payload.amount);
  const splitWith = Array.isArray(payload.splitWith) ? payload.splitWith : [];

  if (!desc) throw new Error('Description is required.');
  [desc, category, paidBy].forEach(requirePlainText_);
  if (!paidBy) throw new Error('Select who paid.');
  if (isNaN(amount) || amount <= 0) throw new Error('Enter a valid amount greater than 0.');
  if (splitWith.length === 0) throw new Error('Select at least one person to split with.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = book_();
    // A retry of an entry that did get saved must not add it twice.
    const cache = CacheService.getScriptCache();
    const entryKey = payload.id ? 'entry:' + String(payload.id).slice(0, 60) : '';
    if (entryKey && cache.get(entryKey)) return getAppData();

    const summarySheet = ss.getSheetByName(SUMMARY_SHEET);
    const expensesSheet = ss.getSheetByName(EXPENSES_SHEET);

    const slots = summarySheet.getRange(NAMES_RANGE).getValues().flat().map(v => String(v || '').trim());
    [paidBy, ...splitWith].forEach(name => {
      if (!slots.includes(name)) throw new Error(name + ' is no longer in the group.');
    });
    const checkboxes = slots.map(name => name !== '' && splitWith.includes(name));
    const dateVal = payload.date ? new Date(payload.date + 'T12:00:00') : new Date();

    const rows = readExpenseRows_(ss);
    const emptyOffset = rows.findIndex(row => String(row[1] || '').trim() === '');
    if (emptyOffset === -1) throw new Error('The expense sheet is full (' + rows.length + ' entries).');
    const targetRow = emptyOffset + FIRST_EXPENSE_ROW;

    const rowValues = [dateVal, desc, category, paidBy, round2_(amount), ...checkboxes];
    expensesSheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);

    SpreadsheetApp.flush();
    if (entryKey) cache.put(entryKey, '1', 21600);
    rows[emptyOffset] = rowValues;
    return getAppData(rows);
  } finally {
    lock.releaseLock();
  }
}

function deleteExpense(rowNumber) {
  const row = parseInt(rowNumber, 10);
  if (isNaN(row) || row < FIRST_EXPENSE_ROW || row > LAST_EXPENSE_ROW) throw new Error('Invalid expense row.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = book_();
    const expensesSheet = ss.getSheetByName(EXPENSES_SHEET);
    expensesSheet.getRange(row, 1, 1, 5).clearContent();
    expensesSheet.getRange(row, 6, 1, MAX_PARTICIPANTS).setValues([Array(MAX_PARTICIPANTS).fill(false)]);
    SpreadsheetApp.flush();
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function recordSettlement(fromName, toName, amount, id) {
  const pay = round2_(parseFloat(amount));
  if (!fromName || !toName || isNaN(pay) || pay <= 0) {
    throw new Error('Invalid settlement details.');
  }

  return addExpense({
    id: id,
    date: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    description: 'Settlement: ' + fromName + ' → ' + toName,
    category: 'Other',
    paidBy: fromName,
    amount: pay,
    splitWith: [toName]
  });
}

function parseFamily_(cell) {
  const text = String(cell || '').trim();
  const name = text.replace(/\s*\(pays\)$/i, '').trim();
  return { name: name, pays: name !== '' && name !== text };
}

function buildFamilies_(participants) {
  const byName = new Map();
  participants.filter(p => p.family).forEach(p => {
    const key = p.family.toLowerCase();
    if (!byName.has(key)) byName.set(key, { name: p.family, payer: '', members: [], net: 0 });
    const family = byName.get(key);
    family.members.push(p.name);
    family.net = round2_(family.net + p.net);
    if (p.paysForFamily && !family.payer) family.payer = p.name;
  });
  const families = [...byName.values()];
  families.forEach(f => { if (!f.payer) f.payer = f.members[0]; });
  return families;
}

// Each family settles as one unit, through its payer. Everyone else settles alone.
function settlingUnits_(participants, families) {
  return families.map(f => ({ name: f.payer, net: f.net }))
    .concat(participants.filter(p => !p.family).map(p => ({ name: p.name, net: p.net })));
}

// oldName is the family being edited, or empty for a new one.
function saveFamily(payload) {
  const oldName = String(payload.oldName || '').trim().toLowerCase();
  const name = String(payload.name || '').trim();
  const payer = String(payload.payer || '').trim();
  const members = Array.isArray(payload.members) ? payload.members : [];

  if (!name) throw new Error('Enter a family name.');
  requirePlainText_(name);
  if (name.length > 30) throw new Error('Family name must be 30 characters or fewer.');
  if (parseFamily_(name).name !== name) throw new Error('Family name cannot end with (pays).');
  if (members.length < 2) throw new Error('Choose at least two people.');
  if (!members.includes(payer)) throw new Error('Choose who pays for the family.');

  return updateFamilies_((names, cells) => {
    members.forEach(m => {
      if (!names.includes(m)) throw new Error(m + ' is no longer in the group.');
    });
    return names.map((person, i) => {
      const current = parseFamily_(cells[i]).name;
      const key = current.toLowerCase();
      const mine = key !== '' && key === oldName;
      if (person && !mine && key === name.toLowerCase()) throw new Error('There is already a family called ' + current + '.');
      if (!members.includes(person)) return mine ? '' : cells[i];
      if (current && !mine) throw new Error(person + ' is already in ' + current + '.');
      return person === payer ? name + PAYS_SUFFIX : name;
    });
  });
}

function removeFamily(rawName) {
  const key = String(rawName || '').trim().toLowerCase();
  if (!key) throw new Error('Choose a family to remove.');
  return updateFamilies_((names, cells) => cells.map(c => parseFamily_(c).name.toLowerCase() === key ? '' : c));
}

function updateFamilies_(change) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = book_().getSheetByName(SUMMARY_SHEET);
    const read = range => sheet.getRange(range).getValues().flat().map(v => String(v || '').trim());
    const cells = change(read(NAMES_RANGE), read(FAMILY_RANGE));
    sheet.getRange(FAMILY_RANGE).setValues(cells.map(c => [c]));
    SpreadsheetApp.flush();
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function computeSimplifiedSettlements_(participants) {
  const debtors = [];
  const creditors = [];

  participants.forEach(p => {
    const net = round2_(p.net);
    if (net < -0.01) debtors.push({ name: p.name, amount: Math.abs(net) });
    else if (net > 0.01) creditors.push({ name: p.name, amount: net });
  });

  debtors.sort((a, b) => b.amount - a.amount);
  creditors.sort((a, b) => b.amount - a.amount);

  const transfers = [];
  let i = 0, j = 0;

  while (i < debtors.length && j < creditors.length) {
    const pay = round2_(Math.min(debtors[i].amount, creditors[j].amount));
    if (pay > 0.009) {
      transfers.push({ from: debtors[i].name, to: creditors[j].name, amount: pay });
    }
    debtors[i].amount = round2_(debtors[i].amount - pay);
    creditors[j].amount = round2_(creditors[j].amount - pay);

    if (debtors[i].amount <= 0.01) i++;
    if (creditors[j].amount <= 0.01) j++;
  }

  return transfers;
}

function round2_(n) {
  return Math.round((Number(n) + Number.EPSILON) * 100) / 100;
}

function formatDate_(val) {
  if (val instanceof Date && !isNaN(val)) {
    // Local getters already use the script's time zone, and Utilities.formatDate is slow per row.
    const pad = n => String(n).padStart(2, '0');
    return val.getFullYear() + '-' + pad(val.getMonth() + 1) + '-' + pad(val.getDate());
  }
  return String(val || '');
}
