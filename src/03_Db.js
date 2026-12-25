/**
 * 03_Db.js
 * Unlimited normalized CRUD for Transactions, Accounts, Categories, Budgets, Settings,
 * plus Audit_Log and server-side permission/scope enforcement.
 */

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('BUSY · Server is busy, please try again in a moment.');
  }
  try {
    return fn();
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}

function safeCellText_(val) {
  const s = String(val === null || val === undefined ? '' : val).trim();
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

function toPositiveAmount_(val) {
  const n = Number(val);
  if (!Number.isFinite(n) || n <= 0) {
    throw new Error('VALIDATION · Amount must be a number greater than 0.');
  }
  return Math.round(n * 100) / 100;
}

function toSignedAmount_(val) {
  const n = Number(val);
  if (!Number.isFinite(n)) {
    throw new Error('VALIDATION · Invalid numeric value.');
  }
  return Math.round(n * 100) / 100;
}

function normalizeDateStr_(raw) {
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    return Utilities.formatDate(raw, APP_META.timeZone, 'yyyy-MM-dd');
  }
  const s = String(raw || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    throw new Error('VALIDATION · Date must be in YYYY-MM-DD format.');
  }
  return s;
}

function monthFromDateStr_(dateStr) {
  return Number(dateStr.slice(5, 7));
}

function auditLog_(ss, actorEmail, action, entityType, entityId, beforeObj, afterObj) {
  ss.getSheetByName(TABS.AUDIT_LOG).appendRow([
    Utilities.getUuid(),
    new Date().toISOString(),
    String(actorEmail || ''),
    String(action || ''),
    String(entityType || ''),
    String(entityId || ''),
    beforeObj ? JSON.stringify(beforeObj) : '',
    afterObj ? JSON.stringify(afterObj) : ''
  ]);
}

function readSettingsMap_(ss) {
  const sh = ss.getSheetByName(TABS.SETTINGS);
  const last = sh.getLastRow();
  const map = {};
  if (last < 2) return map;
  const vals = sh.getRange(2, 1, last - 1, 2).getValues();
  vals.forEach(r => {
    const k = String(r[0] || '').trim();
    if (k) map[k] = String(r[1] ?? '');
  });
  return map;
}

function upsertSetting_(ss, key, value, description) {
  const sh = ss.getSheetByName(TABS.SETTINGS);
  const last = sh.getLastRow();
  const nowIso = new Date().toISOString();
  if (last >= 2) {
    const keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim() === key) {
        sh.getRange(i + 2, 2).setValue(String(value));
        sh.getRange(i + 2, 4).setValue(nowIso);
        return;
      }
    }
  }
  sh.appendRow([key, String(value), String(description || ''), nowIso]);
}

function assertBookUnlocked_(ss) {
  const s = readSettingsMap_(ss);
  if (s.book_locked === 'true') {
    throw new Error('BOOK_LOCKED · This accounting book is currently locked by Admin.');
  }
}

function setBookLocked_(actor, locked) {
  requireAdmin_(actor);
  return withLock_(() => {
    const ss = getBook_();
    const s = readSettingsMap_(ss);
    const rev = Number(s.lock_revision || 0) + 1;
    upsertSetting_(ss, 'book_locked', locked ? 'true' : 'false', 'True prevents write operations');
    upsertSetting_(ss, 'lock_revision', String(rev), 'Monotonic counter for book lock state');
    auditLog_(ss, actor.email, locked ? 'lock_book' : 'unlock_book', 'setting', 'book_locked', { locked: s.book_locked === 'true' }, { locked: Boolean(locked), rev });
    return { bookLocked: Boolean(locked), lockRevision: rev };
  });
}

/* ==================== MASTER READERS ==================== */

function readAccountsAll_(ss) {
  const sh = ss.getSheetByName(TABS.ACCOUNTS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS[TABS.ACCOUNTS].length).getValues().map((r, i) => ({
    rowNumber: i + 2,
    accountId: String(r[0] || ''),
    name: String(r[1] || ''),
    group: String(r[2] || 'bank'),
    openingBalance: Number(r[3] || 0),
    bgColor: String(r[4] || '#e2e8f0'),
    fgColor: String(r[5] || '#0f172a'),
    isActive: r[6] === true || String(r[6]).toUpperCase() === 'TRUE',
    sortOrder: Number(r[7] || i + 1)
  })).filter(a => a.accountId);
}

function readCategoriesAll_(ss) {
  const sh = ss.getSheetByName(TABS.CATEGORIES);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS[TABS.CATEGORIES].length).getValues().map((r, i) => ({
    rowNumber: i + 2,
    categoryId: String(r[0] || ''),
    type: String(r[1] || 'expense'),
    name: String(r[2] || ''),
    bgColor: String(r[3] || '#e2e8f0'),
    fgColor: String(r[4] || '#0f172a'),
    isActive: r[5] === true || String(r[5]).toUpperCase() === 'TRUE',
    sortOrder: Number(r[6] || i + 1)
  })).filter(c => c.categoryId);
}

function readBudgetsAll_(ss) {
  const sh = ss.getSheetByName(TABS.BUDGETS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS[TABS.BUDGETS].length).getValues().map(r => ({
    budgetKey: String(r[0] || ''),
    year: Number(r[1] || 0),
    month: Number(r[2] || 0),
    categoryId: String(r[3] || ''),
    amount: Number(r[4] || 0),
    updatedBy: String(r[5] || ''),
    updatedAt: String(r[6] || '')
  })).filter(b => b.budgetKey);
}

function readTransactionsAll_(ss) {
  const sh = ss.getSheetByName(TABS.TRANSACTIONS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS[TABS.TRANSACTIONS].length).getValues().map((r, i) => ({
    rowNumber: i + 2,
    txId: String(r[0] || ''),
    date: r[1] instanceof Date ? Utilities.formatDate(r[1], APP_META.timeZone, 'yyyy-MM-dd') : String(r[1] || ''),
    month: Number(r[2] || 0),
    type: String(r[3] || ''),
    categoryId: String(r[4] || ''),
    fromAccountId: String(r[5] || ''),
    toAccountId: String(r[6] || ''),
    partyName: String(r[7] || ''),
    amount: Number(r[8] || 0),
    note: String(r[9] || ''),
    status: String(r[10] || 'active'),
    createdBy: String(r[11] || '').toLowerCase(),
    updatedBy: String(r[12] || '').toLowerCase(),
    updatedAt: String(r[13] || '')
  })).filter(t => t.txId);
}

function accountAllowedForUser_(actor, accountId) {
  if (actor.role === 'admin') return true;
  if (!actor.allowedAccounts || !actor.allowedAccounts.length) return true;
  return !accountId || actor.allowedAccounts.includes(accountId);
}

/* ==================== BOOTSTRAP & DASHBOARD ==================== */

function getBootstrapData_(actor, month) {
  const ss = getBook_();
  const settings = readSettingsMap_(ss);
  const targetMonth = Number(month) >= 1 && Number(month) <= 12
    ? Number(month)
    : Number(Utilities.formatDate(new Date(), APP_META.timeZone, 'M'));

  const accounts = readAccountsAll_(ss)
    .filter(a => a.isActive !== false && accountAllowedForUser_(actor, a.accountId))
    .map(({ rowNumber, ...rest }) => rest);
  const categories = readCategoriesAll_(ss)
    .filter(c => c.isActive !== false)
    .map(({ rowNumber, ...rest }) => rest);
  const budgets = readBudgetsAll_(ss).filter(b => b.month === targetMonth);

  const txAll = readTransactionsAll_(ss).filter(t => t.status === 'active');
  const visibleTx = txAll.filter(t => {
    if (actor.role !== 'admin' && actor.permissions.tx_own_only && t.createdBy !== actor.email) {
      return false;
    }
    return accountAllowedForUser_(actor, t.fromAccountId) && accountAllowedForUser_(actor, t.toAccountId);
  });

  // Compute ending balances up to targetMonth
  const balances = {};
  const currentBalances = {};
  accounts.forEach(a => {
    balances[a.accountId] = a.openingBalance;
    currentBalances[a.accountId] = a.openingBalance;
  });
  let monthIncome = 0;
  let monthExpense = 0;

  visibleTx.forEach(t => {
    if (t.toAccountId && Object.prototype.hasOwnProperty.call(currentBalances, t.toAccountId)) {
      currentBalances[t.toAccountId] += t.amount;
    }
    if (t.fromAccountId && Object.prototype.hasOwnProperty.call(currentBalances, t.fromAccountId)) {
      currentBalances[t.fromAccountId] -= t.amount;
    }
    if (t.month <= targetMonth) {
      if (t.toAccountId && Object.prototype.hasOwnProperty.call(balances, t.toAccountId)) {
        balances[t.toAccountId] += t.amount;
      }
      if (t.fromAccountId && Object.prototype.hasOwnProperty.call(balances, t.fromAccountId)) {
        balances[t.fromAccountId] -= t.amount;
      }
    }
    if (t.month === targetMonth) {
      if (t.type === 'income') monthIncome += t.amount;
      if (t.type === 'expense') monthExpense += t.amount;
    }
  });

  const currentAvailableBalance = Math.round(
    accounts
      .filter(a => a.group !== 'debt' && a.group !== 'receivable')
      .reduce((s, a) => s + (currentBalances[a.accountId] || 0), 0) * 100
  ) / 100;


  const canSeeTx = actor.role === 'admin' || actor.permissions.tx_view;
  const monthTx = canSeeTx
    ? visibleTx.filter(t => t.month === targetMonth).map(({ rowNumber, ...rest }) => rest).reverse()
    : [];

  return {
    meta: getVersionInfo_(),
    user: publicUser_(actor),
    settings,
    month: targetMonth,
    accounts: accounts.map(a => ({ ...a, balance: Math.round((balances[a.accountId] || 0) * 100) / 100 })),
    categories,
    budgets,
    summary: {
      monthIncome: Math.round(monthIncome * 100) / 100,
      monthExpense: Math.round(monthExpense * 100) / 100,
      netCashflow: Math.round((monthIncome - monthExpense) * 100) / 100,
      currentAvailableBalance
    },
    knownParties: (() => {
      const seen = new Map();
      const addP = (raw) => {
        const clean = String(raw || '').trim()
          .replace(/\s*[-–—]\s*(bayar|lunas|cicil|cicilan|pelunasan|tambah|tambahan|hutang|piutang|pay|paid|repay|repayment)\b.*$/i, '')
          .replace(/\s+/g, ' ').trim();
        if (!clean || clean === '(Tanpa Pihak)') return;
        const k = clean.toLowerCase();
        if (!seen.has(k)) seen.set(k, clean);
      };
      const opSh = ss.getSheetByName(TABS.DEBT_OPENING);
      if (opSh && opSh.getLastRow() >= 2) {
        opSh.getRange(2, 1, opSh.getLastRow() - 1, 1).getValues().forEach(r => addP(r[0]));
      }
      visibleTx.forEach(t => addP(t.partyName));
      return Array.from(seen.values()).sort((a, b) => a.localeCompare(b));
    })(),
    transactions: monthTx
  };
}

/* ==================== MASTER WRITES (UNLIMITED) ==================== */

function saveAccount_(actor, payload) {
  requirePerm_(actor, 'master_manage');
  return withLock_(() => {
    const ss = getBook_();
    assertBookUnlocked_(ss);
    const sh = ss.getSheetByName(TABS.ACCOUNTS);
    const name = safeCellText_(payload && payload.name);
    if (!name) throw new Error('VALIDATION · Account name is required.');
    const group = ['cash', 'bank', 'ewallet', 'debt', 'receivable'].includes(payload.group) ? payload.group : 'bank';
    const opening = toSignedAmount_(payload.openingBalance || 0);
    const bg = String(payload.bgColor || '#e2e8f0').trim();
    const fg = String(payload.fgColor || '#0f172a').trim();
    const isActive = payload.isActive !== false;

    const all = readAccountsAll_(ss);
    const existing = payload.accountId ? all.find(a => a.accountId === payload.accountId) : null;

    if (existing) {
      const sortOrder = Number(payload.sortOrder || existing.sortOrder);
      sh.getRange(existing.rowNumber, 2, 1, 7).setValues([[name, group, opening, bg, fg, isActive, sortOrder]]);
      const after = { accountId: existing.accountId, name, group, openingBalance: opening, bgColor: bg, fgColor: fg, isActive, sortOrder };
      auditLog_(ss, actor.email, 'update', 'account', existing.accountId, existing, after);
      return after;
    }

    const accountId = 'acc_' + Utilities.getUuid().slice(0, 8);
    const sortOrder = Number(payload.sortOrder || all.length + 1);
    sh.appendRow([accountId, name, group, opening, bg, fg, isActive, sortOrder]);
    const created = { accountId, name, group, openingBalance: opening, bgColor: bg, fgColor: fg, isActive, sortOrder };
    auditLog_(ss, actor.email, 'create', 'account', accountId, null, created);
    return created;
  });
}

function saveCategory_(actor, payload) {
  requirePerm_(actor, 'master_manage');
  return withLock_(() => {
    const ss = getBook_();
    assertBookUnlocked_(ss);
    const sh = ss.getSheetByName(TABS.CATEGORIES);
    const name = safeCellText_(payload && payload.name);
    if (!name) throw new Error('VALIDATION · Category name is required.');
    const type = payload.type === 'income' ? 'income' : 'expense';
    const bg = String(payload.bgColor || '#e2e8f0').trim();
    const fg = String(payload.fgColor || '#0f172a').trim();
    const isActive = payload.isActive !== false;

    const all = readCategoriesAll_(ss);
    const existing = payload.categoryId ? all.find(c => c.categoryId === payload.categoryId) : null;

    if (existing) {
      const sortOrder = Number(payload.sortOrder || existing.sortOrder);
      sh.getRange(existing.rowNumber, 2, 1, 6).setValues([[type, name, bg, fg, isActive, sortOrder]]);
      const after = { categoryId: existing.categoryId, type, name, bgColor: bg, fgColor: fg, isActive, sortOrder };
      auditLog_(ss, actor.email, 'update', 'category', existing.categoryId, existing, after);
      return after;
    }

    const categoryId = 'cat_' + Utilities.getUuid().slice(0, 8);
    const sortOrder = Number(payload.sortOrder || all.length + 1);
    sh.appendRow([categoryId, type, name, bg, fg, isActive, sortOrder]);
    const created = { categoryId, type, name, bgColor: bg, fgColor: fg, isActive, sortOrder };
    auditLog_(ss, actor.email, 'create', 'category', categoryId, null, created);
    return created;
  });
}

function saveBudget_(actor, year, month, categoryId, amount) {
  requirePerm_(actor, 'budget_manage');
  return withLock_(() => {
    const ss = getBook_();
    assertBookUnlocked_(ss);
    const y = Number(year);
    const m = Number(month);
    if (!Number.isInteger(y) || y < 1900 || y > 2100) throw new Error('VALIDATION · Invalid year.');
    if (!Number.isInteger(m) || m < 1 || m > 12) throw new Error('VALIDATION · Invalid month.');
    const amt = toSignedAmount_(amount);
    if (amt < 0) throw new Error('VALIDATION · Budget cannot be negative.');
    const key = y + '-' + String(m).padStart(2, '0') + '|' + String(categoryId || '').trim();
    const nowIso = new Date().toISOString();

    const sh = ss.getSheetByName(TABS.BUDGETS);
    const last = sh.getLastRow();
    if (last >= 2) {
      const keys = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < keys.length; i++) {
        if (String(keys[i][0]) === key) {
          sh.getRange(i + 2, 5, 1, 3).setValues([[amt, actor.email, nowIso]]);
          auditLog_(ss, actor.email, 'update', 'budget', key, null, { amount: amt });
          return { budgetKey: key, year: y, month: m, categoryId, amount: amt };
        }
      }
    }
    sh.appendRow([key, y, m, categoryId, amt, actor.email, nowIso]);
    auditLog_(ss, actor.email, 'create', 'budget', key, null, { amount: amt });
    return { budgetKey: key, year: y, month: m, categoryId, amount: amt };
  });
}

/* ==================== TRANSACTION WRITES (UNLIMITED) ==================== */

function createTransaction_(actor, payload) {
  requirePerm_(actor, 'tx_create');
  return withLock_(() => {
    const ss = getBook_();
    assertBookUnlocked_(ss);

    const date = normalizeDateStr_(payload.date);
    const month = monthFromDateStr_(date);
    const type = String(payload.type || '').trim();
    if (!['expense', 'income', 'transfer'].includes(type)) {
      throw new Error('VALIDATION · Type must be expense, income, or transfer.');
    }
    const amount = toPositiveAmount_(payload.amount);
    const categoryId = type === 'transfer' ? '' : String(payload.categoryId || '').trim();
    const fromAccountId = type === 'income' ? '' : String(payload.fromAccountId || '').trim();
    const toAccountId = type === 'expense' ? '' : String(payload.toAccountId || '').trim();
    const partyName = safeCellText_(payload.partyName || '');
    const note = safeCellText_(payload.note || '');

    if (type === 'expense' && (!fromAccountId || !categoryId)) throw new Error('VALIDATION · Expense needs account and category.');
    if (type === 'income' && (!toAccountId || !categoryId)) throw new Error('VALIDATION · Income needs account and category.');
    if (type === 'transfer' && (!fromAccountId || !toAccountId || fromAccountId === toAccountId)) {
      throw new Error('VALIDATION · Transfer needs two different accounts.');
    }
    if (!accountAllowedForUser_(actor, fromAccountId) || !accountAllowedForUser_(actor, toAccountId)) {
      throw new Error('PERM_DENIED · Account not allowed for this user.');
    }

    const txId = Utilities.getUuid();
    const nowIso = new Date().toISOString();
    const row = [txId, date, month, type, categoryId, fromAccountId, toAccountId, partyName, amount, note, 'active', actor.email, actor.email, nowIso];
    ss.getSheetByName(TABS.TRANSACTIONS).appendRow(row);

    const created = { txId, date, month, type, categoryId, fromAccountId, toAccountId, partyName, amount, note, status: 'active', createdBy: actor.email, updatedBy: actor.email, updatedAt: nowIso };
    auditLog_(ss, actor.email, 'create', 'transaction', txId, null, created);
    return created;
  });
}

function updateTransaction_(actor, txId, payload) {
  requirePerm_(actor, 'tx_edit');
  return withLock_(() => {
    const ss = getBook_();
    assertBookUnlocked_(ss);

    const all = readTransactionsAll_(ss);
    const existing = all.find(t => t.txId === txId && t.status === 'active');
    if (!existing) throw new Error('NOT_FOUND · Transaction not found.');
    if (actor.role !== 'admin' && actor.permissions.tx_own_only && existing.createdBy !== actor.email) {
      throw new Error('PERM_DENIED · You can only edit your own transactions.');
    }

    const date = normalizeDateStr_(payload.date || existing.date);
    const month = monthFromDateStr_(date);
    const type = ['expense', 'income', 'transfer'].includes(payload.type) ? payload.type : existing.type;
    const amount = toPositiveAmount_(payload.amount !== undefined ? payload.amount : existing.amount);
    const categoryId = type === 'transfer' ? '' : String(payload.categoryId !== undefined ? payload.categoryId : existing.categoryId).trim();
    const fromAccountId = type === 'income' ? '' : String(payload.fromAccountId !== undefined ? payload.fromAccountId : existing.fromAccountId).trim();
    const toAccountId = type === 'expense' ? '' : String(payload.toAccountId !== undefined ? payload.toAccountId : existing.toAccountId).trim();
    const partyName = safeCellText_(payload.partyName !== undefined ? payload.partyName : existing.partyName);
    const note = safeCellText_(payload.note !== undefined ? payload.note : existing.note);
    const nowIso = new Date().toISOString();

    if (!accountAllowedForUser_(actor, fromAccountId) || !accountAllowedForUser_(actor, toAccountId)) {
      throw new Error('PERM_DENIED · Account not allowed for this user.');
    }

    const sh = ss.getSheetByName(TABS.TRANSACTIONS);
    sh.getRange(existing.rowNumber, 2, 1, 13).setValues([[
      date, month, type, categoryId, fromAccountId, toAccountId, partyName, amount, note, 'active', existing.createdBy, actor.email, nowIso
    ]]);

    const after = { txId, date, month, type, categoryId, fromAccountId, toAccountId, partyName, amount, note, status: 'active', createdBy: existing.createdBy, updatedBy: actor.email, updatedAt: nowIso };
    auditLog_(ss, actor.email, 'update', 'transaction', txId, existing, after);
    return after;
  });
}

function deleteTransaction_(actor, txId) {
  requirePerm_(actor, 'tx_delete');
  return withLock_(() => {
    const ss = getBook_();
    assertBookUnlocked_(ss);

    const all = readTransactionsAll_(ss);
    const existing = all.find(t => t.txId === txId && t.status === 'active');
    if (!existing) throw new Error('NOT_FOUND · Transaction not found.');
    if (actor.role !== 'admin' && actor.permissions.tx_own_only && existing.createdBy !== actor.email) {
      throw new Error('PERM_DENIED · You can only delete your own transactions.');
    }

    const nowIso = new Date().toISOString();
    const sh = ss.getSheetByName(TABS.TRANSACTIONS);
    sh.getRange(existing.rowNumber, 11, 1, 4).setValues([['deleted', existing.createdBy, actor.email, nowIso]]);
    auditLog_(ss, actor.email, 'delete', 'transaction', txId, existing, { status: 'deleted', updatedBy: actor.email, updatedAt: nowIso });
    return { txId, status: 'deleted' };
  });
}
/* ==================== DEBT & RECEIVABLE LEDGER ==================== */

function getDebtLedger_(actor) {
  requirePerm_(actor, 'report_view');
  const ss = getBook_();
  const accounts = readAccountsAll_(ss).filter(a => accountAllowedForUser_(actor, a.accountId));
  const recIds = new Set(accounts.filter(a => a.group === 'receivable').map(a => a.accountId));
  const debtIds = new Set(accounts.filter(a => a.group === 'debt').map(a => a.accountId));

  const recMap = new Map();
  const debtMap = new Map();
  const normalizeParty_ = (raw) => {
    let s = String(raw || '').trim();
    if (!s) return '(Tanpa Pihak)';
    s = s.replace(/\s*[-–—]\s*(bayar|lunas|cicil|cicilan|pelunasan|tambah|tambahan|hutang|piutang|pay|paid|repay|repayment)\b.*$/i, '').trim();
    return s.replace(/\s+/g, ' ') || '(Tanpa Pihak)';
  };
  const ensure = (map, party) => {
    const display = normalizeParty_(party);
    const key = display.toLowerCase();
    if (!map.has(key)) map.set(key, { party: display, opening: 0, added: 0, repaid: 0, balance: 0 });
    return map.get(key);
  };

  // 1. Seed opening balances from previous year (Debt_Opening tab)
  const opSh = ss.getSheetByName(TABS.DEBT_OPENING);
  if (opSh && opSh.getLastRow() >= 2) {
    const opRows = opSh.getRange(2, 1, opSh.getLastRow() - 1, 4).getValues();
    opRows.forEach(r => {
      const party = String(r[0] || '').trim();
      const kind = String(r[1] || '').trim().toLowerCase();
      const bal = Number(r[2] || 0);
      if (!party || !Number.isFinite(bal) || bal === 0) return;
      if (kind === 'receivable') {
        const x = ensure(recMap, party);
        x.opening += bal; x.balance += bal;
      } else if (kind === 'debt') {
        const x = ensure(debtMap, party);
        x.opening += bal; x.balance += bal;
      }
    });
  }

  // 2. Layer all active transactions from the current year
  const txAll = readTransactionsAll_(ss).filter(t => t.status === 'active');
  const visible = txAll.filter(t => {
    if (actor.role !== 'admin' && actor.permissions.tx_own_only && t.createdBy !== actor.email) return false;
    return accountAllowedForUser_(actor, t.fromAccountId) && accountAllowedForUser_(actor, t.toAccountId);
  });

  visible.forEach(t => {
    if (recIds.has(t.toAccountId)) {
      const r = ensure(recMap, t.partyName);
      r.added += t.amount; r.balance += t.amount;
    }
    if (recIds.has(t.fromAccountId)) {
      const r = ensure(recMap, t.partyName);
      r.repaid += t.amount; r.balance -= t.amount;
    }
    if (debtIds.has(t.fromAccountId)) {
      const d = ensure(debtMap, t.partyName);
      d.added += t.amount; d.balance += t.amount;
    }
    if (debtIds.has(t.toAccountId)) {
      const d = ensure(debtMap, t.partyName);
      d.repaid += t.amount; d.balance -= t.amount;
    }
  });

  const roundList = (map) => Array.from(map.values())
    .map(x => ({
      party: x.party,
      opening: Math.round(x.opening * 100) / 100,
      added: Math.round(x.added * 100) / 100,
      repaid: Math.round(x.repaid * 100) / 100,
      balance: Math.round(x.balance * 100) / 100
    }))
    .sort((a, b) => Math.abs(b.balance) - Math.abs(a.balance));

  return {
    receivables: roundList(recMap),
    debts: roundList(debtMap)
  };
}
/**
 * Rollover ledger to nextYear by cloning current book:
 * - Updates Accounts opening_balance to ending balance of current year
 * - Replaces Debt_Opening with non-zero ending balances per party
 * - Clears Transactions, Access_Requests, Audit_Log (adds 1 rollover log)
 * - Shifts Budgets year to nextYear as starting template
 * - Updates Settings (book_year, book_locked=FALSE, lock_revision=0)
 * - Stores { year: spreadsheetId } in ScriptProperties (YEAR_BOOKS_JSON)
 */
function rolloverToNextYear_(actor, nextYear, lockOldBook) {
  if (!actor || actor.role !== 'admin') {
    throw new Error('Hanya Super Admin yang dapat membuat buku tahun baru.');
  }
  const yr = Number(nextYear);
  if (!Number.isInteger(yr) || yr < 2000 || yr > 2100) {
    throw new Error('Tahun buku tidak valid.');
  }

  const props = PropertiesService.getScriptProperties();
  let yearMap = {};
  try {
    yearMap = JSON.parse(props.getProperty('YEAR_BOOKS_JSON') || '{}');
  } catch (e) { yearMap = {}; }

  const oldSs = getBook_();
  const oldId = oldSs.getId();
  const oldYear = Number(getSettingValue_(oldSs, 'book_year') || (yr - 1));
  if (!yearMap[String(oldYear)]) yearMap[String(oldYear)] = oldId;
  if (yearMap[String(yr)]) {
    throw new Error('Buku untuk tahun ' + yr + ' sudah ada.');
  }

  // 1. Hitung saldo akhir per akun dari buku lama
  const accounts = readAccountsAll_(oldSs);
  const balMap = new Map();
  accounts.forEach(a => balMap.set(a.accountId, Number(a.openingBalance || 0)));

  const txActive = readTransactionsAll_(oldSs).filter(t => t.status === 'active');
  txActive.forEach(t => {
    const amt = Number(t.amount || 0);
    if (t.fromAccountId && balMap.has(t.fromAccountId)) {
      balMap.set(t.fromAccountId, balMap.get(t.fromAccountId) - amt);
    }
    if (t.toAccountId && balMap.has(t.toAccountId)) {
      balMap.set(t.toAccountId, balMap.get(t.toAccountId) + amt);
    }
  });

  // 2. Hitung saldo akhir Hutang & Piutang per pihak
  const debtLedger = getDebtLedger_(actor);
  const nowIso = new Date().toISOString();

  // 3. Gandakan spreadsheet lama agar semua rumus & tab tetap identik
  const newSs = oldSs.copy('Jurnal Keuangan v1.0 (' + yr + ')');
  const newId = newSs.getId();
  try {
    const parents = DriveApp.getFileById(oldId).getParents();
    if (parents.hasNext()) {
      DriveApp.getFileById(newId).moveTo(parents.next());
    }
  } catch (e) { /* biarkan di lokasi default jika folder tidak terbaca */ }

  // 4. Update Accounts opening_balance di buku baru
  const accSh = newSs.getSheetByName(TABS.ACCOUNTS);
  if (accSh && accSh.getLastRow() >= 2) {
    const n = accSh.getLastRow() - 1;
    const accRows = accSh.getRange(2, 1, n, 4).getValues();
    const newOpening = accRows.map(r => {
      const id = String(r[0] || '').trim();
      const endBal = balMap.has(id) ? Math.round(balMap.get(id) * 100) / 100 : Number(r[3] || 0);
      return [endBal];
    });
    accSh.getRange(2, 4, n, 1).setValues(newOpening);
  }

  // 5. Ganti isi Debt_Opening dengan sisa akhir per pihak
  const opSh = newSs.getSheetByName(TABS.DEBT_OPENING);
  if (opSh) {
    if (opSh.getLastRow() >= 2) {
      opSh.getRange(2, 1, opSh.getLastRow() - 1, Math.max(opSh.getLastColumn(), 5)).clearContent();
    }
    const carryRows = [];
    (debtLedger.receivables || []).forEach(x => {
      if (Number(x.balance || 0) !== 0) {
        carryRows.push([x.party, 'receivable', Number(x.balance), 'Saldo awal dari ' + oldYear, nowIso]);
      }
    });
    (debtLedger.debts || []).forEach(x => {
      if (Number(x.balance || 0) !== 0) {
        carryRows.push([x.party, 'debt', Number(x.balance), 'Saldo awal dari ' + oldYear, nowIso]);
      }
    });
    if (carryRows.length > 0) {
      opSh.getRange(2, 1, carryRows.length, 5).setValues(carryRows);
    }
  }

  // 6. Kosongkan Transactions di buku baru
  const txSh = newSs.getSheetByName(TABS.TRANSACTIONS);
  if (txSh && txSh.getLastRow() >= 2) {
    txSh.getRange(2, 1, txSh.getLastRow() - 1, Math.max(txSh.getLastColumn(), 14)).clearContent();
  }

  // 7. Geser tahun pada template Budgets di buku baru
  const bSh = newSs.getSheetByName(TABS.BUDGETS);
  if (bSh && bSh.getLastRow() >= 2) {
    const n = bSh.getLastRow() - 1;
    const bRows = bSh.getRange(2, 1, n, 7).getValues();
    const nextBRows = bRows.map(r => {
      const m = Number(r[2] || 1);
      const catId = String(r[3] || '').trim();
      const mm = String(m).padStart(2, '0');
      return [yr + '-' + mm + '|' + catId, yr, m, catId, Number(r[4] || 0), actor.email, nowIso];
    });
    bSh.getRange(2, 1, n, 7).setValues(nextBRows);
  }

  // 8. Kosongkan Access_Requests di buku baru
  const reqSh = newSs.getSheetByName(TABS.ACCESS_REQUESTS);
  if (reqSh && reqSh.getLastRow() >= 2) {
    reqSh.getRange(2, 1, reqSh.getLastRow() - 1, Math.max(reqSh.getLastColumn(), 10)).clearContent();
  }

  // 9. Update Settings di buku baru
  const setSh = newSs.getSheetByName(TABS.SETTINGS);
  if (setSh && setSh.getLastRow() >= 2) {
    const n = setSh.getLastRow() - 1;
    const sRows = setSh.getRange(2, 1, n, 4).getValues();
    sRows.forEach(r => {
      const k = String(r[0] || '').trim();
      if (k === 'book_year') { r[1] = yr; r[3] = nowIso; }
      else if (k === 'book_locked') { r[1] = false; r[3] = nowIso; }
      else if (k === 'lock_revision') { r[1] = 0; r[3] = nowIso; }
    });
    setSh.getRange(2, 1, n, 4).setValues(sRows);
  }

  // 10. Reset Audit_Log buku baru + catat 1 baris rollover
  const audSh = newSs.getSheetByName(TABS.AUDIT_LOG);
  if (audSh) {
    if (audSh.getLastRow() >= 2) {
      audSh.getRange(2, 1, audSh.getLastRow() - 1, Math.max(audSh.getLastColumn(), 8)).clearContent();
    }
    audSh.getRange(2, 1, 1, 8).setValues([[
      Utilities.getUuid(),
      nowIso,
      actor.email,
      'rollover_year',
      'book',
      String(yr),
      JSON.stringify({ fromYear: oldYear, fromSpreadsheetId: oldId }),
      JSON.stringify({ toYear: yr, carriedDebts: (debtLedger.receivables || []).length + (debtLedger.debts || []).length })
    ]]);
  }

  // 11. Simpan mapping tahun ke ScriptProperties
  yearMap[String(yr)] = newId;
  props.setProperty('YEAR_BOOKS_JSON', JSON.stringify(yearMap));

  // Opsional: kunci buku lama jika diminta
  if (lockOldBook) {
    setBookLocked_(actor, true);
  }

  return {
    ok: true,
    fromYear: oldYear,
    newYear: yr,
    spreadsheetId: newId,
    url: newSs.getUrl(),
    years: Object.keys(yearMap).sort()
  };
}

function getSettingValue_(ss, key) {
  const sh = ss.getSheetByName(TABS.SETTINGS);
  if (!sh || sh.getLastRow() < 2) return '';
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === key) return rows[i][1];
  }
  return '';
}

function listBookYears_(actor) {
  if (!actor || actor.role !== 'admin') return { activeYear: '', years: [] };
  const props = PropertiesService.getScriptProperties();
  const activeId = props.getProperty(PROP_KEYS.SPREADSHEET_ID) || '';
  let yearMap = {};
  try {
    yearMap = JSON.parse(props.getProperty('YEAR_BOOKS_JSON') || '{}');
  } catch (e) { yearMap = {}; }

  const ss = getBook_();
  const activeYear = String(getSettingValue_(ss, 'book_year') || new Date().getFullYear());
  if (!yearMap[activeYear] && activeId) {
    yearMap[activeYear] = activeId;
    props.setProperty('YEAR_BOOKS_JSON', JSON.stringify(yearMap));
  }
  const years = Object.keys(yearMap).sort();
  return { activeYear, years };
}

function switchActiveBookYear_(actor, targetYear) {
  if (!actor || actor.role !== 'admin') {
    throw new Error('Hanya Super Admin yang dapat mengganti buku tahun aktif.');
  }
  const yr = String(targetYear || '').trim();
  const props = PropertiesService.getScriptProperties();
  let yearMap = {};
  try {
    yearMap = JSON.parse(props.getProperty('YEAR_BOOKS_JSON') || '{}');
  } catch (e) { yearMap = {}; }

  const targetId = yearMap[yr];
  if (!targetId) throw new Error('Buku untuk tahun ' + yr + ' belum ditemukan.');

  props.setProperty(PROP_KEYS.SPREADSHEET_ID, targetId);
  return { ok: true, activeYear: yr, spreadsheetId: targetId };
}

function deleteAccount_(accountId) {
  return withLock_(() => {
    const ss = getBook_();
    const sh = ss.getSheetByName(TABS.ACCOUNTS);
    if (!sh) throw new Error('TAB_MISSING: Accounts');
    const headers = HEADERS[TABS.ACCOUNTS] || [];
    const activeCol = headers.indexOf('is_active') + 1;
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(accountId)) {
        if (activeCol > 0) sh.getRange(i + 1, activeCol).setValue(false);
        else sh.deleteRow(i + 1);
        return { ok: true, accountId: String(accountId) };
      }
    }
    throw new Error('ACCOUNT_NOT_FOUND');
  });
}

function deleteCategory_(categoryId) {
  return withLock_(() => {
    const ss = getBook_();
    const sh = ss.getSheetByName(TABS.CATEGORIES);
    if (!sh) throw new Error('TAB_MISSING: Categories');
    const headers = HEADERS[TABS.CATEGORIES] || [];
    const activeCol = headers.indexOf('is_active') + 1;
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(categoryId)) {
        if (activeCol > 0) sh.getRange(i + 1, activeCol).setValue(false);
        else sh.deleteRow(i + 1);
        return { ok: true, categoryId: String(categoryId) };
      }
    }
    throw new Error('CATEGORY_NOT_FOUND');
  });
}
