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
    .filter(a => accountAllowedForUser_(actor, a.accountId))
    .map(({ rowNumber, ...rest }) => rest);
  const categories = readCategoriesAll_(ss).map(({ rowNumber, ...rest }) => rest);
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
  accounts.forEach(a => { balances[a.accountId] = a.openingBalance; });
  let monthIncome = 0;
  let monthExpense = 0;

  visibleTx.forEach(t => {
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
      netCashflow: Math.round((monthIncome - monthExpense) * 100) / 100
    },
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
