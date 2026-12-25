/**
 * 04_Api.js
 * Web app entry point (doGet), HTML partial loader (include_),
 * and single RPC gateway (journalApi) with server-side auth & permission checks.
 */

function doGet() {
  const tpl = HtmlService.createTemplateFromFile('index');
  tpl.appVersion = APP_META.version;
  tpl.appName = APP_META.name;
  return tpl
    .evaluate()
    .setTitle(APP_META.name + ' · ' + APP_META.version)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function include_(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Single RPC entry point called by frontend:
 * google.script.run.journalApi(method, argsArray, sessionToken)
 */
function journalApi(method, args, sessionToken) {
  const list = Array.isArray(args) ? args : [];

  // Public endpoints (no session required)
  const publicRoutes = {
    getVersionInfo: () => getVersionInfo_(),
    requestLoginOtp: (email) => requestLoginOtp_(email),
    confirmEmailOtp: (email, otp) => confirmEmailOtp_(email, otp)
  };

  if (Object.prototype.hasOwnProperty.call(publicRoutes, method)) {
    return publicRoutes[method](...list);
  }

  // Protected endpoints (verify signed session & reload live permissions)
  const actor = requireAuth_(sessionToken);

  const authRoutes = {
    getBootstrapData: (month) => getBootstrapData_(actor, month),
    getBootstrapData: (a, b) => getBootstrapData_(actor, b !== undefined ? b : a),
        createTransaction: (payload) => createTransaction_(actor, payload),
    updateTransaction: (txId, payload) => updateTransaction_(actor, txId, payload),
    saveAccount: (payload) => saveAccount_(actor, payload),
    saveCategory: (payload) => saveCategory_(actor, payload),
    saveBudget: (year, month, categoryId, amount) => saveBudget_(actor, year, month, categoryId, amount),
    setBookLocked: (locked) => setBookLocked_(actor, locked),
    listUsers: () => listUsers_(actor),
    inviteUser: (email, displayName, perms, allowedAccounts) => inviteUser_(actor, email, displayName, perms, allowedAccounts),
    updateUserPermissions: (userId, perms, allowedAccounts, status) => updateUserPermissions_(actor, userId, perms, allowedAccounts, status),
    submitAccessRequest: (requestedPerms, reason) => submitAccessRequest_(actor, requestedPerms, reason),
    listAccessRequests: () => listAccessRequests_(actor),
    reviewAccessRequest: (requestId, decision, reviewNote) => reviewAccessRequest_(actor, requestId, decision, reviewNote),
    getAnnualSummary: (year) => getAnnualSummary_(actor, year),
    getDebtLedger: () => getDebtLedger_(actor),
    rolloverToNextYear: (nextYear, lockOldBook) => rolloverToNextYear_(actor, nextYear, !!lockOldBook),
    listBookYears: () => listBookYears_(actor),
    switchActiveBookYear: (targetYear) => switchActiveBookYear_(actor, targetYear),
  deleteAccount: (a, b) => {
    const raw = Array.isArray(a) ? a[0] : (typeof a === 'string' || (a && typeof a === 'object') ? a : (Array.isArray(b) ? b[0] : b));
    const accountId = (raw && typeof raw === 'object') ? (raw.accountId || raw.id) : String(raw || '').trim();
    if (!accountId) throw new Error('accountId is required');
    return deleteAccount_(accountId);
  },

  deleteCategory: (a, b) => {
    const raw = Array.isArray(a) ? a[0] : (typeof a === 'string' || (a && typeof a === 'object') ? a : (Array.isArray(b) ? b[0] : b));
    const categoryId = (raw && typeof raw === 'object') ? (raw.categoryId || raw.id) : String(raw || '').trim();
    if (!categoryId) throw new Error('categoryId is required');
    return deleteCategory_(categoryId);
  },
  };

  if (!Object.prototype.hasOwnProperty.call(authRoutes, method)) {
    throw new Error('UNKNOWN_METHOD · ' + String(method || ''));
  }
  return authRoutes[method](...list);
}

function getAnnualSummary_(actor, year) {
  requirePerm_(actor, 'report_view');
  const ss = getBook_();
  const txAll = readTransactionsAll_(ss).filter(t => t.status === 'active');
  const visible = txAll.filter(t => {
    if (actor.role !== 'admin' && actor.permissions.tx_own_only && t.createdBy !== actor.email) return false;
    return accountAllowedForUser_(actor, t.fromAccountId) && accountAllowedForUser_(actor, t.toAccountId);
  });

  const targetYear = Number(year) || Number(readSettingsMap_(ss).book_year) || new Date().getFullYear();
  const months = Array.from({ length: 12 }, (_, idx) => ({
    month: idx + 1,
    income: 0,
    expense: 0,
    net: 0
  }));

  visible.forEach(t => {
    const ty = Number(String(t.date || '').slice(0, 4));
    if (ty !== targetYear || t.month < 1 || t.month > 12) return;
    if (t.type === 'income') months[t.month - 1].income += t.amount;
    if (t.type === 'expense') months[t.month - 1].expense += t.amount;
  });

  months.forEach(m => {
    m.income = Math.round(m.income * 100) / 100;
    m.expense = Math.round(m.expense * 100) / 100;
    m.net = Math.round((m.income - m.expense) * 100) / 100;
  });

  return { year: targetYear, months };
}
