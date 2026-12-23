/**
 * 01_Setup.gs
 * Creates a clean English-standardized, unlimited-capacity Spreadsheet (v1.0.0.0.000)
 * with dynamic formulas (SUMIFS / FILTER / MAP / XLOOKUP / QUERY).
 * Run bootstrapV1() ONCE from the Apps Script editor.
 */

function bootstrapV1() {
  const props = PropertiesService.getScriptProperties();
  const existingId = props.getProperty(PROP_KEYS.SPREADSHEET_ID);
  if (existingId) {
    throw new Error(
      'ALREADY_BOOTSTRAPPED · Spreadsheet ID already saved (' + existingId + '). ' +
      'Clear ' + PROP_KEYS.SPREADSHEET_ID + ' manually if you intend to create a brand-new book.'
    );
  }

  const adminEmail = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  if (!adminEmail) {
    throw new Error('ADMIN_EMAIL_MISSING · Run bootstrapV1() while signed in as the Super Admin Google account.');
  }

  const bookYear = Number(Utilities.formatDate(new Date(), APP_META.timeZone, 'yyyy'));
  const title = APP_META.name + ' ' + APP_META.version + ' (' + bookYear + ')';
  const ss = SpreadsheetApp.create(title);
  ss.setSpreadsheetLocale(APP_META.locale);
  ss.setSpreadsheetTimeZone(APP_META.timeZone);

  const defaultSheet = ss.getSheets()[0];

  // 1. Create normalized data tabs
  const dataOrder = [
    TABS.TRANSACTIONS,
    TABS.ACCOUNTS,
    TABS.CATEGORIES,
    TABS.BUDGETS,
    TABS.SETTINGS,
    TABS.USERS,
    TABS.ACCESS_REQUESTS,
    TABS.AUDIT_LOG
  ];

  dataOrder.forEach(name => {
    const sh = ss.insertSheet(name);
    const hdr = HEADERS[name];
    sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, hdr.length, 150);
  });

  // 2. Create dynamic English summary tabs
  const shMonthly = ss.insertSheet(TABS.SUMMARY_MONTHLY);
  const shAnnual = ss.insertSheet(TABS.SUMMARY_ANNUAL);
  const shDebt = ss.insertSheet(TABS.DEBT_LEDGER);

  buildSummaryMonthlyTab_(shMonthly, bookYear);
  buildSummaryAnnualTab_(shAnnual, bookYear);
  buildDebtLedgerTab_(shDebt);

  // Remove blank default Sheet1
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  // 3. Seed Settings
  const nowIso = new Date().toISOString();
  const settingsRows = [
    ['app_version', APP_META.version, 'Current web app & spreadsheet release version', nowIso],
    ['schema_version', APP_META.schemaVersion, 'Normalized database schema version', nowIso],
    ['book_year', String(bookYear), 'Accounting year for this ledger', nowIso],
    ['currency_code', APP_META.defaultCurrency, 'Display currency code (default IDR)', nowIso],
    ['default_lang', 'id', 'Default UI language (id or en)', nowIso],
    ['book_locked', 'false', 'True prevents write operations', nowIso],
    ['lock_revision', '0', 'Monotonic counter for book lock state', nowIso],
    ['backup_schedule', 'off', 'Backup cadence: off / daily / weekly / monthly / yearly', nowIso],
    ['last_backup_at', '', 'ISO timestamp of the latest backup', nowIso]
  ];
  ss.getSheetByName(TABS.SETTINGS).getRange(2, 1, settingsRows.length, 4).setValues(settingsRows);

  // 4. Seed Super Admin in Users tab
  const adminRow = [[
    Utilities.getUuid(),
    adminEmail,
    'Super Admin',
    'admin',
    'active',
    JSON.stringify(getAllPermissionMap_(true)),
    JSON.stringify([]), // empty = all accounts allowed
    '',
    '',
    adminEmail,
    nowIso,
    nowIso,
    nowIso
  ]];
  ss.getSheetByName(TABS.USERS).getRange(2, 1, 1, HEADERS[TABS.USERS].length).setValues(adminRow);

  // 5. Format numeric columns as open-ended ranges
  ss.getSheetByName(TABS.TRANSACTIONS).getRange('B2:B').setNumberFormat('yyyy-mm-dd');
  ss.getSheetByName(TABS.TRANSACTIONS).getRange('I2:I').setNumberFormat('#,##0.00');
  ss.getSheetByName(TABS.ACCOUNTS).getRange('D2:D').setNumberFormat('#,##0.00');
  ss.getSheetByName(TABS.BUDGETS).getRange('E2:E').setNumberFormat('#,##0.00');

  // 6. Persist runtime pointers
  props.setProperties({
    [PROP_KEYS.SPREADSHEET_ID]: ss.getId(),
    [PROP_KEYS.ADMIN_EMAIL]: adminEmail,
    [PROP_KEYS.APP_VERSION]: APP_META.version,
    [PROP_KEYS.INSTANCE_ID]: Utilities.getUuid(),
    [PROP_KEYS.SESSION_SECRET]: Utilities.getUuid() + '-' + Utilities.getUuid()
  });

  console.log('Created ' + title);
  console.log('Spreadsheet URL: ' + ss.getUrl());
  console.log('Admin Email: ' + adminEmail);
  return { id: ss.getId(), url: ss.getUrl(), version: APP_META.version };
}

function buildSummaryMonthlyTab_(sh, bookYear) {
  sh.getRange('A1').setValue('MONTHLY SUMMARY (' + bookYear + ')').setFontWeight('bold');
  sh.getRange('A2:B2').setValues([['Selected Month (1-12)', 1]]);
  sh.getRange('A3:B3').setValues([['Sync Status', '=IF(COUNTIF(Transactions!K2:K,"active")=0,"EMPTY - No transactions yet","OK - Dynamic formulas active")']]);

  // Dynamic Account Balances (unlimited rows)
  sh.getRange('A5:F5').setValues([['account_id', 'account_name', 'opening_balance', 'inflow', 'outflow', 'ending_balance']]).setFontWeight('bold');
  sh.getRange('A6').setFormula('=IFERROR(FILTER(Accounts!A2:A, Accounts!A2:A<>"", Accounts!G2:G=TRUE), "")');
  sh.getRange('B6').setFormula('=IF(A6="","",ARRAYFORMULA(IF(A6:A="","",IFERROR(XLOOKUP(A6:A,Accounts!A2:A,Accounts!B2:B,""),""))))');
  sh.getRange('C6').setFormula('=IF(A6="","",ARRAYFORMULA(IF(A6:A="","",IFERROR(XLOOKUP(A6:A,Accounts!A2:A,Accounts!D2:D,0),0))))');
  sh.getRange('D6').setFormula('=IF(A6="","",MAP(A6:A,LAMBDA(id,IF(id="","",SUMIFS(Transactions!I2:I,Transactions!G2:G,id,Transactions!C2:C,"<="&$B$2,Transactions!K2:K,"active")))))');
  sh.getRange('E6').setFormula('=IF(A6="","",MAP(A6:A,LAMBDA(id,IF(id="","",SUMIFS(Transactions!I2:I,Transactions!F2:F,id,Transactions!C2:C,"<="&$B$2,Transactions!K2:K,"active")))))');
  sh.getRange('F6').setFormula('=IF(A6="","",ARRAYFORMULA(IF(A6:A="","",C6:C+D6:D-E6:E)))');
  sh.getRange('C6:F').setNumberFormat('#,##0.00');
  sh.setFrozenRows(5);
}

function buildSummaryAnnualTab_(sh, bookYear) {
  sh.getRange('A1').setValue('ANNUAL CASHFLOW SUMMARY (' + bookYear + ')').setFontWeight('bold');
  sh.getRange('A3:E3').setValues([['month', 'month_name', 'total_income', 'total_expense', 'net_cashflow']]).setFontWeight('bold');

  const months = [
    [1, 'January'], [2, 'February'], [3, 'March'], [4, 'April'],
    [5, 'May'], [6, 'June'], [7, 'July'], [8, 'August'],
    [9, 'September'], [10, 'October'], [11, 'November'], [12, 'December']
  ];
  sh.getRange(4, 1, 12, 2).setValues(months);
  for (let m = 1; m <= 12; m++) {
    const r = 3 + m;
    sh.getRange(r, 3).setFormula('=SUMIFS(Transactions!I2:I,Transactions!C2:C,A' + r + ',Transactions!D2:D,"income",Transactions!K2:K,"active")');
    sh.getRange(r, 4).setFormula('=SUMIFS(Transactions!I2:I,Transactions!C2:C,A' + r + ',Transactions!D2:D,"expense",Transactions!K2:K,"active")');
    sh.getRange(r, 5).setFormula('=C' + r + '-D' + r);
  }
  sh.getRange('B16').setValue('TOTAL').setFontWeight('bold');
  sh.getRange('C16:E16').setFormulas([['=SUM(C4:C15)', '=SUM(D4:D15)', '=SUM(E4:E15)']]).setFontWeight('bold');
  sh.getRange('C4:E16').setNumberFormat('#,##0.00');
  sh.setFrozenRows(3);
}

function buildDebtLedgerTab_(sh) {
  sh.getRange('A1').setValue('DEBT & RECEIVABLE LEDGER (BY PARTY)').setFontWeight('bold');
  sh.getRange('A3').setFormula(
    '=IFERROR(QUERY(Transactions!A1:N,' +
    '"SELECT H, SUM(I) WHERE H <> \'\' AND K = \'active\' AND D = \'transfer\' GROUP BY H ORDER BY H LABEL H \'party_name\', SUM(I) \'total_transfer_volume\'",1),' +
    '"No party-linked transfer records yet")'
  );
  sh.getRange('B4:B').setNumberFormat('#,##0.00');
  sh.setFrozenRows(3);
}
