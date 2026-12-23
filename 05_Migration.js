/**
 * 05_Migration.js
 * ONE-TIME migration script from legacy "Jurnal Keuangan v6.1" (read-only)
 * to the new English-standardized v1.0.0.0.000 Spreadsheet.
 *
 * Safe to remove from src/ after verifying migrated totals match v6.1.
 */

const LEGACY_V61_ID = '1Wsjj-K867oEjoXgaeg0qK38DL9PRx_2yhRw6uahD9rE';
const LEGACY_MONTHS = [
  'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
  'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
];

function guessAccountGroup_(name) {
  const n = String(name || '').toLowerCase();
  if (n.includes('hutang') || n.includes('utang') || n.includes('debt')) return 'debt';
  if (n.includes('piutang') || n.includes('receivable')) return 'receivable';
  if (n.includes('cash') || n.includes('tunai') || n.includes('dompet')) return 'cash';
  if (n.includes('ovo') || n.includes('gopay') || n.includes('dana') || n.includes('shopeepay') || n.includes('wallet')) return 'ewallet';
  return 'bank';
}

function splitLegacyPartyNote_(raw) {
  const s = String(raw === null || raw === undefined ? '' : raw).trim();
  const idx = s.indexOf('-');
  if (idx > -1) {
    const party = s.slice(0, idx).trim();
    const note = s.slice(idx + 1).trim();
    if (party && note) return { party, note };
  }
  return { party: '', note: s };
}

function fmtLegacyDate_(val, fallbackYear, monthNum) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, APP_META.timeZone, 'yyyy-MM-dd');
  }
  const s = String(val || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  return fallbackYear + '-' + String(monthNum).padStart(2, '0') + '-01';
}

function migrateFromV61() {
  const dst = getBook_();
  const txSh = dst.getSheetByName(TABS.TRANSACTIONS);
  const accSh = dst.getSheetByName(TABS.ACCOUNTS);
  const catSh = dst.getSheetByName(TABS.CATEGORIES);
  const budSh = dst.getSheetByName(TABS.BUDGETS);

  // Safety guard: avoid accidental double import
  if (txSh.getLastRow() > 1 || accSh.getLastRow() > 1 || catSh.getLastRow() > 1) {
    throw new Error('MIGRATION_BLOCKED · Target book already has data. Clear Transactions/Accounts/Categories/Budgets rows (keep header row 1) before re-running.');
  }

  const src = SpreadsheetApp.openById(LEGACY_V61_ID);
  const setting = src.getSheetByName('Setting');
  if (!setting) throw new Error('LEGACY_INVALID · Sheet "Setting" not found in v6.1.');

  const bookYear = Number(setting.getRange('C4').getValue()) || 2026;
  const adminEmail = (PropertiesService.getScriptProperties().getProperty(PROP_KEYS.ADMIN_EMAIL) || 'migration@system').toLowerCase();
  const nowIso = new Date().toISOString();

  // 1. Read master slots + colors + budgets + opening balances
  const rngNames = setting.getRange('C27:C80');
  const names = rngNames.getDisplayValues();
  const bgs = rngNames.getBackgrounds();
  const fgs = rngNames.getFontColors();
  const budgetsRaw = setting.getRange('D27:D46').getValues();
  const openingRaw = setting.getRange('E66:E80').getValues();

  const catMapExp = new Map();
  const catMapInc = new Map();
  const accMap = new Map();

  const catRows = [];
  const accRows = [];
  const budRows = [];

  // Expense categories (C27:C46)
  for (let i = 0; i < 20; i++) {
    const name = String(names[i][0] || '').trim();
    if (!name) continue;
    const catId = 'cat_exp_' + String(catMapExp.size + 1).padStart(2, '0');
    catMapExp.set(name, catId);
    catRows.push([catId, 'expense', name, bgs[i][0] || '#e2e8f0', fgs[i][0] || '#0f172a', true, catMapExp.size]);

    const monthlyBud = Number(budgetsRaw[i][0] || 0);
    if (monthlyBud > 0) {
      for (let m = 1; m <= 12; m++) {
        const key = bookYear + '-' + String(m).padStart(2, '0') + '|' + catId;
        budRows.push([key, bookYear, m, catId, Math.round(monthlyBud * 100) / 100, adminEmail, nowIso]);
      }
    }
  }

  // Income categories (C52:C61 -> offset 25..34 in C27:C80)
  for (let i = 0; i < 10; i++) {
    const idx = (52 - 27) + i;
    const name = String(names[idx][0] || '').trim();
    if (!name) continue;
    const catId = 'cat_inc_' + String(catMapInc.size + 1).padStart(2, '0');
    catMapInc.set(name, catId);
    catRows.push([catId, 'income', name, bgs[idx][0] || '#e2e8f0', fgs[idx][0] || '#0f172a', true, catMapInc.size]);
  }

  // Accounts (C66:C80 -> offset 39..53 in C27:C80)
  for (let i = 0; i < 15; i++) {
    const idx = (66 - 27) + i;
    const name = String(names[idx][0] || '').trim();
    if (!name) continue;
    const accId = 'acc_' + String(accMap.size + 1).padStart(2, '0');
    const opening = Math.round(Number(openingRaw[i][0] || 0) * 100) / 100;
    accMap.set(name, accId);
    accRows.push([accId, name, guessAccountGroup_(name), opening, bgs[idx][0] || '#e2e8f0', fgs[idx][0] || '#0f172a', true, accMap.size]);
  }

  // 2. Read all 12 monthly tabs (H6:X305)
  const txRows = [];
  let sumIncome = 0;
  let sumExpense = 0;
  let sumTransfer = 0;

  LEGACY_MONTHS.forEach((tabName, mIdx) => {
    const sh = src.getSheetByName(tabName);
    if (!sh) return;
    const monthNum = mIdx + 1;
    const vals = sh.getRange('H6:X305').getValues();

    vals.forEach(row => {
      // Expense: H:L -> slice(0,5) = [date, category, note, account, amount]
      const expSlice = row.slice(0, 5);
      if (expSlice.some(c => String(c ?? '').trim() !== '')) {
        const amt = Math.round(Number(expSlice[4] || 0) * 100) / 100;
        if (amt > 0) {
          const catName = String(expSlice[1] || '').trim();
          const accName = String(expSlice[3] || '').trim();
          const catId = catMapExp.get(catName) || catName;
          const accId = accMap.get(accName) || accName;
          const dateStr = fmtLegacyDate_(expSlice[0], bookYear, monthNum);
          txRows.push([
            Utilities.getUuid(), dateStr, monthNum, 'expense',
            catId, accId, '', '', amt, safeCellText_(expSlice[2]),
            'active', adminEmail, adminEmail, nowIso
          ]);
          sumExpense += amt;
        }
      }

      // Income: N:R -> slice(6,11) = [date, category, account, amount, note]
      const incSlice = row.slice(6, 11);
      if (incSlice.some(c => String(c ?? '').trim() !== '')) {
        const amt = Math.round(Number(incSlice[3] || 0) * 100) / 100;
        if (amt > 0) {
          const catName = String(incSlice[1] || '').trim();
          const accName = String(incSlice[2] || '').trim();
          const catId = catMapInc.get(catName) || catName;
          const accId = accMap.get(accName) || accName;
          const dateStr = fmtLegacyDate_(incSlice[0], bookYear, monthNum);
          txRows.push([
            Utilities.getUuid(), dateStr, monthNum, 'income',
            catId, '', accId, '', amt, safeCellText_(incSlice[4]),
            'active', adminEmail, adminEmail, nowIso
          ]);
          sumIncome += amt;
        }
      }

      // Transfer: T:X -> slice(12,17) = [date, fromAcc, toAcc, amount, rawNote]
      const trfSlice = row.slice(12, 17);
      if (trfSlice.some(c => String(c ?? '').trim() !== '')) {
        const amt = Math.round(Number(trfSlice[3] || 0) * 100) / 100;
        if (amt > 0) {
          const fromId = accMap.get(String(trfSlice[1] || '').trim()) || String(trfSlice[1] || '').trim();
          const toId = accMap.get(String(trfSlice[2] || '').trim()) || String(trfSlice[2] || '').trim();
          const split = splitLegacyPartyNote_(trfSlice[4]);
          const dateStr = fmtLegacyDate_(trfSlice[0], bookYear, monthNum);
          txRows.push([
            Utilities.getUuid(), dateStr, monthNum, 'transfer',
            '', fromId, toId, safeCellText_(split.party), amt, safeCellText_(split.note),
            'active', adminEmail, adminEmail, nowIso
          ]);
          sumTransfer += amt;
        }
      }
    });
  });

  // 3. Batch write to v1.0.0.0.000
  if (accRows.length) accSh.getRange(2, 1, accRows.length, HEADERS[TABS.ACCOUNTS].length).setValues(accRows);
  if (catRows.length) catSh.getRange(2, 1, catRows.length, HEADERS[TABS.CATEGORIES].length).setValues(catRows);
  if (budRows.length) budSh.getRange(2, 1, budRows.length, HEADERS[TABS.BUDGETS].length).setValues(budRows);
  if (txRows.length) txSh.getRange(2, 1, txRows.length, HEADERS[TABS.TRANSACTIONS].length).setValues(txRows);

  upsertSetting_(dst, 'book_year', String(bookYear), 'Accounting year for this ledger');
  auditLog_(dst, adminEmail, 'migrate_v61', 'book', String(bookYear), null, {
    accounts: accRows.length,
    categories: catRows.length,
    budgets: budRows.length,
    transactions: txRows.length,
    sumIncome: Math.round(sumIncome * 100) / 100,
    sumExpense: Math.round(sumExpense * 100) / 100,
    sumTransfer: Math.round(sumTransfer * 100) / 100
  });

  console.log('MIGRATION COMPLETE (' + bookYear + ')');
  console.log('Accounts: ' + accRows.length + ' | Categories: ' + catRows.length + ' | Budgets: ' + budRows.length + ' | Transactions: ' + txRows.length);
  console.log('Totals -> Income: ' + sumIncome.toFixed(2) + ' | Expense: ' + sumExpense.toFixed(2) + ' | Transfer: ' + sumTransfer.toFixed(2));
}
