/**
 * 06_ImportDebtOpening.js
 * ONE-TIME script to copy Block 4C (previous-year Debt/Receivable opening balances)
 * from Jurnal Keuangan v6.1 into the new "Debt_Opening" tab.
 * Safe to remove from src/ after running once.
 */

function importLegacyDebtOpening() {
  const dst = getBook_();
  let sh = dst.getSheetByName(TABS.DEBT_OPENING);
  if (!sh) {
    sh = dst.insertSheet(TABS.DEBT_OPENING);
    const hdr = HEADERS[TABS.DEBT_OPENING];
    sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  if (sh.getLastRow() > 1) {
    throw new Error('ALREADY_IMPORTED · Debt_Opening already has rows.');
  }

  const src = SpreadsheetApp.openById('1Wsjj-K867oEjoXgaeg0qK38DL9PRx_2yhRw6uahD9rE');
  const rekap = src.getSheetByName('Rekap Tahunan');
  if (!rekap) throw new Error('LEGACY_INVALID · "Rekap Tahunan" not found.');

  // Block 4C rows B120:E139 -> [kind ('Piutang'/'Hutang'), party_name, amount, note]
  const raw = rekap.getRange('B120:E139').getValues();
  const nowIso = new Date().toISOString();
  const rows = [];

  raw.forEach(r => {
    const label = String(r[0] || '').trim().toLowerCase();
    const party = String(r[1] || '').trim();
    const amt = Math.round(Number(r[2] || 0) * 100) / 100;
    const note = String(r[3] || '').trim();
    if (!party || amt === 0) return;
    const kind = label.includes('piutang') ? 'receivable' : (label.includes('hutang') || label.includes('utang')) ? 'debt' : '';
    if (!kind) return;
    rows.push([party, kind, amt, note, nowIso]);
  });

  if (rows.length) {
    sh.getRange(2, 1, rows.length, 5).setValues(rows);
    sh.getRange('C2:C').setNumberFormat('#,##0.00');
  }

  // Also ensure account group for "Piutang" is 'receivable' and "Hutang" is 'debt'
  const accSh = dst.getSheetByName(TABS.ACCOUNTS);
  if (accSh.getLastRow() >= 2) {
    const accVals = accSh.getRange(2, 1, accSh.getLastRow() - 1, 3).getValues();
    accVals.forEach((a, i) => {
      const nm = String(a[1] || '').trim().toLowerCase();
      if (nm.includes('piutang') && a[2] !== 'receivable') accSh.getRange(i + 2, 3).setValue('receivable');
      if ((nm.includes('hutang') || nm.includes('utang')) && !nm.includes('piutang') && a[2] !== 'debt') accSh.getRange(i + 2, 3).setValue('debt');
    });
  }

  console.log('IMPORT DEBT OPENING COMPLETE · Rows imported: ' + rows.length);
  rows.forEach(x => console.log(' - [' + x[1] + '] ' + x[0] + ': ' + x[2]));
}
