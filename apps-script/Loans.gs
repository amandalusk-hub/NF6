/**
 * Loans.gs — Loan registry + amortization + Plaid auto-matching.
 *
 * How it works:
 *  1. LOANS sheet holds one row per loan with terms + a "Plaid Match Pattern"
 *     text that identifies incoming payments from that borrower in the
 *     TLMND_TRANSACTIONS feed (e.g. "SOLARIS-FL HOLDI").
 *  2. For any active loan, _generateAmortizationSchedule_ produces the full
 *     payment schedule from the terms (N monthly rows: date, expected amount,
 *     interest portion, principal portion, remaining balance).
 *  3. _matchLoanPayments_ scans TLMND_TRANSACTIONS for the loan's Plaid
 *     pattern and returns actual received payments.
 *  4. getLoansStatus stitches schedule + payments together for the dashboard
 *     Loans tab: expected vs actual, on-track status, remaining balance.
 *
 * Adding a new loan is a Loans-tab "+ Add Loan" click — no code change.
 */

var LOANS_HEADERS = [
  'ID',
  'Name',
  'Entity',
  'Direction',              // 'Receivable' (default — money owed TO you, like Solaris/Waskar/MacDonald)
                            // | 'Payable' (money YOU owe, like Texas loan / Oriental loan).
                            // Determines whether the matcher looks for inflows (positive amounts)
                            // or outflows (negative amounts, normalized to positive for display).
  'Source Account',         // For Payable loans: the account name/mask that pays this loan
                            // (e.g. 'NF Texas ...1234' or 'Fidelity ...6454'). Used to
                            // additionally filter Plaid matches so a general "MORTGAGE"
                            // pattern doesn't match unrelated wires.
  'Original Principal',
  'Accrued Interest',
  'Effective Principal',
  'Annual Rate',
  'Term (Months)',
  'First Payment Date',
  'Monthly Payment',
  'Payment Type',           // 'Beginning of Period' | 'End of Period'
  'Loan Type',              // 'Amortizing' (default) | 'Interest Only'
  'Plaid Match Pattern',
  'Status',                 // Active | Paid Off | Delinquent | Deferred
  'Notes',
  'Linked Asset ID',        // Optional: for Receivable, the Assets row this loan tracks.
                            // For Payable, the Liabilities row this loan tracks.
  'Date Added',
  'Last Updated'
];

function ensureLoansSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('LOANS');
  if (!sheet) {
    sheet = ss.insertSheet('LOANS');
    _writeLoansHeader_(sheet);
    return sheet;
  }
  // Detect a legacy / foreign LOANS sheet (from a prior loans tracker with
  // completely different columns: Borrower, Amount, Currency, etc.). If the
  // header row doesn't look like ours (Name should be at col 2 per our
  // schema), rename the old sheet aside as LOANS_LEGACY_<timestamp> and
  // create a fresh LOANS sheet with our headers.
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var existing = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var col2 = String(existing[1] || '').toLowerCase();
  var isOurs = col2 === 'name';
  if (!isOurs && sheet.getLastRow() >= 1 && existing[0]) {
    // Not our schema — preserve the legacy sheet by renaming, then create
    // a fresh LOANS sheet. Idempotent: if a rename target already exists,
    // append -2, -3, etc.
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmm');
    var newName = 'LOANS_LEGACY_' + stamp;
    var suffix = 1;
    while (ss.getSheetByName(newName)) { suffix++; newName = 'LOANS_LEGACY_' + stamp + '-' + suffix; }
    sheet.setName(newName);
    sheet = ss.insertSheet('LOANS');
    _writeLoansHeader_(sheet);
    return sheet;
  }
  // Our schema — auto-add any missing columns (schema drift).
  var missing = LOANS_HEADERS.filter(function(h){ return existing.indexOf(h) < 0; });
  if (missing.length) {
    var startCol = existing.length + 1;
    sheet.getRange(1, startCol, 1, missing.length)
      .setValues([missing])
      .setFontWeight('bold').setBackground('#14263d').setFontColor('#ffffff');
  }
  return sheet;
}
function _writeLoansHeader_(sheet) {
  sheet.getRange(1, 1, 1, LOANS_HEADERS.length)
    .setValues([LOANS_HEADERS])
    .setFontWeight('bold')
    .setBackground('#14263d')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, LOANS_HEADERS.length);
}

// Menu-callable: rename the current LOANS sheet aside (if it exists) and
// create a fresh one. Used to recover from schema corruption. Existing data
// is NOT lost — it's just moved to a LOANS_LEGACY_<timestamp> sheet Amanda
// can inspect or delete manually. After this, re-run the loan seeds.
function resetLoansSheet() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('LOANS');
  if (!sheet) {
    _writeLoansHeader_(ss.insertSheet('LOANS'));
    ui.alert('Created fresh LOANS sheet. Now run Init Solaris Loan / Init Waskar Loan again.');
    return;
  }
  var resp = ui.alert(
    'Reset LOANS sheet?',
    'This renames the current LOANS sheet aside (as LOANS_LEGACY_<timestamp> — nothing deleted) and creates a fresh one with the correct column order.\n\n' +
    'After reset, run:\n' +
    '  Tracker → Loans → Init Solaris Loan\n' +
    '  Tracker → Loans → Backfill Solaris Jan-Mar payments\n' +
    '  Tracker → Loans → Init Waskar Loan\n\n' +
    'Proceed?',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp !== ui.Button.OK) return;
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmm');
  var newName = 'LOANS_LEGACY_' + stamp;
  var suffix = 1;
  while (ss.getSheetByName(newName)) { suffix++; newName = 'LOANS_LEGACY_' + stamp + '-' + suffix; }
  sheet.setName(newName);
  _writeLoansHeader_(ss.insertSheet('LOANS'));
  ui.alert('Renamed old sheet to "' + newName + '" and created a fresh LOANS sheet.\n\nNow run:\n  Init Solaris Loan\n  Backfill Solaris Jan-Mar payments\n  Init Waskar Loan');
}

// Menu-callable: backfill MacDonald's monthly interest payments from loan
// start (Jun 2024) through Sep 2026 as manual entries. Amanda said he's
// current on interest and the next payment is due Oct 1, 2026. Smart-skips
// any month already covered by a Plaid payment (so lump sums like the
// June 2026 $8,333 wire for Jun-Sep aren't double-counted for that month).
function backfillMacDonaldHistorical() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var loans = getLoans();
  var mac = loans.filter(function(l){
    return String(l.Name||'').toLowerCase().indexOf('macdonald') >= 0;
  })[0];
  if (!mac) { ui.alert('No MacDonald loan found. Run Init MacDonald Loan first.'); return; }

  var resp = ui.alert(
    'Backfill MacDonald historical payments?',
    'Fills in every monthly interest payment from loan start (Jun 2024) ' +
    'through Sep 2026 as MANUAL entries. Any month already covered by a ' +
    'Plaid entry is skipped (so lump-sum multi-month wires don\'t double-' +
    'count for the month they landed in).\n\n' +
    'Each manual entry: $2,083.33 interest / $0 principal.\n\n' +
    'For lump-covered months (e.g. the June 2026 $8,333 covering Jun-Sep):\n' +
    '  - The lump\'s month gets the Plaid entry as-is (may show variance)\n' +
    '  - The other months it covers get filled as manuals\n' +
    '  - Total received = actual sum of Plaid + manuals\n' +
    'You\'ll see composite ×2 badges on months where both exist — safe to\n' +
    'remove any conflicting manual via the row drilldown.\n\n' +
    'Proceed?',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp !== ui.Button.OK) return;

  var schedule = _generateAmortizationSchedule_(mac);
  var existing = _matchLoanPayments_(mac);
  var covered = {};
  existing.forEach(function(p){ covered[p.date.substring(0, 7)] = true; });

  var cutoffYm = '2026-09';   // through Sep 2026 (Oct 1 is next-due)
  var added = 0, skipped = 0;
  schedule.forEach(function(row){
    var ym = row.dueDate.substring(0, 7);
    if (ym > cutoffYm) return;
    if (covered[ym]) { skipped++; return; }
    addManualLoanPayment(
      mac.ID,
      row.dueDate,
      row.payment,       // $2,083.33
      'Backfilled: interest for ' + ym + ' (MacDonald caught-up-through-Sep-2026 backfill)',
      row.principal,     // 0 for interest-only
      row.interest,      // $2,083.33
      'received'
    );
    added++;
    covered[ym] = true;
  });
  ui.alert('Added ' + added + ' manual monthly entries. Skipped ' + skipped + ' months already covered by Plaid.\n\nRefresh the Loans tab to see the updated schedule. Next due should now be Oct 1, 2026.');
}

// Menu-callable one-time seed for the Amegy Texas mortgage (709 Kuhlman
// Rd, Houston TX). Per closing disclosure signed 9/17/2026:
//   Lender:   Zions Bancorporation, N.A. dba Amegy Bank
//   Borrower: Michael Nguyen (via Nancy Nguyen Suthiwong as Agent)
//   Amount:   $6,400,000
//   Rate:     6.625% (initial, adjusts year 8)
//   Product:  2 Year Interest Only, 7/1 Adjustable Rate, 30 yr term
//   Payments: Years 1-2 = $17,666.67 interest only
//             Years 3-7 = $41,926.39 P&I amortizing
//             Years 8-30 = adjustable $29,028 – $61,790
//   Source:   NF USA TX LLC ···5155 (paid from this account)
//   First:    November 1, 2026
// We seed the INITIAL 2-year IO phase only. In Nov 2028, edit the loan
// with the new amortizing terms.
function seedTexasLoan() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var loans = getLoans();
  var existing = loans.filter(function(l){
    var n = String(l.Name||'').toLowerCase();
    return n.indexOf('texas') >= 0 || n.indexOf('kuhlman') >= 0 || n.indexOf('amegy') >= 0;
  })[0];
  if (existing) {
    ui.alert('A Texas / Kuhlman / Amegy loan already exists in LOANS — no change made.');
    return;
  }
  var resp = ui.alert(
    'Seed Amegy Texas Loan?',
    'Add the Amegy Bank Texas mortgage (Payable — Mike owes):\n\n' +
    '  Lender:        Zions Bancorporation dba Amegy Bank\n' +
    '  Borrower:      Michael Nguyen\n' +
    '  Property:      709 Kuhlman Rd, Houston, TX 77024\n' +
    '  Amount:        $6,400,000\n' +
    '  Rate:          6.625% (adjustable starting year 8)\n' +
    '  Product:       30-yr / 2yr IO / 7-1 ARM\n' +
    '  Phase 1:       Nov 2026 – Oct 2028, INTEREST ONLY $17,666.67/mo\n' +
    '  Phase 2:       Nov 2028 – Oct 2033, amortizing $41,926.39/mo\n' +
    '  Phase 3:       Nov 2033 – Oct 2056, adjustable $29,028-$61,790\n' +
    '  Direction:     Payable (Mike owes)\n' +
    '  Source:        NF USA TX (account ···5155)\n' +
    '  Plaid pattern: AMEGY BANK|ZIONS BANC (matches wire descriptions like\n' +
    '                 "ORIG CO NAME:AMEGY BANK OF TE ... BLPAYMENTS")\n\n' +
    'Seeding INITIAL 2-yr IO phase only (24 rows). In Nov 2028, edit the ' +
    'loan to switch to amortizing.\n\nProceed?',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp !== ui.Button.OK) return;

  var res = addLoan({
    name: 'Texas Mortgage — 709 Kuhlman Rd (Amegy Bank)',
    entity: 'NF USA TX LLC',
    direction: 'Payable',
    sourceAccount: 'NF USA TX',
    originalPrincipal: 6400000,
    accruedInterest: 0,
    effectivePrincipal: 6400000,
    annualRate: 6.625,
    termMonths: 24,
    firstPaymentDate: '2026-11-01',
    monthlyPayment: 17666.67,
    paymentType: 'End of Period',
    loanType: 'Interest Only',
    plaidPattern: 'AMEGY BANK|ZIONS BANC',
    status: 'Active',
    notes: 'Amegy Bank / Zions Bancorporation mortgage. Closing disclosure ' +
           'signed 9/17/2026, disbursement 9/23/2026. Property: 709 Kuhlman Rd, ' +
           'Houston TX 77024. Loan ID 508726070197821. Full 30-year term with ' +
           'hybrid schedule:\n' +
           '  • Phase 1 (Nov 2026 – Oct 2028, 24 mo): Interest Only $17,666.67/mo (seeded here)\n' +
           '  • Phase 2 (Nov 2028 – Oct 2033, 60 mo): Amortizing $41,926.39/mo — RE-SEED WHEN THIS PHASE STARTS\n' +
           '  • Phase 3 (Nov 2033 – Oct 2056, 276 mo): Adjustable $29,028 – $61,790 range\n' +
           'Payment comes OUT of NF USA TX LLC ···5155.'
  });
  if (!res.success) { ui.alert('Failed to add loan: ' + (res.error || 'unknown')); return; }
  ui.alert(
    'Texas loan added.\n\n' +
    'Next steps:\n' +
    '1. Loans tab → shows under "📤 Loans You Owe" section\n' +
    '2. Schedule shows Nov 2026 – Oct 2028 (24 IO payments). Balance stays at $6.4M through phase 1.\n' +
    '3. First Plaid detection will be November — my daily 7 AM alert will email you if it doesn\'t come out.\n' +
    '4. If AMEGY|ZIONS BANC doesn\'t match the actual wire description, edit the loan and update the Plaid Match Pattern.\n' +
    '5. In November 2028, edit the loan to switch to phase 2 amortizing terms.'
  );
}

// Menu-callable one-time seed for the Michael MacDonald loan.
// Interest-only mortgage: $500k @ 5%, 10-year term, monthly interest only
// ($2,083.33), principal balloon at maturity 4/30/2034. Per commitment
// letter dated April 10, 2024 (44 N. Green Acre Drive, Cherry Hill, NJ).
function seedMacDonaldLoan() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var loans = getLoans();
  var existing = loans.filter(function(l){
    return String(l.Name||'').toLowerCase().indexOf('macdonald') >= 0;
  })[0];
  if (existing) {
    ui.alert('A MacDonald loan already exists in LOANS — no change made.');
    return;
  }
  var resp = ui.alert(
    'Seed MacDonald Loan?',
    'Add the Michael MacDonald interest-only mortgage:\n\n' +
    '  Borrower:      Michael MacDonald\n' +
    '  Lender:        TLMND LLC\n' +
    '  Property:      44 N. Green Acre Drive, Cherry Hill, NJ\n' +
    '  Principal:     $500,000 (interest-only)\n' +
    '  Rate:          5% annual\n' +
    '  Monthly int:   $2,083.33\n' +
    '  Yearly int:    $25,000\n' +
    '  First payment: 2024-06-01\n' +
    '  Maturity:      2034-04-30 (principal balloon due)\n' +
    '  Term:          120 monthly interest payments\n' +
    '  Plaid pattern: DEPOSIT ID NUMBER 553083\n\n' +
    'Loan Type = Interest Only, so every schedule row is $2,083.33 interest\n' +
    'with $0 principal — balance stays at $500k until the final row where\n' +
    'the entire $500k is due.\n\n' +
    'Proceed?',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp !== ui.Button.OK) return;
  var res = addLoan({
    name: 'MacDonald Loan (44 N Green Acre Drive)',
    entity: 'TLMND',
    originalPrincipal: 500000,
    accruedInterest: 0,
    effectivePrincipal: 500000,
    annualRate: 5,
    termMonths: 120,
    firstPaymentDate: '2024-06-01',
    monthlyPayment: 2083.33,
    paymentType: 'End of Period',
    loanType: 'Interest Only',
    plaidPattern: 'DEPOSIT ID NUMBER 553083',
    status: 'Active',
    notes: 'Interest-only mortgage per commitment letter April 10, 2024. ' +
           'Borrower: Michael MacDonald. Property: 44 N. Green Acre Drive, ' +
           'Cherry Hill, NJ 08003. $500,000 @ 5% fixed. Monthly interest ' +
           '$2,083.33 (annual $25,000). Principal balloon at maturity ' +
           '4/30/2034. Borrower sometimes pays monthly, sometimes lump sums ' +
           'covering multiple months (e.g. $8,333 = 4 months).'
  });
  if (!res.success) { ui.alert('Failed to add loan: ' + (res.error || 'unknown')); return; }
  ui.alert(
    'MacDonald loan added.\n\n' +
    'Next steps:\n' +
    '1. Loans tab → Refresh — the schedule shows 120 rows (Jun 2024 – May 2034).\n' +
    '2. Plaid payments matching "DEPOSIT ID NUMBER 553083" will auto-match by month.\n' +
    '3. If a lump sum covers multiple months, use Mark Payment as Received on the additional months manually.\n' +
    '4. Edit the loan → set Linked Asset if you want an asset balance to auto-sync.'
  );
}

// Menu-callable one-time seed for the Waskar loan (Wasica Holdings, LLC).
// Terms from Amanda's amortization calculator: $793,026.46 principal, 7%,
// 15 years, $7,127.95/mo. Plaid Match Pattern uses pipe-delimited "WASICA
// HOLDINGS|WASKAR" so both book transfers ("BOOK TRANSFER CREDIT B/O: WASICA
// HOLDINGS, LLC…") and wire descriptions ("WASKAR TEJEDA…") are caught.
//
// Also seeds ONE big manual catch-up entry for 04/18/2026 ($220,966.34)
// representing the back-payments covered by that lump wire.
//
// First payment date is a PLACEHOLDER (2023-07-01) — Amanda should edit it
// to the actual start date from the loan docs (Loans tab → Edit → change
// First Payment Date → Save). The schedule will regenerate.
function seedWaskarLoan() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var loans = getLoans();
  var existing = loans.filter(function(l){
    var n = String(l.Name||'').toLowerCase();
    return n.indexOf('waskar') >= 0 || n.indexOf('wasica') >= 0;
  })[0];
  if (existing) {
    ui.alert('A Waskar / Wasica loan already exists in the LOANS sheet — no change made.');
    return;
  }
  var resp = ui.alert(
    'Seed Waskar Loan?',
    'Add the Waskar / Wasica Holdings loan with these terms:\n\n' +
    '  Lender:           TLMND LLC\n' +
    '  Borrower:         Waskar Tejeda / Wasica Holdings, LLC\n' +
    '  Agreement date:   June 28, 2023\n' +
    '  Principal:        $793,026.46\n' +
    '  Rate:             7% annual\n' +
    '  Term:             180 months (15 years)\n' +
    '  Monthly payment:  $7,127.95\n' +
    '  First payment:    2023-07-01\n' +
    '  Match pattern:    WASICA HOLDINGS|WASKAR\n\n' +
    'Also adds ONE manual catch-up entry for 04/18/2026:\n' +
    '  Amount:     $220,966.34\n' +
    '  Principal:  $84,746.09\n' +
    '  Interest:   $136,220.25\n' +
    '  Represents back-payments covered by that lump wire.\n\n' +
    'Plaid should then match Feb/Mar/Jul/Aug 2026 monthly wires automatically.\n\n' +
    'Proceed?',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp !== ui.Button.OK) return;
  var res = addLoan({
    name: 'Waskar Loan (Wasica Holdings, LLC)',
    entity: 'TLMND',
    originalPrincipal: 793026.46,
    accruedInterest: 0,
    effectivePrincipal: 793026.46,
    annualRate: 7,
    termMonths: 180,
    firstPaymentDate: '2023-07-01',
    monthlyPayment: 7127.95,
    paymentType: 'End of Period',
    plaidPattern: 'WASICA HOLDINGS|WASKAR',
    status: 'Active',
    notes: 'Loan Agreement dated June 28, 2023. Lender TLMND LLC, Borrower Waskar Tejeda ' +
           '(Wasica Holdings, LLC). Terms from amortization calculator: $793,026.46 @ 7% × ' +
           '15y, $7,127.95/mo. Plaid pattern catches both "BOOK TRANSFER CREDIT B/O: WASICA" ' +
           'and "WASKAR" wires. First payment July 1, 2023.'
  });
  if (!res.success) { ui.alert('Failed to add loan: ' + (res.error || 'unknown')); return; }
  // Add the catch-up manual entry WITH the real principal/interest split so
  // the current-balance calc correctly drops by $84,746 (not just the one
  // schedule row's ~$2,500 expected split).
  addManualLoanPayment(res.id, '2026-04-18', 220966.34,
    'Catch-up wire covering back-payments (Jul 2023 – Apr 2026). Per Amanda\'s Payment Log: ' +
    '$84,746.09 principal + $136,220.25 interest.',
    84746.09,   // principal
    136220.25); // interest
  ui.alert(
    'Waskar loan added.\n\n' +
    'Next steps:\n' +
    '1. Loans tab → Refresh — the schedule shows all 180 months. Feb/Mar/Jul/Aug 2026 rows should auto-match from Plaid.\n' +
    '2. The 04/18/2026 catch-up entry lands on the April 2026 row (blue "✓ Manual" badge).\n' +
    '3. Edit the loan → set Linked Asset if you want the asset balance to auto-sync.'
  );
}

// Menu-callable: backfill Waskar's historical monthly payments as N
// individual manual entries with correct amortization principal/interest
// split per month, and remove the single big catch-up entry if present.
// N defaults to 31 (Jul 2023 - Jan 2026, i.e. everything before Amanda's
// Feb 2026 Plaid tracking started).
function seedWaskarHistoricalPayments() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var loans = getLoans();
  var waskar = loans.filter(function(l){
    var n = String(l.Name||'').toLowerCase();
    return n.indexOf('waskar') >= 0 || n.indexOf('wasica') >= 0;
  })[0];
  if (!waskar) { ui.alert('No Waskar loan found. Run Init Waskar Loan first.'); return; }

  var resp = ui.prompt(
    'Backfill Waskar historical monthlies',
    'Backfill how many monthly payments from loan start? (default 31 = Jul 2023 → Jan 2026, right before Feb 2026 Plaid tracking starts).\n\n' +
    'This will:\n' +
    '  1. Remove the existing $220,966 catch-up entry (if present)\n' +
    '  2. Add N separate manual entries with correct principal/interest split per month\n\n' +
    'Enter number of months (or Cancel):',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var n = Number(resp.getResponseText()) || 31;
  if (n < 1 || n > 180) { ui.alert('Enter between 1 and 180.'); return; }

  var schedule = _generateAmortizationSchedule_(waskar);
  if (schedule.length < n) { ui.alert('Schedule only has ' + schedule.length + ' rows.'); return; }

  // Remove the old lump catch-up if it's there ($220,966.34 on 2026-04-18).
  try { _removeManualPaymentByLoanAndDate(waskar.ID, '2026-04-18', 220966.34); } catch(e) {}

  // Add N monthly entries — one per schedule row.
  var added = 0;
  for (var i = 0; i < n; i++) {
    var r = schedule[i];
    addManualLoanPayment(
      waskar.ID,
      r.dueDate,
      r.payment,
      'Backfilled: month ' + (i+1) + ' historical payment (pre-Plaid tracking)',
      r.principal,
      r.interest,
      'received'
    );
    added++;
  }
  ui.alert('Backfilled ' + added + ' monthly payments for Waskar (' + schedule[0].dueDate + ' → ' + schedule[n-1].dueDate + '). Removed old lump catch-up entry.');
}

// Menu-callable backfill for Solaris pre-Plaid payments (Jan / Feb / Mar
// 2026). Uses Jan 7 (from Amanda's bank statement) + estimated Feb/Mar
// dates matching the observed Plaid pattern (payments arrive ~2–7 days
// after the 1st). Amanda can edit dates later from the Loans tab by
// removing + re-adding a payment if she has the exact bank statement date.
// One-shot fix: find the current active Solaris loan, generate its schedule,
// and populate the Principal + Interest columns on its backfilled manual
// entries (Jan/Feb/Mar 2026) using the exact per-row split from the
// amortization schedule. Also reports any orphaned backfill rows that
// belong to a stale (deleted / re-seeded) Solaris loan ID so Amanda can
// delete them manually.
//
// Why this exists: seedSolarisMissingPayments writes Amount but leaves
// Principal + Interest blank. In theory the composite-math pro-rata should
// cover that, but it's not reaching those rows (likely because the active
// loan ID shifted and the manual entries now point to a stale ID). This
// function is idempotent — safe to re-run; already-populated rows are
// skipped, nothing is deleted.
function fixSolarisBackfillPrincipal() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var loans = getLoans();
  var solaris = loans.filter(function(l){ return /solaris/i.test(String(l.Name||'')); })[0];
  if (!solaris) { ui.alert('No active Solaris loan found. Run "Loans → Init Solaris Loan" first.'); return; }
  var activeId = String(solaris.ID || '');
  var schedule = _generateAmortizationSchedule_(solaris);
  if (!schedule || !schedule.length) { ui.alert('Schedule generation failed for Solaris.'); return; }
  var monthToRow = {};
  schedule.forEach(function(r) {
    var ym = String(r.dueDate).substring(0, 7);
    if (monthToRow[ym] == null) monthToRow[ym] = r;
  });

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LOAN_MANUAL_PAYMENTS');
  if (!sheet || sheet.getLastRow() < 2) { ui.alert('LOAN_MANUAL_PAYMENTS sheet is empty.'); return; }
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iLoan = hdr.indexOf('Loan ID');
  var iDate = hdr.indexOf('Date');
  var iAmount = hdr.indexOf('Amount');
  var iPrincipal = hdr.indexOf('Principal');
  var iInterest = hdr.indexOf('Interest');
  var iType = hdr.indexOf('Type');
  var iNotes = hdr.indexOf('Notes');
  var iIdCol = hdr.indexOf('ID');
  if (iLoan < 0 || iDate < 0 || iPrincipal < 0 || iInterest < 0) {
    ui.alert('LOAN_MANUAL_PAYMENTS sheet is missing required columns.'); return;
  }
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, hdr.length).getValues();

  var fixed = 0;
  var alreadyOk = 0;
  var orphans = [];       // {id, loanId, date, amount, notes}
  var noMatchingRow = 0;

  for (var r = 0; r < rows.length; r++) {
    var row = rows[r];
    var notes = iNotes >= 0 ? String(row[iNotes] || '') : '';
    // Only touch Solaris backfill-looking rows.
    var looksBackfill = /backfilled|pre-plaid/i.test(notes) || /2026-0[123]/.test(String(row[iDate]));
    var rowLoanId = String(row[iLoan] || '');

    // Case 1: belongs to the ACTIVE Solaris loan. Force-overwrite the P/I
    // columns from the schedule's expected split for that month. We don't
    // skip "already-set" rows because the common failure mode here is the
    // columns having a wrong value (e.g. 0) that the generic composite math
    // then credits as 0 principal — which is exactly the bug we're fixing.
    if (rowLoanId === activeId) {
      var d = row[iDate] instanceof Date ? row[iDate] : new Date(row[iDate]);
      if (isNaN(d.getTime())) continue;
      var ym = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM');
      var sr = monthToRow[ym];
      if (!sr) { noMatchingRow++; continue; }
      var curPrincipal = Number(row[iPrincipal]);
      var curInterest  = Number(row[iInterest]);
      var pMatches = row[iPrincipal] !== '' && row[iPrincipal] != null && !isNaN(curPrincipal) && Math.abs(curPrincipal - sr.principal) < 0.01;
      var iMatches = row[iInterest]  !== '' && row[iInterest]  != null && !isNaN(curInterest)  && Math.abs(curInterest  - sr.interest)  < 0.01;
      if (pMatches && iMatches) { alreadyOk++; continue; }
      sheet.getRange(r + 2, iPrincipal + 1).setValue(sr.principal);
      sheet.getRange(r + 2, iInterest + 1).setValue(sr.interest);
      if (iType >= 0 && !String(row[iType] || '').trim()) {
        sheet.getRange(r + 2, iType + 1).setValue('received');
      }
      fixed++;
      continue;
    }

    // Case 2: looks like a Solaris backfill but belongs to a DIFFERENT (stale)
    // loan ID. Collect for a cleanup report.
    if (looksBackfill) {
      // Match loosely — amount ~$16,655.63 and date in Jan-Mar 2026
      var amt = Number(row[iAmount] || 0);
      if (Math.abs(amt - 16655.63) < 1) {
        orphans.push({
          id:     iIdCol >= 0 ? String(row[iIdCol] || '') : '(no id)',
          loanId: rowLoanId,
          date:   String(row[iDate] || ''),
          amount: amt,
          notes:  notes
        });
      }
    }
  }

  var msg = 'Fixed ' + fixed + ' Solaris backfill rows with explicit principal/interest.\n' +
            (alreadyOk ? '(' + alreadyOk + ' already had principal set — left alone.)\n' : '') +
            (noMatchingRow ? '(' + noMatchingRow + ' had dates that don\'t map to a schedule row.)\n' : '') +
            '\nActive Solaris Loan ID: ' + activeId + '\n';
  if (orphans.length) {
    msg += '\n⚠ Found ' + orphans.length + ' orphaned backfill rows pointing to stale loan ID(s):\n';
    orphans.forEach(function(o) {
      msg += '  ' + o.id + '  Loan ID: ' + o.loanId + '  Date: ' + o.date + '  $' + o.amount.toFixed(2) + '\n';
    });
    msg += '\nSafe to delete those rows from LOAN_MANUAL_PAYMENTS — they belong to a Solaris loan that no longer exists.';
  }
  ui.alert('Fix Solaris Backfill', msg, ui.ButtonSet.OK);
  Logger.log(msg);
}

function seedSolarisMissingPayments() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var loans = getLoans();
  var solaris = loans.filter(function(l){ return String(l.Name||'').toLowerCase().indexOf('solaris') >= 0; })[0];
  if (!solaris) { ui.alert('No Solaris loan found. Run "Loans → Init Solaris Loan" first.'); return; }
  var resp = ui.alert(
    'Backfill Solaris payments?',
    'This will add MANUAL payment entries for Jan / Feb / Mar 2026 (payments Plaid doesn\'t have).\n\n' +
    'Amount: $16,655.63 each\n' +
    'Dates: 1/7/2026 (from bank statement), 2/6/2026 (estimated), 3/5/2026 (estimated)\n\n' +
    'You can adjust dates later by removing + re-adding on the Loans tab.\n\nProceed?',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp !== ui.Button.OK) return;
  var seeds = [
    { date: '2026-01-07', amount: 16655.63, notes: 'Backfilled: Jan 2026 payment (pre-Plaid, per bank statement)' },
    { date: '2026-02-06', amount: 16655.63, notes: 'Backfilled: Feb 2026 payment (pre-Plaid, estimated date)' },
    { date: '2026-03-05', amount: 16655.63, notes: 'Backfilled: Mar 2026 payment (pre-Plaid, estimated date)' }
  ];
  var added = 0;
  seeds.forEach(function(s) {
    addManualLoanPayment(solaris.ID, s.date, s.amount, s.notes);
    added++;
  });
  ui.alert('Seeded ' + added + ' backfill payments. Refresh the Loans tab to see them.');
}

// Menu-callable one-time seed for Solaris — uses the exact terms Amanda
// pulled off her existing amortization schedule.
function initSolarisLoan() {
  ensureLoansSheet_();
  var loans = getLoans();
  if (loans.some(function(l){ return String(l.Name||'').toLowerCase().indexOf('solaris') >= 0; })) {
    SpreadsheetApp.getUi().alert('Solaris loan already exists in the LOANS sheet — no change made.');
    return;
  }
  addLoan({
    name: 'Solaris-FL Holding LLC Loan',
    entity: 'TLMND',
    originalPrincipal: 1170000,
    accruedInterest: 87901.85,
    effectivePrincipal: 1257901.85,
    annualRate: 10.25,
    termMonths: 120,
    firstPaymentDate: '2026-01-01',
    monthlyPayment: 16655.63,
    paymentType: 'Beginning of Period',
    plaidPattern: 'SOLARIS-FL HOLDI',
    status: 'Active',
    notes: 'Original $1,170,000 disbursed 04/17/25-04/22/25. ' +
           '258 days accrued interest at 10.25% = $87,901.85. ' +
           'Loan amount w/ accrued interest: $1,257,901.85. ' +
           'Est. total interest over life: $740,773.51.'
  });
  SpreadsheetApp.getUi().alert('Solaris loan added. Open the Loans tab on the dashboard.');
}

function getLoans() {
  var sheet = ensureLoansSheet_();
  if (sheet.getLastRow() < 2) return [];
  // Read by ACTUAL header row (not LOANS_HEADERS order) so a schema that
  // evolved by appending columns (Linked Asset ID) still maps correctly to
  // existing data rows. Prevents the "No loans yet" bug where the Linked
  // Asset ID column was appended but LOANS_HEADERS put it before Date Added
  // — every field after position 13 was being read from the wrong column.
  var lastCol = Math.max(sheet.getLastColumn(), LOANS_HEADERS.length);
  var headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastCol).getValues();
  return vals.map(function(r) {
    var obj = {};
    headerRow.forEach(function(h, i){
      if (!h) return;   // skip trailing empty header cells
      var v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      obj[h] = v;
    });
    return obj;
  }).filter(function(o){ return o.ID; });
}

// Map a data payload to a sheet row that matches the ACTUAL header order
// in the LOANS sheet (which may have Linked Asset ID appended at the end
// after auto-migration). Header-name-based so schema drift can't corrupt.
function _loanRowForData_(sheet, data, defaults) {
  var lastCol = Math.max(sheet.getLastColumn(), LOANS_HEADERS.length);
  var headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  return headerRow.map(function(h){
    if (!h) return '';
    if (defaults.hasOwnProperty(h)) return defaults[h];
    return '';
  });
}
function _loanDataToDefaults_(data, id, now) {
  return {
    'ID': id,
    'Name': data.name || '',
    'Entity': data.entity || '',
    'Direction': data.direction || 'Receivable',
    'Source Account': data.sourceAccount || '',
    'Original Principal': Number(data.originalPrincipal) || 0,
    'Accrued Interest': Number(data.accruedInterest) || 0,
    'Effective Principal': Number(data.effectivePrincipal) || Number(data.originalPrincipal) || 0,
    'Annual Rate': Number(data.annualRate) || 0,
    'Term (Months)': Number(data.termMonths) || 0,
    'First Payment Date': data.firstPaymentDate || '',
    'Monthly Payment': Number(data.monthlyPayment) || 0,
    'Payment Type': data.paymentType || 'End of Period',
    'Loan Type': data.loanType || 'Amortizing',
    'Plaid Match Pattern': data.plaidPattern || '',
    'Status': data.status || 'Active',
    'Notes': data.notes || '',
    'Linked Asset ID': data.linkedAssetId || '',
    'Date Added': now,
    'Last Updated': now
  };
}
function addLoan(data) {
  _requireEditor_();
  _logAudit_('addLoan', 'loan', '', data && data.name, 'Added loan: ' + (data && data.name || ''));
  var sheet = ensureLoansSheet_();
  var now = new Date();
  var id = 'l_' + Utilities.getUuid().substring(0, 8);
  var row = _loanRowForData_(sheet, data, _loanDataToDefaults_(data, id, now));
  sheet.appendRow(row);
  return { success: true, id: id };
}

function updateLoan(id, data) {
  _requireEditor_();
  _logAudit_('updateLoan', 'loan', id, data && data.name, 'Updated loan: ' + (data && data.name || ''));
  var sheet = ensureLoansSheet_();
  if (sheet.getLastRow() < 2) return { success: false, error: 'No loans found.' };
  var lastCol = Math.max(sheet.getLastColumn(), LOANS_HEADERS.length);
  var headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var idCol = headerRow.indexOf('ID');
  if (idCol < 0) return { success: false, error: 'LOANS sheet is missing an ID column.' };
  var vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastCol).getValues();
  // Header-name-based partial update — only touch fields the caller sent.
  var fieldMap = {
    'Name': ['name', function(v){ return v; }],
    'Entity': ['entity', function(v){ return v; }],
    'Direction': ['direction', function(v){ return v; }],
    'Source Account': ['sourceAccount', function(v){ return v; }],
    'Original Principal': ['originalPrincipal', function(v){ return Number(v); }],
    'Accrued Interest': ['accruedInterest', function(v){ return Number(v); }],
    'Effective Principal': ['effectivePrincipal', function(v){ return Number(v); }],
    'Annual Rate': ['annualRate', function(v){ return Number(v); }],
    'Term (Months)': ['termMonths', function(v){ return Number(v); }],
    'First Payment Date': ['firstPaymentDate', function(v){ return v; }],
    'Monthly Payment': ['monthlyPayment', function(v){ return Number(v); }],
    'Payment Type': ['paymentType', function(v){ return v; }],
    'Loan Type': ['loanType', function(v){ return v; }],
    'Plaid Match Pattern': ['plaidPattern', function(v){ return v; }],
    'Status': ['status', function(v){ return v; }],
    'Notes': ['notes', function(v){ return v; }],
    'Linked Asset ID': ['linkedAssetId', function(v){ return v; }]
  };
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][idCol]) !== String(id)) continue;
    var row = vals[i].slice();
    headerRow.forEach(function(h, colIdx) {
      if (!h) return;
      if (fieldMap[h]) {
        var m = fieldMap[h];
        if (data[m[0]] !== undefined) row[colIdx] = m[1](data[m[0]]);
      } else if (h === 'Last Updated') {
        row[colIdx] = new Date();
      }
    });
    sheet.getRange(i + 2, 1, 1, lastCol).setValues([row]);
    return { success: true };
  }
  return { success: false, error: 'Loan not found: ' + id };
}

function deleteLoan(id) {
  _requireEditor_();
  var sheet = ensureLoansSheet_();
  if (sheet.getLastRow() < 2) return { success: false, error: 'No loans found.' };
  var vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, LOANS_HEADERS.length).getValues();
  var nameIdx = LOANS_HEADERS.indexOf('Name');
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === String(id)) {
      var name = nameIdx >= 0 ? vals[i][nameIdx] : '';
      _logAudit_('deleteLoan', 'loan', id, name, 'Deleted loan: ' + name);
      sheet.deleteRow(i + 2);
      return { success: true };
    }
  }
  return { success: false, error: 'Loan not found: ' + id };
}

// Amortization schedule generator. Matches the "Beginning of Period" convention
// Amanda's Solaris schedule uses: payment 1 has $0 interest (payment applied
// to principal before interest accrues), then subsequent payments compute
// interest on the pre-payment balance.
function _generateAmortizationSchedule_(loan) {
  var principal = Number(loan['Effective Principal']) || Number(loan['Original Principal']) || 0;
  var annualRate = Number(loan['Annual Rate']) || 0;
  var termMonths = Number(loan['Term (Months)']) || 0;
  var monthlyPayment = Number(loan['Monthly Payment']) || 0;
  var paymentType = String(loan['Payment Type'] || 'End of Period');
  var loanType = String(loan['Loan Type'] || 'Amortizing');
  var firstRaw = loan['First Payment Date'];
  var firstPayment = firstRaw instanceof Date ? firstRaw : new Date(firstRaw);

  if (!principal || !termMonths || !monthlyPayment || isNaN(firstPayment.getTime())) return [];

  // Interest-only loans (e.g. MacDonald): every monthly row = interest only,
  // principal stays untouched until the final maturity row where it balloons.
  if (loanType.toLowerCase().indexOf('interest') >= 0) {
    var monthlyRateIO = (annualRate / 100) / 12;
    // Monthly Payment column overrides the auto-computed principal × rate
    // calc. This is the right behavior for construction loans where only
    // a portion of the committed principal has been drawn (so Amegy bills
    // interest on, say, $2.69M even though the loan is "for" $6.4M). Set
    // Monthly Payment on the LOANS row to whatever the lender actually
    // bills; Effective Principal stays at the full commitment so the
    // dashboard reads "a $6.4M loan" the way Mike wants to see it.
    // Fall back to principal × rate / 12 when Monthly Payment is blank
    // or zero, which preserves MacDonald's behavior.
    var interestPmt = (monthlyPayment && monthlyPayment > 0)
      ? monthlyPayment
      : principal * monthlyRateIO;
    var firstYmdIO = Utilities.formatDate(firstPayment, 'UTC', 'yyyy-MM-dd').split('-');
    var firstYIO = Number(firstYmdIO[0]), firstMIO = Number(firstYmdIO[1]) - 1, firstDIO = Number(firstYmdIO[2]);
    var schedule = [];
    for (var n = 1; n <= termMonths; n++) {
      var targetY = firstYIO, targetM = firstMIO + n - 1;
      while (targetM > 11) { targetY++; targetM -= 12; }
      var daysInTarget = new Date(targetY, targetM + 1, 0).getDate();
      var targetD = Math.min(firstDIO, daysInTarget);
      var dueDate = new Date(targetY, targetM, targetD);
      var isFinal = (n === termMonths);
      var thisPayment  = isFinal ? (interestPmt + principal) : interestPmt;
      var principalPmt = isFinal ? principal : 0;
      var balanceAfter = isFinal ? 0 : principal;
      schedule.push({
        n: n,
        dueDate: Utilities.formatDate(dueDate, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        payment:      Math.round(thisPayment  * 100) / 100,
        interest:     Math.round(interestPmt  * 100) / 100,
        principal:    Math.round(principalPmt * 100) / 100,
        balanceAfter: Math.round(balanceAfter * 100) / 100
      });
    }
    return schedule;
  }

  // Normalize firstPayment to the intended calendar date. "2026-01-01" parsed
  // by new Date() lands on UTC midnight, which in ET reads as 12/31/2025 —
  // shifting all schedule rows a day earlier. Rebuild from the ISO parts so
  // the schedule dates line up with what Amanda entered.
  var firstYmd = Utilities.formatDate(firstPayment, 'UTC', 'yyyy-MM-dd').split('-');
  var firstY = Number(firstYmd[0]), firstM = Number(firstYmd[1]) - 1, firstD = Number(firstYmd[2]);

  var monthlyRate = (annualRate / 100) / 12;
  var balance = principal;
  var schedule = [];
  var isBOP = paymentType.toLowerCase().indexOf('beginning') >= 0;

  for (var n = 1; n <= termMonths; n++) {
    // Safe month-add: clamp the day to the target month's last day so a
    // loan starting on the 31st doesn't roll over ("Feb 31" → "Mar 3").
    var targetY = firstY, targetM = firstM + n - 1;
    while (targetM > 11) { targetY++; targetM -= 12; }
    var daysInTarget = new Date(targetY, targetM + 1, 0).getDate();
    var targetD = Math.min(firstD, daysInTarget);
    var dueDate = new Date(targetY, targetM, targetD);
    var interest, principalPaid, thisPayment;

    if (isBOP && n === 1) {
      // Beginning-of-period, first payment: no interest yet.
      interest = 0;
      thisPayment = Math.min(monthlyPayment, balance);
      principalPaid = thisPayment;
    } else {
      interest = balance * monthlyRate;
      // Final payment: adjust so balance zeroes out exactly.
      var normalPrincipal = monthlyPayment - interest;
      if (normalPrincipal >= balance) {
        principalPaid = balance;
        thisPayment = balance + interest;
      } else {
        principalPaid = normalPrincipal;
        thisPayment = monthlyPayment;
      }
    }

    balance = Math.max(0, balance - principalPaid);
    schedule.push({
      n: n,
      dueDate: Utilities.formatDate(dueDate, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      payment: Math.round(thisPayment * 100) / 100,
      interest: Math.round(interest * 100) / 100,
      principal: Math.round(principalPaid * 100) / 100,
      balanceAfter: Math.round(balance * 100) / 100
    });
    if (balance <= 0.01) break;
  }
  return schedule;
}

// Scan TLMND_TRANSACTIONS for received payments matching this loan's pattern,
// plus any manually-entered payments (from LOAN_MANUAL_PAYMENTS sheet).
// Manual entries are for payments that Plaid doesn't have — e.g. loan
// payments received before the Plaid connection was set up, or into an
// account not synced by Plaid. Merged list is sorted oldest-first.
function _matchLoanPayments_(loan) {
  var payments = [];

  // (1) Plaid-matched payments from TLMND_TRANSACTIONS.
  // The Plaid Match Pattern supports multiple patterns separated by |
  // (e.g. "WASICA HOLDINGS|WASKAR") so loans that arrive under different
  // bank descriptions can all be caught. Match on ANY pattern (OR).
  // Direction determines whether we look for inflows or outflows:
  //   Receivable: positive amounts (money coming in from a borrower)
  //   Payable:    negative amounts (Mike wiring OUT to a lender);
  //               additionally filtered by Source Account when set
  //               so a broad "MORTGAGE" pattern doesn't accidentally
  //               match unrelated wires from other accounts.
  var direction = String(loan['Direction'] || 'Receivable').toLowerCase();
  var isPayable = direction === 'payable';
  var srcAccountFilter = String(loan['Source Account'] || '').toLowerCase().trim();
  // Anything dated before this loan's first payment can't be for this loan
  // — it might be a payment on a prior loan with the same lender (e.g. an
  // old Amegy loan being refinanced by a new Amegy loan). Guard against
  // false positives on both Receivables and Payables.
  var firstPayRaw = loan['First Payment Date'];
  var firstPay = firstPayRaw instanceof Date ? firstPayRaw : new Date(firstPayRaw);
  var firstPayIso = isNaN(firstPay.getTime()) ? null
    : Utilities.formatDate(firstPay, 'UTC', 'yyyy-MM-dd');
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('TLMND_TRANSACTIONS');
  var rawPattern = String(loan['Plaid Match Pattern'] || '').trim();
  var patterns = rawPattern
    ? rawPattern.split('|').map(function(p){ return p.toLowerCase().trim(); }).filter(function(p){ return p.length > 0; })
    : [];
  if (sheet && sheet.getLastRow() >= 2 && patterns.length) {
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var iDate = headers.indexOf('Date');
    var iAccount = headers.indexOf('Account');
    var iName = headers.indexOf('Name');
    var iMerchant = headers.indexOf('Merchant');
    var iAmount = headers.indexOf('Amount USD');
    if (iDate >= 0 && iAmount >= 0 && iName >= 0) {
      var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
      rows.forEach(function(r) {
        // Check pattern against Name AND Merchant together. Plaid sometimes
        // puts identifying detail (e.g. "DEPOSIT ID NUMBER 553083") in
        // Merchant rather than Name — Name may just read "DEPOSIT".
        // Concatenating both fields means a pattern matches no matter
        // which field Plaid filed it under.
        var haystack = (String(r[iName] || '') + ' ' +
                        (iMerchant >= 0 ? String(r[iMerchant] || '') : '')).toLowerCase();
        // ANY of the patterns matches → match.
        var hit = false;
        for (var pi = 0; pi < patterns.length; pi++) {
          if (haystack.indexOf(patterns[pi]) >= 0) { hit = true; break; }
        }
        if (!hit) return;
        var d = r[iDate] instanceof Date ? r[iDate] : new Date(r[iDate]);
        if (isNaN(d.getTime())) return;
        var amount = Number(r[iAmount] || 0);
        // Filter by direction (sign of amount).
        if (isPayable) {
          if (amount >= 0) return;    // Payable needs outflow (negative)
        } else {
          if (amount <= 0) return;    // Receivable needs inflow (positive)
        }
        // Optional source-account filter for Payable loans. Supports
        // pipe-delimited values ("Fidelity 9007|Oriental 0451") so one
        // loan can match payments from multiple accounts — common when
        // the borrower switches which account auto-debits over time.
        // Any substring match (in either direction) counts.
        if (isPayable && srcAccountFilter) {
          var acct = String(r[iAccount] || '').toLowerCase();
          var acctNorm = acct.replace(/[^a-z0-9]/g, '');
          var srcOk = false;
          var srcParts = srcAccountFilter.split('|').map(function(s){ return s.trim(); }).filter(Boolean);
          for (var si = 0; si < srcParts.length; si++) {
            var src = srcParts[si];
            var srcNorm = src.replace(/[^a-z0-9]/g, '');
            if (acct.indexOf(src) >= 0 || acctNorm.indexOf(srcNorm) >= 0 || srcNorm.indexOf(acctNorm) >= 0) {
              srcOk = true; break;
            }
          }
          if (!srcOk) return;
        }
        payments.push({
          date: Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
          amount: Math.abs(amount),   // normalize to positive for display consistency
          account: String(r[iAccount] || ''),
          name: String(r[iName] || ''),
          source: 'plaid'
        });
      });
    }
  }

  // Filter out any payment dated before the loan's first payment date —
  // those can't be for this loan (probably a prior loan with the same
  // lender). Applied AFTER pattern + sign filters so debug tools still see
  // the full pre-filter set if we ever want it.
  if (firstPayIso) {
    payments = payments.filter(function(p){ return p.date >= firstPayIso; });
  }

  // (2) Manual entries for this loan (both received AND missed).
  var manualSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LOAN_MANUAL_PAYMENTS');
  if (manualSheet && manualSheet.getLastRow() >= 2) {
    var mh = manualSheet.getRange(1, 1, 1, manualSheet.getLastColumn()).getValues()[0];
    var mLoan = mh.indexOf('Loan ID');
    var mDate = mh.indexOf('Date');
    var mAmount = mh.indexOf('Amount');
    var mPrincipal = mh.indexOf('Principal');
    var mInterest = mh.indexOf('Interest');
    var mType = mh.indexOf('Type');
    var mNotes = mh.indexOf('Notes');
    var mRows = manualSheet.getRange(2, 1, manualSheet.getLastRow() - 1, mh.length).getValues();
    var loanId = String(loan.ID || '');
    mRows.forEach(function(r) {
      if (String(r[mLoan] || '') !== loanId) return;
      var d = r[mDate] instanceof Date ? r[mDate] : new Date(r[mDate]);
      if (isNaN(d.getTime())) return;
      var type = mType >= 0 ? String(r[mType] || 'received').toLowerCase() : 'received';
      var amount = Number(r[mAmount] || 0);
      // Missed entries have amount=0; received need amount > 0.
      if (type !== 'missed' && amount <= 0) return;
      var manualPrincipal = mPrincipal >= 0 && r[mPrincipal] !== '' ? Number(r[mPrincipal]) : null;
      var manualInterest = mInterest >= 0 && r[mInterest] !== '' ? Number(r[mInterest]) : null;
      payments.push({
        date: Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        amount: amount,
        account: '(manual entry)',
        name: mNotes >= 0 ? (String(r[mNotes] || '') || (type === 'missed' ? 'Missed payment' : 'Manual payment entry')) : (type === 'missed' ? 'Missed payment' : 'Manual payment entry'),
        source: 'manual',
        type: type,           // 'received' | 'missed'
        manualPrincipal: type === 'missed' ? 0 : manualPrincipal,
        manualInterest:  type === 'missed' ? 0 : manualInterest
      });
    });
  }

  payments.sort(function(a, b) { return a.date.localeCompare(b.date); });
  return payments;
}

// ─── Manual Payments ──────────────────────────────────────────────────────
// For payments Plaid doesn't have (predates the connection, wrong account,
// etc.). Stored in LOAN_MANUAL_PAYMENTS. UI: click a Pending/Overdue row
// in the Loans tab → "Mark as received" → creates a row here.
var LOAN_MANUAL_HEADERS = [
  'ID', 'Loan ID', 'Date', 'Amount', 'Principal', 'Interest', 'Type', 'Notes', 'Entered By', 'Entered At'
];

function ensureManualPaymentsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('LOAN_MANUAL_PAYMENTS');
  if (!sheet) {
    sheet = ss.insertSheet('LOAN_MANUAL_PAYMENTS');
    sheet.getRange(1, 1, 1, LOAN_MANUAL_HEADERS.length)
      .setValues([LOAN_MANUAL_HEADERS])
      .setFontWeight('bold').setBackground('#14263d').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    return sheet;
  }
  // Auto-add any headers we've since introduced (Principal, Interest were
  // added when Waskar's lump-sum catch-up needed a real principal split).
  var existing = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
  var missing = LOAN_MANUAL_HEADERS.filter(function(h){ return existing.indexOf(h) < 0; });
  if (missing.length) {
    var startCol = existing.length + 1;
    sheet.getRange(1, startCol, 1, missing.length)
      .setValues([missing])
      .setFontWeight('bold').setBackground('#14263d').setFontColor('#ffffff');
  }
  return sheet;
}

// type: 'received' (default) marks the row paid with amount/principal/interest.
//       'missed' marks the row as intentionally not paid (borrower defaulted
//       for that month). Missed entries have amount=0, don't count as
//       received, and don't reduce the loan balance.
// principal + interest are OPTIONAL. When provided (e.g. for a lump-sum
// catch-up that covers many periods at once), they override the schedule
// row's expected split when computing current balance. When omitted, the
// balance formula falls back to the schedule row's expected principal.
function addManualLoanPayment(loanId, dateStr, amount, notes, principal, interest, type) {
  _requireEditor_();
  if (!loanId || !dateStr) return { success: false, error: 'Loan ID and date required.' };
  type = (type === 'missed') ? 'missed' : 'received';
  if (type === 'received' && !amount) return { success: false, error: 'Amount required for a received payment.' };
  var sheet = ensureManualPaymentsSheet_();
  var id = 'mp_' + Utilities.getUuid().substring(0, 8);
  var amt = type === 'missed' ? 0 : (Number(amount) || 0);
  var pVal = type === 'missed' ? 0 : (principal != null && principal !== '' ? Number(principal) : '');
  var iVal = type === 'missed' ? 0 : (interest  != null && interest  !== '' ? Number(interest)  : '');
  // Build defaults keyed by header NAME, then map onto the sheet's ACTUAL
  // header row. This survives schema drift — the same issue that hit LOANS
  // when the Type column was auto-appended after existing data.
  var defaults = {
    'ID':         id,
    'Loan ID':    loanId,
    'Date':       dateStr,
    'Amount':     amt,
    'Principal':  pVal,
    'Interest':   iVal,
    'Type':       type,
    'Notes':      notes || '',
    'Entered By': _currentUserEmail_() || '(unknown)',
    'Entered At': new Date()
  };
  var lastCol = Math.max(sheet.getLastColumn(), LOAN_MANUAL_HEADERS.length);
  var headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var row = headerRow.map(function(h){ return h && defaults.hasOwnProperty(h) ? defaults[h] : ''; });
  sheet.appendRow(row);
  var splitNote = type === 'missed' ? ' [MISSED]' : ((pVal !== '' && iVal !== '') ? ' (P $' + pVal + ' / I $' + iVal + ')' : '');
  _logAudit_('addManualPayment', 'loan', loanId, '', 'Manual payment: ' + dateStr + ' $' + amt + splitNote + (notes ? ' — ' + notes : ''));
  // getLoansStatus is cached (loansStatus_v1) with a 30s TTL. Without
  // busting it, a freshly-linked Plaid payment doesn't show up as
  // received on the loan for up to 30 seconds — which looks like
  // "nothing happened" from the UI.
  try { if (typeof _invalidateReadCache_ === 'function') _invalidateReadCache_(['loansStatus_v1', 'fullData_v1']); } catch(e) {}
  return { success: true, id: id };
}

function deleteManualLoanPayment(id) {
  _requireEditor_();
  var sheet = ensureManualPaymentsSheet_();
  if (sheet.getLastRow() < 2) return { success: false, error: 'No manual payments.' };
  var vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === String(id)) {
      _logAudit_('deleteManualPayment', 'loan', vals[i][1], '', 'Removed manual payment: ' + id);
      sheet.deleteRow(i + 2);
      try { if (typeof _invalidateReadCache_ === 'function') _invalidateReadCache_(['loansStatus_v1', 'fullData_v1']); } catch(e) {}
      return { success: true };
    }
  }
  return { success: false, error: 'Manual payment not found: ' + id };
}

// Frontend-friendly: remove a manual payment by (loanId, date, amount) so the
// client doesn't need to know the mp_xxx id. Used from the drilldown's
// "Remove Manual Entry" button.
function _removeManualPaymentByLoanAndDate(loanId, dateStr, amount) {
  _requireEditor_();
  var sheet = ensureManualPaymentsSheet_();
  if (sheet.getLastRow() < 2) return { success: false, error: 'No manual payments.' };
  var mh = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iId = mh.indexOf('ID');
  var iLoan = mh.indexOf('Loan ID');
  var iDate = mh.indexOf('Date');
  var iAmount = mh.indexOf('Amount');
  var vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, mh.length).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][iLoan]) !== String(loanId)) continue;
    var rowDate = vals[i][iDate] instanceof Date
      ? Utilities.formatDate(vals[i][iDate], Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(vals[i][iDate] || '');
    if (rowDate !== String(dateStr || '')) continue;
    if (Math.abs(Number(vals[i][iAmount]) - Number(amount)) > 0.01) continue;
    _logAudit_('deleteManualPayment', 'loan', loanId, '', 'Removed manual payment: ' + dateStr + ' $' + amount);
    sheet.deleteRow(i + 2);
    return { success: true };
  }
  return { success: false, error: 'Manual payment not found for that date/amount.' };
}

// Menu-callable: send a SAMPLE alert email right now so Amanda can see the
// format without having to wait for a real overdue payment. Uses sample
// alert records (one Receivable, one Payable, one Asset-based) so every
// section of the modern HTML template renders.
function sendTestLoanAlertEmail() {
  _requireEditor_();
  var props = PropertiesService.getScriptProperties();
  var to = props.getProperty('LOAN_ALERT_RECIPIENT')
        || (typeof _getOwnerEmail_ === 'function' ? _getOwnerEmail_() : '')
        || props.getProperty('DAILY_PDF_RECIPIENT');
  var cc = props.getProperty('LOAN_ALERT_CC_RECIPIENT') || _LOAN_ALERT_CC_DEFAULT;
  if (!to) { SpreadsheetApp.getUi().alert('No primary recipient found. Set LOAN_ALERT_RECIPIENT or OWNER_EMAIL script property.'); return; }

  var receivableAlerts = [{
    loanName: 'MacDonald Loan (44 N Green Acre Drive)',
    entity:   'TLMND',
    n:        29,
    expected: 2083.33,
    due:      '2026-10-01',
    daysPast: 12
  }];
  var payableAlerts = [{
    loanName: 'Texas Mortgage — 709 Kuhlman Rd (Amegy Bank)',
    entity:   'NF USA TX LLC',
    n:        1,
    expected: 17666.67,
    due:      '2026-11-01',
    daysPast: 13,
    source:   'NF USA TX'   // _buildLoanAlertHtml_ looks up live balance
  }];
  var assetAlerts = [];
  var totalAlerts = receivableAlerts.length + payableAlerts.length + assetAlerts.length;

  var htmlBody = _buildLoanAlertHtml_(receivableAlerts, payableAlerts, assetAlerts, totalAlerts, to, cc);
  // Insert a bright TEST banner at the very top of the shell content so
  // the recipient can't miss that this isn't a live alert.
  var testBanner = '<div style="max-width:720px;margin:0 auto 10px auto;padding:10px 14px;background:#fff3cd;border:1px solid #ffe08a;border-radius:4px;color:#7a5f00;font-family:-apple-system,BlinkMacSystemFont,\'Segoe UI\',Arial,sans-serif;font-size:12.5px;font-weight:600">TEST ALERT — for previewing the format only. No real payment is overdue.</div>';
  htmlBody = testBanner + htmlBody;

  var plainBody = '*** TEST ALERT — for previewing the format only. No real payment is overdue. ***\n\n' +
                  _buildLoanAlertPlain_(receivableAlerts, payableAlerts, assetAlerts, totalAlerts, to, cc);

  var mailOpts = {
    to: to,
    subject: '[TEST] Loan Payment Alert — ' + totalAlerts + ' overdue payment' + (totalAlerts === 1 ? '' : 's'),
    htmlBody: htmlBody,
    body: plainBody,
    name: 'Loan Payment Monitor (TEST)'
  };
  if (cc) mailOpts.cc = cc;
  MailApp.sendEmail(mailOpts);
  SpreadsheetApp.getUi().alert('Test alert sent.\n\nTo: ' + to + (cc ? '\nCC: ' + cc : '') + '\n\nCheck your inbox in a minute.');
}

// Daily 7 AM alert: check every ACTIVE loan (both directions); if a schedule
// row's due date is more than GRACE days ago and there's no matching Plaid
// payment AND no manual Received/Missed entry, email Amanda + Brandon so
// someone can chase it down. Covers:
//   Receivable (📥 owed to Mike) — borrower hasn't paid this month
//   Payable    (📤 Mike owes)   — outgoing payment didn't get taken out
var _LOAN_ALERT_GRACE_DAYS = 10;   // Amanda: "by the 10th of the month if it isnt there then email me"
var _LOAN_ALERT_CC_DEFAULT = 'brandon.cheema@nf6.com';

// Look up the current USD balance of the account that a loan's Source Account
// field refers to. We match Source Account substring against Assets first
// (since payment accounts are usually cash assets on the tracker), then fall
// back to Liabilities (in case the source is a linked credit card).
// Returns { name, balance } or null if we can't find a match.
function _lookupAccountBalance_(sourceAccount) {
  var q = String(sourceAccount || '').toLowerCase().trim();
  if (!q) return null;

  // Assets
  try {
    var aSheet = getSheet_('ASSETS');
    var aData = aSheet.getDataRange().getValues();
    var aH = aData[0];
    var iName = aH.indexOf('Name');
    var iUsd  = aH.indexOf('USD Value');
    var iMine = aH.indexOf('My Share USD');
    var iArch = aH.indexOf('Archived');
    if (iName >= 0) {
      for (var r = 1; r < aData.length; r++) {
        var arch = iArch >= 0 ? (String(aData[r][iArch] || '').toLowerCase() === 'yes' || aData[r][iArch] === true) : false;
        if (arch) continue;
        var name = String(aData[r][iName] || '').toLowerCase();
        if (name && name.indexOf(q) >= 0) {
          // Prefer My Share USD (what actually shows on the dashboard); fall
          // back to USD Value if the sharing column is empty for this row.
          var bal = iMine >= 0 ? Number(aData[r][iMine]) || 0 : 0;
          if (!bal && iUsd >= 0) bal = Number(aData[r][iUsd]) || 0;
          return { name: String(aData[r][iName] || ''), balance: bal };
        }
      }
    }
  } catch(e) { Logger.log('_lookupAccountBalance_ (assets) failed: ' + e.message); }

  // Liabilities
  try {
    var lSheet = getSheet_('LIABILITIES');
    var lData = lSheet.getDataRange().getValues();
    var lH = lData[0];
    var liName = lH.indexOf('Name');
    var liUsd  = lH.indexOf('USD Value');
    var liArch = lH.indexOf('Archived');
    if (liName >= 0) {
      for (var lr = 1; lr < lData.length; lr++) {
        var larch = liArch >= 0 ? (String(lData[lr][liArch] || '').toLowerCase() === 'yes' || lData[lr][liArch] === true) : false;
        if (larch) continue;
        var lname = String(lData[lr][liName] || '').toLowerCase();
        if (lname && lname.indexOf(q) >= 0) {
          var lbal = liUsd >= 0 ? Number(lData[lr][liUsd]) || 0 : 0;
          return { name: String(lData[lr][liName] || ''), balance: -lbal };  // liability = negative
        }
      }
    }
  } catch(e) { Logger.log('_lookupAccountBalance_ (liabilities) failed: ' + e.message); }

  return null;
}

function _fmtBalanceUSD_(n) {
  var neg = n < 0;
  var abs = Math.abs(n);
  return (neg ? '-' : '') + '$' + abs.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function checkLoanPaymentAlerts() {
  var props = PropertiesService.getScriptProperties();
  // Primary recipient: LOAN_ALERT_RECIPIENT if set, else the owner email
  // (Amanda), else the daily/weekly PDF recipient as a final fallback.
  var to = props.getProperty('LOAN_ALERT_RECIPIENT')
        || (typeof _getOwnerEmail_ === 'function' ? _getOwnerEmail_() : '')
        || props.getProperty('DAILY_PDF_RECIPIENT')
        || props.getProperty('WEEKLY_PDF_RECIPIENT');
  // CC: LOAN_ALERT_CC_RECIPIENT if set, else Brandon (per Amanda's default).
  var cc = props.getProperty('LOAN_ALERT_CC_RECIPIENT') || _LOAN_ALERT_CC_DEFAULT;
  if (!to) {
    Logger.log('checkLoanPaymentAlerts: no primary recipient configured.');
    return;
  }
  var statuses;
  try { statuses = getLoansStatus(); }
  catch(e) { Logger.log('checkLoanPaymentAlerts: getLoansStatus failed: ' + e.message); return; }

  var today = new Date();
  var todayMs = today.getTime();
  var receivableAlerts = [];
  var payableAlerts = [];

  (statuses || []).forEach(function(s) {
    var loan = s.loan || {};
    if (String(loan.Status||'').toLowerCase() !== 'active') return;
    var dir = String(loan.Direction||'Receivable').toLowerCase();
    var bucket = dir === 'payable' ? payableAlerts : receivableAlerts;
    var schedule = s.schedule || [];
    schedule.forEach(function(row) {
      if (row.received || row.missed) return;
      var due = new Date(row.dueDate + 'T00:00:00');
      var daysPast = Math.floor((todayMs - due.getTime()) / 86400000);
      if (daysPast >= _LOAN_ALERT_GRACE_DAYS) {
        bucket.push({
          loanName: loan.Name || '(unnamed loan)',
          entity:   loan.Entity || '',
          source:   loan['Source Account'] || '',
          n: row.n,
          due: row.dueDate,
          expected: row.payment,
          daysPast: daysPast
        });
      }
    });
  });

  // Also scan ASSETS for Promissory Notes / Loans Receivable rows whose
  // Details.loanDue is past grace. These are receivables that live only on
  // the ASSETS sheet (not seeded as a LOANS row), e.g. the Dominican
  // Republic loan — visible on the dashboard with "Overdue 75d" but
  // invisible to this alerter until now.
  var assetAlerts = [];
  try {
    var assetsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ASSETS');
    if (assetsSheet && assetsSheet.getLastRow() >= 2) {
      var aHdr = assetsSheet.getRange(1, 1, 1, assetsSheet.getLastColumn()).getValues()[0];
      var aIdCat = aHdr.indexOf('Category');
      var aIdName = aHdr.indexOf('Name');
      var aIdEnt = aHdr.indexOf('Entity');
      var aIdDet = aHdr.indexOf('Details');
      var aIdArch = aHdr.indexOf('Archived');
      var aIdLinked = aHdr.indexOf('Linked Asset ID');   // some loans already alert via LOANS
      // Build set of asset IDs already covered by a LOANS-sheet-driven alert
      var coveredAssetIds = {};
      (statuses || []).forEach(function(s) {
        var lid = String((s.loan||{})['Linked Asset ID'] || '').trim();
        if (lid) coveredAssetIds[lid] = true;
      });
      var aData = assetsSheet.getRange(2, 1, assetsSheet.getLastRow() - 1, aHdr.length).getValues();
      for (var ar = 0; ar < aData.length; ar++) {
        var row = aData[ar];
        var cat = String(row[aIdCat] || '').toLowerCase();
        if (cat.indexOf('loan') < 0 && cat.indexOf('promissory') < 0) continue;
        var arch = aIdArch >= 0 ? String(row[aIdArch] || '').toLowerCase() : '';
        if (arch === 'yes' || arch === 'true') continue;
        if (coveredAssetIds[String(row[0])]) continue;   // already alerted via LOANS
        var detRaw = aIdDet >= 0 ? row[aIdDet] : '';
        if (!detRaw) continue;
        var det; try { det = JSON.parse(detRaw); } catch(e) { continue; }
        // Honor a per-asset suppress flag. Set via Tracker → Loans → Pause
        // overdue alerts for an asset — intended for loans where you've
        // deliberately paused chasing (e.g. Dominican Republic loan where
        // Mike hasn't decided what to do yet). The row still shows on the
        // dashboard with its real history; it just doesn't nag.
        if (det && (det.suppressAlerts === true || String(det.alertStatus||'').toLowerCase() === 'paused')) continue;
        var dueStr = det && det.loanDue;
        if (!dueStr) continue;
        var dueDate = new Date(String(dueStr) + (String(dueStr).length === 10 ? 'T00:00:00' : ''));
        if (isNaN(dueDate.getTime())) continue;
        var dp = Math.floor((todayMs - dueDate.getTime()) / 86400000);
        if (dp < _LOAN_ALERT_GRACE_DAYS) continue;
        assetAlerts.push({
          loanName: String(row[aIdName] || '(unnamed asset loan)'),
          entity:   aIdEnt >= 0 ? String(row[aIdEnt] || '') : '',
          due:      String(dueStr).substring(0, 10),
          daysPast: dp
        });
      }
    }
  } catch (e) { Logger.log('checkLoanPaymentAlerts: asset-scan failed: ' + e.message); }

  var totalAlerts = receivableAlerts.length + payableAlerts.length + assetAlerts.length;
  if (!totalAlerts) { Logger.log('checkLoanPaymentAlerts: no overdue payments (grace=' + _LOAN_ALERT_GRACE_DAYS + ' days).'); return; }

  // Shell/hero/tiles/table helpers live in Compliance.gs and are safe to
  // call from any file (Apps Script hoists all declarations globally).
  var htmlBody = _buildLoanAlertHtml_(receivableAlerts, payableAlerts, assetAlerts, totalAlerts, to, cc);
  var plainBody = _buildLoanAlertPlain_(receivableAlerts, payableAlerts, assetAlerts, totalAlerts, to, cc);

  var mailOpts = {
    to: to,
    subject: 'Loan Payment Alert — ' + totalAlerts + ' overdue payment' + (totalAlerts === 1 ? '' : 's'),
    body: plainBody,
    htmlBody: htmlBody,
    name: 'Loan Payment Monitor'
  };
  if (cc) mailOpts.cc = cc;

  MailApp.sendEmail(mailOpts);
  Logger.log('checkLoanPaymentAlerts: emailed ' + totalAlerts + ' alerts to ' + to + (cc ? ' cc ' + cc : ''));
}

// Build the modern-styled HTML body for the loan payment alert. Mirrors
// the Dorado-report / Compliance-reminder look: serif title, navy hero
// card with a gold number, stat tiles, navy-header tables.
function _buildLoanAlertHtml_(recv, pay, asset, total, to, cc) {
  // Exposure totals for the hero + tiles.
  var recvExpected  = recv.reduce(function(s, a) { return s + Number(a.expected || 0); }, 0);
  var payExpected   = pay.reduce(function(s, a) { return s + Number(a.expected || 0); }, 0);
  var totalExposure = recvExpected + payExpected;

  var tiles = [
    { label: 'Payments overdue', value: total, color: _COMP_RED },
    { label: 'Owed to us', value: '$' + Math.round(recvExpected).toLocaleString(), sub: recv.length + ' loan' + (recv.length === 1 ? '' : 's') },
    { label: 'We owe', value: '$' + Math.round(payExpected).toLocaleString(), sub: pay.length + ' loan' + (pay.length === 1 ? '' : 's') },
    { label: 'Asset notes', value: asset.length, sub: 'promissory / receivable' }
  ];

  var heroValue = String(total) + '<span style="font-size:16px;color:#9fb0c3;font-weight:400;margin-left:6px">payment' + (total === 1 ? '' : 's') + '</span>';

  var sections = '';

  // Receivables table.
  if (recv.length) {
    sections += _compSectionHeading_('Loans Owed to Mike');
    var recvRows = recv.map(function(a) {
      var past = Math.abs(a.daysPast || 0);
      return [
        '<div style="font-weight:600;color:' + _COMP_NAVY + '">' + _complianceEscH_(a.loanName) + '</div>' +
          (a.entity ? '<div style="color:' + _COMP_MUTED + ';font-size:11px;margin-top:2px">' + _complianceEscH_(a.entity) + '</div>' : ''),
        '<span style="color:' + _COMP_MUTED + ';font-size:11.5px;white-space:nowrap">Payment #' + _complianceEscH_(String(a.n || '')) + '</span>',
        '<span style="color:' + _COMP_NAVY + ';font-variant-numeric:tabular-nums;white-space:nowrap">' + _complianceEscH_(_compFmtDate_(a.due) || a.due || '') + '</span>',
        '<span style="color:' + _COMP_RED + ';font-weight:600;font-size:11px;white-space:nowrap">' + past + 'd overdue</span>',
        '<span style="color:' + _COMP_NAVY + ';font-weight:600;font-variant-numeric:tabular-nums;white-space:nowrap">$' + Number(a.expected || 0).toLocaleString(undefined, {minimumFractionDigits:2, maximumFractionDigits:2}) + '</span>'
      ];
    });
    sections += _compTable_(
      [{label:'Loan'}, {label:'Payment'}, {label:'Due'}, {label:'Overdue'}, {label:'Expected', align:'right'}],
      recvRows
    );
  }

  // Payables table (with account balance + shortfall warning inline).
  if (pay.length) {
    sections += _compSectionHeading_('Loans Mike Owes');
    var payRows = pay.map(function(a) {
      var past = Math.abs(a.daysPast || 0);
      var sourceLine = '(no source account set)';
      var balanceLine = '';
      if (a.source) {
        var acct = _lookupAccountBalance_(a.source);
        if (acct) {
          var short = acct.balance < Number(a.expected || 0);
          sourceLine = _complianceEscH_(acct.name);
          balanceLine = '<div style="margin-top:3px;color:' + (short ? _COMP_RED : _COMP_MUTED) + ';font-size:11px;font-variant-numeric:tabular-nums">Balance: ' + _complianceEscH_(_fmtBalanceUSD_(acct.balance)) + (short ? ' — SHORT ' + _complianceEscH_(_fmtBalanceUSD_(Number(a.expected || 0) - acct.balance)) : '') + '</div>';
        } else {
          sourceLine = _complianceEscH_(a.source);
          balanceLine = '<div style="margin-top:3px;color:' + _COMP_MUTED + ';font-size:11px;font-style:italic">Not found on Assets/Liabilities to check balance</div>';
        }
      }
      return [
        '<div style="font-weight:600;color:' + _COMP_NAVY + '">' + _complianceEscH_(a.loanName) + '</div>' +
          (a.entity ? '<div style="color:' + _COMP_MUTED + ';font-size:11px;margin-top:2px">' + _complianceEscH_(a.entity) + '</div>' : ''),
        '<span style="color:' + _COMP_MUTED + ';font-size:11.5px;white-space:nowrap">Payment #' + _complianceEscH_(String(a.n || '')) + '</span>',
        '<span style="color:' + _COMP_NAVY + ';font-variant-numeric:tabular-nums;white-space:nowrap">' + _complianceEscH_(_compFmtDate_(a.due) || a.due || '') + '</span>',
        '<span style="color:' + _COMP_RED + ';font-weight:600;font-size:11px;white-space:nowrap">' + past + 'd overdue</span>',
        '<div style="color:' + _COMP_NAVY + ';font-size:11.5px">From: ' + sourceLine + '</div>' + balanceLine,
        '<span style="color:' + _COMP_NAVY + ';font-weight:600;font-variant-numeric:tabular-nums;white-space:nowrap">$' + Number(a.expected || 0).toLocaleString(undefined, {minimumFractionDigits:2, maximumFractionDigits:2}) + '</span>'
      ];
    });
    sections += _compTable_(
      [{label:'Loan'}, {label:'Payment'}, {label:'Due'}, {label:'Overdue'}, {label:'Source'}, {label:'Expected', align:'right'}],
      payRows
    );
  }

  // Asset-based receivables.
  if (asset.length) {
    sections += _compSectionHeading_('Asset-Based Loans (Promissory Notes / Receivables)');
    var assetRows = asset.map(function(a) {
      var past = Math.abs(a.daysPast || 0);
      return [
        '<div style="font-weight:600;color:' + _COMP_NAVY + '">' + _complianceEscH_(a.loanName) + '</div>' +
          (a.entity ? '<div style="color:' + _COMP_MUTED + ';font-size:11px;margin-top:2px">' + _complianceEscH_(a.entity) + '</div>' : ''),
        '<span style="color:' + _COMP_NAVY + ';font-variant-numeric:tabular-nums">' + _complianceEscH_(_compFmtDate_(a.due) || a.due || '') + '</span>',
        '<span style="color:' + _COMP_RED + ';font-weight:600;font-size:11px">' + past + 'd overdue</span>'
      ];
    });
    sections += _compTable_(
      [{label:'Loan'}, {label:'Due'}, {label:'Overdue', align:'right'}],
      assetRows
    );
  }

  // "Next steps" callout box.
  var nextSteps =
    '<div style="margin-top:10px;background:' + _COMP_SOFT + ';border-left:3px solid ' + _COMP_GOLD + ';padding:14px 18px;border-radius:3px">' +
      '<div style="font-family:Georgia,\'Times New Roman\',serif;font-size:13.5px;font-weight:700;color:' + _COMP_NAVY + ';margin-bottom:6px">Next steps</div>' +
      '<div style="color:' + _COMP_NAVY + ';font-size:12.5px;line-height:1.6">' +
        '<strong>Receivables:</strong> reach out to the borrower. If they say they already paid, open the Loans tab → click the row → <em>Mark Payment as Received</em> with their actual date.<br>' +
        '<strong>Payables:</strong> check the source account for a recent outgoing wire/ACH. If it went out but Plaid missed it, <em>Mark Payment as Received</em>. If it truly didn\'t go out, follow up with the lender and <em>Mark as Missed</em>.' +
      '</div>' +
    '</div>';

  var body =
    '<p style="margin:0 0 20px 0;color:' + _COMP_NAVY + ';font-size:14px;line-height:1.5">' +
      total + ' loan payment' + (total === 1 ? ' is' : 's are') + ' more than ' + _LOAN_ALERT_GRACE_DAYS + ' days past due with no matching Plaid activity.' +
    '</p>' +
    _compHero_('Loan payments overdue · ' + _LOAN_ALERT_GRACE_DAYS + 'd past grace', heroValue, '#f0a0a0') +
    _compStatTiles_(tiles) +
    sections +
    nextSteps;

  var today = (new Date()).toISOString().substring(0, 10);
  return _compEmailShell_('Loan Payment Alert', _compFmtDate_(today), body);
}

// Plain-text fallback (for mail clients that don't render the HTML body).
function _buildLoanAlertPlain_(recv, pay, asset, total, to, cc) {
  var lines = ['Loan payment alerts — ' + total + ' payment(s) are more than ' + _LOAN_ALERT_GRACE_DAYS + ' days past due with no matching Plaid activity:', ''];
  if (recv.length) {
    lines.push('LOANS OWED TO MIKE (borrower payments missing)');
    lines.push('--------------------------------------------------');
    recv.forEach(function(a) {
      lines.push('  * ' + a.loanName + (a.entity ? ' (' + a.entity + ')' : ''));
      lines.push('    Payment #' + a.n + ' - Expected $' + Number(a.expected||0).toFixed(2));
      lines.push('    Due: ' + a.due + ' (' + a.daysPast + ' days overdue)');
      lines.push('');
    });
  }
  if (pay.length) {
    lines.push('LOANS MIKE OWES (outgoing payments not detected)');
    lines.push('--------------------------------------------------');
    pay.forEach(function(a) {
      lines.push('  * ' + a.loanName + (a.entity ? ' (' + a.entity + ')' : ''));
      lines.push('    Payment #' + a.n + ' - Expected $' + Number(a.expected||0).toFixed(2));
      lines.push('    Due: ' + a.due + ' (' + a.daysPast + ' days overdue)');
      lines.push('    From: ' + (a.source || '(no account set)'));
      if (a.source) {
        var acct = _lookupAccountBalance_(a.source);
        if (acct) {
          var short = acct.balance < Number(a.expected||0);
          lines.push('    Balance: ' + _fmtBalanceUSD_(acct.balance) + (short ? ' SHORT by ' + _fmtBalanceUSD_(Number(a.expected||0) - acct.balance) : ''));
        }
      }
      lines.push('');
    });
  }
  if (asset.length) {
    lines.push('ASSET-BASED LOANS (promissory notes / receivables past due)');
    lines.push('--------------------------------------------------');
    asset.forEach(function(a) {
      lines.push('  * ' + a.loanName + (a.entity ? ' (' + a.entity + ')' : ''));
      lines.push('    Due: ' + a.due + ' (' + a.daysPast + ' days overdue)');
      lines.push('');
    });
  }
  lines.push('Next steps:');
  lines.push('  Receivables: reach out to the borrower. In Loans tab, Mark Payment as Received with the actual date they sent.');
  lines.push('  Payables: check source account. If paid, Mark Payment as Received. If missed, follow up and Mark as Missed.');
  lines.push('');
  lines.push('Config: recipient = ' + to + (cc ? ' | cc = ' + cc : ''));
  return lines.join('\n');
}

// Trigger-callable: recompute every loan's status, which internally syncs
// each loan's outstanding balance to its Linked Asset. Called from the daily
// 7 AM trigger so dashboard asset values stay fresh without needing anyone
// to visit the Loans tab. No return value; errors logged, never thrown.
function syncAllLoanLinkedAssets() {
  try {
    var results = getLoansStatus();
    var synced = 0;
    (results || []).forEach(function(s){
      if (s && s.summary && s.summary.linkedAssetSync && s.summary.linkedAssetSync.updated) synced++;
    });
    Logger.log('syncAllLoanLinkedAssets: ran across ' + (results||[]).length + ' loans, ' + synced + ' asset balances updated.');
  } catch(e) {
    Logger.log('syncAllLoanLinkedAssets failed: ' + e.message);
  }
}

// Web-callable — full status for the dashboard Loans tab. Returns an array
// per active loan with:
//   { loan, schedule (rows w/ received flag + actual date+amount), summary }
// Wrapped in try/catch per-loan so ONE loan with bad data can't zero out the
// whole response — the frontend gets partial results plus an _error field
// per broken loan.
function getLoansStatus() {
  var all = getLoans();
  Logger.log('getLoansStatus: getLoans returned ' + all.length + ' rows');
  var loans = all.filter(function(l){ return String(l.Status||'').toLowerCase() !== 'deleted'; });
  Logger.log('getLoansStatus: after status-filter, ' + loans.length + ' active loans');
  var result = loans.map(function(loan) {
    try { return _computeLoanStatus_(loan); }
    catch(e) {
      Logger.log('getLoansStatus: loan "' + loan.Name + '" errored: ' + e.message + '\n' + (e.stack || ''));
      return {
        loan: loan,
        schedule: [],
        summary: { paymentsReceived: 0, paymentsScheduled: 0, totalReceived: 0, totalScheduled: 0, currentBalance: 0, nextDue: null, pctPaid: 0 },
        _error: e.message
      };
    }
  });
  // Normalize the entire response before returning to the client. google.script.run's
  // serializer silently returns null if any nested value is unserializable (e.g. an
  // undefined field, a shared object reference, or a Date snuck in). JSON round-trip
  // guarantees the return is a clean tree of primitives + arrays + plain objects.
  try {
    return JSON.parse(JSON.stringify(result));
  } catch(e) {
    Logger.log('getLoansStatus: JSON round-trip failed: ' + e.message);
    return [];
  }
}

function _computeLoanStatus_(loan) {
    var schedule = _generateAmortizationSchedule_(loan);
    var payments = _matchLoanPayments_(loan);

    // Interest-only lump sum auto-split: for interest-only loans, borrowers
    // often pay lump wires covering multiple months (e.g. MacDonald's
    // 6/1/2026 $8,333 wire = 4 months of $2,083.33). Detect Plaid entries
    // that are >=1.5x the expected monthly and distribute them across N
    // consecutive months so each month shows as ✓ Received without
    // double-counting.
    // Manual entries are user-controlled — we don't touch them here.
    var loanType = String(loan['Loan Type'] || 'Amortizing');
    var expectedMonthly = Number(loan['Monthly Payment']) || 0;
    if (loanType.toLowerCase().indexOf('interest') >= 0 && expectedMonthly > 0) {
      var expanded = [];
      payments.forEach(function(p) {
        var isPlaid = (p.source || 'plaid') === 'plaid';
        if (!isPlaid || p.amount < expectedMonthly * 1.5) { expanded.push(p); return; }
        // Round to nearest whole month; cap at 24 to avoid runaway if a
        // borrower prepays years at once (unlikely but bounded).
        var monthsCovered = Math.min(24, Math.max(2, Math.round(p.amount / expectedMonthly)));
        var startYmd = String(p.date || '').split('-');
        var y = Number(startYmd[0]), m = Number(startYmd[1]) - 1, d = Number(startYmd[2]) || 1;
        for (var i = 0; i < monthsCovered; i++) {
          var subM = m + i, subY = y;
          while (subM > 11) { subY++; subM -= 12; }
          var subDate = subY + '-' + ('0'+(subM+1)).slice(-2) + '-' + ('0'+d).slice(-2);
          expanded.push({
            date: subDate,
            amount: expectedMonthly,
            account: p.account,
            name: 'Part ' + (i+1) + ' of ' + monthsCovered + ' — $' + p.amount.toFixed(2) + ' lump wire on ' + p.date,
            source: 'plaid',
            type: 'received'
          });
        }
      });
      payments = expanded;
    }

    // Month-based matching: ALL payments in a calendar month go to that
    // month's schedule row as a COMPOSITE entry. Handles the common case
    // where one monthly payment arrives as two wires a day apart (e.g.
    // Waskar's $1,000 on Apr 6 + $6,128 on Apr 7 = one $7,128 April
    // payment). If no schedule row exists for a payment's month (payment
    // before first due or after last), fall back to the closest row.
    //
    // Build month → row index map.
    var monthToRow = {};
    schedule.forEach(function(r, i) {
      var ym = r.dueDate.substring(0, 7);
      if (monthToRow[ym] == null) monthToRow[ym] = i;
    });
    // Group payments by target row.
    var paymentsByRow = {};   // rowIdx → [payment, payment, ...]
    payments.forEach(function(p) {
      var ym = p.date.substring(0, 7);
      var rowIdx = monthToRow[ym];
      if (rowIdx == null) {
        // No schedule row for this month — find closest by date distance.
        var bestI = -1, bestDelta = Infinity;
        for (var i = 0; i < schedule.length; i++) {
          var delta = Math.abs(new Date(schedule[i].dueDate + 'T00:00:00').getTime() -
                               new Date(p.date + 'T00:00:00').getTime());
          if (delta < bestDelta) { bestDelta = delta; bestI = i; }
        }
        rowIdx = bestI;
      }
      if (rowIdx < 0) return;
      if (!paymentsByRow[rowIdx]) paymentsByRow[rowIdx] = [];
      paymentsByRow[rowIdx].push(p);
    });

    var scheduleWithStatus = schedule.map(function(row, i) {
      var ps = paymentsByRow[i] || [];
      if (!ps.length) {
        return {
          n: row.n, dueDate: row.dueDate, payment: row.payment,
          interest: row.interest, principal: row.principal, balanceAfter: row.balanceAfter,
          received: false, missed: false,
          actualDate: null, actualAmount: null, variance: 0,
          source: null, principalPaid: 0, txn: null, txns: []
        };
      }
      // If ALL entries on this row are missed, mark the row missed (not
      // received, no principal credited, no amount). If mixed missed +
      // received, the received portion wins — the missed markers become
      // just notes in the drilldown.
      var allMissed = ps.every(function(p){ return p.type === 'missed'; });
      if (allMissed) {
        return {
          n: row.n, dueDate: row.dueDate, payment: row.payment,
          interest: row.interest, principal: row.principal, balanceAfter: row.balanceAfter,
          received: false, missed: true,
          actualDate: ps[0].date, actualAmount: 0, variance: 0,
          source: 'manual', principalPaid: 0,
          txn: { date: ps[0].date, amount: 0, account: '(missed)', name: ps[0].name || 'Missed payment', source: 'manual', type: 'missed' },
          txns: ps.map(function(p){ return { date: p.date, amount: 0, account: '(missed)', name: p.name || 'Missed payment', source: 'manual', type: 'missed' }; })
        };
      }
      // Composite math (received): sum the payment amounts; sum the principal
      // portions (manual entries use their stored split, Plaid entries
      // pro-rate the row's expected principal by the payment's share of
      // expected total). Ignore any missed entries mixed in.
      var received = ps.filter(function(p){ return p.type !== 'missed'; });
      var totalAmount = received.reduce(function(s, p){ return s + (p.amount||0); }, 0);
      var totalPrincipal = 0;
      received.forEach(function(p){
        if (p.manualPrincipal != null) {
          totalPrincipal += p.manualPrincipal;
        } else {
          var expected = row.payment || 1;
          totalPrincipal += (row.principal || 0) * (p.amount / expected);
        }
      });
      var earliestDate = received[0].date;
      var dominantSource = received.every(function(p){ return p.source === 'manual'; })
        ? 'manual'
        : (received.some(function(p){ return p.source === 'manual'; }) ? 'mixed' : 'plaid');
      var txnList = ps.map(function(p){
        return { date: p.date, amount: p.amount, account: p.account, name: p.name, source: p.source || 'plaid', type: p.type || 'received', manualPrincipal: p.manualPrincipal, manualInterest: p.manualInterest };
      });
      return {
        n: row.n, dueDate: row.dueDate, payment: row.payment,
        interest: row.interest, principal: row.principal, balanceAfter: row.balanceAfter,
        received: true, missed: false,
        actualDate: earliestDate,
        actualAmount: totalAmount,
        variance: totalAmount - row.payment,
        source: dominantSource,
        principalPaid: totalPrincipal,
        txn: txnList[0],   // primary — first chronologically (kept for backward compat)
        txns: txnList      // full list — frontend can show all in drilldown
      };
    });

    var received = scheduleWithStatus.filter(function(r){ return r.received; });
    var missed   = scheduleWithStatus.filter(function(r){ return r.missed;   });
    var totalReceived = received.reduce(function(s, r){ return s + (r.actualAmount||0); }, 0);
    var totalScheduled = schedule.reduce(function(s, r){ return s + r.payment; }, 0);
    // Break out received into principal vs interest so an interest-only
    // loan like MacDonald visibly shows $58k received / $0 principal —
    // making it obvious the loan balance isn't being paid down.
    var totalPrincipalReceived = received.reduce(function(s, r){ return s + (r.principalPaid || 0); }, 0);
    var totalInterestReceived  = received.reduce(function(s, r){
      return s + Math.max(0, (r.actualAmount || 0) - (r.principalPaid || 0));
    }, 0);

    // Current outstanding balance = effective principal minus principal
    // actually paid down by received rows. Works whether the received rows
    // are contiguous or scattered (e.g. Apr–Sep matched, Jan–Mar still
    // pending), because we're summing what actually happened rather than
    // trusting the schedule's precomputed balanceAfter (which assumes all
    // prior rows were paid on time).
    // Uses each row's principalPaid (manual override if provided, else the
    // schedule's expected split) so a $220,966 catch-up wire correctly
    // credits its $84,746 principal portion instead of just $2,500.
    var principalPaid = received.reduce(function(s, r){ return s + (r.principalPaid || 0); }, 0);
    var effective = Number(loan['Effective Principal']) || 0;
    var currentBalance = Math.max(0, effective - principalPaid);

    // Next expected payment (first row that isn't yet received OR missed).
    var nextDue = scheduleWithStatus.find(function(r){ return !r.received && !r.missed; }) || null;

    // If this loan is linked to an asset, push the current outstanding
    // balance up to that asset row on the Assets sheet so the dashboard
    // stays consistent. This is a light writeback — only fires when the
    // asset's stored value actually differs from what the loan schedule
    // computes, so most Loans-tab loads are read-only.
    var linkedAssetId = String(loan['Linked Asset ID'] || '').trim();
    var linkSync = null;
    if (linkedAssetId) {
      try { linkSync = _syncLinkedAssetBalance_(linkedAssetId, currentBalance, loan['Name']); }
      catch(e) { Logger.log('_syncLinkedAssetBalance_ failed for ' + linkedAssetId + ': ' + e.message); }
    }

    return {
      loan: loan,
      schedule: scheduleWithStatus,
      summary: {
        paymentsReceived:  received.length,
        paymentsMissed:    missed.length,
        paymentsScheduled: schedule.length,
        totalReceived:     totalReceived,
        totalPrincipalReceived: totalPrincipalReceived,
        totalInterestReceived:  totalInterestReceived,
        totalScheduled:    totalScheduled,
        currentBalance:    currentBalance,
        nextDue:           nextDue,
        pctPaid:           schedule.length ? (received.length / schedule.length) : 0,
        linkedAssetSync:   linkSync
      }
    };
}

// Update the linked ASSET or LIABILITY row's stored balance to match the
// loan's current outstanding. Dispatches by looking up the ID in Assets
// first, then Liabilities — a linked Payable loan (e.g. the Texas /
// Amegy mortgage) can now sync into the Liabilities sheet directly, so
// paying it down drives the liability total down on the dashboard.
// Returns { updated: bool, oldValue, newValue, kind } for the UI.
function _syncLinkedAssetBalance_(linkedId, loanBalance, loanName) {
  if (!linkedId) return null;
  var asAsset = _syncLinkedAssetRow_(linkedId, loanBalance, loanName);
  if (asAsset) return asAsset;
  return _syncLinkedLiabilityRow_(linkedId, loanBalance, loanName);
}

function _syncLinkedAssetRow_(assetId, loanBalance, loanName) {
  var sheet = getSheet_('ASSETS');
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var iId    = headers.indexOf('ID');
  var iLocal = headers.indexOf('Local Value');
  var iUsd   = headers.indexOf('USD Value');
  var iMine  = headers.indexOf('My Share USD');
  var iUpd   = headers.indexOf('Last Updated');
  if (iId < 0 || iMine < 0) return null;
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][iId]) !== String(assetId)) continue;
    // My Share % is INFORMATIONAL only on this schema — the loan balance IS
    // already the share-adjusted amount. Write the loan balance to every
    // value column 1:1 without multiplying by share%.
    var oldMine = iMine >= 0 ? (Number(data[r][iMine]) || 0) : 0;
    if (Math.abs(loanBalance - oldMine) < 1) return { updated: false, oldValue: oldMine, newValue: loanBalance, kind: 'asset' };
    if (iLocal >= 0) sheet.getRange(r + 1, iLocal + 1).setValue(loanBalance);
    if (iUsd   >= 0) sheet.getRange(r + 1, iUsd + 1).setValue(loanBalance);
    if (iMine  >= 0) sheet.getRange(r + 1, iMine + 1).setValue(loanBalance);
    if (iUpd   >= 0) sheet.getRange(r + 1, iUpd + 1).setValue(new Date());
    _logAudit_('syncLoanBalance', 'asset', assetId, loanName, 'Synced from loan: ' + loanBalance.toFixed(2));
    return { updated: true, oldValue: oldMine, newValue: loanBalance, kind: 'asset' };
  }
  return null;
}

// Same idea but for the LIABILITIES sheet. Liabilities have Amount (local)
// and USD Value — no My Share %, so the loan balance writes 1:1.
function _syncLinkedLiabilityRow_(liabId, loanBalance, loanName) {
  var sheet = getSheet_('LIABILITIES');
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var iId    = headers.indexOf('ID');
  var iAmt   = headers.indexOf('Amount');
  var iUsd   = headers.indexOf('USD Value');
  var iUpd   = headers.indexOf('Last Updated');
  if (iId < 0) return null;
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][iId]) !== String(liabId)) continue;
    var oldUsd = iUsd >= 0 ? (Number(data[r][iUsd]) || 0) : 0;
    if (Math.abs(loanBalance - oldUsd) < 1) return { updated: false, oldValue: oldUsd, newValue: loanBalance, kind: 'liability' };
    if (iAmt >= 0) sheet.getRange(r + 1, iAmt + 1).setValue(loanBalance);
    if (iUsd >= 0) sheet.getRange(r + 1, iUsd + 1).setValue(loanBalance);
    if (iUpd >= 0) sheet.getRange(r + 1, iUpd + 1).setValue(new Date());
    _logAudit_('syncLoanBalance', 'liability', liabId, loanName, 'Synced from loan: ' + loanBalance.toFixed(2));
    return { updated: true, oldValue: oldUsd, newValue: loanBalance, kind: 'liability' };
  }
  return null;
}

// Diagnostic — runs getLoansStatus and shows what it returned. Answers
// "the sheet has data but the Loans tab is empty — what's actually happening
// server-side?" Any per-loan errors are surfaced.
function debugLoansStatus() {
  var r = getLoansStatus();
  var report = 'getLoansStatus returned ' + r.length + ' loan status object(s).\n\n';
  r.forEach(function(s, i) {
    report += '── Loan ' + (i+1) + ' ──\n';
    report += '  Name: ' + (s.loan && s.loan.Name || '(missing)') + '\n';
    report += '  ID:   ' + (s.loan && s.loan.ID   || '(missing)') + '\n';
    report += '  Schedule rows: ' + (s.schedule ? s.schedule.length : 0) + '\n';
    report += '  Payments received: ' + (s.summary && s.summary.paymentsReceived) + '\n';
    report += '  Current balance:   $' + (s.summary && s.summary.currentBalance) + '\n';
    if (s._error) report += '  ⚠ ERROR: ' + s._error + '\n';
    report += '\n';
  });
  if (!r.length) report += '(empty — check LOANS sheet + browser console)';
  Logger.log(report);
  SpreadsheetApp.getUi().alert('getLoansStatus Diagnostic', report, SpreadsheetApp.getUi().ButtonSet.OK);
}

// Diagnostic — dumps the raw contents of the LOANS sheet as an alert so we
// can see whether the header row and data rows are actually aligned. Useful
// after schema migrations or when the Loans tab shows shifted / empty data.
function debugLoansSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('LOANS');
  if (!sheet) { SpreadsheetApp.getUi().alert('LOANS sheet does not exist.'); return; }
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  var report = 'LOANS sheet: ' + lastRow + ' rows × ' + lastCol + ' columns\n\n';
  if (lastRow < 1) { report += '(sheet is empty)'; SpreadsheetApp.getUi().alert('Debug LOANS', report, SpreadsheetApp.getUi().ButtonSet.OK); return; }
  var allVals = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  report += 'HEADER ROW:\n';
  allVals[0].forEach(function(h, i){ report += '  Col ' + (i+1) + ': "' + h + '"\n'; });
  report += '\n';
  for (var r = 1; r < allVals.length; r++) {
    report += 'ROW ' + (r+1) + ':\n';
    allVals[r].forEach(function(v, i){
      var vDisp = v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : String(v);
      if (vDisp.length > 60) vDisp = vDisp.substring(0, 57) + '...';
      report += '  Col ' + (i+1) + ' (' + (allVals[0][i] || '?') + '): ' + vDisp + '\n';
    });
    report += '\n';
  }
  Logger.log(report);
  var ui = SpreadsheetApp.getUi();
  var alertText = report.length > 6000 ? report.substring(0, 6000) + '\n\n… (truncated — full report in Executions log)' : report;
  ui.alert('LOANS Sheet Debug', alertText, ui.ButtonSet.OK);
}

// Diagnostic — shows Amanda what the Plaid matcher is actually seeing for a
// given loan. Menu-callable. Answers: is the January payment missing because
// (a) the sheet doesn't have January data at all, or (b) the January
// transaction has a different name than the loan's Plaid Match Pattern?
function debugLoanMatches() {
  var loans = getLoans();
  if (!loans.length) { SpreadsheetApp.getUi().alert('No loans registered yet.'); return; }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('TLMND_TRANSACTIONS');
  if (!sheet || sheet.getLastRow() < 2) { SpreadsheetApp.getUi().alert('TLMND_TRANSACTIONS is empty.'); return; }
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iDate = headers.indexOf('Date');
  var iName = headers.indexOf('Name');
  var iAmount = headers.indexOf('Amount USD');
  var iAccount = headers.indexOf('Account');
  var iNotes = headers.indexOf('Notes');
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();

  // Overall sheet stats.
  var minDate = null, maxDate = null;
  rows.forEach(function(r){
    var d = r[iDate] instanceof Date ? r[iDate] : new Date(r[iDate]);
    if (isNaN(d.getTime())) return;
    if (!minDate || d < minDate) minDate = d;
    if (!maxDate || d > maxDate) maxDate = d;
  });

  var report = 'TLMND_TRANSACTIONS: ' + rows.length + ' rows\n' +
               'Date range: ' + (minDate ? Utilities.formatDate(minDate, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '?') +
               ' → ' + (maxDate ? Utilities.formatDate(maxDate, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '?') + '\n\n';

  loans.forEach(function(loan) {
    var pattern = String(loan['Plaid Match Pattern'] || '').toLowerCase().trim();
    var name = String(loan.Name || '');
    report += '── ' + name + ' ──\n';
    report += 'Loan pattern: "' + loan['Plaid Match Pattern'] + '"\n';
    if (!pattern) { report += '  (no pattern set — cannot match)\n\n'; return; }

    // (1) Broader search: try the first significant word of the pattern
    //     (e.g. "solaris" from "SOLARIS-FL HOLDI") so we catch alternate
    //     spellings like "SOLARIS WIRE" or "SOLARIS PAYMENT".
    var firstWord = (pattern.match(/[a-z]{4,}/) || [''])[0];
    var broadMatches = [], exactMatches = [], excludedMatches = [], negativeMatches = [];
    rows.forEach(function(r) {
      var n = String(r[iName] || '').toLowerCase();
      var amt = Number(r[iAmount] || 0);
      var notes = String(r[iNotes] || '');
      var isExc = notes.indexOf('[EXCLUDED]') >= 0;
      var d = r[iDate] instanceof Date ? r[iDate] : new Date(r[iDate]);
      var ds = isNaN(d.getTime()) ? '?' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      var rowSum = ds + '  $' + amt.toFixed(2) + '  ' + String(r[iName] || '').substring(0, 80) +
                   (isExc ? ' [EXCLUDED]' : '');
      if (firstWord && n.indexOf(firstWord) >= 0) {
        broadMatches.push(rowSum);
        if (n.indexOf(pattern) >= 0) {
          if (isExc) excludedMatches.push(rowSum);
          else if (amt <= 0) negativeMatches.push(rowSum);
          else exactMatches.push(rowSum);
        }
      }
    });
    report += 'Broad match ("' + firstWord + '" anywhere): ' + broadMatches.length + ' rows\n';
    report += 'Exact pattern match, matched: ' + exactMatches.length + ' rows\n';
    if (excludedMatches.length) report += 'Exact match but EXCLUDED: ' + excludedMatches.length + ' rows\n';
    if (negativeMatches.length) report += 'Exact match but amount <= 0 (outflow): ' + negativeMatches.length + ' rows\n';
    report += '\nAll broad matches (widest possible):\n';
    broadMatches.forEach(function(m){ report += '  ' + m + '\n'; });
    report += '\n';
  });

  // Log AND alert. Long output → open in the sheet's execution log.
  Logger.log(report);
  var ui = SpreadsheetApp.getUi();
  // Alert dialog has a size limit; truncate if huge.
  var alertText = report.length > 6000 ? report.substring(0, 6000) + '\n\n… (truncated — full report in Executions log)' : report;
  ui.alert('Loan Matcher Diagnostic', alertText, ui.ButtonSet.OK);
}

// Web-callable — returns the loan (if any) linked to a given asset ID.
// Used by the asset detail modal to show a banner directing users to the
// Loans tab instead of maintaining a separate manual Payment Log.
function getLoanLinkedToAsset(assetId) {
  if (!assetId) return null;
  var loans = getLoans();
  var linked = loans.filter(function(l){ return String(l['Linked Asset ID']||'') === String(assetId); })[0];
  if (!linked) return null;
  // Also compute LIVE totals from the loan's schedule + Plaid-matched
  // payments so the asset detail modal can show real Principal Received,
  // Interest Received, Outstanding Interest, etc. — instead of "--" when
  // the manual payment log on the asset is empty.
  var summary = null;
  try {
    var status = _computeLoanStatus_(linked);
    if (status && status.summary) summary = status.summary;
  } catch (e) {
    Logger.log('getLoanLinkedToAsset: _computeLoanStatus_ failed for ' + linked.ID + ': ' + e.message);
  }
  return {
    loanId: linked.ID,
    loanName: linked.Name,
    plaidPattern: linked['Plaid Match Pattern'],
    monthlyPayment: linked['Monthly Payment'],
    originalPrincipal: Number(linked['Original Principal']) || 0,
    effectivePrincipal: Number(linked['Effective Principal']) || 0,
    annualRate: Number(linked['Annual Rate']) || 0,
    loanType: linked['Loan Type'] || 'Amortizing',
    firstPaymentDate: linked['First Payment Date'],
    totals: summary ? {
      principalReceived: Number(summary.totalPrincipalReceived) || 0,
      interestReceived:  Number(summary.totalInterestReceived)  || 0,
      totalReceived:     Number(summary.totalReceived)          || 0,
      currentBalance:    Number(summary.currentBalance)         || 0,
      paymentsReceived:  summary.paymentsReceived               || 0,
      paymentsScheduled: summary.paymentsScheduled              || 0
    } : null
  };
}

// Web-callable — for the "Linked Asset / Liability" dropdown in the Loans
// modal. Returns EVERY non-archived asset AND non-archived liability so
// Amanda can link a Receivable loan to an Asset row (increases net worth)
// or a Payable loan to a Liability row (increases debt). Each row is
// tagged with `kind: 'asset' | 'liability'` so the frontend can render
// them under separate optgroups. Sort: by kind, then category/type, then
// name.
function getLoanableAssets() {
  var out = [];

  // Assets
  var aSheet = getSheet_('ASSETS');
  var aData = aSheet.getDataRange().getValues();
  var aH = aData[0];
  var aI = {
    id: aH.indexOf('ID'), name: aH.indexOf('Name'), cat: aH.indexOf('Category'),
    ent: aH.indexOf('Entity'), share: aH.indexOf('My Share %'),
    mine: aH.indexOf('My Share USD'), arch: aH.indexOf('Archived')
  };
  for (var r = 1; r < aData.length; r++) {
    var arch = aI.arch >= 0 ? (String(aData[r][aI.arch] || '').toLowerCase() === 'yes' || aData[r][aI.arch] === true) : false;
    if (arch) continue;
    out.push({
      id:           String(aData[r][aI.id] || ''),
      kind:         'asset',
      name:         String(aData[r][aI.name] || ''),
      category:     String(aData[r][aI.cat] || ''),
      entity:       aI.ent >= 0 ? String(aData[r][aI.ent] || '') : '',
      sharePct:     aI.share >= 0 ? (Number(aData[r][aI.share]) || 100) : 100,
      currentValue: aI.mine >= 0 ? (Number(aData[r][aI.mine]) || 0) : 0
    });
  }

  // Liabilities (for Payable loans — Texas / Amegy mortgage, etc.)
  var lSheet = getSheet_('LIABILITIES');
  var lData = lSheet.getDataRange().getValues();
  var lH = lData[0];
  var lI = {
    id: lH.indexOf('ID'), name: lH.indexOf('Name'), type: lH.indexOf('Type'),
    usd: lH.indexOf('USD Value'), arch: lH.indexOf('Archived')
  };
  for (var r2 = 1; r2 < lData.length; r2++) {
    var larch = lI.arch >= 0 ? (String(lData[r2][lI.arch] || '').toLowerCase() === 'yes' || lData[r2][lI.arch] === true) : false;
    if (larch) continue;
    out.push({
      id:           String(lData[r2][lI.id] || ''),
      kind:         'liability',
      name:         String(lData[r2][lI.name] || ''),
      category:     lI.type >= 0 ? String(lData[r2][lI.type] || '') : 'Liability',
      entity:       '',
      sharePct:     100,
      currentValue: lI.usd >= 0 ? (Number(lData[r2][lI.usd]) || 0) : 0
    });
  }

  out.sort(function(a, b){
    if (a.kind !== b.kind) return a.kind === 'asset' ? -1 : 1;
    var c = String(a.category||'').localeCompare(String(b.category||''));
    if (c !== 0) return c;
    return String(a.name||'').localeCompare(String(b.name||''));
  });
  return out;
}


// ── Pause / resume overdue alerts for an asset-based loan ─────────────────
//
// For asset-based loans (promissory notes / loans receivable that live on
// ASSETS but aren't seeded as LOANS rows — e.g. the Dominican Republic
// loan), the overdue alerter has no per-loan "pause" switch. This writes
// a suppressAlerts flag into the row's Details JSON, and the asset-scan
// in checkLoanPaymentAlerts honors it (skips the row). Idempotent and
// reversible via the same menu.
//
// Menu-callable. Prompts for the asset name (substring match), lists
// matches if ambiguous, then toggles the flag.

function pauseAssetLoanAlerts() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('ASSETS');
  if (!sheet || sheet.getLastRow() < 2) { ui.alert('No ASSETS rows found.'); return; }
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iName = hdr.indexOf('Name');
  var iCat  = hdr.indexOf('Category');
  var iEnt  = hdr.indexOf('Entity');
  var iDet  = hdr.indexOf('Details');
  var iArch = hdr.indexOf('Archived');
  if (iName < 0 || iCat < 0 || iDet < 0) { ui.alert('ASSETS sheet missing Name/Category/Details columns.'); return; }

  // Build the list of asset-based loans that COULD alert (loan/promissory
  // category, not archived, has a loanDue in Details). Show their current
  // suppress state so Amanda can pick which one to toggle.
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, hdr.length).getValues();
  var candidates = [];
  data.forEach(function(row, i) {
    var cat = String(row[iCat] || '').toLowerCase();
    if (cat.indexOf('loan') < 0 && cat.indexOf('promissory') < 0) return;
    var arch = iArch >= 0 ? String(row[iArch] || '').toLowerCase() : '';
    if (arch === 'yes' || arch === 'true') return;
    var detRaw = row[iDet];
    var det = {}; try { det = detRaw ? JSON.parse(detRaw) : {}; } catch(e) { det = {}; }
    if (!det.loanDue) return;
    candidates.push({
      rowIdx:   i + 2,
      name:     String(row[iName] || ''),
      entity:   iEnt >= 0 ? String(row[iEnt] || '') : '',
      due:      det.loanDue,
      paused:   det.suppressAlerts === true || String(det.alertStatus||'').toLowerCase() === 'paused',
      det:      det
    });
  });

  if (!candidates.length) {
    ui.alert('No asset-based loans found (ASSETS rows with Category containing "loan" or "promissory" and a loanDue date in Details).');
    return;
  }

  // Show the list and ask which to toggle. Accept EITHER the row number
  // from the list OR any unique substring of the loan name.
  var list = candidates.map(function(c, i) {
    return (i + 1) + '. ' + (c.paused ? '[PAUSED] ' : '[active] ') + c.name + (c.entity ? ' · ' + c.entity : '') + '  (due ' + String(c.due).substring(0, 10) + ')';
  }).join('\n');
  var resp = ui.prompt('Pause / Resume Overdue Alerts',
    'Asset-based loans that overdue-alerts can fire on:\n\n' + list +
    '\n\nType the NUMBER from the list (e.g. "1") or any part of the loan name. ' +
    'A row marked [PAUSED] will not trigger daily overdue alert emails until you toggle it back.',
    ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var raw = String(resp.getResponseText() || '').trim();
  if (!raw) return;
  var pick = null;
  // Try as a 1-based list number first.
  if (/^\d+$/.test(raw)) {
    var n = parseInt(raw, 10);
    if (n >= 1 && n <= candidates.length) pick = candidates[n - 1];
    else { ui.alert('Number out of range. Pick between 1 and ' + candidates.length + '.'); return; }
  } else {
    var needle = raw.toLowerCase();
    var matches = candidates.filter(function(c) { return c.name.toLowerCase().indexOf(needle) >= 0; });
    if (!matches.length) {
      ui.alert('No loan name contains "' + raw + '". Try the row number from the list instead (1–' + candidates.length + ').');
      return;
    }
    if (matches.length > 1) {
      ui.alert('Multiple matches — type the row number instead, or refine the search:\n\n' + matches.map(function(m) { return '  • ' + m.name; }).join('\n'));
      return;
    }
    pick = matches[0];
  }
  var nowPaused = !pick.paused;
  pick.det.suppressAlerts = nowPaused;
  if (nowPaused) pick.det.alertStatus = 'paused';
  else           delete pick.det.alertStatus;
  sheet.getRange(pick.rowIdx, iDet + 1).setValue(JSON.stringify(pick.det));
  ui.alert('"' + pick.name + '" is now ' + (nowPaused
    ? 'PAUSED — the daily overdue alerter will skip this row until you toggle it back.'
    : 'ACTIVE — the daily overdue alerter will include this row again on the next run.'));
  Logger.log('pauseAssetLoanAlerts: ' + pick.name + ' → ' + (nowPaused ? 'paused' : 'active'));
}

// Menu-callable: just show which asset-based loans currently have their
// overdue alerts paused. Read-only — no toggling. Useful for "wait, which
// ones did I pause and when?" questions without having to run the toggle
// menu and risk flipping the wrong row.
function listPausedAssetLoans() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('ASSETS');
  if (!sheet || sheet.getLastRow() < 2) { ui.alert('No ASSETS rows found.'); return; }
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iName = hdr.indexOf('Name');
  var iCat  = hdr.indexOf('Category');
  var iEnt  = hdr.indexOf('Entity');
  var iDet  = hdr.indexOf('Details');
  var iArch = hdr.indexOf('Archived');
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, hdr.length).getValues();
  var paused = [];
  data.forEach(function(row) {
    var cat = String(row[iCat] || '').toLowerCase();
    if (cat.indexOf('loan') < 0 && cat.indexOf('promissory') < 0) return;
    var arch = iArch >= 0 ? String(row[iArch] || '').toLowerCase() : '';
    if (arch === 'yes' || arch === 'true') return;
    var detRaw = row[iDet];
    var det = {}; try { det = detRaw ? JSON.parse(detRaw) : {}; } catch(e) { det = {}; }
    if (det.suppressAlerts === true || String(det.alertStatus||'').toLowerCase() === 'paused') {
      paused.push({
        name:   String(row[iName] || ''),
        entity: iEnt >= 0 ? String(row[iEnt] || '') : '',
        due:    det.loanDue ? String(det.loanDue).substring(0, 10) : '(no due date)'
      });
    }
  });
  if (!paused.length) {
    ui.alert('No asset-based loans are currently paused.\n\nAll of them will trigger overdue alerts normally. To pause one, use Tracker → Loans → Pause / Resume overdue alerts for an asset-based loan.');
    return;
  }
  var list = paused.map(function(p, i) {
    return (i + 1) + '. ' + p.name + (p.entity ? ' · ' + p.entity : '') + '  (due ' + p.due + ')';
  }).join('\n');
  ui.alert('Paused asset-based loans (' + paused.length + ')',
    list + '\n\nTo unpause any of these, use Tracker → Loans → Pause / Resume overdue alerts for an asset-based loan — same menu, pick the row, it toggles back to active.',
    ui.ButtonSet.OK);
}


// ── "Link Plaid transaction" picker: find candidates + link one ───────────
//
// When the auto-matcher misses a payment (e.g. a check deposit that Plaid
// logs as just "DEPOSIT" with no identifying detail), Amanda can click
// "Link Plaid txn" on the Pending/Overdue schedule row, see a list of
// candidate Plaid rows, and pick the one that satisfied that payment.
// The pick flows through the existing addManualLoanPayment path so it
// shows up as a Manual payment on the schedule — just with notes that
// record which Plaid row it came from.

// Returns up to 25 candidate inflow rows from TLMND_TRANSACTIONS that
// could plausibly be the missing payment:
//   - Direction matches the loan (Receivable → positive amounts;
//     Payable → negative amounts, converted to positive for display)
//   - Amount within ±$500 of expectedAmount (loose so slight
//     under/overpayments still show up)
//   - Not already matched by any LOANS row's Plaid Match Pattern (so we
//     don't suggest the same transaction for two different loans)
//   - Not already linked to a manual payment on this same loan on the
//     same date + amount (avoid obvious duplicates)
//   - Sorted by how close the date is to dueDateIso (nearest first)
// loanId + expectedAmount + dueDateIso drive the query; opts is optional:
//   { showAll: true }  → bypass the amount-tolerance filter (useful when the
//                        actual payment is way off expected, e.g. construction
//                        loan with only partial principal drawn)
function getUnmatchedTLMNDInflowCandidates(loanId, expectedAmount, dueDateIso, opts) {
  if (!loanId) return [];
  opts = opts || {};
  var showAll = opts.showAll === true;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var loansSheet = ss.getSheetByName('LOANS');
  if (!loansSheet || loansSheet.getLastRow() < 2) return [];

  // Resolve the requesting loan's direction + source account + all patterns.
  var lHdr = loansSheet.getRange(1, 1, 1, loansSheet.getLastColumn()).getValues()[0];
  var lData = loansSheet.getRange(2, 1, loansSheet.getLastRow() - 1, lHdr.length).getValues();
  var iLId   = lHdr.indexOf('ID');
  var iDir   = lHdr.indexOf('Direction');
  var iSrc   = lHdr.indexOf('Source Account');
  var iPat   = lHdr.indexOf('Plaid Match Pattern');
  var thisLoan = null;
  // Patterns from OTHER loans — we only skip candidates that belong to a
  // different loan. Skipping candidates that match the CURRENT loan's own
  // pattern would hide the very transactions we're trying to link
  // (classic bug: Texas loan pattern "AMEGY BANK|ZIONS BANC" would filter
  // out the actual Amegy ACH we want to show in the picker).
  var allPatterns = [];
  lData.forEach(function(row) {
    var isThisLoan = String(row[iLId]) === String(loanId);
    if (isThisLoan) { thisLoan = row; return; }
    var pat = String(row[iPat] || '').trim();
    if (pat) {
      pat.split('|').map(function(p){ return p.toLowerCase().trim(); }).filter(Boolean).forEach(function(p) {
        allPatterns.push(p);
      });
    }
  });
  if (!thisLoan) return [];
  var direction = String(thisLoan[iDir] || 'Receivable').toLowerCase();
  var isPayable = direction === 'payable';
  var sourceAccount = iSrc >= 0 ? String(thisLoan[iSrc] || '').toLowerCase().trim() : '';

  // Already-linked rows (date+amount) so re-opening the picker doesn't
  // suggest the same transaction twice.
  var manualSheet = ss.getSheetByName('LOAN_MANUAL_PAYMENTS');
  var linkedKeys = {};
  if (manualSheet && manualSheet.getLastRow() >= 2) {
    var mHdr = manualSheet.getRange(1, 1, 1, manualSheet.getLastColumn()).getValues()[0];
    var mData = manualSheet.getRange(2, 1, manualSheet.getLastRow() - 1, mHdr.length).getValues();
    var mLoan = mHdr.indexOf('Loan ID');
    var mDate = mHdr.indexOf('Date');
    var mAmt  = mHdr.indexOf('Amount');
    mData.forEach(function(r) {
      if (String(r[mLoan]) !== String(loanId)) return;
      var d = r[mDate] instanceof Date ? Utilities.formatDate(r[mDate], 'UTC', 'yyyy-MM-dd') : String(r[mDate] || '').substring(0, 10);
      linkedKeys[d + '|' + Number(r[mAmt] || 0).toFixed(2)] = true;
    });
  }

  var expected = Number(expectedAmount) || 0;
  var dueDate = dueDateIso ? new Date(dueDateIso + 'T12:00:00') : null;
  // Widen tolerance so construction loans (partial draws) and other
  // large-variance cases surface the real payment. ±$500 or ±50%,
  // whichever larger. showAll bypasses entirely.
  var tol = Math.max(500, expected * 0.5);

  // Scan a given sheet and push accepted rows into results.
  function scanSheet(sheet) {
    if (!sheet || sheet.getLastRow() < 2) return [];
    var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var iDate  = hdr.indexOf('Date');
    var iAcct  = hdr.indexOf('Account');
    var iName  = hdr.indexOf('Name');
    var iMerch = hdr.indexOf('Merchant');
    var iAmt   = hdr.indexOf('Amount USD');
    if (iDate < 0 || iAmt < 0 || iName < 0) return [];
    var iCat = hdr.indexOf('Category');
    var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, hdr.length).getValues();
    var out = [];
    data.forEach(function(r) {
      var amount = Number(r[iAmt] || 0);
      if (isPayable) { if (amount >= 0) return; } else { if (amount <= 0) return; }
      var absAmt = Math.abs(amount);
      if (!showAll && Math.abs(absAmt - expected) > tol) return;
      var acct = String(r[iAcct] || '');
      // Payable loans with a Source Account set: only show transactions
      // from that account (or ANY of them if pipe-delimited — common for
      // loans whose auto-debit moves between accounts). Fuzzy substring
      // match in either direction, normalized to alphanumeric.
      if (isPayable && sourceAccount) {
        var acctL = acct.toLowerCase();
        var acctNorm = acctL.replace(/[^a-z0-9]/g, '');
        var srcOk = false;
        var srcParts = sourceAccount.split('|').map(function(s){ return s.trim(); }).filter(Boolean);
        for (var si = 0; si < srcParts.length; si++) {
          var src = srcParts[si];
          var srcNorm = src.replace(/[^a-z0-9]/g, '');
          if (acctL.indexOf(src) >= 0 || acctNorm.indexOf(srcNorm) >= 0 || srcNorm.indexOf(acctNorm) >= 0) {
            srcOk = true; break;
          }
        }
        if (!srcOk) return;
      }
      var name = String(r[iName] || '');
      var merch = iMerch >= 0 ? String(r[iMerch] || '') : '';
      var haystack = (name + ' ' + merch).toLowerCase();
      // Skip if already matched by any OTHER loan's pattern.
      var alreadyMatched = false;
      for (var pi = 0; pi < allPatterns.length; pi++) {
        if (haystack.indexOf(allPatterns[pi]) >= 0) { alreadyMatched = true; break; }
      }
      if (alreadyMatched) return;
      var d = r[iDate] instanceof Date ? r[iDate] : new Date(r[iDate]);
      if (isNaN(d.getTime())) return;
      var dISO = Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
      var key = dISO + '|' + absAmt.toFixed(2);
      if (linkedKeys[key]) return;
      var daysFromDue = dueDate ? Math.round((d.getTime() - dueDate.getTime()) / 86400000) : 0;
      out.push({
        date:         dISO,
        amount:       absAmt,
        name:         name,
        merchant:     merch,
        account:      acct,
        category:     iCat >= 0 ? String(r[iCat] || '') : '',
        daysFromDue:  daysFromDue,
        amountDelta:  absAmt - expected
      });
    });
    return out;
  }

  // Search both sheets so we catch loans that pay from accounts outside the
  // TLMND sync (Texas → NF USA TX, etc.). Dedupe on date+amount+account.
  var candidates = scanSheet(ss.getSheetByName('TLMND_TRANSACTIONS'));
  var plaidCands = scanSheet(ss.getSheetByName('PLAID_TRANSACTIONS'));
  var seenKey = {};
  candidates.forEach(function(c) { seenKey[c.date + '|' + c.amount.toFixed(2) + '|' + c.account] = true; });
  plaidCands.forEach(function(c) {
    var k = c.date + '|' + c.amount.toFixed(2) + '|' + c.account;
    if (!seenKey[k]) { candidates.push(c); seenKey[k] = true; }
  });

  // Sort by date-proximity to due date (nearest first), then by amount-match.
  candidates.sort(function(a, b) {
    var da = Math.abs(a.daysFromDue), db = Math.abs(b.daysFromDue);
    if (da !== db) return da - db;
    return Math.abs(a.amountDelta) - Math.abs(b.amountDelta);
  });
  return candidates.slice(0, 25);
}


// Diagnostic: dump every PLAID_TRANSACTIONS outflow from any NF USA TX
// account in the last 45 days. Shows date, account, name, merchant, amount
// so we can see EXACTLY what Plaid has and why the Link Plaid picker
// isn't surfacing the Amegy ACH that Amanda knows cleared.
function debugTexasAccountRecentOutflows() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var sheet = ss.getSheetByName('PLAID_TRANSACTIONS');
  if (!sheet || sheet.getLastRow() < 2) {
    ui.alert('PLAID_TRANSACTIONS is empty.\n\nRun Tracker → All Transactions → Sync ALL Plaid Transactions first.');
    return;
  }
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iDate  = hdr.indexOf('Date');
  var iAcct  = hdr.indexOf('Account');
  var iName  = hdr.indexOf('Name');
  var iMerch = hdr.indexOf('Merchant');
  var iAmt   = hdr.indexOf('Amount USD');
  if (iDate < 0 || iAcct < 0 || iAmt < 0) {
    ui.alert('PLAID_TRANSACTIONS missing required columns (Date, Account, Amount USD).');
    return;
  }
  var cutoff = new Date(); cutoff.setDate(cutoff.getDate() - 45);
  var cutoffISO = Utilities.formatDate(cutoff, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, hdr.length).getValues();
  var rows = [];
  var allAccounts = {};
  data.forEach(function(r) {
    var acct = String(r[iAcct] || '');
    allAccounts[acct] = (allAccounts[acct] || 0) + 1;
    // Only outflows from any account containing "TX" / "Texas"
    var acctL = acct.toLowerCase();
    if (acctL.indexOf('tx') < 0 && acctL.indexOf('texas') < 0) return;
    var amt = Number(r[iAmt] || 0);
    if (amt >= 0) return;
    var d = r[iDate];
    var dISO = d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(d || '').substring(0, 10);
    if (dISO < cutoffISO) return;
    rows.push({
      date: dISO,
      amt:  Math.abs(amt),
      name: String(r[iName] || ''),
      merch: iMerch >= 0 ? String(r[iMerch] || '') : '',
      acct: acct
    });
  });
  rows.sort(function(a, b) { return a.date < b.date ? 1 : -1; });   // newest first
  var acctList = Object.keys(allAccounts).sort().map(function(a) { return '  "' + a + '" — ' + allAccounts[a] + ' txns'; }).join('\n');
  if (!rows.length) {
    ui.alert('Diagnostic: no NF USA TX outflows in PLAID_TRANSACTIONS (last 45 days)',
      'No outflow rows found where the Account label contains "tx" or "texas".\n\n' +
      'Every distinct Account label present in PLAID_TRANSACTIONS (with txn count):\n\n' + acctList +
      '\n\nIf none of those look like your NF USA TX ···5155 account, the Plaid sync hasn\'t pulled that account yet. Run Tracker → All Transactions → Sync ALL Plaid Transactions.',
      ui.ButtonSet.OK);
    return;
  }
  var lines = rows.map(function(r) {
    return r.date + '  −$' + r.amt.toFixed(2).padStart(10, ' ') + '  [' + r.acct + ']\n' +
           '  NAME:     "' + r.name + '"\n' +
           '  MERCHANT: "' + r.merch + '"';
  });
  var msg = 'Diagnostic: NF USA TX outflows in PLAID_TRANSACTIONS (last 45 days, newest first)\n\n' +
            rows.length + ' row(s) found:\n\n' + lines.join('\n\n');
  Logger.log(msg);
  ui.alert('NF USA TX Recent Outflows', msg, ui.ButtonSet.OK);
}


// One-shot: set the Texas loan's Monthly Payment column to $14,857.30 so
// the interest-only schedule reflects what Amegy is actually billing right
// now (construction loan, only ~$2.69M of $6.4M drawn). Effective
// Principal is left at $6.4M — Mike wants the dashboard to keep showing
// the full loan commitment. Change the amount as new draws happen.
function setTexasLoanCurrentMonthlyPayment() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var resp = ui.prompt('Texas Loan — Current Monthly Payment',
    'Enter the amount Amegy is currently billing (reflects today\'s drawn ' +
    'balance). This updates only the Monthly Payment column on the Texas ' +
    'loan — Effective Principal stays at $6.4M so Mike\'s dashboard view ' +
    'of the full commitment is preserved.\n\nCurrent Amegy bill: $14,857.30',
    ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var raw = String(resp.getResponseText() || '').trim().replace(/[$,]/g, '');
  var amt = Number(raw);
  if (!amt || amt <= 0) { ui.alert('Enter a valid dollar amount.'); return; }

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LOANS');
  if (!sheet || sheet.getLastRow() < 2) { ui.alert('LOANS sheet missing.'); return; }
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iName = hdr.indexOf('Name');
  var iPay  = hdr.indexOf('Monthly Payment');
  if (iName < 0 || iPay < 0) { ui.alert('LOANS sheet missing Name or Monthly Payment column.'); return; }
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, hdr.length).getValues();
  var updated = 0;
  data.forEach(function(row, i) {
    var n = String(row[iName] || '').toLowerCase();
    if (n.indexOf('texas') >= 0 || n.indexOf('kuhlman') >= 0 || n.indexOf('amegy') >= 0) {
      sheet.getRange(i + 2, iPay + 1).setValue(amt);
      updated++;
    }
  });
  if (!updated) { ui.alert('No Texas/Kuhlman/Amegy loan found on LOANS sheet.'); return; }
  ui.alert('Texas loan Monthly Payment set to $' + amt.toLocaleString(undefined, {minimumFractionDigits:2, maximumFractionDigits:2}) +
    '\n\nReload the Loans tab — every pending schedule row should now show this as the Expected amount.');
}


// ── Oriental Bank Dorado Mortgage — one-time seed ─────────────────────────
//
// Payable. Fixed-rate 15-yr amortizing refi on Mike's Dorado condo:
//   Loan ID 280600873064, disbursed 7/11/2025, $2,548,000 @ 5.875%.
//   P&I = $21,329.78/mo; actual ACH = $21,683.30/mo (P&I + escrow).
// Pulled from Mike's Fidelity ···9007 first week of every month.
// First payment: Aug 1, 2025.
function seedOrientalDoradoLoan() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var loans = getLoans();
  var existing = loans.filter(function(l) {
    var n = String(l.Name || '').toLowerCase();
    return n.indexOf('oriental') >= 0 && (n.indexOf('dorado') >= 0 || n.indexOf('plantation') >= 0);
  })[0];
  if (existing) {
    ui.alert('An Oriental Dorado loan already exists in LOANS — no change made.\n\nExisting: ' + existing.Name);
    return;
  }
  var resp = ui.alert(
    'Seed Oriental Bank Dorado Mortgage?',
    'Add the Oriental Bank refi on Plantation Village PH05 (Payable — Mike owes):\n\n' +
    '  Lender:        Oriental Bank\n' +
    '  Property:      Plantation Village I PH05, Dorado PR 00646\n' +
    '  Loan ID:       280600873064\n' +
    '  Loan Amount:   $2,548,000\n' +
    '  Rate:          5.875% fixed\n' +
    '  Term:          15 years (180 months)\n' +
    '  Type:          Amortizing\n' +
    '  First Payment: Aug 1, 2025 (disbursed 7/11/2025)\n' +
    '  P&I only:      $21,329.78/mo\n' +
    '  Full ACH:      $21,683.30/mo (P&I + escrow)\n' +
    '  Direction:     Payable\n' +
    '  Source:        Fidelity ···9007 (Mike personal)\n' +
    '  Plaid pattern: ORIENTAL BANK|Oriental Prest\n\n' +
    'The schedule Expected will be $21,683.30 so the actual ACH matches cleanly.\n' +
    'When the escrow adjusts (it has — Oct = $21,683.30 vs Aug = $21,668.72), run\n' +
    'Tracker → Loans → Oriental: Set current monthly payment.\n\nProceed?',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp !== ui.Button.OK) return;
  var res = addLoan({
    name: 'Oriental Bank Mortgage — Plantation Village PH05 (Dorado PR)',
    entity: 'MN Personal',
    direction: 'Payable',
    sourceAccount: 'Fidelity 9007|Oriental 0451',
    originalPrincipal: 2548000,
    accruedInterest: 0,
    effectivePrincipal: 2548000,
    annualRate: 5.875,
    termMonths: 180,
    firstPaymentDate: '2025-08-01',
    monthlyPayment: 21683.30,
    paymentType: 'End of Period',
    loanType: 'Amortizing',
    plaidPattern: 'ORIENTAL BANK|Oriental Prest',
    status: 'Active',
    notes: 'Oriental Bank refi, Loan ID 280600873064. Closing 7/7/2025, ' +
           'disbursement 7/11/2025. Property: Plantation Village I PH05, ' +
           'Dorado PR 00646. Fixed-rate 15-yr amortizing.\n' +
           '  • P&I = $21,329.78/mo\n' +
           '  • Escrow varies (property tax / HO6 / homeowner\'s ins)\n' +
           '  • Full ACH to Oriental = $21,683.30 (Oct/Nov 2026)\n' +
           '  • Earlier months (Mar-Sep 2026) = $21,668.72 before escrow adjust\n' +
           'ACH debited from Fidelity ···9007 first week of every month. ' +
           'Late fee: 5% of P&I after 15 days. Contact: Sandra Cruz Alverio ' +
           '(scruz@orientalbank.com, 787-644-0817).'
  });
  if (!res.success) { ui.alert('Failed to add loan: ' + (res.error || 'unknown')); return; }
  ui.alert(
    'Oriental Dorado loan added.\n\n' +
    'Next steps:\n' +
    '1. Loans tab → look for "Oriental Bank Mortgage — Plantation Village" under "Loans You Owe"\n' +
    '2. Historical Aug 2025 → Oct 2026 payments ($21,668.72 × ~14 months) will auto-match ' +
    'from PLAID_TRANSACTIONS if they\'re synced. Older months may show as Overdue — use ' +
    'Link Plaid or Mark Received to backfill.\n' +
    '3. Each Dec 2026 onward should auto-match cleanly.\n' +
    '4. If the escrow amount changes (it does periodically), run:\n' +
    '   Tracker → Loans → Oriental: Set current monthly payment'
  );
}

// Parallel to setTexasLoanCurrentMonthlyPayment — updates the Oriental loan's
// Monthly Payment column whenever Oriental's escrow adjusts the bill.
function setOrientalLoanCurrentMonthlyPayment() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var resp = ui.prompt('Oriental Loan — Current Monthly Payment',
    'Enter the amount Oriental is currently debiting from Fidelity ···9007 ' +
    '(P&I + escrow). Updates only the Monthly Payment column — rate, ' +
    'principal, and term stay the same.\n\n' +
    'Known amounts: Oct/Nov 2026 = $21,683.30 · Mar-Sep 2026 = $21,668.72',
    ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var raw = String(resp.getResponseText() || '').trim().replace(/[$,]/g, '');
  var amt = Number(raw);
  if (!amt || amt <= 0) { ui.alert('Enter a valid dollar amount.'); return; }

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LOANS');
  if (!sheet || sheet.getLastRow() < 2) { ui.alert('LOANS sheet missing.'); return; }
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iName = hdr.indexOf('Name');
  var iPay  = hdr.indexOf('Monthly Payment');
  if (iName < 0 || iPay < 0) { ui.alert('LOANS sheet missing Name or Monthly Payment column.'); return; }
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, hdr.length).getValues();
  var updated = 0;
  data.forEach(function(row, i) {
    var n = String(row[iName] || '').toLowerCase();
    if (n.indexOf('oriental') >= 0 && (n.indexOf('dorado') >= 0 || n.indexOf('plantation') >= 0)) {
      sheet.getRange(i + 2, iPay + 1).setValue(amt);
      updated++;
    }
  });
  if (!updated) { ui.alert('No Oriental Dorado loan found on LOANS sheet. Seed it first.'); return; }
  ui.alert('Oriental loan Monthly Payment set to $' + amt.toLocaleString(undefined, {minimumFractionDigits:2, maximumFractionDigits:2}) +
    '\n\nReload the Loans tab — every pending schedule row should show this as the Expected amount.');
}


// One-shot: patch the Oriental Dorado loan's Source Account column to
// accept BOTH Fidelity 9007 (current) and Oriental 0451 (historical).
// Lets the auto-matcher backfill the ~15 months of history without
// re-seeding.
function fixOrientalLoanSourceAccounts() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LOANS');
  if (!sheet || sheet.getLastRow() < 2) { ui.alert('LOANS sheet missing.'); return; }
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iName = hdr.indexOf('Name');
  var iSrc  = hdr.indexOf('Source Account');
  if (iName < 0 || iSrc < 0) { ui.alert('LOANS sheet missing Name or Source Account column.'); return; }
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, hdr.length).getValues();
  var updated = 0;
  data.forEach(function(row, i) {
    var n = String(row[iName] || '').toLowerCase();
    if (n.indexOf('oriental') >= 0 && (n.indexOf('dorado') >= 0 || n.indexOf('plantation') >= 0)) {
      sheet.getRange(i + 2, iSrc + 1).setValue('Fidelity 9007|Oriental 0451');
      updated++;
    }
  });
  if (!updated) { ui.alert('No Oriental Dorado loan found on LOANS sheet.'); return; }
  ui.alert('Oriental loan Source Account set to "Fidelity 9007|Oriental 0451".\n\n' +
    'Reload the Loans tab — every historical Oriental ACH from EITHER account ' +
    'should now auto-match to the appropriate schedule row. If some months are ' +
    'still Overdue, use the "Link Plaid" button or Mark Payment Received on each.');
}


// One-shot: backfill the 9 Oriental mortgage payments that came out of
// Fidelity ···9007 (Mar 2026 – Nov 2026). These aren't in PLAID_TRANSACTIONS
// because Fidelity is linked via SnapTrade, which only surfaces brokerage
// holdings — not cash-account ACH debits. So we record them manually from
// Amanda's Fidelity statement data.
//
// After this, the earlier Aug 2025 – Feb 2026 payments (which came from
// Oriental ···0451) should auto-match from PLAID_TRANSACTIONS once the
// Source Account is set to "Fidelity 9007|Oriental 0451".
function backfillOrientalFidelityPayments() {
  _requireEditor_();
  var ui = SpreadsheetApp.getUi();

  // Find the Oriental Dorado loan.
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LOANS');
  if (!sheet || sheet.getLastRow() < 2) { ui.alert('LOANS sheet missing.'); return; }
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var iId = hdr.indexOf('ID');
  var iName = hdr.indexOf('Name');
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, hdr.length).getValues();
  var loanId = null;
  data.forEach(function(row) {
    var n = String(row[iName] || '').toLowerCase();
    if (n.indexOf('oriental') >= 0 && (n.indexOf('dorado') >= 0 || n.indexOf('plantation') >= 0)) {
      loanId = String(row[iId]);
    }
  });
  if (!loanId) { ui.alert('Oriental Dorado loan not found. Seed it first.'); return; }

  // Hard-coded Fidelity 9007 payments from Amanda's statement screenshots.
  // Covers Oct 2025 → Nov 2026 (14 months total). Per her Fidelity view,
  // the escrow amount changes twice — initial $21,848.23 for the first
  // two payments (Oct/Nov 2025) while the first escrow cycle settled,
  // then $21,668.72 from Dec 2025 through Aug 2026, then $21,683.30
  // from Sep 2026 onward (current).
  var payments = [
    { date: '2026-11-05', amount: 21683.30, desc: 'DIRECT DEBIT Oriental PrestOriental P (Cash)' },
    { date: '2026-10-05', amount: 21683.30, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2026-09-03', amount: 21683.30, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2026-08-04', amount: 21668.72, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2026-07-06', amount: 21668.72, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER as of 2026-07-03 (Cash)' },
    { date: '2026-06-05', amount: 21668.72, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2026-05-05', amount: 21668.72, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2026-04-06', amount: 21668.72, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER as of 2026-04-03 (Cash)' },
    { date: '2026-03-03', amount: 21668.72, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2026-02-03', amount: 21668.72, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2026-01-09', amount: 21668.72, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2025-12-03', amount: 21668.72, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2025-11-04', amount: 21848.23, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' },
    { date: '2025-10-03', amount: 21848.23, desc: 'DIRECT DEBIT ORIENTAL BANK AT TRNSFER (Cash)' }
  ];

  var resp = ui.alert('Backfill Oriental Fidelity payments?',
    'Create ' + payments.length + ' manual payment entries for the Oriental Dorado loan — ' +
    'one for each Oct 2025 – Nov 2026 Fidelity ···9007 debit:\n\n' +
    '  • 3 × $21,683.30 (Sep–Nov 2026)\n' +
    '  • 9 × $21,668.72 (Dec 2025–Aug 2026)\n' +
    '  • 2 × $21,848.23 (Oct–Nov 2025)\n' +
    '  Total: $' + payments.reduce(function(s, p){ return s + p.amount; }, 0).toLocaleString() + '\n\n' +
    'Each entry says "Fidelity ···9007 ACH — SnapTrade doesn\'t export cash debits, ' +
    'manual backfill". Dedupes on date+amount so it\'s safe to re-run.\n\nProceed?',
    ui.ButtonSet.OK_CANCEL);
  if (resp !== ui.Button.OK) return;

  var created = 0, skipped = 0;
  // Check for existing entries to avoid duplicates on re-run.
  var manualSheet = ensureManualPaymentsSheet_();
  var existing = {};
  if (manualSheet.getLastRow() >= 2) {
    var mHdr = manualSheet.getRange(1, 1, 1, manualSheet.getLastColumn()).getValues()[0];
    var mData = manualSheet.getRange(2, 1, manualSheet.getLastRow() - 1, mHdr.length).getValues();
    var mLoan = mHdr.indexOf('Loan ID');
    var mDate = mHdr.indexOf('Date');
    var mAmt  = mHdr.indexOf('Amount');
    mData.forEach(function(r) {
      if (String(r[mLoan]) !== String(loanId)) return;
      var d = r[mDate] instanceof Date ? Utilities.formatDate(r[mDate], 'UTC', 'yyyy-MM-dd') : String(r[mDate] || '').substring(0, 10);
      existing[d + '|' + Number(r[mAmt] || 0).toFixed(2)] = true;
    });
  }

  payments.forEach(function(p) {
    var key = p.date + '|' + p.amount.toFixed(2);
    if (existing[key]) { skipped++; return; }
    var notes = 'Fidelity ···9007 ACH — SnapTrade doesn\'t export cash debits, manual backfill. ' +
                'Plaid descriptor: ' + p.desc;
    var res = addManualLoanPayment(loanId, p.date, p.amount, notes, null, null, 'received');
    if (res && res.success) created++;
  });

  ui.alert('Backfill complete.\n\n' +
    '  • Created: ' + created + ' manual payment(s)\n' +
    '  • Skipped (already linked): ' + skipped + '\n\n' +
    'Reload the Loans tab — Mar 2026 through Nov 2026 rows on the Oriental Dorado ' +
    'schedule should now show ✓ Manual with their actual amounts.');
}
