import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as XLSX from 'xlsx';

process.env.NODE_ENV = 'test';
process.env.USE_PERSISTENT_MEMORY_DB = 'false';

import { connectDB, disconnectDB } from '../src/db.js';
import { createApp } from '../src/index.js';
import { generateSecondWorkbookFixtures } from './createSecondWorkbook.js';
import { User } from '../src/models/User.js';
import { Workbook } from '../src/models/Workbook.js';
import { Sheet } from '../src/models/Sheet.js';
import { SheetRow } from '../src/models/SheetRow.js';
import { RecordModel } from '../src/models/Record.js';
import { FormulaIssue } from '../src/models/FormulaIssue.js';
import { Link } from '../src/models/Link.js';
import { previewImportBatch, commitImportBatch } from '../src/services/import/pipeline.js';
import { buildDashboardData } from '../src/services/dashboard/aggregator.js';
import { exportWorkbookToXlsxBuffer } from '../src/services/export/excelExporter.js';
import { hashPassword } from '../src/utils/security.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SAMPLE_WORKBOOK_PATH = path.resolve(__dirname, '../../Finance_Sample_Workbook.xlsx');

function loadFile(filePath) {
  return {
    originalname: path.basename(filePath),
    buffer: fs.readFileSync(filePath),
    mimetype: filePath.endsWith('.csv')
      ? 'text/csv'
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  };
}

function approxEq(a, b, tol = 0.01) {
  return Math.abs(Number(a) - Number(b)) <= tol;
}

async function runAllTests() {
  console.log('=== LedgerLens Verification Suite ===\n');
  const conn = await connectDB();
  await conn.db.dropDatabase();

  try {
    const pwHash = await hashPassword('TestPass123!');
    const user = await User.create({ email: 'tester@example.com', name: 'Test User', passwordHash: pwHash });

    // =========================================================================
    // TEST 1: Attached Sample Workbook (Finance_Sample_Workbook.xlsx)
    // =========================================================================
    console.log('[1/6] Testing Finance_Sample_Workbook.xlsx import, formulas, links, and totals...');
    const wb1 = await Workbook.create({ userId: user._id, name: 'Sample Family Test' });
    const sampleFile = loadFile(SAMPLE_WORKBOOK_PATH);

    const preview1 = await previewImportBatch(wb1._id, [sampleFile]);
    assert.equal(preview1.sheets.length, 9, 'Should detect all 9 sheets without dropping any');

    const byName1 = Object.fromEntries(preview1.sheets.map((s) => [s.name, s]));
    assert.equal(byName1.Overview.mode, 'summary_kv', 'Overview should be detected as summary_kv');
    assert.equal(byName1.Transactions.headerRowIndex, 0, 'Transactions header is row 1 (index 0)');
    assert.equal(byName1.Transactions.mapping.role, 'expenses', 'Transactions maps to expenses role');
    assert.equal(byName1.Transactions.mapping.subRole, 'transactions_mixed', 'Transactions detects mixed Expense/Income');
    assert.equal(byName1.Transactions.mapping.signConvention, 'negative_is_outflow', 'Detects negative outflows');
    assert.equal(byName1.Cards.mapping.role, 'credit_cards');
    assert.equal(byName1['Card Bills'].mapping.role, 'credit_cards');
    assert.equal(byName1['Card Bills'].mapping.subRole, 'card_bill');
    assert.equal(byName1.Loans.mapping.role, 'loans');
    assert.equal(byName1['EMI Schedule'].mapping.role, 'loans');
    assert.equal(byName1['Upcoming Dues'].mapping.role, 'custom');
    assert.equal(byName1['Upcoming Dues'].mapping.subRole, 'upcoming_dues');
    assert.equal(byName1.Categories.mapping.role, 'custom');
    assert.equal(byName1.Accounts.mapping.role, 'custom');

    // Verify links detected (formulas + hyperlinks + relational IDs)
    assert.ok(preview1.links.some((l) => l.type === 'formula'), 'Should detect formula links');
    assert.ok(preview1.links.some((l) => l.type === 'hyperlink'), 'Should detect hyperlink links');
    assert.ok(preview1.links.some((l) => l.type === 'foreign_key'), 'Should detect FK relational links');

    const commit1 = await commitImportBatch(wb1._id, [sampleFile], {});
    console.log('   Commit summary:', JSON.stringify(commit1.calcSummary));

    // Check Overview calculated values match original sample cells!
    const overviewSheet = await Sheet.findOne({ workbookId: wb1._id, name: 'Overview' });
    const overviewRows = await SheetRow.find({ sheetId: overviewSheet._id }).lean();
    const cellVal = (r1, col) => overviewRows.find((r) => r.rowIndex === r1 - 1)?.cells?.[col]?.v;

    assert.ok(approxEq(cellVal(11, 'B'), 52180), `Overview!B11 expected 52180, got ${cellVal(11, 'B')}`);
    assert.ok(approxEq(cellVal(12, 'B'), 95000), `Overview!B12 expected 95000, got ${cellVal(12, 'B')}`);
    assert.ok(approxEq(cellVal(13, 'B'), 42820), `Overview!B13 expected 42820, got ${cellVal(13, 'B')}`);
    assert.ok(approxEq(cellVal(14, 'B'), 12250), `Overview!B14 expected 12250, got ${cellVal(14, 'B')}`);
    assert.ok(approxEq(cellVal(15, 'B'), 840000), `Overview!B15 expected 840000, got ${cellVal(15, 'B')}`);

    // Confirm missing legacy workbook reference Overview!B25 (Old_Tracker.xlsx) was detected from OOXML externalLinks!
    const issues1 = await FormulaIssue.find({ workbookId: wb1._id }).lean();
    console.log('   Sample workbook issues:', issues1.map((i) => ({ sheet: i.sheetName, cell: i.cellRef, type: i.issueType, orig: i.originalValue, comp: i.computedValue, msg: i.message })));
    assert.ok(
      issues1.some(
        (i) =>
          i.sheetName === 'Overview' &&
          i.cellRef === 'B25' &&
          i.issueType === 'missing_external_file' &&
          /Old_Tracker\.xlsx/i.test(i.message)
      ),
      `Overview!B25 should report missing_external_file for Old_Tracker.xlsx, got: ${JSON.stringify(issues1)}`
    );

    // Check dashboard KPIs match sample workbook!
    const dash1 = await buildDashboardData(user._id, wb1._id);
    assert.ok(approxEq(dash1.kpis.totalSpend, 52180), `Dashboard totalSpend expected 52180, got ${dash1.kpis.totalSpend}`);
    assert.ok(approxEq(dash1.kpis.totalIncome, 95000), `Dashboard totalIncome expected 95000, got ${dash1.kpis.totalIncome}`);
    assert.ok(approxEq(dash1.kpis.netCashFlow, 42820), `Dashboard netCashFlow expected 42820, got ${dash1.kpis.netCashFlow}`);
    assert.ok(approxEq(dash1.kpis.totalCardDue, 12250), `Dashboard totalCardDue expected 12250, got ${dash1.kpis.totalCardDue}`);
    assert.ok(approxEq(dash1.kpis.totalLoanPrincipal, 840000), `Dashboard loan principal expected 840000, got ${dash1.kpis.totalLoanPrincipal}`);
    assert.ok(approxEq(dash1.kpis.totalLoanOutstanding, 708000), `Dashboard loan outstanding expected 708000, got ${dash1.kpis.totalLoanOutstanding}`);
    assert.equal(dash1.upcomingPayments.length, 4, 'Should have 4 upcoming payments');
    assert.equal(dash1.capabilities.monthly_spend, true);
    assert.equal(dash1.capabilities.cash_flow, true);
    assert.equal(dash1.capabilities.category_breakdown, true);
    assert.equal(dash1.capabilities.card_dues, true);
    assert.equal(dash1.capabilities.loan_balances, true);
    assert.equal(dash1.capabilities.upcoming_payments, true);
    console.log('   PASS: All 9 sheets, formulas, links, broken ref, and KPIs match!\n');

    // =========================================================================
    // TEST 2: Re-import Duplicate Prevention with Saved Mapping
    // =========================================================================
    console.log('[2/6] Testing saved mapping & duplicate-free re-import...');
    const rePreview = await previewImportBatch(wb1._id, [sampleFile]);
    const txRe = rePreview.sheets.find((s) => s.name === 'Transactions');
    assert.equal(txRe.savedMappingMatched, true, 'Should match saved mapping on re-import');
    assert.equal(txRe.reimportDiff.duplicateRows, 10, 'All 10 existing Transaction rows should be detected as duplicates');
    assert.equal(txRe.reimportDiff.newRows, 0, '0 new rows expected on identical re-import');

    const reCommit = await commitImportBatch(wb1._id, [sampleFile], {});
    assert.equal(reCommit.counts.skipped, reCommit.counts.skipped > 0 ? reCommit.counts.skipped : -1, 'Should skip duplicate rows');
    const txSheet = await Sheet.findOne({ workbookId: wb1._id, name: 'Transactions' });
    const txCountAfter = await RecordModel.countDocuments({ sheetId: txSheet._id });
    assert.equal(txCountAfter, 10, `Transactions record count must remain 10 after re-import, got ${txCountAfter}`);
    console.log(`   PASS: Saved mapping matched; skipped ${reCommit.counts.skipped} duplicate rows; count stayed 10!\n`);

    // =========================================================================
    // TEST 3: Second Workbook (Different Layout, Cross-File Link, Security Redaction, CSV)
    // =========================================================================
    console.log('[3/6] Testing second workbook (non-row-1 headers, merges, totals, cross-file, redaction, CSV)...');
    const fixtures = generateSecondWorkbookFixtures();
    const wb2 = await Workbook.create({ userId: user._id, name: 'Second Layout Test' });
    const files2 = [loadFile(fixtures.mainPath), loadFile(fixtures.fxPath), loadFile(fixtures.csvPath)];

    const preview2 = await previewImportBatch(wb2._id, files2);
    const ledgerP = preview2.sheets.find((s) => s.name === 'Monthly Ledger');
    const creditP = preview2.sheets.find((s) => s.name === 'Credit Summary');
    const debtP = preview2.sheets.find((s) => s.name === 'Mortgage & Debt');
    const kpiP = preview2.sheets.find((s) => s.name === 'KPI Rollup');
    const notesP = preview2.sheets.find((s) => s.name === 'Random Notes');
    const csvP = preview2.sheets.find((s) => s.fileName === 'extra_bank_export.csv');

    assert.equal(ledgerP.headerRowIndex, 3, `Monthly Ledger header should be row 4 (index 3), got ${ledgerP.headerRowIndex}`);
    assert.ok(ledgerP.totalsRowIndices.includes(11), `Monthly Ledger should detect TOTAL row at index 11, got ${ledgerP.totalsRowIndices}`);
    assert.equal(ledgerP.mapping.signConvention, 'separate_debit_credit', 'Should detect separate debit/credit cols');
    assert.equal(ledgerP.currencyHint, 'USD', 'Should detect USD currency');
    assert.equal(creditP.headerRowIndex, 2, `Credit Summary header should be row 3 (index 2), got ${creditP.headerRowIndex}`);
    assert.equal(debtP.headerRowIndex, 1, `Mortgage & Debt header should be row 2 (index 1), got ${debtP.headerRowIndex}`);
    assert.equal(kpiP.mode, 'summary_kv', 'KPI Rollup should be summary_kv');
    assert.equal(notesP.mapping.role, 'custom', 'Random Notes preserved as custom table');
    assert.equal(csvP.dataRowCount, 3, 'Semicolon CSV should parse all 3 rows');
    assert.ok(preview2.missingFiles.some((m) => m.fileName.toLowerCase().includes('old_archive_2024')), 'Should detect missing external file Old_Archive_2024.xlsx');
    assert.ok(preview2.links.some((l) => l.type === 'external_workbook' && l.status === 'resolved'), 'Should resolve FX_Rates_2026.xlsx cross-file link');

    const commit2 = await commitImportBatch(wb2._id, files2, {});
    console.log('   Commit2 summary:', JSON.stringify(commit2.calcSummary));
    console.log('   Totals checks:', JSON.stringify(commit2.totalsChecks));

    // Security verification: CVV & full card numbers MUST NOT appear in ANY cell value or formula in MongoDB!
    const allWb2Rows = await SheetRow.find({ workbookId: wb2._id }).lean();
    const cellsOnlyJson = JSON.stringify(allWb2Rows.map((r) => r.cells));
    assert.equal(cellsOnlyJson.includes('842'), false, 'SECURITY FAILURE: CVV 842 found in stored sheetRow cells!');
    assert.equal(cellsOnlyJson.includes('4111-1111-1111-1111'), false, 'SECURITY FAILURE: full Visa number found in DB!');
    assert.equal(cellsOnlyJson.includes('5500 0000 0000 0004'), false, 'SECURITY FAILURE: full Mastercard number found in DB!');
    assert.ok(cellsOnlyJson.includes('•••• 1111'), 'Card number in column should be masked to •••• 1111');
    assert.ok(cellsOnlyJson.includes('•••• 0004'), 'Card number in Notes text should be masked to •••• 0004');
    assert.ok(commit2.securityRedactions >= 3, `Expected >= 3 security redactions, got ${commit2.securityRedactions}`);

    // Cross-file calculation verification: Spend in EUR = 2054.25 * 0.92 = 1889.91
    const kpiSheet = await Sheet.findOne({ workbookId: wb2._id, name: 'KPI Rollup' });
    const kpiRows = await SheetRow.find({ sheetId: kpiSheet._id }).lean();
    const kpiVal = (r1) => kpiRows.find((r) => r.rowIndex === r1 - 1)?.cells?.B?.v;
    assert.ok(approxEq(kpiVal(1), 2054.25), `KPI Total Spend expected 2054.25, got ${kpiVal(1)}`);
    assert.ok(approxEq(kpiVal(3), 0.92), `KPI cross-file FX rate expected 0.92, got ${kpiVal(3)}`);
    assert.ok(approxEq(kpiVal(4), 1889.91), `KPI EUR conversion expected 1889.91, got ${kpiVal(4)}`);
    assert.ok(approxEq(kpiVal(5), 1250), `Missing external link should preserve cached 1250, got ${kpiVal(5)}`);

    // Unsupported formula, missing file, broken ref, and intentional value mismatch MUST all be reported!
    const issues2 = await FormulaIssue.find({ workbookId: wb2._id }).lean();
    assert.ok(issues2.some((i) => i.issueType === 'unsupported_function' && i.cellRef === 'B6'), 'LET() should be listed as unsupported_function');
    assert.ok(issues2.some((i) => i.issueType === 'missing_external_file' && i.cellRef === 'B5'), 'Old_Archive_2024.xlsx should be missing_external_file');
    assert.ok(issues2.some((i) => i.issueType === 'broken_reference' && i.cellRef === 'B7'), 'DeletedTab!A1:A5 should be broken_reference');
    assert.ok(issues2.some((i) => i.issueType === 'value_mismatch' && i.cellRef === 'B8'), 'Stale cached 9999 vs 2054.25 must be flagged as value_mismatch');
    assert.ok(
      commit2.totalsChecks.filter((c) => c.cellRef !== 'B8').every((c) => c.status === 'match'),
      'All real TOTAL row & summary SUM checks should match imported rows!'
    );
    assert.equal(
      commit2.totalsChecks.find((c) => c.cellRef === 'B8')?.status,
      'mismatch',
      'Intentional stale KPI Rollup!B8 (9999 vs 2054.25) must be flagged as mismatch!'
    );

    // Verify unknown column "Extra Tag" was preserved!
    const ledgerRec = await RecordModel.findOne({ workbookId: wb2._id, sheetName: 'Monthly Ledger' }).lean();
    assert.ok(ledgerRec && 'Extra Tag' in ledgerRec.extra, 'Unknown column "Extra Tag" must be preserved in record.extra');

    // Verify single-sheet limited data hides unsupported widgets!
    const wbMinimal = await Workbook.create({ userId: user._id, name: 'Minimal Notes Only' });
    const notesOnlyWs = XLSX.utils.aoa_to_sheet([['Item', 'Qty'], ['Apples', 3], ['Oranges', 5]]);
    const notesOnlyWb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(notesOnlyWb, notesOnlyWs, 'Shopping');
    const minBuf = XLSX.write(notesOnlyWb, { type: 'buffer', bookType: 'xlsx' });
    await commitImportBatch(wbMinimal._id, [{ originalname: 'shopping.xlsx', buffer: minBuf }], {});
    const dashMin = await buildDashboardData(user._id, wbMinimal._id);
    assert.equal(dashMin.capabilities.monthly_spend, false, 'Unsupported monthly_spend must be hidden');
    assert.equal(dashMin.capabilities.card_dues, false, 'Unsupported card_dues must be hidden');
    assert.equal(dashMin.capabilities.loan_balances, false, 'Unsupported loan_balances must be hidden');
    assert.equal(dashMin.capabilities.upcoming_payments, false, 'Unsupported upcoming_payments must be hidden');
    console.log('   PASS: Layout detection, cross-file math, redaction, issues, and widget gating all passed!\n');

    // =========================================================================
    // TEST 4: Live HTTP API Smoke Tests (Auth, Cell Edit Formula Cascade, Add/Delete Row, Export)
    // =========================================================================
    console.log('[4/6] Testing live Express API, cross-sheet formula propagation & row CRUD...');
    const app = createApp();
    const server = await new Promise((resolve) => {
      const s = app.listen(0, () => resolve(s));
    });
    const port = server.address().port;
    const base = `http://127.0.0.1:${port}/api`;

    try {
      // Login
      const regRes = await fetch(`${base}/auth/register`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ email: 'api@example.com', name: 'API User', password: 'StrongPassword9!' }),
      });
      assert.equal(regRes.status, 201);
      const { token, defaultWorkbookId } = await regRes.json();
      const headers = { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' };

      // Ensure passwordHash is NEVER returned
      const meRes = await fetch(`${base}/auth/me`, { headers });
      const meJson = await meRes.json();
      assert.equal(meJson.user.passwordHash, undefined, 'passwordHash must never be leaked');

      // Import sample workbook via multipart endpoint
      const fd = new FormData();
      fd.append('files', new Blob([sampleFile.buffer], { type: sampleFile.mimetype }), sampleFile.originalname);
      const commitRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/imports/commit`, {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}` },
        body: fd,
      });
      assert.equal(commitRes.status, 201);

      // Edit Transactions!E2 from -4200 to -5200 (1000 more spend) and verify Overview!B11 updates from 52180 -> 53180!
      const sheetsRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/sheets`, { headers });
      const { sheets } = await sheetsRes.json();
      const txS = sheets.find((s) => s.name === 'Transactions');
      const ovS = sheets.find((s) => s.name === 'Overview');

      const editRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/sheets/${txS._id}/cells`, {
        method: 'PATCH',
        headers,
        body: JSON.stringify({ rowIndex: 1, colLetter: 'E', value: -5200 }),
      });
      assert.equal(editRes.status, 200);

      const ovAfterRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/sheets/${ovS._id}`, { headers });
      const ovAfter = await ovAfterRes.json();
      const b11 = ovAfter.rows.find((r) => r.rowIndex === 10)?.cells?.B?.v;
      const b13 = ovAfter.rows.find((r) => r.rowIndex === 12)?.cells?.B?.v;
      assert.ok(approxEq(b11, 53180), `Live edit cascade: Overview!B11 expected 53180, got ${b11}`);
      assert.ok(approxEq(b13, 41820), `Live edit cascade: Overview!B13 expected 41820, got ${b13}`);

      // Add a new Transaction row via Records API (Category ID CAT-04 -> VLOOKUP should resolve "Groceries"!)
      const addRecRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/records`, {
        method: 'POST',
        headers,
        body: JSON.stringify({
          sheetId: txS._id,
          values: {
            'Txn ID': 'T-011',
            Date: '2026-02-01',
            'Category ID': 'CAT-04',
            'Amount (INR)': -1000,
            Type: 'Expense',
            'Account ID': 'ACC-01',
            Note: 'API test grocery',
          },
        }),
      });
      assert.equal(addRecRes.status, 201);
      const { record: addedRec } = await addRecRes.json();
      assert.equal(addedRec.categoryLabel, 'Groceries', `VLOOKUP clone on new row should yield Groceries, got ${addedRec.categoryLabel}`);

      // Verify Overview!B11 automatically expanded range to include new row: 53180 + 1000 = 54180!
      const dashRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/dashboard`, { headers });
      const dashApi = await dashRes.json();
      assert.ok(approxEq(dashApi.kpis.totalSpend, 54180), `Dashboard after adding row expected 54180, got ${dashApi.kpis.totalSpend}`);

      // Add a custom category and custom field
      const catRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/categories`, {
        method: 'POST',
        headers,
        body: JSON.stringify({ name: 'Pets', group: 'Lifestyle', color: '#8b5cf6' }),
      });
      assert.equal(catRes.status, 201);

      const fieldRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/sheets/${txS._id}/fields`, {
        method: 'POST',
        headers,
        body: JSON.stringify({ label: 'Receipt URL', dataType: 'string' }),
      });
      assert.equal(fieldRes.status, 201);

      // Reject CVV custom field!
      const badFieldRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/sheets/${txS._id}/fields`, {
        method: 'POST',
        headers,
        body: JSON.stringify({ label: 'Card CVV', dataType: 'string' }),
      });
      assert.equal(badFieldRes.status, 400, 'Should reject creating a CVV custom field');

      // Delete the added record and verify Overview!B11 returns to 53180!
      const delRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/records/${addedRec._id}`, {
        method: 'DELETE',
        headers,
      });
      assert.equal(delRes.status, 200);
      const dashAfterDel = await (await fetch(`${base}/workbooks/${defaultWorkbookId}/dashboard`, { headers })).json();
      assert.ok(approxEq(dashAfterDel.kpis.totalSpend, 53180), `After delete expected 53180, got ${dashAfterDel.kpis.totalSpend}`);

      // Save dashboard layout
      const layoutRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/dashboard/layout`, {
        method: 'PUT',
        headers,
        body: JSON.stringify({
          widgets: [{ id: 'card_dues', visible: true, order: 0, size: 'lg', height: 'normal' }],
        }),
      });
      assert.equal(layoutRes.status, 200);

      // Verify GET /diagnostics works end-to-end (catches missing imports like reconcileWorkbookTotals)
      const diagRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/diagnostics`, { headers });
      assert.equal(diagRes.status, 200, 'GET /diagnostics must return 200');
      const diagJson = await diagRes.json();
      assert.ok(Array.isArray(diagJson.issues), 'diagnostics should return issues array');
      assert.ok(Array.isArray(diagJson.totalsChecks), 'diagnostics should return totalsChecks array');
      assert.ok(Array.isArray(diagJson.links), 'diagnostics should return links array');

      // =====================================================================
      // TEST 5: Excel Export Round-Trip Verification
      // =====================================================================
      console.log('   Testing Excel export round-trip...');
      const expRes = await fetch(`${base}/workbooks/${defaultWorkbookId}/export/xlsx`, { headers });
      assert.equal(expRes.status, 200);
      const expBuf = Buffer.from(await expRes.arrayBuffer());
      const expWb = XLSX.read(expBuf, { type: 'buffer', cellFormula: true });
      assert.equal(expWb.SheetNames.length, 9, 'Exported workbook must contain all 9 sheets');
      assert.ok(expWb.Sheets.Overview.B11?.f, 'Exported Overview!B11 must preserve its formula');
      assert.ok(approxEq(expWb.Sheets.Overview.B11?.v, 53180), `Exported Overview!B11 cached value expected 53180, got ${expWb.Sheets.Overview.B11?.v}`);
      assert.equal(expWb.Sheets.Transactions.I1?.v, 'Receipt URL', 'Exported Transactions must include user-added custom field column');

      console.log('   PASS: Auth, live formula edits, VLOOKUP row append, delete, categories, custom fields, layout, and .xlsx export passed!\n');
    } finally {
      server.close();
    }

    // =========================================================================
    // TEST 6: Reconcile Mismatch Reporting Check
    // =========================================================================
    console.log('[5/6] Testing explicit totals mismatch detection...');
    const mmWb = await Workbook.create({ userId: user._id, name: 'Totals Mismatch Test' });
    const mmWs = XLSX.utils.aoa_to_sheet([
      ['Date', 'Item', 'Amount'],
      ['2026-01-01', 'A', 100],
      ['2026-01-02', 'B', 250],
      ['Total', '', { t: 'n', f: 'SUM(C2:C3)', v: 999 }], // wrong cached Excel total!
    ]);
    const mmBook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(mmBook, mmWs, 'Spend');
    const mmBuf = XLSX.write(mmBook, { type: 'buffer', bookType: 'xlsx' });
    const mmCommit = await commitImportBatch(mmWb._id, [{ originalname: 'bad_total.xlsx', buffer: mmBuf }], {});
    assert.equal(mmCommit.totalsChecks.length, 1);
    assert.equal(mmCommit.totalsChecks[0].status, 'mismatch', 'Should flag stale Excel total 999 vs 350');
    assert.ok(approxEq(mmCommit.totalsChecks[0].diff, -649), `Expected diff -649, got ${mmCommit.totalsChecks[0].diff}`);
    console.log('   PASS: Totals mismatch accurately flagged (imported 350 vs Excel 999, diff -649)!\n');

    // =========================================================================
    // TEST 7: Export buffer helper direct check on workbook 2
    // =========================================================================
    console.log('[6/6] Checking second workbook export has zero leaked secrets...');
    const exp2Buf = await exportWorkbookToXlsxBuffer(wb2._id);
    const exp2Wb = XLSX.read(exp2Buf, { type: 'buffer' });
    const exp2Json = JSON.stringify(exp2Wb.Sheets);
    assert.equal(exp2Json.includes('842'), false, 'Exported wb2 must not contain CVV 842');
    assert.equal(exp2Json.includes('4111-1111-1111-1111'), false, 'Exported wb2 must not contain full Visa number');
    assert.equal(exp2Json.includes('5500 0000 0000 0004'), false, 'Exported wb2 must not contain full Mastercard number');
    console.log('   PASS: Second workbook export clean & secret-free!\n');

    // =========================================================================
    // TEST 7: Excel-Replacement Creation, Field/Row/Totals CRUD, & Cross-Workbook Live Links!
    // =========================================================================
    console.log('[7/7] Testing scratch sheet creation, field/row/totals CRUD & live cross-workbook links...');
    const app2 = createApp();
    const srv2 = await new Promise((resolve) => {
      const s = app2.listen(0, () => resolve(s));
    });
    const base2 = `http://127.0.0.1:${srv2.address().port}/api`;

    try {
      const reg2 = await fetch(`${base2}/auth/register`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ email: 'linktest@example.com', name: 'Link Tester', password: 'StrongPassword9!' }),
      });
      assert.equal(reg2.status, 201);
      const { token: tok2, defaultWorkbookId: wbAId } = await reg2.json();
      const h2 = { Authorization: `Bearer ${tok2}`, 'Content-Type': 'application/json' };

      // Rename Workbook A -> "Source Sales"
      await fetch(`${base2}/workbooks/${wbAId}`, {
        method: 'PATCH',
        headers: h2,
        body: JSON.stringify({ name: 'Source Sales' }),
      });

      // Create a brand new sheet from scratch inside Workbook A with select + formula column!
      const csA = await fetch(`${base2}/workbooks/${wbAId}/sheets`, {
        method: 'POST',
        headers: h2,
        body: JSON.stringify({
          name: 'Orders',
          role: 'income',
          subRole: 'income_list',
          initialRows: 2,
          fields: [
            { label: 'Order ID', dataType: 'string' },
            { label: 'Qty', dataType: 'number' },
            { label: 'Unit Price', dataType: 'currency' },
            { label: 'Line Total', dataType: 'formula', formulaTemplate: '=B2*C2' },
            { label: 'Status', dataType: 'select', options: ['Paid', 'Pending'] },
          ],
        }),
      });
      assert.equal(csA.status, 201);
      const { sheet: ordersSheet } = await csA.json();

      // Batch edit (simulate paste from Excel)
      const batchRes = await fetch(`${base2}/workbooks/${wbAId}/sheets/${ordersSheet._id}/cells/batch`, {
        method: 'PATCH',
        headers: h2,
        body: JSON.stringify({
          edits: [
            { rowIndex: 1, colLetter: 'A', value: 'ORD-1' },
            { rowIndex: 1, colLetter: 'B', value: 3 },
            { rowIndex: 1, colLetter: 'C', value: 100 },
            { rowIndex: 1, colLetter: 'E', value: 'Paid' },
            { rowIndex: 2, colLetter: 'A', value: 'ORD-2' },
            { rowIndex: 2, colLetter: 'B', value: 5 },
            { rowIndex: 2, colLetter: 'C', value: 200 },
            { rowIndex: 2, colLetter: 'E', value: 'Pending' },
          ],
        }),
      });
      assert.equal(batchRes.status, 200);

      // Add live Totals row (=SUM on Line Total col D)
      const totRes = await fetch(`${base2}/workbooks/${wbAId}/sheets/${ordersSheet._id}/totals-row`, {
        method: 'POST',
        headers: h2,
        body: JSON.stringify({ aggregations: { B: 'SUM', D: 'SUM' }, label: 'TOTAL' }),
      });
      assert.equal(totRes.status, 200);

      const ordersAfter = await (await fetch(`${base2}/workbooks/${wbAId}/sheets/${ordersSheet._id}`, { headers: h2 })).json();
      assert.ok(approxEq(ordersAfter.rows.find((r) => r.rowIndex === 1)?.cells?.D?.v, 300), 'Line total row 1 should be 300');
      assert.ok(approxEq(ordersAfter.rows.find((r) => r.rowIndex === 2)?.cells?.D?.v, 1000), 'Line total row 2 should be 1000');
      assert.ok(approxEq(ordersAfter.rows.find((r) => r.rowIndex === 3)?.cells?.D?.v, 1300), 'Totals row should sum to 1300');

      // Duplicate row 2 & verify total becomes 2300
      const dupRes = await fetch(`${base2}/workbooks/${wbAId}/sheets/${ordersSheet._id}/rows/2/duplicate`, {
        method: 'POST',
        headers: h2,
      });
      assert.equal(dupRes.status, 201);
      const ordersDup = await (await fetch(`${base2}/workbooks/${wbAId}/sheets/${ordersSheet._id}`, { headers: h2 })).json();
      assert.ok(approxEq(ordersDup.rows.find((r) => r.kind === 'totals')?.cells?.D?.v, 2300), 'After duplicate total should be 2300');

      // Rename field C -> "Rate" and verify persistence
      const renRes = await fetch(`${base2}/workbooks/${wbAId}/sheets/${ordersSheet._id}/fields/C`, {
        method: 'PATCH',
        headers: h2,
        body: JSON.stringify({ header: 'Rate' }),
      });
      assert.equal(renRes.status, 200);
      assert.equal((await renRes.json()).sheet.mapping.columns.find((c) => c.colLetter === 'C').header, 'Rate');

      // Create Workbook B ("Executive Summary") and LINK Workbook A's total & order lookup LIVE!
      const wbBRes = await fetch(`${base2}/workbooks`, {
        method: 'POST',
        headers: h2,
        body: JSON.stringify({ name: 'Executive Summary' }),
      });
      const wbBId = (await wbBRes.json()).workbook.id;
      const summarySheet = (
        await (
          await fetch(`${base2}/workbooks/${wbBId}/sheets`, {
            method: 'POST',
            headers: h2,
            body: JSON.stringify({ name: 'KPIs', mode: 'summary_kv', initialRows: 4 }),
          })
        ).json()
      ).sheet;

      // Apply live cross-workbook SUM link from Source Sales -> Orders col D into KPIs!B1
      const lnk1 = await fetch(`${base2}/workbooks/${wbBId}/links/apply`, {
        method: 'POST',
        headers: h2,
        body: JSON.stringify({
          targetSheetId: summarySheet._id,
          destRowIndex: 0,
          destColLetter: 'B',
          mode: 'aggregate',
          sourceWorkbookId: wbAId,
          sourceSheetId: ordersSheet._id,
          aggregateFn: 'SUM',
          sourceColLetter: 'D',
        }),
      });
      assert.equal(lnk1.status, 201);

      let kpiData = await (await fetch(`${base2}/workbooks/${wbBId}/sheets/${summarySheet._id}`, { headers: h2 })).json();
      assert.ok(approxEq(kpiData.rows.find((r) => r.rowIndex === 0)?.cells?.B?.v, 2300), 'Cross-workbook SUM should equal 2300');

      // NOW EDIT SOURCE WORKBOOK A (Orders!B2 from 5 -> 10 => Line Total 2000 => Sum 3300)
      // AND VERIFY WORKBOOK B AUTOMATICALLY CASCADES TO 3300!!
      const editA = await fetch(`${base2}/workbooks/${wbAId}/sheets/${ordersSheet._id}/cells`, {
        method: 'PATCH',
        headers: h2,
        body: JSON.stringify({ rowIndex: 2, colLetter: 'B', value: 10 }),
      });
      assert.equal(editA.status, 200);
      assert.equal((await editA.json()).cascadedWorkbookCount, 1, 'Should cascade recalc to dependent Workbook B!');

      kpiData = await (await fetch(`${base2}/workbooks/${wbBId}/sheets/${summarySheet._id}`, { headers: h2 })).json();
      assert.ok(approxEq(kpiData.rows.find((r) => r.rowIndex === 0)?.cells?.B?.v, 3300), 'Dependent Workbook B must auto-update to 3300!');

      console.log('   PASS: Scratch sheet, batch paste, duplicate row, totals row, field rename, AND live cross-workbook cascade passed!\n');
    } finally {
      srv2.close();
    }

    console.log('=== ALL 7 VERIFICATION SUITES PASSED ===');
  } finally {
    await disconnectDB();
  }
}

runAllTests().catch((err) => {
  console.error('\nTEST FAILED:', err);
  process.exit(1);
});
