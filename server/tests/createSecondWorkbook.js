import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as XLSX from 'xlsx';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
export const FIXTURES_DIR = path.join(__dirname, 'fixtures');

/**
 * Generates a second finance workbook with a completely different layout from
 * Finance_Sample_Workbook.xlsx, plus a linked companion workbook and a semicolon CSV.
 */
export function generateSecondWorkbookFixtures() {
  fs.mkdirSync(FIXTURES_DIR, { recursive: true });

  // 1) Main workbook: Household_Budget_2026.xlsx
  const wb = XLSX.utils.book_new();

  // Sheet 1: Monthly Ledger (merged banner, blank spacer, header on ROW 4, separate Debit/Credit, totals row, sensitive cols!)
  const ledgerWs = XLSX.utils.aoa_to_sheet([
    ['2026 PERSONAL CASHBOOK', '', '', '', '', '', '', '', ''],
    ['USD Checking — Multi-Month Layout Test (Header on Row 4)', '', '', '', '', '', '', '', ''],
    ['', '', '', '', '', '', '', '', ''],
    ['Ref', 'Txn Date', 'Vendor / Memo', 'Bucket', 'Debit ($)', 'Credit ($)', 'Extra Tag', 'Card Number', 'CVV'],
    ['L101', '2026-01-05', 'Whole Foods Market', 'Food', 185.5, 0, 'Essential', '4111-1111-1111-1111', '842'],
    ['L102', '2026-01-12', 'City Electric Co', 'Housing', 142.0, 0, 'Autopay', '', ''],
    ['L103', '2026-01-28', 'Acme Corp Payroll', 'Salary', 0, 4200.0, 'Recurring', '', ''],
    ['L104', '2026-02-02', 'Skyline Apartments', 'Housing', 1650.0, 0, 'Rent', '', ''],
    ['L105', '2026-02-14', 'Metro Pharmacy', 'Medical', 64.25, 0, 'Reimbursable', '', ''],
    ['L106', '2026-02-28', 'Acme Corp Payroll', 'Salary', 0, 4200.0, 'Recurring', '', ''],
    ['L107', '2026-03-03', 'Blue Bottle Coffee', 'Dining', 12.5, 0, 'Leisure', '', ''],
    ['TOTAL', '', 'Quarter Totals', '', { t: 'n', f: 'SUM(E5:E11)', v: 2054.25 }, { t: 'n', f: 'SUM(F5:F11)', v: 8400 }, '', '', ''],
  ]);
  ledgerWs['!merges'] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 8 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 8 } },
  ];
  for (let r = 5; r <= 12; r += 1) {
    if (ledgerWs[`E${r}`]) ledgerWs[`E${r}`].z = '$#,##0.00';
    if (ledgerWs[`F${r}`]) ledgerWs[`F${r}`].z = '$#,##0.00';
  }
  XLSX.utils.book_append_sheet(wb, ledgerWs, 'Monthly Ledger');

  // Sheet 2: Credit Summary (header on Row 3, inline card number inside Notes to verify text masking!)
  const cardsWs = XLSX.utils.aoa_to_sheet([
    ['Credit Card Statement Tracker', '', '', '', '', '', ''],
    ['', '', '', '', '', '', ''],
    ['Card Name', 'Statement Period', 'Due Date', 'Statement Total ($)', 'Amount Paid ($)', 'Balance Due ($)', 'Notes'],
    ['Sapphire Everyday', '2026-02', '2026-03-18', 1120.0, 500.0, { t: 'n', f: 'D4-E4', v: 620.0 }, 'Auto-ref card 5500 0000 0000 0004 on file'],
    ['Cashback Gold', '2026-02', '2026-03-22', 430.5, 430.5, { t: 'n', f: 'D5-E5', v: 0 }, 'Paid in full'],
  ]);
  cardsWs['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 6 } }];
  for (let r = 4; r <= 5; r += 1) {
    cardsWs[`D${r}`].z = '$#,##0.00';
    cardsWs[`E${r}`].z = '$#,##0.00';
    cardsWs[`F${r}`].z = '$#,##0.00';
  }
  XLSX.utils.book_append_sheet(wb, cardsWs, 'Credit Summary');

  // Sheet 3: Mortgage & Debt (header on Row 2)
  const loansWs = XLSX.utils.aoa_to_sheet([
    ['Active Debt Facilities', '', '', '', '', '', ''],
    ['Facility', 'Institution', 'Loan Amount ($)', 'Monthly Installment ($)', 'Term', 'Payments Made', 'Remaining Balance ($)'],
    ['Auto Financing', 'First Credit Union', 24000, 500, 48, 10, { t: 'n', f: 'C3-(D3*F3)', v: 19000 }],
  ]);
  loansWs['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 6 } }];
  loansWs.C3.z = '$#,##0.00';
  loansWs.D3.z = '$#,##0.00';
  loansWs.G3.z = '$#,##0.00';
  XLSX.utils.book_append_sheet(wb, loansWs, 'Mortgage & Debt');

  // Sheet 4: KPI Rollup (non-tabular summary sheet with cross-sheet, cross-file, missing-file, unsupported, and broken refs!)
  const kpiWs = XLSX.utils.aoa_to_sheet([
    ['Total Spend', { t: 'n', f: "SUM('Monthly Ledger'!E5:E11)", v: 2054.25 }],
    ['Total Income', { t: 'n', f: "SUM('Monthly Ledger'!F5:F11)", v: 8400 }],
    ['EUR Conversion Rate', { t: 'n', f: "'[FX_Rates_2026.xlsx]Rates'!B2", v: 0.92 }],
    ['Spend in EUR', { t: 'n', f: 'B1*B3', v: 1889.91 }],
    ['Missing Legacy Total', { t: 'n', f: "'[Old_Archive_2024.xlsx]Archive'!C10", v: 1250 }],
    ['Unsupported Excel Fn', { t: 'n', f: 'LET(x,10,x+5)', v: 15 }],
    ['Broken Sheet Ref', { t: 'n', f: 'SUM(DeletedTab!A1:A5)', v: 0 }],
    // Intentional mismatch cell to prove mismatch detection catches discrepancies!
    ['Stale Cached Check', { t: 'n', f: "SUM('Monthly Ledger'!E5:E11)", v: 9999.0 }],
  ]);
  kpiWs.B1.z = '$#,##0.00';
  kpiWs.B2.z = '$#,##0.00';
  kpiWs.B4.z = '€#,##0.00';
  XLSX.utils.book_append_sheet(wb, kpiWs, 'KPI Rollup');

  // Sheet 5: Random Notes (unknown custom sheet — must be kept!)
  const notesWs = XLSX.utils.aoa_to_sheet([
    ['Topic', 'Reminder', 'Owner'],
    ['Insurance', 'Renew policy before May', 'Household'],
    ['Tax Prep', 'Collect W-2 and charity receipts', 'Personal'],
  ]);
  XLSX.utils.book_append_sheet(wb, notesWs, 'Random Notes');

  const mainPath = path.join(FIXTURES_DIR, 'Household_Budget_2026.xlsx');
  XLSX.writeFile(wb, mainPath);

  // 2) Companion workbook: FX_Rates_2026.xlsx
  const fxWb = XLSX.utils.book_new();
  const fxWs = XLSX.utils.aoa_to_sheet([
    ['Pair', 'Rate', 'Updated'],
    ['USD/EUR', 0.92, '2026-01-01'],
    ['USD/INR', 84.5, '2026-01-01'],
  ]);
  XLSX.utils.book_append_sheet(fxWb, fxWs, 'Rates');
  const fxPath = path.join(FIXTURES_DIR, 'FX_Rates_2026.xlsx');
  XLSX.writeFile(fxWb, fxPath);

  // 3) Semicolon-delimited CSV bank export
  const csvContent = [
    'Date;Description;Category;Amount;Type',
    '05/03/2026;Cloud Hosting;Tech;-49.00;Expense',
    '10/03/2026;Freelance Invoice;Consulting;850.00;Income',
    '12/03/2026;Grocery Run;Food;-76.40;Expense',
  ].join('\n');
  const csvPath = path.join(FIXTURES_DIR, 'extra_bank_export.csv');
  fs.writeFileSync(csvPath, csvContent, 'utf8');

  return { mainPath, fxPath, csvPath };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const out = generateSecondWorkbookFixtures();
  console.log('Generated test fixtures:', out);
}
