import { colLetterToIndex, isErrorString, parseRange } from '../../utils/excelCoords.js';
import { parseNumericValue, roundMoney } from '../../utils/numberUtils.js';
import { Sheet } from '../../models/Sheet.js';
import { SheetRow } from '../../models/SheetRow.js';
import { FormulaIssue } from '../../models/FormulaIssue.js';
import { Workbook } from '../../models/Workbook.js';

/**
 * Reconcile imported/calculated totals against:
 * 1) Detected `totals` rows on every tabular sheet.
 * 2) Plain `SUM(Sheet!colA:colB)` summary cells on summary sheets.
 * Reports exact matches and mismatches in `formulaIssues` and returns the report.
 */
export async function reconcileWorkbookTotals(workbookId) {
  const sheets = await Sheet.find({ workbookId }).lean();
  const rows = await SheetRow.find({ workbookId }).sort({ rowIndex: 1 }).lean();

  const rowsBySheetId = new Map();
  const sheetByName = new Map();
  for (const s of sheets) {
    rowsBySheetId.set(String(s._id), []);
    sheetByName.set(s.name.toLowerCase(), s);
    sheetByName.set(s.hfSheetName.toLowerCase(), s);
  }
  for (const r of rows) {
    rowsBySheetId.get(String(r.sheetId))?.push(r);
  }

  const checks = [];
  const mismatchIssues = [];

  // 1) Check tabular sheets that have explicit detected totals rows.
  for (const s of sheets) {
    if (s.mode !== 'tabular') continue;
    const sRows = rowsBySheetId.get(String(s._id)) || [];
    const dataRows = sRows.filter((r) => r.kind === 'data');
    const totalsRows = sRows.filter((r) => r.kind === 'totals');
    if (totalsRows.length === 0) continue;

    for (const col of s.mapping?.columns || []) {
      if (col.isRedacted || (col.dataType !== 'currency' && col.dataType !== 'number')) continue;

      for (const tr of totalsRows) {
        const cell = tr.cells?.[col.colLetter];
        if (!cell) continue;
        // Only reconcile SUM / SUBTOTAL / direct aggregation cells (not AVERAGE/COUNT/text labels).
        if (cell.f && !/^\s*=?\s*-?\s*(SUM|SUBTOTAL)\s*\(/i.test(cell.f)) continue;
        if (!cell.f && typeof cell.v !== 'number') continue;

        const originalCached = parseNumericValue(cell.origV);
        const calculatedVal = parseNumericValue(cell.v);
        if (originalCached === null && calculatedVal === null) continue;

        // If the totals cell explicitly specifies a SUM(X1:X2) range, sum only rows inside that range!
        let rowsToSum = dataRows;
        if (cell.f) {
          const rangeM = /^\s*=?\s*-?\s*(?:SUM|SUBTOTAL)\s*\(\s*(?:\d+\s*,\s*)?(?:(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)\s*\)$/i.exec(cell.f);
          if (rangeM) {
            const rBounds = parseRange(rangeM[1]);
            if (rBounds) {
              rowsToSum = dataRows.filter((dr) => dr.rowIndex >= rBounds.s.r && dr.rowIndex <= rBounds.e.r);
            }
          }
        }

        let importedSum = 0;
        let hasNumeric = false;
        for (const dr of rowsToSum) {
          const val = parseNumericValue(dr.cells?.[col.colLetter]?.v);
          if (val !== null) {
            importedSum += val;
            hasNumeric = true;
          }
        }
        if (!hasNumeric) continue;
        importedSum = roundMoney(importedSum);

        const calcDiff = calculatedVal !== null ? roundMoney(importedSum - calculatedVal) : 0;
        const origDiff = originalCached !== null ? roundMoney(importedSum - originalCached) : 0;
        const matchCalc = calculatedVal === null || Math.abs(calcDiff) <= 0.01;
        const matchOrig = originalCached === null || Math.abs(origDiff) <= 0.01;
        const isMatch = matchCalc && matchOrig;
        const diff = !matchOrig ? origDiff : calcDiff;

        checks.push({
          scope: 'totals_row',
          sheetId: String(s._id),
          sheetName: s.name,
          cellRef: `${col.colLetter}${tr.rowIndex + 1}`,
          columnHeader: col.header,
          formula: cell.f || null,
          importedSum,
          calculatedTotal: calculatedVal !== null ? roundMoney(calculatedVal) : null,
          originalExcelTotal: originalCached !== null ? roundMoney(originalCached) : null,
          diff,
          status: isMatch ? 'match' : 'mismatch',
        });

        if (!isMatch) {
          mismatchIssues.push({
            workbookId,
            sheetId: s._id,
            sheetName: s.name,
            cellRef: `${col.colLetter}${tr.rowIndex + 1}`,
            formula: cell.f || null,
            originalValue: originalCached,
            computedValue: importedSum,
            diff,
            issueType: 'totals_mismatch',
            severity: 'warning',
            message: `Totals mismatch on ${s.name}!${col.colLetter}${tr.rowIndex + 1} (${col.header}): imported rows sum to ${importedSum}, Excel cell shows ${originalCached ?? calculatedVal} (diff ${diff}).`,
          });
        }
      }
    }
  }

  // 2) Check summary sheets with single-range =SUM('Sheet'!$C$2:$C$10) formulas against imported data rows.
  const sumFormulaRe = /^=\s*(-)?\s*SUM\s*\(\s*(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!\s*(\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)\s*\)$/i;

  for (const s of sheets) {
    const sRows = rowsBySheetId.get(String(s._id)) || [];
    for (const r of sRows) {
      for (const [colLetter, cell] of Object.entries(r.cells || {})) {
        if (!cell?.f) continue;
        const m = sumFormulaRe.exec(cell.f.trim());
        if (!m) continue;
        const negate = Boolean(m[1]);
        const targetSheetName = (m[2] ? m[2].replace(/''/g, "'") : m[3]).toLowerCase();
        const targetSheet = sheetByName.get(targetSheetName);
        if (!targetSheet) continue;

        const range = parseRange(m[4]);
        if (!range || range.s.c !== range.e.c) continue;
        const targetRows = (rowsBySheetId.get(String(targetSheet._id)) || []).filter(
          (tr) => tr.kind === 'data' && tr.rowIndex >= range.s.r && tr.rowIndex <= range.e.r
        );
        const colIdx = range.s.c;
        let importedSum = 0;
        for (const tr of targetRows) {
          const targetCell = Object.values(tr.cells || {}).find((tc) => colLetterToIndex(tc.colLetter) === colIdx);
          const v = parseNumericValue(targetCell?.v);
          if (v !== null) importedSum += v;
        }
        if (negate) importedSum = -importedSum;
        importedSum = roundMoney(importedSum);

        const originalCached = isErrorString(cell.origV) ? null : parseNumericValue(cell.origV);
        const calculatedVal = isErrorString(cell.v) ? null : parseNumericValue(cell.v);
        const refVal = originalCached ?? calculatedVal;
        if (refVal === null) continue;

        const diff = roundMoney(importedSum - refVal);
        const isMatch = Math.abs(diff) <= 0.01;
        const cellRef = `${colLetter}${r.rowIndex + 1}`;

        checks.push({
          scope: 'summary_formula',
          sheetId: String(s._id),
          sheetName: s.name,
          cellRef,
          columnHeader: `${targetSheet.name}!${m[4]}`,
          formula: cell.f,
          importedSum,
          calculatedTotal: calculatedVal !== null ? roundMoney(calculatedVal) : null,
          originalExcelTotal: originalCached !== null ? roundMoney(originalCached) : null,
          diff,
          status: isMatch ? 'match' : 'mismatch',
        });

        if (!isMatch) {
          mismatchIssues.push({
            workbookId,
            sheetId: s._id,
            sheetName: s.name,
            cellRef,
            formula: cell.f,
            originalValue: originalCached,
            computedValue: importedSum,
            diff,
            issueType: 'totals_mismatch',
            severity: 'warning',
            message: `Summary mismatch on ${s.name}!${cellRef}: imported sum is ${importedSum}, original Excel cell is ${refVal} (diff ${diff}).`,
          });
        }
      }
    }
  }

  await FormulaIssue.deleteMany({ workbookId, issueType: 'totals_mismatch' });
  if (mismatchIssues.length > 0) {
    await FormulaIssue.insertMany(mismatchIssues);
  }

  const passed = checks.filter((c) => c.status === 'match').length;
  const failed = checks.filter((c) => c.status === 'mismatch').length;

  await Workbook.updateOne(
    { _id: workbookId },
    {
      $set: {
        'lastCalcSummary.totalsChecksPassed': passed,
        'lastCalcSummary.totalsChecksFailed': failed,
      },
    }
  );

  return { checks, passed, failed, mismatches: mismatchIssues };
}
