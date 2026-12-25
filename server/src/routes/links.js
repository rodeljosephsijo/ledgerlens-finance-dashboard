import { Router } from 'express';
import { z } from 'zod';
import { Workbook } from '../models/Workbook.js';
import { Sheet } from '../models/Sheet.js';
import { SheetRow } from '../models/SheetRow.js';
import { Link } from '../models/Link.js';
import { requireAuth } from '../middleware/auth.js';
import { requireWorkbook } from '../middleware/workbookAccess.js';
import { asyncHandler, httpError } from '../middleware/errorHandler.js';
import { colIndexToLetter, colLetterToIndex, quoteSheetName } from '../utils/excelCoords.js';
import { getSupportedFunctions, cloneFormulaToRow } from '../services/calc/formulaEngine.js';
import { recalculateWithDependents } from '../services/calc/cascade.js';

const router = Router();
router.use(requireAuth);

const CURATED_FUNCTIONS = [
  { name: 'SUM', syntax: 'SUM(range)', desc: 'Add all numbers in a range' },
  { name: 'SUMIF', syntax: 'SUMIF(range, criteria, sum_range)', desc: 'Sum cells matching a single condition' },
  { name: 'SUMIFS', syntax: 'SUMIFS(sum_range, criteria_range1, criteria1)', desc: 'Sum cells matching multiple conditions' },
  { name: 'AVERAGE', syntax: 'AVERAGE(range)', desc: 'Calculate average of numbers' },
  { name: 'AVERAGEIF', syntax: 'AVERAGEIF(range, criteria, avg_range)', desc: 'Average cells matching a condition' },
  { name: 'COUNT', syntax: 'COUNT(range)', desc: 'Count numeric cells' },
  { name: 'COUNTA', syntax: 'COUNTA(range)', desc: 'Count non-empty cells' },
  { name: 'COUNTIF', syntax: 'COUNTIF(range, criteria)', desc: 'Count cells matching a condition' },
  { name: 'MIN', syntax: 'MIN(range)', desc: 'Smallest value in range' },
  { name: 'MAX', syntax: 'MAX(range)', desc: 'Largest value in range' },
  { name: 'IF', syntax: 'IF(condition, value_if_true, value_if_false)', desc: 'Conditional logic' },
  { name: 'IFERROR', syntax: 'IFERROR(value, fallback)', desc: 'Catch errors cleanly' },
  { name: 'VLOOKUP', syntax: 'VLOOKUP(key, table_range, col_index, FALSE)', desc: 'Look up a value from another sheet or file' },
  { name: 'INDEX', syntax: 'INDEX(range, row_num, col_num)', desc: 'Return cell at row/col intersection' },
  { name: 'MATCH', syntax: 'MATCH(lookup_value, range, 0)', desc: 'Find position of value in a column' },
  { name: 'ROUND', syntax: 'ROUND(number, digits)', desc: 'Round to specified decimal places' },
  { name: 'ABS', syntax: 'ABS(number)', desc: 'Absolute (non-negative) value' },
  { name: 'PMT', syntax: 'PMT(rate_per_period, n_periods, principal)', desc: 'Monthly loan/EMI payment calculator' },
  { name: 'DATE', syntax: 'DATE(year, month, day)', desc: 'Create a date value' },
  { name: 'YEAR', syntax: 'YEAR(date)', desc: 'Extract year from a date' },
  { name: 'MONTH', syntax: 'MONTH(date)', desc: 'Extract month (1–12) from a date' },
  { name: 'DAY', syntax: 'DAY(date)', desc: 'Extract day (1–31) from a date' },
  { name: 'TODAY', syntax: 'TODAY()', desc: 'Current date' },
  { name: 'CONCATENATE', syntax: 'CONCATENATE(a, b, ...)', desc: 'Join text values together' },
];

// Return live HyperFormula function catalog for autocomplete inside the Formula Bar!
router.get(
  '/:workbookId/formulas/catalog',
  requireWorkbook,
  asyncHandler(async (_req, res) => {
    const supported = Array.from(getSupportedFunctions()).sort();
    return res.json({
      featured: CURATED_FUNCTIONS.filter((f) => supported.includes(f.name)),
      allFunctions: supported,
    });
  })
);

// List ALL workbooks, sheets, columns, and sample/summary rows owned by the current user
// so the guided Link Builder can link ANY result, amount, date, or lookup column across files!
router.get(
  '/catalog/targets',
  asyncHandler(async (req, res) => {
    const workbooks = await Workbook.find({ userId: req.user._id }).sort({ createdAt: 1 }).lean();
    const wbIds = workbooks.map((w) => w._id);
    const sheets = await Sheet.find({ workbookId: { $in: wbIds } }).sort({ sheetIndex: 1 }).lean();

    const targets = [];
    for (const wb of workbooks) {
      const wbSheets = sheets.filter((s) => String(s.workbookId) === String(wb._id));
      targets.push({
        workbookId: String(wb._id),
        workbookName: wb.name,
        defaultCurrency: wb.defaultCurrency,
        sheets: wbSheets.map((s) => ({
          sheetId: String(s._id),
          name: s.name,
          mode: s.mode,
          role: s.mapping?.role || 'custom',
          dataStartRow: s.layout?.dataStartRow,
          dataEndRow: s.layout?.dataEndRow,
          totalsRowIndices: s.layout?.totalsRowIndices || [],
          maxRowIndex: s.layout?.maxRowIndex ?? 0,
          maxColIndex: s.layout?.maxColIndex ?? 0,
          columns: (s.mapping?.columns || []).map((c) => ({
            colLetter: c.colLetter,
            colIndex: c.colIndex,
            header: c.header,
            dataType: c.dataType,
          })),
        })),
      });
    }

    return res.json({ workbooks: targets });
  })
);

// Preview top rows & totals rows of a target sheet inside the Link Builder picker.
router.get(
  '/catalog/targets/:targetWorkbookId/:targetSheetId/preview',
  asyncHandler(async (req, res) => {
    const wb = await Workbook.findOne({ _id: req.params.targetWorkbookId, userId: req.user._id }).lean();
    if (!wb) throw httpError(404, 'Target workbook not found.');
    const sheet = await Sheet.findOne({ _id: req.params.targetSheetId, workbookId: wb._id }).lean();
    if (!sheet) throw httpError(404, 'Target sheet not found.');

    const [topRows, totalsRows] = await Promise.all([
      SheetRow.find({ sheetId: sheet._id }).sort({ rowIndex: 1 }).limit(30).lean(),
      SheetRow.find({ sheetId: sheet._id, kind: 'totals' }).sort({ rowIndex: 1 }).lean(),
    ]);

    const seen = new Set();
    const merged = [];
    for (const r of [...topRows, ...totalsRows]) {
      if (seen.has(r.rowIndex)) continue;
      seen.add(r.rowIndex);
      merged.push(r);
    }
    merged.sort((a, b) => a.rowIndex - b.rowIndex);

    return res.json({ workbook: wb, sheet, rows: merged });
  })
);

function buildSheetPrefix({ isSameWorkbook, targetWorkbookName, targetSheetName }) {
  if (isSameWorkbook) {
    return `${quoteSheetName(targetSheetName)}!`;
  }
  const safeWb = targetWorkbookName.replace(/'/g, "''").replace(/[\[\]]/g, '');
  const safeSh = targetSheetName.replace(/'/g, "''");
  return `'[${safeWb}]${safeSh}'!`;
}

const applyLinkSchema = z.object({
  targetSheetId: z.string().min(1), // destination sheet (inside :workbookId)
  destRowIndex: z.number().int().min(0).optional(),
  destColLetter: z.string().regex(/^[A-Z]{1,3}$/i).optional(),
  mode: z.enum(['cell', 'aggregate', 'lookup']),
  sourceWorkbookId: z.string().min(1),
  sourceSheetId: z.string().min(1),
  // For mode='cell'
  sourceCellRef: z.string().optional(),
  // For mode='aggregate'
  aggregateFn: z.enum(['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MIN', 'MAX', 'SUMIF', 'COUNTIF']).optional(),
  sourceColLetter: z.string().optional(),
  filterColLetter: z.string().optional(),
  filterValue: z.string().optional(),
  // For mode='lookup' (VLOOKUP column across sheets or files!)
  localKeyColLetter: z.string().optional(),
  sourceKeyColLetter: z.string().optional(),
  sourceReturnColLetter: z.string().optional(),
  newFieldLabel: z.string().optional(),
  applyToAllRows: z.boolean().default(true),
});

router.post(
  '/:workbookId/links/apply',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = applyLinkSchema.parse(req.body);
    const destSheet = await Sheet.findOne({ _id: parsed.targetSheetId, workbookId: req.workbook._id });
    if (!destSheet) throw httpError(404, 'Destination sheet not found.');

    const srcWorkbook = await Workbook.findOne({ _id: parsed.sourceWorkbookId, userId: req.user._id }).lean();
    if (!srcWorkbook) throw httpError(404, 'Source workbook not found.');
    const srcSheet = await Sheet.findOne({ _id: parsed.sourceSheetId, workbookId: srcWorkbook._id }).lean();
    if (!srcSheet) throw httpError(404, 'Source sheet not found.');

    const isSameWorkbook = String(srcWorkbook._id) === String(req.workbook._id);
    const prefix = buildSheetPrefix({
      isSameWorkbook,
      targetWorkbookName: srcWorkbook.name,
      targetSheetName: srcSheet.name,
    });

    let formula = '';
    let linkToRef = '';

    if (parsed.mode === 'cell') {
      if (!parsed.sourceCellRef) throw httpError(400, 'Select a source cell reference.');
      if (parsed.destRowIndex === undefined || !parsed.destColLetter) {
        throw httpError(400, 'Select a destination cell.');
      }
      const cleanRef = parsed.sourceCellRef.toUpperCase().replace(/[^A-Z0-9$]/g, '');
      formula = `=${prefix}${cleanRef}`;
      linkToRef = cleanRef;

      const destCol = parsed.destColLetter.toUpperCase();
      let rowDoc = await SheetRow.findOne({ sheetId: destSheet._id, rowIndex: parsed.destRowIndex });
      if (!rowDoc) {
        rowDoc = new SheetRow({
          workbookId: req.workbook._id,
          sheetId: destSheet._id,
          rowIndex: parsed.destRowIndex,
          kind: destSheet.mode === 'tabular' && parsed.destRowIndex > (destSheet.layout.headerRowIndex ?? -1) ? 'data' : 'summary',
          cells: {},
        });
      }
      rowDoc.cells = {
        ...(rowDoc.cells || {}),
        [destCol]: {
          colIndex: colLetterToIndex(destCol),
          colLetter: destCol,
          v: null,
          displayV: null,
          origV: null,
          f: formula,
          t: 'n',
          hfStatus: 'pending',
        },
      };
      rowDoc.markModified('cells');
      await rowDoc.save();

      destSheet.layout.maxRowIndex = Math.max(destSheet.layout.maxRowIndex ?? 0, parsed.destRowIndex);
      destSheet.layout.maxColIndex = Math.max(destSheet.layout.maxColIndex ?? 0, colLetterToIndex(destCol));
      await destSheet.save();

      await Link.create({
        workbookId: req.workbook._id,
        type: isSameWorkbook ? 'formula' : 'external_workbook',
        fromSheetId: destSheet._id,
        fromSheetName: destSheet.name,
        fromRef: `${destCol}${parsed.destRowIndex + 1}`,
        toWorkbookId: isSameWorkbook ? null : srcWorkbook._id,
        toWorkbookName: srcWorkbook.name,
        toFileName: isSameWorkbook ? null : srcWorkbook.name,
        toSheetId: srcSheet._id,
        toSheetName: srcSheet.name,
        toRef: linkToRef,
        status: 'resolved',
        formula,
      });
    } else if (parsed.mode === 'aggregate') {
      if (!parsed.sourceColLetter || !parsed.aggregateFn) {
        throw httpError(400, 'Select an aggregation function and source column.');
      }
      if (parsed.destRowIndex === undefined || !parsed.destColLetter) {
        throw httpError(400, 'Select a destination cell.');
      }
      const sCol = parsed.sourceColLetter.toUpperCase();
      const startR1 = (srcSheet.layout?.dataStartRow ?? 1) + 1;
      const endR1 = Math.max(startR1, (srcSheet.layout?.dataEndRow ?? srcSheet.layout?.maxRowIndex ?? startR1) + 1);
      const valRange = `${prefix}$${sCol}$${startR1}:$${sCol}$${endR1}`;

      if (parsed.aggregateFn === 'SUMIF' || parsed.aggregateFn === 'COUNTIF') {
        const fCol = (parsed.filterColLetter || sCol).toUpperCase();
        const critRange = `${prefix}$${fCol}$${startR1}:$${fCol}$${endR1}`;
        const safeCrit = String(parsed.filterValue || '').replace(/"/g, '""');
        formula =
          parsed.aggregateFn === 'SUMIF'
            ? `=SUMIF(${critRange},"${safeCrit}",${valRange})`
            : `=COUNTIF(${critRange},"${safeCrit}")`;
      } else {
        formula = `=${parsed.aggregateFn}(${valRange})`;
      }
      linkToRef = `${sCol}${startR1}:${sCol}${endR1}`;

      const destCol = parsed.destColLetter.toUpperCase();
      let rowDoc = await SheetRow.findOne({ sheetId: destSheet._id, rowIndex: parsed.destRowIndex });
      if (!rowDoc) {
        rowDoc = new SheetRow({
          workbookId: req.workbook._id,
          sheetId: destSheet._id,
          rowIndex: parsed.destRowIndex,
          kind: destSheet.mode === 'tabular' && parsed.destRowIndex > (destSheet.layout.headerRowIndex ?? -1) ? 'data' : 'summary',
          cells: {},
        });
      }
      rowDoc.cells = {
        ...(rowDoc.cells || {}),
        [destCol]: {
          colIndex: colLetterToIndex(destCol),
          colLetter: destCol,
          v: null,
          displayV: null,
          origV: null,
          f: formula,
          t: 'n',
          hfStatus: 'pending',
        },
      };
      rowDoc.markModified('cells');
      await rowDoc.save();

      await Link.create({
        workbookId: req.workbook._id,
        type: isSameWorkbook ? 'formula' : 'external_workbook',
        fromSheetId: destSheet._id,
        fromSheetName: destSheet.name,
        fromRef: `${destCol}${parsed.destRowIndex + 1}`,
        toWorkbookId: isSameWorkbook ? null : srcWorkbook._id,
        toWorkbookName: srcWorkbook.name,
        toFileName: isSameWorkbook ? null : srcWorkbook.name,
        toSheetId: srcSheet._id,
        toSheetName: srcSheet.name,
        toRef: linkToRef,
        status: 'resolved',
        formula,
      });
    } else if (parsed.mode === 'lookup') {
      if (!parsed.localKeyColLetter || !parsed.sourceKeyColLetter || !parsed.sourceReturnColLetter) {
        throw httpError(400, 'Select local key column, source key column, and return value column.');
      }
      const keyColIdx = colLetterToIndex(parsed.sourceKeyColLetter);
      const retColIdx = colLetterToIndex(parsed.sourceReturnColLetter);
      const startR1 = (srcSheet.layout?.dataStartRow ?? 1) + 1;
      const endR1 = Math.max(startR1, (srcSheet.layout?.dataEndRow ?? srcSheet.layout?.maxRowIndex ?? startR1) + 1);
      const lKey = parsed.localKeyColLetter.toUpperCase();
      const sKey = parsed.sourceKeyColLetter.toUpperCase();
      const sRet = parsed.sourceReturnColLetter.toUpperCase();

      // Use INDEX/MATCH so lookup works even when return column is to the LEFT of key column!
      const hr = destSheet.layout.headerRowIndex ?? 0;
      const firstDataR1 = hr + 2;
      const templateFormula = `=IFERROR(INDEX(${prefix}$${sRet}$${startR1}:$${sRet}$${endR1},MATCH(${lKey}${firstDataR1},${prefix}$${sKey}$${startR1}:$${sKey}$${endR1},0)),"")`;

      let destColLetter = parsed.destColLetter?.toUpperCase();
      if (!destColLetter) {
        const nextIdx = (destSheet.layout.maxColIndex ?? -1) + 1;
        destColLetter = colIndexToLetter(nextIdx);
        const label = parsed.newFieldLabel?.trim() || `${srcSheet.name} ${sRet}`;
        destSheet.mapping.columns.push({
          colIndex: nextIdx,
          colLetter: destColLetter,
          header: label,
          normalizedHeader: label.toLowerCase(),
          dataType: 'formula',
          canonicalField: null,
          keep: true,
          hasFormulas: true,
          formulaTemplate: templateFormula,
          options: [],
          isUserAdded: true,
        });
        destSheet.extraFields.push({
          key: label.toLowerCase().replace(/\s+/g, '_'),
          label,
          colLetter: destColLetter,
          colIndex: nextIdx,
          dataType: 'formula',
        });
        destSheet.layout.maxColIndex = nextIdx;
        await destSheet.save();

        const headerRow = await SheetRow.findOne({ sheetId: destSheet._id, rowIndex: hr });
        if (headerRow) {
          headerRow.cells = {
            ...(headerRow.cells || {}),
            [destColLetter]: {
              colIndex: nextIdx,
              colLetter: destColLetter,
              v: label,
              displayV: label,
              origV: label,
              t: 's',
            },
          };
          headerRow.markModified('cells');
          await headerRow.save();
        }
      }

      if (parsed.applyToAllRows) {
        const dataRows = await SheetRow.find({ sheetId: destSheet._id, kind: 'data' }).sort({ rowIndex: 1 }).lean();
        if (dataRows.length > 0) {
          const ops = dataRows.map((dr) => {
            const rf = cloneFormulaToRow(templateFormula, firstDataR1, dr.rowIndex + 1);
            const nextCells = {
              ...(dr.cells || {}),
              [destColLetter]: {
                colIndex: colLetterToIndex(destColLetter),
                colLetter: destColLetter,
                v: null,
                displayV: null,
                origV: null,
                f: rf,
                t: 's',
                hfStatus: 'pending',
              },
            };
            return { updateOne: { filter: { _id: dr._id }, update: { $set: { cells: nextCells } } } };
          });
          await SheetRow.bulkWrite(ops, { ordered: false });
        }
      }

      formula = templateFormula;
      linkToRef = `${sKey}${startR1}:${sRet}${endR1}`;
      void keyColIdx;
      void retColIdx;

      await Link.create({
        workbookId: req.workbook._id,
        type: isSameWorkbook ? 'formula' : 'external_workbook',
        fromSheetId: destSheet._id,
        fromSheetName: destSheet.name,
        fromRef: destColLetter,
        toWorkbookId: isSameWorkbook ? null : srcWorkbook._id,
        toWorkbookName: srcWorkbook.name,
        toFileName: isSameWorkbook ? null : srcWorkbook.name,
        toSheetId: srcSheet._id,
        toSheetName: srcSheet.name,
        toRef: linkToRef,
        status: 'resolved',
        formula,
      });
    }

    const result = await recalculateWithDependents(req.workbook._id);
    return res.status(201).json({
      formula,
      calcSummary: result.calcSummary,
      cascadedWorkbookCount: result.cascadedWorkbookIds.length,
    });
  })
);

export default router;
