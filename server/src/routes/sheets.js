import { Router } from 'express';
import { z } from 'zod';
import { Sheet } from '../models/Sheet.js';
import { SheetRow } from '../models/SheetRow.js';
import { Link } from '../models/Link.js';
import { FormulaIssue } from '../models/FormulaIssue.js';
import { requireAuth } from '../middleware/auth.js';
import { requireWorkbook } from '../middleware/workbookAccess.js';
import { asyncHandler, httpError } from '../middleware/errorHandler.js';
import { colIndexToLetter, colLetterToIndex, expandRangeEndRowInFormula } from '../utils/excelCoords.js';
import { sanitizeCellInput, normalizeHeader, safeKey } from '../utils/security.js';
import {
  applyValueToCell,
  cloneFormulaToRow,
  expandFormulasForAppendedRow,
  recalculateWorkspace,
} from '../services/calc/formulaEngine.js';
import { syncRecordsForSheet, syncAllRecordsInWorkbook } from '../services/calc/recordSync.js';
import { reconcileWorkbookTotals } from '../services/calc/reconciler.js';
import { computeRowHash, computeDedupKey, saveImportMapping } from '../services/import/dedupService.js';

const router = Router();
router.use(requireAuth);

async function loadSheetOrFail(workbookId, sheetId) {
  const sheet = await Sheet.findOne({ _id: sheetId, workbookId });
  if (!sheet) throw httpError(404, 'Sheet not found.');
  return sheet;
}

router.get(
  '/:workbookId/sheets',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const sheets = await Sheet.find({ workbookId: req.workbook._id }).sort({ sheetIndex: 1, createdAt: 1 }).lean();
    return res.json({ sheets });
  })
);

router.get(
  '/:workbookId/sheets/:sheetId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const [rows, outgoingLinks, incomingLinks, issues] = await Promise.all([
      SheetRow.find({ sheetId: sheet._id }).sort({ rowIndex: 1 }).lean(),
      Link.find({ fromSheetId: sheet._id }).lean(),
      Link.find({ toSheetId: sheet._id }).lean(),
      FormulaIssue.find({ sheetId: sheet._id }).lean(),
    ]);
    return res.json({ sheet, rows, outgoingLinks, incomingLinks, issues });
  })
);

const cellEditSchema = z.object({
  rowIndex: z.number().int().min(0),
  colLetter: z.string().regex(/^[A-Z]{1,3}$/i),
  value: z.union([z.string(), z.number(), z.boolean(), z.null()]),
});

router.patch(
  '/:workbookId/sheets/:sheetId/cells',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = cellEditSchema.parse(req.body);
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const colLetter = parsed.colLetter.toUpperCase();
    const colMeta = (sheet.mapping?.columns || []).find((c) => c.colLetter === colLetter);

    const security = sanitizeCellInput({
      value: parsed.value,
      formula: typeof parsed.value === 'string' && parsed.value.trim().startsWith('=') ? parsed.value.trim() : null,
      header: colMeta?.header || '',
    });
    if (security.columnBlocked && parsed.value !== null && parsed.value !== '') {
      throw httpError(400, security.message);
    }

    let rowDoc = await SheetRow.findOne({ sheetId: sheet._id, rowIndex: parsed.rowIndex });
    if (!rowDoc) {
      rowDoc = new SheetRow({
        workbookId: req.workbook._id,
        sheetId: sheet._id,
        rowIndex: parsed.rowIndex,
        kind: sheet.mode === 'tabular' && parsed.rowIndex > (sheet.layout.headerRowIndex ?? -1) ? 'data' : 'summary',
        cells: {},
      });
    }

    const existingCell = rowDoc.cells?.[colLetter] || {
      colIndex: colLetterToIndex(colLetter),
      colLetter,
      z: colMeta?.numberFormat || '',
    };
    const sanitizedInput = security.redacted ? security.value : parsed.value;
    const updatedCell = applyValueToCell(existingCell, sanitizedInput, colMeta);
    updatedCell.colIndex = colLetterToIndex(colLetter);
    updatedCell.colLetter = colLetter;
    if (security.redacted) {
      updatedCell.redacted = true;
      updatedCell.redactionReason = security.reason;
    }

    rowDoc.cells = { ...(rowDoc.cells || {}), [colLetter]: updatedCell };
    rowDoc.rowHash = computeRowHash(rowDoc.cells);
    if (rowDoc.kind === 'data') {
      rowDoc.dedupKey = computeDedupKey(rowDoc.cells, sheet.mapping?.dedupKeyColumns || [], 0);
    }
    rowDoc.markModified('cells');
    await rowDoc.save();

    // Recalculate ALL dependent sheets/formulas in HyperFormula!
    const calcSummary = await recalculateWorkspace(req.workbook._id);
    await syncAllRecordsInWorkbook(req.workbook._id);
    const reconciliation = await reconcileWorkbookTotals(req.workbook._id);

    const freshRows = await SheetRow.find({ sheetId: sheet._id }).sort({ rowIndex: 1 }).lean();
    return res.json({
      rows: freshRows,
      calcSummary: {
        ...calcSummary,
        issues: undefined,
        totalsChecksPassed: reconciliation.passed,
        totalsChecksFailed: reconciliation.failed,
      },
      redactionNotice: security.redacted ? security.message : null,
    });
  })
);

const addRowSchema = z.object({
  values: z.record(z.any()),
});

router.post(
  '/:workbookId/sheets/:sheetId/rows',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = addRowSchema.parse(req.body);
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const rows = await SheetRow.find({ sheetId: sheet._id }).sort({ rowIndex: 1 });

    const dataRows = rows.filter((r) => r.kind === 'data');
    const totalsRows = rows.filter((r) => r.kind === 'totals');
    const oldEndDataRow0 =
      dataRows.length > 0
        ? dataRows[dataRows.length - 1].rowIndex
        : (sheet.layout?.headerRowIndex ?? 0);
    const insertAt = oldEndDataRow0 + 1;
    const prevDataRow = dataRows.length > 0 ? dataRows[dataRows.length - 1] : null;

    // Shift totals rows down if they sit at or after insertAt.
    if (totalsRows.length > 0) {
      for (const tr of [...totalsRows].sort((a, b) => b.rowIndex - a.rowIndex)) {
        if (tr.rowIndex >= insertAt) {
          tr.rowIndex += 1;
          await tr.save();
        }
      }
    }

    // Build cell map for the new row, respecting security redaction & cloning formulas from prev row!
    const colByLetter = new Map((sheet.mapping?.columns || []).map((c) => [c.colLetter, c]));
    const newCells = {};
    const notices = [];

    // 1) First clone formulas from the previous data row (e.g. VLOOKUP or row calculations).
    if (prevDataRow) {
      for (const [colLetter, pCell] of Object.entries(prevDataRow.cells || {})) {
        if (pCell?.f) {
          newCells[colLetter] = {
            colIndex: colLetterToIndex(colLetter),
            colLetter,
            v: null,
            displayV: null,
            origV: null,
            f: cloneFormulaToRow(pCell.f, prevDataRow.rowIndex + 1, insertAt + 1),
            origF: null,
            t: 'n',
            z: pCell.z || '',
            hfStatus: 'pending',
            errorCode: null,
            redacted: false,
          };
        }
      }
    }

    // 2) Apply user-provided values (by colLetter OR header OR canonicalField).
    const allCols = [...(sheet.mapping?.columns || [])];
    for (const [k, rawVal] of Object.entries(parsed.values || {})) {
      if (rawVal === undefined) continue;
      const colMeta =
        colByLetter.get(k.toUpperCase()) ||
        allCols.find((c) => c.canonicalField === k) ||
        allCols.find((c) => c.header === k) ||
        allCols.find((c) => c.normalizedHeader === normalizeHeader(k));

      if (!colMeta) continue;
      const colLetter = colMeta.colLetter;
      // Don't overwrite a cloned formula if caller sent empty string/null for a formula col.
      if (newCells[colLetter]?.f && (rawVal === '' || rawVal === null)) continue;

      const sec = sanitizeCellInput({ value: rawVal, formula: null, header: colMeta.header });
      if (sec.columnBlocked && rawVal !== null && rawVal !== '') {
        throw httpError(400, sec.message);
      }
      if (sec.redacted) notices.push(sec.message);

      const base = {
        colIndex: colMeta.colIndex,
        colLetter,
        z: colMeta.numberFormat || '',
      };
      const built = applyValueToCell(base, sec.redacted ? sec.value : rawVal, colMeta);
      if (sec.redacted) {
        built.redacted = true;
        built.redactionReason = sec.reason;
      }
      newCells[colLetter] = built;
    }

    const rowDoc = await SheetRow.create({
      workbookId: req.workbook._id,
      sheetId: sheet._id,
      rowIndex: insertAt,
      kind: 'data',
      dedupKey: computeDedupKey(newCells, sheet.mapping?.dedupKeyColumns || [], 0),
      rowHash: computeRowHash(newCells),
      cells: newCells,
    });

    // Expand formulas referencing old dataEndRow across the entire workspace!
    await expandFormulasForAppendedRow(req.workbook._id, sheet, oldEndDataRow0, insertAt);

    // Update sheet layout bounds & stats.
    sheet.layout.dataEndRow = insertAt;
    if (totalsRows.length > 0) {
      sheet.layout.totalsRowIndices = totalsRows.map((tr) => tr.rowIndex);
    }
    sheet.layout.maxRowIndex = Math.max(sheet.layout.maxRowIndex || 0, insertAt, ...(sheet.layout.totalsRowIndices || []));
    sheet.stats.dataRowCount = dataRows.length + 1;
    sheet.stats.rowCount = rows.length + 1;
    await sheet.save();

    const calcSummary = await recalculateWorkspace(req.workbook._id);
    await syncAllRecordsInWorkbook(req.workbook._id);
    const reconciliation = await reconcileWorkbookTotals(req.workbook._id);

    return res.status(201).json({
      row: await SheetRow.findById(rowDoc._id).lean(),
      redactionNotices: notices,
      calcSummary: {
        ...calcSummary,
        issues: undefined,
        totalsChecksPassed: reconciliation.passed,
        totalsChecksFailed: reconciliation.failed,
      },
    });
  })
);

router.delete(
  '/:workbookId/sheets/:sheetId/rows/:rowIndex',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const rowIndex = Number(req.params.rowIndex);
    if (!Number.isInteger(rowIndex) || rowIndex < 0) throw httpError(400, 'Invalid row index.');

    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const targetRow = await SheetRow.findOne({ sheetId: sheet._id, rowIndex });
    if (!targetRow) throw httpError(404, 'Row not found.');

    await SheetRow.deleteOne({ _id: targetRow._id });

    // Re-compact rows strictly after deleted row if it was a data row inside the table.
    const laterRows = await SheetRow.find({ sheetId: sheet._id, rowIndex: { $gt: rowIndex } }).sort({ rowIndex: 1 });
    for (const lr of laterRows) {
      lr.rowIndex -= 1;
      await lr.save();
    }

    const oldEnd = sheet.layout.dataEndRow;
    if (targetRow.kind === 'data' && oldEnd !== null && oldEnd > (sheet.layout.dataStartRow ?? 0)) {
      const targetNames = new Set([sheet.name.toLowerCase(), sheet.hfSheetName.toLowerCase()]);
      const allRows = await SheetRow.find({ workbookId: req.workbook._id });
      const ops = [];
      for (const rDoc of allRows) {
        const isLocal = String(rDoc.sheetId) === String(sheet._id);
        let dirty = false;
        for (const cell of Object.values(rDoc.cells || {})) {
          if (!cell?.f) continue;
          const res = expandRangeEndRowInFormula(cell.f, {
            isTargetSheet: (sn) => targetNames.has(String(sn).toLowerCase()),
            isLocalTarget: isLocal,
            oldEndRow1: oldEnd + 1,
            newEndRow1: oldEnd,
          });
          if (res.changed) {
            cell.f = res.formula;
            dirty = true;
          }
        }
        if (dirty) {
          ops.push({ updateOne: { filter: { _id: rDoc._id }, update: { $set: { cells: rDoc.cells } } } });
        }
      }
      if (ops.length > 0) await SheetRow.bulkWrite(ops);
      sheet.layout.dataEndRow = oldEnd - 1;
    }

    const remaining = await SheetRow.find({ sheetId: sheet._id }).lean();
    sheet.layout.totalsRowIndices = remaining.filter((r) => r.kind === 'totals').map((r) => r.rowIndex);
    sheet.layout.maxRowIndex = remaining.reduce((m, r) => Math.max(m, r.rowIndex), sheet.layout.headerRowIndex ?? 0);
    sheet.stats.dataRowCount = remaining.filter((r) => r.kind === 'data').length;
    sheet.stats.rowCount = remaining.length;
    await sheet.save();

    await recalculateWorkspace(req.workbook._id);
    await syncAllRecordsInWorkbook(req.workbook._id);
    await reconcileWorkbookTotals(req.workbook._id);

    return res.json({ ok: true });
  })
);

const addFieldSchema = z.object({
  label: z.string().min(1).max(60),
  dataType: z.enum(['string', 'number', 'currency', 'date', 'boolean']).default('string'),
});

router.post(
  '/:workbookId/sheets/:sheetId/fields',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = addFieldSchema.parse(req.body);
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    if (sheet.mode !== 'tabular') {
      throw httpError(400, 'Custom fields can only be added to tabular sheets.');
    }

    const sec = sanitizeCellInput({ value: '', formula: null, header: parsed.label });
    if (sec.columnBlocked) {
      throw httpError(400, sec.message);
    }

    const nextColIndex = (sheet.layout.maxColIndex ?? 0) + 1;
    const colLetter = colIndexToLetter(nextColIndex);
    const norm = normalizeHeader(parsed.label);
    const key = safeKey(norm.replace(/\s+/g, '_'));

    if ((sheet.mapping.columns || []).some((c) => c.normalizedHeader === norm)) {
      throw httpError(409, `A field named "${parsed.label}" already exists on this sheet.`);
    }

    sheet.mapping.columns.push({
      colIndex: nextColIndex,
      colLetter,
      header: parsed.label.trim(),
      normalizedHeader: norm,
      dataType: parsed.dataType,
      canonicalField: null,
      keep: true,
      currency: parsed.dataType === 'currency' ? sheet.currencyHint : null,
      hasFormulas: false,
      numberFormat: '',
      isKeyCandidate: false,
      isRedacted: false,
      isUserAdded: true,
    });
    sheet.extraFields.push({
      key,
      label: parsed.label.trim(),
      colLetter,
      colIndex: nextColIndex,
      dataType: parsed.dataType,
    });
    sheet.layout.maxColIndex = nextColIndex;
    await sheet.save();

    // Write the column header cell onto the header row so Excel export includes it cleanly!
    const hr = sheet.layout.headerRowIndex;
    if (hr !== null && hr !== undefined) {
      const headerRow = await SheetRow.findOne({ sheetId: sheet._id, rowIndex: hr });
      if (headerRow) {
        headerRow.cells = {
          ...(headerRow.cells || {}),
          [colLetter]: {
            colIndex: nextColIndex,
            colLetter,
            v: parsed.label.trim(),
            displayV: parsed.label.trim(),
            origV: parsed.label.trim(),
            t: 's',
            f: null,
            z: '',
          },
        };
        headerRow.markModified('cells');
        await headerRow.save();
      }
    }

    await syncRecordsForSheet(sheet);
    return res.status(201).json({ sheet });
  })
);

router.patch(
  '/:workbookId/sheets/:sheetId/mapping',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const body = req.body || {};
    if (['expenses', 'income', 'credit_cards', 'loans', 'custom'].includes(body.role)) {
      sheet.mapping.role = body.role;
    }
    if (typeof body.subRole === 'string') sheet.mapping.subRole = body.subRole;
    if (typeof body.signConvention === 'string') sheet.mapping.signConvention = body.signConvention;
    if (body.directionColumn !== undefined) sheet.mapping.directionColumn = body.directionColumn;
    if (Array.isArray(body.columns)) {
      const byLetter = new Map(body.columns.map((c) => [c.colLetter, c]));
      sheet.mapping.columns = sheet.mapping.columns.map((col) => {
        const u = byLetter.get(col.colLetter);
        if (!u) return col;
        return {
          ...col.toObject(),
          canonicalField: col.isRedacted ? null : (u.canonicalField || null),
          keep: u.keep !== false,
          dataType: u.dataType || col.dataType,
        };
      });
    }
    await sheet.save();
    await saveImportMapping(req.workbook._id, sheet);
    await syncRecordsForSheet(sheet);
    return res.json({ sheet });
  })
);

export default router;
