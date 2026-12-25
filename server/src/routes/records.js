import { Router } from 'express';
import { z } from 'zod';
import { RecordModel } from '../models/Record.js';
import { Sheet } from '../models/Sheet.js';
import { SheetRow } from '../models/SheetRow.js';
import { requireAuth } from '../middleware/auth.js';
import { requireWorkbook } from '../middleware/workbookAccess.js';
import { asyncHandler, httpError } from '../middleware/errorHandler.js';
import { sanitizeCellInput, normalizeHeader } from '../utils/security.js';
import {
  applyValueToCell,
  cloneFormulaToRow,
  expandFormulasForAppendedRow,
  recalculateWorkspace,
} from '../services/calc/formulaEngine.js';
import { syncAllRecordsInWorkbook } from '../services/calc/recordSync.js';
import { reconcileWorkbookTotals } from '../services/calc/reconciler.js';
import { computeDedupKey, computeRowHash } from '../services/import/dedupService.js';
import { expandRangeEndRowInFormula } from '../utils/excelCoords.js';

const router = Router();
router.use(requireAuth);

router.get(
  '/:workbookId/records',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const wid = req.workbook._id;
    const {
      role,
      subRole,
      sheetId,
      month,
      category,
      flowDirection,
      q,
      sortBy = 'recordDate',
      sortDir = 'desc',
      page = '1',
      limit = '50',
    } = req.query;

    const filter = { workbookId: wid };
    if (role && role !== 'all') filter.role = String(role);
    if (subRole && subRole !== 'all') filter.subRole = String(subRole);
    if (sheetId && sheetId !== 'all') filter.sheetId = String(sheetId);
    if (month && month !== 'all') filter.monthKey = String(month);
    if (flowDirection && flowDirection !== 'all') filter.flowDirection = String(flowDirection);
    if (category && category !== 'all') {
      filter.categoryLabel = new RegExp(`^${String(category).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`, 'i');
    }
    if (q && String(q).trim()) {
      filter.searchText = new RegExp(String(q).trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'i');
    }

    const allowedSort = new Set(['recordDate', 'absAmount', 'signedAmount', 'categoryLabel', 'sheetName', 'rowIndex']);
    const sortField = allowedSort.has(String(sortBy)) ? String(sortBy) : 'recordDate';
    const dir = sortDir === 'asc' ? 1 : -1;
    const pageNum = Math.max(1, Number(page) || 1);
    const pageSize = Math.min(200, Math.max(1, Number(limit) || 50));

    const [total, records] = await Promise.all([
      RecordModel.countDocuments(filter),
      RecordModel.find(filter)
        .sort({ [sortField]: dir, rowIndex: 1 })
        .skip((pageNum - 1) * pageSize)
        .limit(pageSize)
        .lean(),
    ]);

    return res.json({
      records,
      total,
      page: pageNum,
      limit: pageSize,
      totalPages: Math.max(1, Math.ceil(total / pageSize)),
    });
  })
);

const createRecordSchema = z.object({
  sheetId: z.string().min(1),
  values: z.record(z.any()),
});

router.post(
  '/:workbookId/records',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = createRecordSchema.parse(req.body);
    const sheet = await Sheet.findOne({ _id: parsed.sheetId, workbookId: req.workbook._id });
    if (!sheet) throw httpError(404, 'Target sheet not found.');
    if (sheet.mode !== 'tabular') throw httpError(400, 'Cannot add structured records to a non-tabular summary sheet.');

    const rows = await SheetRow.find({ sheetId: sheet._id }).sort({ rowIndex: 1 });
    const dataRows = rows.filter((r) => r.kind === 'data');
    const totalsRows = rows.filter((r) => r.kind === 'totals');
    const oldEndDataRow0 = dataRows.length > 0 ? dataRows[dataRows.length - 1].rowIndex : (sheet.layout.headerRowIndex ?? 0);
    const insertAt = oldEndDataRow0 + 1;
    const prevDataRow = dataRows.length > 0 ? dataRows[dataRows.length - 1] : null;

    if (totalsRows.length > 0) {
      for (const tr of [...totalsRows].sort((a, b) => b.rowIndex - a.rowIndex)) {
        if (tr.rowIndex >= insertAt) {
          tr.rowIndex += 1;
          await tr.save();
        }
      }
    }

    const cols = sheet.mapping?.columns || [];
    const newCells = {};
    const notices = [];

    if (prevDataRow) {
      for (const [colLetter, pCell] of Object.entries(prevDataRow.cells || {})) {
        if (pCell?.f) {
          newCells[colLetter] = {
            colIndex: pCell.colIndex,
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

    for (const [k, rawVal] of Object.entries(parsed.values || {})) {
      if (rawVal === undefined) continue;
      const colMeta =
        cols.find((c) => c.colLetter === k.toUpperCase()) ||
        cols.find((c) => c.canonicalField === k) ||
        cols.find((c) => c.header === k) ||
        cols.find((c) => c.normalizedHeader === normalizeHeader(k));
      if (!colMeta) continue;
      if (newCells[colMeta.colLetter]?.f && (rawVal === '' || rawVal === null)) continue;

      const sec = sanitizeCellInput({ value: rawVal, formula: null, header: colMeta.header });
      if (sec.columnBlocked && rawVal !== null && rawVal !== '') {
        throw httpError(400, sec.message);
      }
      if (sec.redacted) notices.push(sec.message);

      const cell = applyValueToCell(
        { colIndex: colMeta.colIndex, colLetter: colMeta.colLetter, z: colMeta.numberFormat || '' },
        sec.redacted ? sec.value : rawVal,
        colMeta
      );
      if (sec.redacted) {
        cell.redacted = true;
        cell.redactionReason = sec.reason;
      }
      newCells[colMeta.colLetter] = cell;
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

    await expandFormulasForAppendedRow(req.workbook._id, sheet, oldEndDataRow0, insertAt);

    sheet.layout.dataEndRow = insertAt;
    if (totalsRows.length > 0) sheet.layout.totalsRowIndices = totalsRows.map((tr) => tr.rowIndex);
    sheet.layout.maxRowIndex = Math.max(sheet.layout.maxRowIndex || 0, insertAt, ...(sheet.layout.totalsRowIndices || []));
    sheet.stats.dataRowCount = dataRows.length + 1;
    sheet.stats.rowCount = rows.length + 1;
    await sheet.save();

    await recalculateWorkspace(req.workbook._id);
    await syncAllRecordsInWorkbook(req.workbook._id);
    await reconcileWorkbookTotals(req.workbook._id);

    const record = await RecordModel.findOne({ sheetRowId: rowDoc._id }).lean();
    return res.status(201).json({ record, redactionNotices: notices });
  })
);

router.patch(
  '/:workbookId/records/:recordId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const rec = await RecordModel.findOne({ _id: req.params.recordId, workbookId: req.workbook._id });
    if (!rec) throw httpError(404, 'Record not found.');
    const sheet = await Sheet.findById(rec.sheetId);
    const rowDoc = await SheetRow.findById(rec.sheetRowId);
    if (!sheet || !rowDoc) throw httpError(404, 'Underlying sheet row not found.');

    const updates = req.body?.values || req.body || {};
    const cols = sheet.mapping?.columns || [];
    const notices = [];

    for (const [k, rawVal] of Object.entries(updates)) {
      const colMeta =
        cols.find((c) => c.colLetter === k.toUpperCase()) ||
        cols.find((c) => c.canonicalField === k) ||
        cols.find((c) => c.header === k) ||
        cols.find((c) => c.normalizedHeader === normalizeHeader(k));
      if (!colMeta) continue;

      const sec = sanitizeCellInput({ value: rawVal, formula: null, header: colMeta.header });
      if (sec.columnBlocked && rawVal !== null && rawVal !== '') {
        throw httpError(400, sec.message);
      }
      if (sec.redacted) notices.push(sec.message);

      const existing = rowDoc.cells?.[colMeta.colLetter] || {
        colIndex: colMeta.colIndex,
        colLetter: colMeta.colLetter,
        z: colMeta.numberFormat || '',
      };
      // If user didn't change a formula cell's computed value, skip wiping the formula!
      const incomingIsFormula = typeof rawVal === 'string' && rawVal.trim().startsWith('=');
      if (existing.f && !incomingIsFormula && String(rawVal ?? '') === String(existing.displayV ?? existing.v ?? '')) {
        continue;
      }

      const nextCell = applyValueToCell(existing, sec.redacted ? sec.value : rawVal, colMeta);
      if (sec.redacted) {
        nextCell.redacted = true;
        nextCell.redactionReason = sec.reason;
      }
      rowDoc.cells = { ...(rowDoc.cells || {}), [colMeta.colLetter]: nextCell };
    }

    rowDoc.rowHash = computeRowHash(rowDoc.cells);
    rowDoc.dedupKey = computeDedupKey(rowDoc.cells, sheet.mapping?.dedupKeyColumns || [], 0);
    rowDoc.markModified('cells');
    await rowDoc.save();

    await recalculateWorkspace(req.workbook._id);
    await syncAllRecordsInWorkbook(req.workbook._id);
    await reconcileWorkbookTotals(req.workbook._id);

    const updatedRec = await RecordModel.findOne({ sheetRowId: rowDoc._id }).lean();
    return res.json({ record: updatedRec, redactionNotices: notices });
  })
);

router.delete(
  '/:workbookId/records/:recordId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const rec = await RecordModel.findOne({ _id: req.params.recordId, workbookId: req.workbook._id });
    if (!rec) throw httpError(404, 'Record not found.');
    const sheet = await Sheet.findById(rec.sheetId);
    const rowDoc = await SheetRow.findById(rec.sheetRowId);
    if (!sheet || !rowDoc) {
      await RecordModel.deleteOne({ _id: rec._id });
      return res.json({ ok: true });
    }

    const rowIndex = rowDoc.rowIndex;
    await SheetRow.deleteOne({ _id: rowDoc._id });

    const laterRows = await SheetRow.find({ sheetId: sheet._id, rowIndex: { $gt: rowIndex } }).sort({ rowIndex: 1 });
    for (const lr of laterRows) {
      lr.rowIndex -= 1;
      await lr.save();
    }

    const oldEnd = sheet.layout.dataEndRow;
    if (oldEnd !== null && oldEnd > (sheet.layout.dataStartRow ?? 0)) {
      const targetNames = new Set([sheet.name.toLowerCase(), sheet.hfSheetName.toLowerCase()]);
      const allRows = await SheetRow.find({ workbookId: req.workbook._id });
      const ops = [];
      for (const rDoc of allRows) {
        const isLocal = String(rDoc.sheetId) === String(sheet._id);
        let dirty = false;
        for (const cell of Object.values(rDoc.cells || {})) {
          if (!cell?.f) continue;
          const res2 = expandRangeEndRowInFormula(cell.f, {
            isTargetSheet: (sn) => targetNames.has(String(sn).toLowerCase()),
            isLocalTarget: isLocal,
            oldEndRow1: oldEnd + 1,
            newEndRow1: oldEnd,
          });
          if (res2.changed) {
            cell.f = res2.formula;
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

export default router;
