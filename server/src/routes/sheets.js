import { Router } from 'express';
import { z } from 'zod';
import { Sheet } from '../models/Sheet.js';
import { SheetRow } from '../models/SheetRow.js';
import { RecordModel } from '../models/Record.js';
import { Link } from '../models/Link.js';
import { FormulaIssue } from '../models/FormulaIssue.js';
import { requireAuth } from '../middleware/auth.js';
import { requireWorkbook } from '../middleware/workbookAccess.js';
import { asyncHandler, httpError } from '../middleware/errorHandler.js';
import {
  colIndexToLetter,
  colLetterToIndex,
  expandRangeEndRowInFormula,
} from '../utils/excelCoords.js';
import { sanitizeCellInput, normalizeHeader, safeKey } from '../utils/security.js';
import {
  allocateHfSheetName,
  applyValueToCell,
  cloneFormulaToRow,
  expandFormulasForAppendedRow,
} from '../services/calc/formulaEngine.js';
import { recalculateWithDependents } from '../services/calc/cascade.js';
import { syncRecordsForSheet } from '../services/calc/recordSync.js';
import { computeRowHash, computeDedupKey, saveImportMapping } from '../services/import/dedupService.js';

const router = Router();
router.use(requireAuth);

async function loadSheetOrFail(workbookId, sheetId) {
  const sheet = await Sheet.findOne({ _id: sheetId, workbookId });
  if (!sheet) throw httpError(404, 'Sheet not found.');
  return sheet;
}

const VALID_DATA_TYPES = ['string', 'number', 'currency', 'percentage', 'date', 'boolean', 'select', 'formula', 'link'];

router.get(
  '/:workbookId/sheets',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const sheets = await Sheet.find({ workbookId: req.workbook._id }).sort({ sheetIndex: 1, createdAt: 1 }).lean();
    return res.json({ sheets });
  })
);

// Create a brand new blank sheet / table from scratch (zero Excel import required!)
const createSheetSchema = z.object({
  name: z.string().min(1).max(60),
  mode: z.enum(['tabular', 'summary_kv']).default('tabular'),
  role: z.enum(['expenses', 'income', 'credit_cards', 'loans', 'custom']).default('custom'),
  subRole: z.string().default('other'),
  currencyHint: z.string().max(8).nullable().optional(),
  fields: z
    .array(
      z.object({
        label: z.string().min(1).max(60),
        dataType: z.enum(VALID_DATA_TYPES).default('string'),
        canonicalField: z.string().nullable().optional(),
        options: z.array(z.string()).optional(),
        formulaTemplate: z.string().nullable().optional(),
      })
    )
    .optional(),
  initialRows: z.number().int().min(0).max(50).default(5),
});

router.post(
  '/:workbookId/sheets',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = createSheetSchema.parse(req.body);
    const existing = await Sheet.find({ workbookId: req.workbook._id }).select('hfSheetName name').lean();
    const used = new Set(existing.map((s) => s.hfSheetName.toLowerCase()));
    const hfSheetName = allocateHfSheetName(parsed.name.trim(), used);

    const fields =
      parsed.fields && parsed.fields.length > 0
        ? parsed.fields
        : parsed.mode === 'summary_kv'
          ? [
              { label: 'Metric', dataType: 'string' },
              { label: 'Value', dataType: 'currency' },
              { label: 'Notes', dataType: 'string' },
            ]
          : [
              { label: 'Date', dataType: 'date', canonicalField: 'date' },
              { label: 'Description', dataType: 'string', canonicalField: 'description' },
              { label: 'Category', dataType: 'string', canonicalField: 'category' },
              { label: 'Amount', dataType: 'currency', canonicalField: 'amount' },
              { label: 'Notes', dataType: 'string' },
            ];

    // Screen field names against sensitive secrets
    for (const f of fields) {
      const sec = sanitizeCellInput({ value: '', formula: null, header: f.label });
      if (sec.columnBlocked) throw httpError(400, sec.message);
    }

    const columns = fields.map((f, idx) => {
      const colLetter = colIndexToLetter(idx);
      return {
        colIndex: idx,
        colLetter,
        header: f.label.trim(),
        normalizedHeader: normalizeHeader(f.label),
        dataType: f.dataType || 'string',
        canonicalField: f.canonicalField || null,
        keep: true,
        currency: f.dataType === 'currency' ? (parsed.currencyHint || req.workbook.defaultCurrency || null) : null,
        hasFormulas: f.dataType === 'formula' || Boolean(f.formulaTemplate),
        formulaTemplate: f.formulaTemplate || null,
        options: Array.isArray(f.options) ? f.options.filter(Boolean) : [],
        numberFormat: f.dataType === 'date' ? 'yyyy-mm-dd' : f.dataType === 'percentage' ? '0.0%' : '',
        isKeyCandidate: idx === 0 && /id|ref|code/i.test(f.label),
        isRedacted: false,
        isUserAdded: true,
      };
    });

    const isTabular = parsed.mode === 'tabular';
    const dataCount = parsed.initialRows;
    const sheetDoc = await Sheet.create({
      workbookId: req.workbook._id,
      sourceFileId: null,
      sourceFileName: 'Created in LedgerLens',
      name: parsed.name.trim(),
      hfSheetName,
      sheetIndex: existing.length,
      mode: parsed.mode,
      layout: {
        headerRowIndex: isTabular ? 0 : null,
        dataStartRow: isTabular ? 1 : null,
        dataEndRow: isTabular ? Math.max(0, dataCount) : null,
        totalsRowIndices: [],
        blankRowIndices: [],
        maxColIndex: Math.max(0, columns.length - 1),
        maxRowIndex: isTabular ? dataCount : Math.max(0, dataCount),
      },
      mapping: {
        role: parsed.role,
        subRole: parsed.subRole,
        columns,
        signConvention: parsed.role === 'expenses' ? 'positive_is_outflow' : 'auto',
        dedupKeyColumns: [],
        conflictMode: 'skip',
      },
      currencyHint: parsed.currencyHint || req.workbook.defaultCurrency || null,
      stats: {
        rowCount: isTabular ? 1 + dataCount : dataCount,
        dataRowCount: isTabular ? dataCount : 0,
        formulaCount: 0,
        totalsRowCount: 0,
      },
    });

    const rowDocs = [];
    if (isTabular) {
      const headerCells = {};
      for (const col of columns) {
        headerCells[col.colLetter] = {
          colIndex: col.colIndex,
          colLetter: col.colLetter,
          v: col.header,
          displayV: col.header,
          origV: col.header,
          t: 's',
          f: null,
          z: '',
        };
      }
      rowDocs.push({
        workbookId: req.workbook._id,
        sheetId: sheetDoc._id,
        rowIndex: 0,
        kind: 'header',
        cells: headerCells,
      });

      for (let r = 1; r <= dataCount; r += 1) {
        const cells = {};
        for (const col of columns) {
          if (col.formulaTemplate) {
            cells[col.colLetter] = {
              colIndex: col.colIndex,
              colLetter: col.colLetter,
              v: null,
              displayV: null,
              origV: null,
              f: cloneFormulaToRow(col.formulaTemplate, 2, r + 1),
              t: 'n',
              z: col.numberFormat || '',
              hfStatus: 'pending',
            };
          }
        }
        rowDocs.push({
          workbookId: req.workbook._id,
          sheetId: sheetDoc._id,
          rowIndex: r,
          kind: 'data',
          cells,
        });
      }
    } else {
      for (let r = 0; r < dataCount; r += 1) {
        rowDocs.push({
          workbookId: req.workbook._id,
          sheetId: sheetDoc._id,
          rowIndex: r,
          kind: 'summary',
          cells: {},
        });
      }
    }

    if (rowDocs.length > 0) await SheetRow.insertMany(rowDocs);
    await recalculateWithDependents(req.workbook._id);

    return res.status(201).json({ sheet: await Sheet.findById(sheetDoc._id).lean() });
  })
);

// Rename sheet
router.patch(
  '/:workbookId/sheets/:sheetId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const schema = z.object({ name: z.string().min(1).max(60) });
    const parsed = schema.parse(req.body);
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    sheet.name = parsed.name.trim();
    await sheet.save();
    await RecordModel.updateMany({ sheetId: sheet._id }, { $set: { sheetName: sheet.name } });
    return res.json({ sheet });
  })
);

// Duplicate sheet
router.post(
  '/:workbookId/sheets/:sheetId/duplicate',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const source = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const existing = await Sheet.find({ workbookId: req.workbook._id }).select('hfSheetName').lean();
    const used = new Set(existing.map((s) => s.hfSheetName.toLowerCase()));
    const copyName = `${source.name} Copy`;
    const hfSheetName = allocateHfSheetName(copyName, used);

    const obj = source.toObject();
    delete obj._id;
    delete obj.createdAt;
    delete obj.updatedAt;
    obj.name = copyName;
    obj.hfSheetName = hfSheetName;
    obj.sheetIndex = existing.length;

    const newSheet = await Sheet.create(obj);
    const srcRows = await SheetRow.find({ sheetId: source._id }).lean();
    if (srcRows.length > 0) {
      await SheetRow.insertMany(
        srcRows.map((r) => {
          const copy = { ...r, sheetId: newSheet._id };
          delete copy._id;
          delete copy.createdAt;
          delete copy.updatedAt;
          return copy;
        })
      );
    }
    await syncRecordsForSheet(newSheet);
    await recalculateWithDependents(req.workbook._id);
    return res.status(201).json({ sheet: newSheet });
  })
);

// Delete sheet
router.delete(
  '/:workbookId/sheets/:sheetId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    await Promise.all([
      SheetRow.deleteMany({ sheetId: sheet._id }),
      RecordModel.deleteMany({ sheetId: sheet._id }),
      Link.deleteMany({ $or: [{ fromSheetId: sheet._id }, { toSheetId: sheet._id }] }),
      FormulaIssue.deleteMany({ sheetId: sheet._id }),
      Sheet.deleteOne({ _id: sheet._id }),
    ]);
    await recalculateWithDependents(req.workbook._id);
    return res.json({ ok: true });
  })
);

// Paginated sheet fetch (super fast even on 1,500+ row sheets!)
router.get(
  '/:workbookId/sheets/:sheetId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const limitParam = req.query.limit ? String(req.query.limit) : 'all';
    const pageNum = Math.max(1, Number(req.query.page) || 1);
    const q = req.query.q ? String(req.query.q).trim().toLowerCase() : '';

    const [outgoingLinks, incomingLinks, issues, totalRowCount] = await Promise.all([
      Link.find({ fromSheetId: sheet._id }).lean(),
      Link.find({ toSheetId: sheet._id }).lean(),
      FormulaIssue.find({ sheetId: sheet._id }).lean(),
      SheetRow.countDocuments({ sheetId: sheet._id }),
    ]);

    let rows;
    let totalDataRows = sheet.stats?.dataRowCount || 0;
    let page = 1;
    let totalPages = 1;
    let pageSize = totalRowCount;

    const shouldPaginate = limitParam !== 'all' || (sheet.mode === 'tabular' && totalRowCount > 300 && !q);

    if (shouldPaginate) {
      pageSize = Math.min(500, Math.max(20, limitParam === 'all' ? 100 : Number(limitParam) || 100));
      page = pageNum;
      const fixedRows = await SheetRow.find({
        sheetId: sheet._id,
        kind: { $in: ['banner', 'header', 'totals'] },
      })
        .sort({ rowIndex: 1 })
        .lean();

      if (q) {
        const allData = await SheetRow.find({ sheetId: sheet._id, kind: 'data' }).sort({ rowIndex: 1 }).lean();
        const filtered = allData.filter((r) =>
          Object.values(r.cells || {}).some((c) => String(c?.displayV ?? c?.v ?? '').toLowerCase().includes(q))
        );
        totalDataRows = filtered.length;
        totalPages = Math.max(1, Math.ceil(totalDataRows / pageSize));
        page = Math.min(page, totalPages);
        const slice = filtered.slice((page - 1) * pageSize, page * pageSize);
        rows = [...fixedRows, ...slice].sort((a, b) => a.rowIndex - b.rowIndex);
      } else {
        totalDataRows = await SheetRow.countDocuments({ sheetId: sheet._id, kind: 'data' });
        totalPages = Math.max(1, Math.ceil(totalDataRows / pageSize));
        page = Math.min(page, totalPages);
        const dataSlice = await SheetRow.find({ sheetId: sheet._id, kind: 'data' })
          .sort({ rowIndex: 1 })
          .skip((page - 1) * pageSize)
          .limit(pageSize)
          .lean();
        rows = [...fixedRows, ...dataSlice].sort((a, b) => a.rowIndex - b.rowIndex);
      }
    } else {
      rows = await SheetRow.find({ sheetId: sheet._id }).sort({ rowIndex: 1 }).lean();
      if (q && sheet.mode === 'tabular') {
        rows = rows.filter(
          (r) =>
            r.kind !== 'data' ||
            Object.values(r.cells || {}).some((c) => String(c?.displayV ?? c?.v ?? '').toLowerCase().includes(q))
        );
      }
      totalDataRows = rows.filter((r) => r.kind === 'data').length;
    }

    return res.json({
      sheet,
      rows,
      outgoingLinks,
      incomingLinks,
      issues,
      pagination: {
        page,
        pageSize,
        totalPages,
        totalDataRows,
        totalRowCount,
        paginated: shouldPaginate,
      },
    });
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

    const prevCell = rowDoc.cells?.[colLetter] || null;
    const existingCell = prevCell || {
      colIndex: colLetterToIndex(colLetter),
      colLetter,
      z: colMeta?.numberFormat || '',
    };
    const sanitizedInput = security.redacted ? security.value : parsed.value;
    const updatedCell = applyValueToCell(existingCell, sanitizedInput, colMeta);
    updatedCell.colIndex = colLetterToIndex(colLetter);
    updatedCell.colLetter = colLetter;
    if (prevCell?.style) updatedCell.style = prevCell.style;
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

    if (parsed.rowIndex > (sheet.layout.maxRowIndex ?? 0) || colLetterToIndex(colLetter) > (sheet.layout.maxColIndex ?? 0)) {
      sheet.layout.maxRowIndex = Math.max(sheet.layout.maxRowIndex ?? 0, parsed.rowIndex);
      sheet.layout.maxColIndex = Math.max(sheet.layout.maxColIndex ?? 0, colLetterToIndex(colLetter));
      if (rowDoc.kind === 'data' && parsed.rowIndex > (sheet.layout.dataEndRow ?? -1)) {
        sheet.layout.dataEndRow = parsed.rowIndex;
      }
      await sheet.save();
    }

    const result = await recalculateWithDependents(req.workbook._id);

    return res.json({
      updatedRow: await SheetRow.findById(rowDoc._id).lean(),
      calcSummary: result.calcSummary,
      cascadedWorkbookCount: result.cascadedWorkbookIds.length,
      redactionNotice: security.redacted ? security.message : null,
    });
  })
);

// Batch cell edits (paste from Excel / undo / redo / multi-cell fills in ONE recalc pass!)
const batchEditSchema = z.object({
  edits: z.array(cellEditSchema).min(1).max(1000),
});

router.patch(
  '/:workbookId/sheets/:sheetId/cells/batch',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = batchEditSchema.parse(req.body);
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const colMap = new Map((sheet.mapping?.columns || []).map((c) => [c.colLetter, c]));

    const touchedRows = new Map();
    const notices = [];
    let maxR = sheet.layout.maxRowIndex ?? 0;
    let maxC = sheet.layout.maxColIndex ?? 0;

    for (const edit of parsed.edits) {
      const colLetter = edit.colLetter.toUpperCase();
      const colMeta = colMap.get(colLetter);
      const sec = sanitizeCellInput({
        value: edit.value,
        formula: typeof edit.value === 'string' && edit.value.trim().startsWith('=') ? edit.value.trim() : null,
        header: colMeta?.header || '',
      });
      if (sec.columnBlocked && edit.value !== null && edit.value !== '') {
        notices.push(sec.message);
        continue;
      }
      if (sec.redacted) notices.push(sec.message);

      let rowDoc = touchedRows.get(edit.rowIndex);
      if (!rowDoc) {
        rowDoc = await SheetRow.findOne({ sheetId: sheet._id, rowIndex: edit.rowIndex });
        if (!rowDoc) {
          rowDoc = new SheetRow({
            workbookId: req.workbook._id,
            sheetId: sheet._id,
            rowIndex: edit.rowIndex,
            kind: sheet.mode === 'tabular' && edit.rowIndex > (sheet.layout.headerRowIndex ?? -1) ? 'data' : 'summary',
            cells: {},
          });
        }
        touchedRows.set(edit.rowIndex, rowDoc);
      }

      const prevCell = rowDoc.cells?.[colLetter] || {
        colIndex: colLetterToIndex(colLetter),
        colLetter,
        z: colMeta?.numberFormat || '',
      };
      const nextCell = applyValueToCell(prevCell, sec.redacted ? sec.value : edit.value, colMeta);
      nextCell.colIndex = colLetterToIndex(colLetter);
      nextCell.colLetter = colLetter;
      if (prevCell.style) nextCell.style = prevCell.style;
      if (sec.redacted) {
        nextCell.redacted = true;
        nextCell.redactionReason = sec.reason;
      }
      rowDoc.cells = { ...(rowDoc.cells || {}), [colLetter]: nextCell };

      if (edit.rowIndex > maxR) maxR = edit.rowIndex;
      if (colLetterToIndex(colLetter) > maxC) maxC = colLetterToIndex(colLetter);
    }

    for (const rowDoc of touchedRows.values()) {
      rowDoc.rowHash = computeRowHash(rowDoc.cells);
      if (rowDoc.kind === 'data') {
        rowDoc.dedupKey = computeDedupKey(rowDoc.cells, sheet.mapping?.dedupKeyColumns || [], 0);
      }
      rowDoc.markModified('cells');
      await rowDoc.save();
    }

    sheet.layout.maxRowIndex = maxR;
    sheet.layout.maxColIndex = maxC;
    if (sheet.mode === 'tabular' && maxR > (sheet.layout.dataEndRow ?? -1)) {
      sheet.layout.dataEndRow = maxR;
    }
    await sheet.save();

    const result = await recalculateWithDependents(req.workbook._id);
    return res.json({
      updatedCount: parsed.edits.length,
      notices,
      calcSummary: result.calcSummary,
      cascadedWorkbookCount: result.cascadedWorkbookIds.length,
    });
  })
);

// Cell styling (bold, background highlight, text color, alignment, number format)
const styleSchema = z.object({
  rowIndex: z.number().int().min(0),
  colLetter: z.string().regex(/^[A-Z]{1,3}$/i),
  style: z.object({
    bold: z.boolean().optional(),
    bg: z.string().max(24).nullable().optional(),
    color: z.string().max(24).nullable().optional(),
    align: z.enum(['left', 'center', 'right']).optional(),
  }),
});

router.patch(
  '/:workbookId/sheets/:sheetId/cells/style',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = styleSchema.parse(req.body);
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const colLetter = parsed.colLetter.toUpperCase();
    let rowDoc = await SheetRow.findOne({ sheetId: sheet._id, rowIndex: parsed.rowIndex });
    if (!rowDoc) {
      rowDoc = new SheetRow({
        workbookId: req.workbook._id,
        sheetId: sheet._id,
        rowIndex: parsed.rowIndex,
        kind: sheet.mode === 'tabular' ? 'data' : 'summary',
        cells: {},
      });
    }
    const existing = rowDoc.cells?.[colLetter] || {
      colIndex: colLetterToIndex(colLetter),
      colLetter,
      v: null,
      displayV: null,
      t: 'z',
    };
    existing.style = { ...(existing.style || {}), ...parsed.style };
    rowDoc.cells = { ...(rowDoc.cells || {}), [colLetter]: existing };
    rowDoc.markModified('cells');
    await rowDoc.save();
    return res.json({ ok: true, style: existing.style });
  })
);

// Add row (supports appending OR inserting at any rowIndex!)
const addRowSchema = z.object({
  values: z.record(z.any()).optional(),
  insertAtRowIndex: z.number().int().min(0).optional(),
});

router.post(
  '/:workbookId/sheets/:sheetId/rows',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = addRowSchema.parse(req.body || {});
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const rows = await SheetRow.find({ sheetId: sheet._id }).sort({ rowIndex: 1 });

    const dataRows = rows.filter((r) => r.kind === 'data');
    const totalsRows = rows.filter((r) => r.kind === 'totals');
    const oldEndDataRow0 =
      dataRows.length > 0 ? dataRows[dataRows.length - 1].rowIndex : (sheet.layout?.headerRowIndex ?? 0);

    const minInsert = sheet.mode === 'tabular' ? (sheet.layout.headerRowIndex ?? 0) + 1 : 0;
    const insertAt =
      parsed.insertAtRowIndex !== undefined
        ? Math.max(minInsert, parsed.insertAtRowIndex)
        : oldEndDataRow0 + 1;

    const prevDataRow =
      [...dataRows].reverse().find((r) => r.rowIndex < insertAt) ||
      (dataRows.length > 0 ? dataRows[dataRows.length - 1] : null);

    // Shift every row at >= insertAt down by 1!
    const rowsToShift = rows.filter((r) => r.rowIndex >= insertAt).sort((a, b) => b.rowIndex - a.rowIndex);
    for (const sr of rowsToShift) {
      sr.rowIndex += 1;
      await sr.save();
    }

    const colByLetter = new Map((sheet.mapping?.columns || []).map((c) => [c.colLetter, c]));
    const newCells = {};
    const notices = [];

    // Clone formulas from column template or adjacent data row.
    for (const col of sheet.mapping?.columns || []) {
      const pCell = prevDataRow?.cells?.[col.colLetter];
      const template = col.formulaTemplate || pCell?.f;
      if (template) {
        const refRow1 = col.formulaTemplate ? 2 : prevDataRow.rowIndex + 1;
        newCells[col.colLetter] = {
          colIndex: col.colIndex,
          colLetter: col.colLetter,
          v: null,
          displayV: null,
          origV: null,
          f: cloneFormulaToRow(template, refRow1, insertAt + 1),
          origF: null,
          t: 'n',
          z: col.numberFormat || pCell?.z || '',
          hfStatus: 'pending',
          errorCode: null,
          redacted: false,
        };
      }
    }

    const allCols = [...(sheet.mapping?.columns || [])];
    for (const [k, rawVal] of Object.entries(parsed.values || {})) {
      if (rawVal === undefined) continue;
      const colMeta =
        colByLetter.get(k.toUpperCase()) ||
        allCols.find((c) => c.canonicalField === k) ||
        allCols.find((c) => c.header === k) ||
        allCols.find((c) => c.normalizedHeader === normalizeHeader(k));
      if (!colMeta) continue;
      if (newCells[colMeta.colLetter]?.f && (rawVal === '' || rawVal === null)) continue;

      const sec = sanitizeCellInput({ value: rawVal, formula: null, header: colMeta.header });
      if (sec.columnBlocked && rawVal !== null && rawVal !== '') throw httpError(400, sec.message);
      if (sec.redacted) notices.push(sec.message);

      const built = applyValueToCell(
        { colIndex: colMeta.colIndex, colLetter: colMeta.colLetter, z: colMeta.numberFormat || '' },
        sec.redacted ? sec.value : rawVal,
        colMeta
      );
      if (sec.redacted) {
        built.redacted = true;
        built.redactionReason = sec.reason;
      }
      newCells[colMeta.colLetter] = built;
    }

    const rowDoc = await SheetRow.create({
      workbookId: req.workbook._id,
      sheetId: sheet._id,
      rowIndex: insertAt,
      kind: sheet.mode === 'tabular' ? 'data' : 'summary',
      dedupKey: computeDedupKey(newCells, sheet.mapping?.dedupKeyColumns || [], 0),
      rowHash: computeRowHash(newCells),
      cells: newCells,
    });

    if (sheet.mode === 'tabular') {
      await expandFormulasForAppendedRow(req.workbook._id, sheet, oldEndDataRow0, oldEndDataRow0 + 1);
      sheet.layout.dataEndRow = Math.max(oldEndDataRow0 + 1, insertAt);
    }
    if (totalsRows.length > 0) {
      sheet.layout.totalsRowIndices = totalsRows.map((tr) => tr.rowIndex);
    }
    sheet.layout.maxRowIndex = Math.max(sheet.layout.maxRowIndex || 0, insertAt, oldEndDataRow0 + 1, ...(sheet.layout.totalsRowIndices || []));
    sheet.stats.dataRowCount = dataRows.length + (sheet.mode === 'tabular' ? 1 : 0);
    sheet.stats.rowCount = rows.length + 1;
    await sheet.save();

    const result = await recalculateWithDependents(req.workbook._id);
    return res.status(201).json({
      row: await SheetRow.findById(rowDoc._id).lean(),
      redactionNotices: notices,
      calcSummary: result.calcSummary,
    });
  })
);

// Duplicate row
router.post(
  '/:workbookId/sheets/:sheetId/rows/:rowIndex/duplicate',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const rowIndex = Number(req.params.rowIndex);
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const srcRow = await SheetRow.findOne({ sheetId: sheet._id, rowIndex }).lean();
    if (!srcRow) throw httpError(404, 'Row not found.');

    const insertAt = rowIndex + 1;
    const rowsAfter = await SheetRow.find({ sheetId: sheet._id, rowIndex: { $gte: insertAt } }).sort({ rowIndex: -1 });
    for (const r of rowsAfter) {
      r.rowIndex += 1;
      await r.save();
    }

    const clonedCells = {};
    for (const [colLetter, cell] of Object.entries(srcRow.cells || {})) {
      clonedCells[colLetter] = {
        ...cell,
        f: cell?.f ? cloneFormulaToRow(cell.f, rowIndex + 1, insertAt + 1) : null,
      };
    }

    const oldEnd = sheet.layout.dataEndRow ?? rowIndex;
    const dupDoc = await SheetRow.create({
      workbookId: req.workbook._id,
      sheetId: sheet._id,
      rowIndex: insertAt,
      kind: srcRow.kind,
      dedupKey: computeDedupKey(clonedCells, [], 0),
      rowHash: computeRowHash(clonedCells),
      cells: clonedCells,
    });

    if (sheet.mode === 'tabular') {
      await expandFormulasForAppendedRow(req.workbook._id, sheet, oldEnd, oldEnd + 1);
      sheet.layout.dataEndRow = oldEnd + 1;
    }
    const remaining = await SheetRow.find({ sheetId: sheet._id }).select('rowIndex kind').lean();
    sheet.layout.totalsRowIndices = remaining.filter((r) => r.kind === 'totals').map((r) => r.rowIndex);
    sheet.layout.maxRowIndex = remaining.reduce((m, r) => Math.max(m, r.rowIndex), 0);
    sheet.stats.dataRowCount = remaining.filter((r) => r.kind === 'data').length;
    sheet.stats.rowCount = remaining.length;
    await sheet.save();

    const result = await recalculateWithDependents(req.workbook._id);
    return res.status(201).json({ row: dupDoc, calcSummary: result.calcSummary });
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

    const laterRows = await SheetRow.find({ sheetId: sheet._id, rowIndex: { $gt: rowIndex } }).sort({ rowIndex: 1 });
    for (const lr of laterRows) {
      lr.rowIndex -= 1;
      await lr.save();
    }

    const oldEnd = sheet.layout.dataEndRow;
    if (targetRow.kind === 'data' && oldEnd !== null && oldEnd > (sheet.layout.dataStartRow ?? 0)) {
      const targetNames = new Set([sheet.name.toLowerCase(), sheet.hfSheetName.toLowerCase()]);
      const allRows = await SheetRow.find({ workbookId: req.workbook._id }).lean();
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
      if (ops.length > 0) await SheetRow.bulkWrite(ops, { ordered: false });
      sheet.layout.dataEndRow = oldEnd - 1;
    }

    const remaining = await SheetRow.find({ sheetId: sheet._id }).select('rowIndex kind').lean();
    sheet.layout.totalsRowIndices = remaining.filter((r) => r.kind === 'totals').map((r) => r.rowIndex);
    sheet.layout.maxRowIndex = remaining.reduce((m, r) => Math.max(m, r.rowIndex), sheet.layout.headerRowIndex ?? 0);
    sheet.stats.dataRowCount = remaining.filter((r) => r.kind === 'data').length;
    sheet.stats.rowCount = remaining.length;
    await sheet.save();

    await recalculateWithDependents(req.workbook._id);
    return res.json({ ok: true });
  })
);

// Add custom field (supports dropdown options + auto-formula templates!)
const addFieldSchema = z.object({
  label: z.string().min(1).max(60),
  dataType: z.enum(VALID_DATA_TYPES).default('string'),
  options: z.array(z.string()).optional(),
  formulaTemplate: z.string().nullable().optional(),
  applyFormulaToRows: z.boolean().default(true),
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
    if (sec.columnBlocked) throw httpError(400, sec.message);

    const nextColIndex = (sheet.layout.maxColIndex ?? -1) + 1;
    const colLetter = colIndexToLetter(nextColIndex);
    const norm = normalizeHeader(parsed.label);
    const key = safeKey(norm.replace(/\s+/g, '_'));

    if ((sheet.mapping.columns || []).some((c) => c.normalizedHeader === norm)) {
      throw httpError(409, `A field named "${parsed.label}" already exists on this sheet.`);
    }

    const cleanFormula = parsed.formulaTemplate?.trim()
      ? parsed.formulaTemplate.trim().startsWith('=')
        ? parsed.formulaTemplate.trim()
        : `=${parsed.formulaTemplate.trim()}`
      : null;

    sheet.mapping.columns.push({
      colIndex: nextColIndex,
      colLetter,
      header: parsed.label.trim(),
      normalizedHeader: norm,
      dataType: parsed.dataType,
      canonicalField: null,
      keep: true,
      currency: parsed.dataType === 'currency' ? sheet.currencyHint : null,
      hasFormulas: parsed.dataType === 'formula' || Boolean(cleanFormula),
      formulaTemplate: cleanFormula,
      options: Array.isArray(parsed.options) ? parsed.options.map((o) => o.trim()).filter(Boolean) : [],
      numberFormat: parsed.dataType === 'date' ? 'yyyy-mm-dd' : parsed.dataType === 'percentage' ? '0.0%' : '',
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

    // Write column header cell.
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

    // If a formula template was provided, populate every data row automatically!
    if (cleanFormula && parsed.applyFormulaToRows) {
      const dataRows = await SheetRow.find({ sheetId: sheet._id, kind: 'data' }).sort({ rowIndex: 1 }).lean();
      if (dataRows.length > 0) {
        const ops = dataRows.map((dr) => {
          const nextCells = {
            ...(dr.cells || {}),
            [colLetter]: {
              colIndex: nextColIndex,
              colLetter,
              v: null,
              displayV: null,
              origV: null,
              f: cloneFormulaToRow(cleanFormula, (hr ?? 0) + 2, dr.rowIndex + 1),
              t: 'n',
              z: '',
              hfStatus: 'pending',
            },
          };
          return { updateOne: { filter: { _id: dr._id }, update: { $set: { cells: nextCells } } } };
        });
        await SheetRow.bulkWrite(ops, { ordered: false });
      }
    }

    await recalculateWithDependents(req.workbook._id);
    return res.status(201).json({ sheet: await Sheet.findById(sheet._id).lean() });
  })
);

// Edit / rename / change type / options / auto-formula on an existing column (field)!
const editFieldSchema = z.object({
  header: z.string().min(1).max(60).optional(),
  dataType: z.enum(VALID_DATA_TYPES).optional(),
  options: z.array(z.string()).optional(),
  formulaTemplate: z.string().nullable().optional(),
  applyFormulaToRows: z.boolean().optional(),
  canonicalField: z.string().nullable().optional(),
  width: z.number().int().min(60).max(500).nullable().optional(),
});

router.patch(
  '/:workbookId/sheets/:sheetId/fields/:colLetter',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = editFieldSchema.parse(req.body);
    const colLetter = req.params.colLetter.toUpperCase();
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    const colIdx = (sheet.mapping?.columns || []).findIndex((c) => c.colLetter === colLetter);
    if (colIdx < 0) throw httpError(404, 'Column/field not found.');

    const col = sheet.mapping.columns[colIdx];
    if (parsed.header !== undefined) {
      const sec = sanitizeCellInput({ value: '', formula: null, header: parsed.header });
      if (sec.columnBlocked) throw httpError(400, sec.message);
      col.header = parsed.header.trim();
      col.normalizedHeader = normalizeHeader(parsed.header);
      // Update header cell text
      const hr = sheet.layout.headerRowIndex;
      if (hr !== null && hr !== undefined) {
        const headerRow = await SheetRow.findOne({ sheetId: sheet._id, rowIndex: hr });
        if (headerRow) {
          headerRow.cells = {
            ...(headerRow.cells || {}),
            [colLetter]: {
              ...(headerRow.cells?.[colLetter] || { colIndex: col.colIndex, colLetter }),
              v: col.header,
              displayV: col.header,
              origV: col.header,
              t: 's',
              f: null,
            },
          };
          headerRow.markModified('cells');
          await headerRow.save();
        }
      }
      const ef = (sheet.extraFields || []).find((f) => f.colLetter === colLetter);
      if (ef) ef.label = col.header;
    }

    if (parsed.dataType !== undefined) {
      col.dataType = parsed.dataType;
      if (parsed.dataType === 'formula') col.hasFormulas = true;
    }
    if (parsed.options !== undefined) {
      col.options = parsed.options.map((o) => o.trim()).filter(Boolean);
    }
    if (parsed.canonicalField !== undefined && !col.isRedacted) {
      col.canonicalField = parsed.canonicalField || null;
    }
    if (parsed.width !== undefined) {
      col.width = parsed.width;
    }
    if (parsed.formulaTemplate !== undefined) {
      const cleanFormula = parsed.formulaTemplate?.trim()
        ? parsed.formulaTemplate.trim().startsWith('=')
          ? parsed.formulaTemplate.trim()
          : `=${parsed.formulaTemplate.trim()}`
        : null;
      col.formulaTemplate = cleanFormula;
      col.hasFormulas = Boolean(cleanFormula);

      if (cleanFormula && parsed.applyFormulaToRows) {
        const hr = sheet.layout.headerRowIndex ?? 0;
        const dataRows = await SheetRow.find({ sheetId: sheet._id, kind: 'data' }).sort({ rowIndex: 1 }).lean();
        if (dataRows.length > 0) {
          const ops = dataRows.map((dr) => {
            const nextCells = {
              ...(dr.cells || {}),
              [colLetter]: {
                colIndex: col.colIndex,
                colLetter,
                v: null,
                displayV: null,
                origV: null,
                f: cloneFormulaToRow(cleanFormula, hr + 2, dr.rowIndex + 1),
                t: 'n',
                z: col.numberFormat || '',
                hfStatus: 'pending',
              },
            };
            return { updateOne: { filter: { _id: dr._id }, update: { $set: { cells: nextCells } } } };
          });
          await SheetRow.bulkWrite(ops, { ordered: false });
        }
      }
    }

    sheet.markModified('mapping');
    sheet.markModified('extraFields');
    await sheet.save();
    await recalculateWithDependents(req.workbook._id);
    return res.json({ sheet: await Sheet.findById(sheet._id).lean() });
  })
);

// Delete column/field cleanly
router.delete(
  '/:workbookId/sheets/:sheetId/fields/:colLetter',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const colLetter = req.params.colLetter.toUpperCase();
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    sheet.mapping.columns = (sheet.mapping.columns || []).filter((c) => c.colLetter !== colLetter);
    sheet.extraFields = (sheet.extraFields || []).filter((f) => f.colLetter !== colLetter);
    sheet.markModified('mapping');
    sheet.markModified('extraFields');
    await sheet.save();

    await SheetRow.updateMany({ sheetId: sheet._id }, { $unset: { [`cells.${colLetter}`]: '' } });
    await recalculateWithDependents(req.workbook._id);
    return res.json({ sheet: await Sheet.findById(sheet._id).lean() });
  })
);

// Add or update a live Excel Totals / Summary Row at the bottom of a tabular sheet!
const totalsRowSchema = z.object({
  aggregations: z.record(z.enum(['SUM', 'AVERAGE', 'COUNT', 'MIN', 'MAX', 'NONE'])),
  label: z.string().default('TOTAL'),
});

router.post(
  '/:workbookId/sheets/:sheetId/totals-row',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = totalsRowSchema.parse(req.body);
    const sheet = await loadSheetOrFail(req.workbook._id, req.params.sheetId);
    if (sheet.mode !== 'tabular') throw httpError(400, 'Totals row is only supported on tabular sheets.');

    const rows = await SheetRow.find({ sheetId: sheet._id }).sort({ rowIndex: 1 });
    const dataRows = rows.filter((r) => r.kind === 'data');
    if (dataRows.length === 0) throw httpError(400, 'Add at least one data row first.');
    const startR1 = dataRows[0].rowIndex + 1;
    const endR1 = dataRows[dataRows.length - 1].rowIndex + 1;

    let totalsRow = rows.find((r) => r.kind === 'totals');
    const targetRowIdx = totalsRow ? totalsRow.rowIndex : dataRows[dataRows.length - 1].rowIndex + 1;

    const firstCol = sheet.mapping.columns[0]?.colLetter || 'A';
    const cells = {
      [firstCol]: {
        colIndex: colLetterToIndex(firstCol),
        colLetter: firstCol,
        v: parsed.label,
        displayV: parsed.label,
        origV: parsed.label,
        t: 's',
        f: null,
        style: { bold: true },
      },
    };

    for (const [colLetterRaw, fn] of Object.entries(parsed.aggregations)) {
      if (!fn || fn === 'NONE') continue;
      const cl = colLetterRaw.toUpperCase();
      cells[cl] = {
        colIndex: colLetterToIndex(cl),
        colLetter: cl,
        v: null,
        displayV: null,
        origV: null,
        f: `=${fn}(${cl}${startR1}:${cl}${endR1})`,
        t: 'n',
        hfStatus: 'pending',
        style: { bold: true },
      };
    }

    if (totalsRow) {
      totalsRow.cells = cells;
      totalsRow.markModified('cells');
      await totalsRow.save();
    } else {
      totalsRow = await SheetRow.create({
        workbookId: req.workbook._id,
        sheetId: sheet._id,
        rowIndex: targetRowIdx,
        kind: 'totals',
        cells,
      });
      sheet.layout.totalsRowIndices = [targetRowIdx];
      sheet.layout.maxRowIndex = Math.max(sheet.layout.maxRowIndex || 0, targetRowIdx);
      sheet.stats.totalsRowCount = 1;
      sheet.stats.rowCount = rows.length + 1;
      await sheet.save();
    }

    const result = await recalculateWithDependents(req.workbook._id);
    return res.json({ totalsRow, calcSummary: result.calcSummary });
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
