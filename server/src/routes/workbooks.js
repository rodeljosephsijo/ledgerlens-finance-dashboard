import { Router } from 'express';
import { z } from 'zod';
import { Workbook } from '../models/Workbook.js';
import { SourceFile } from '../models/SourceFile.js';
import { Sheet } from '../models/Sheet.js';
import { SheetRow } from '../models/SheetRow.js';
import { RecordModel } from '../models/Record.js';
import { Category } from '../models/Category.js';
import { ImportMapping } from '../models/ImportMapping.js';
import { Link } from '../models/Link.js';
import { FormulaIssue } from '../models/FormulaIssue.js';
import { ImportRun } from '../models/ImportRun.js';
import { DashboardLayout } from '../models/DashboardLayout.js';
import { requireAuth } from '../middleware/auth.js';
import { requireWorkbook } from '../middleware/workbookAccess.js';
import { asyncHandler } from '../middleware/errorHandler.js';
import { recalculateWorkspace } from '../services/calc/formulaEngine.js';
import { reconcileWorkbookTotals } from '../services/calc/reconciler.js';
import { syncAllRecordsInWorkbook } from '../services/calc/recordSync.js';

const router = Router();
router.use(requireAuth);

const createSchema = z.object({
  name: z.string().min(1).max(120),
  defaultCurrency: z.string().max(8).nullable().optional(),
});

const updateSchema = z.object({
  name: z.string().min(1).max(120).optional(),
  defaultCurrency: z.string().max(8).nullable().optional(),
});

router.get(
  '/',
  asyncHandler(async (req, res) => {
    const workbooks = await Workbook.find({ userId: req.user._id }).sort({ createdAt: 1 }).lean();
    const results = await Promise.all(
      workbooks.map(async (wb) => {
        const [sheetCount, recordCount, issueCount] = await Promise.all([
          Sheet.countDocuments({ workbookId: wb._id }),
          RecordModel.countDocuments({ workbookId: wb._id }),
          FormulaIssue.countDocuments({ workbookId: wb._id, severity: { $in: ['error', 'warning'] } }),
        ]);
        return {
          ...wb,
          id: String(wb._id),
          sheetCount,
          recordCount,
          issueCount,
        };
      })
    );
    return res.json({ workbooks: results });
  })
);

router.post(
  '/',
  asyncHandler(async (req, res) => {
    const parsed = createSchema.parse(req.body);
    const wb = await Workbook.create({
      userId: req.user._id,
      name: parsed.name.trim(),
      defaultCurrency: parsed.defaultCurrency || null,
    });
    return res.status(201).json({ workbook: { ...wb.toJSON(), id: String(wb._id) } });
  })
);

router.patch(
  '/:workbookId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = updateSchema.parse(req.body);
    if (parsed.name !== undefined) req.workbook.name = parsed.name.trim();
    if (parsed.defaultCurrency !== undefined) req.workbook.defaultCurrency = parsed.defaultCurrency || null;
    await req.workbook.save();
    return res.json({ workbook: { ...req.workbook.toJSON(), id: String(req.workbook._id) } });
  })
);

router.delete(
  '/:workbookId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const wid = req.workbook._id;
    await Promise.all([
      SourceFile.deleteMany({ workbookId: wid }),
      Sheet.deleteMany({ workbookId: wid }),
      SheetRow.deleteMany({ workbookId: wid }),
      RecordModel.deleteMany({ workbookId: wid }),
      Category.deleteMany({ workbookId: wid }),
      ImportMapping.deleteMany({ workbookId: wid }),
      Link.deleteMany({ workbookId: wid }),
      FormulaIssue.deleteMany({ workbookId: wid }),
      ImportRun.deleteMany({ workbookId: wid }),
      DashboardLayout.deleteMany({ workbookId: wid }),
      Workbook.deleteOne({ _id: wid }),
    ]);
    return res.json({ ok: true });
  })
);

router.get(
  '/:workbookId/diagnostics',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const wid = req.workbook._id;
    const [issues, links, mappings, files, runs, reconciliation] = await Promise.all([
      FormulaIssue.find({ workbookId: wid }).sort({ severity: 1, createdAt: -1 }).lean(),
      Link.find({ workbookId: wid }).sort({ status: -1, type: 1 }).lean(),
      ImportMapping.find({ workbookId: wid }).sort({ lastUsedAt: -1 }).lean(),
      SourceFile.find({ workbookId: wid }).sort({ createdAt: -1 }).lean(),
      ImportRun.find({ workbookId: wid }).sort({ createdAt: -1 }).limit(20).lean(),
      reconcileWorkbookTotals(wid),
    ]);

    return res.json({
      calcSummary: req.workbook.lastCalcSummary || {},
      issues,
      links,
      mappings,
      files,
      runs,
      totalsChecks: reconciliation.checks,
      totalsSummary: { passed: reconciliation.passed, failed: reconciliation.failed },
    });
  })
);

router.post(
  '/:workbookId/recalculate',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const wid = req.workbook._id;
    const calcSummary = await recalculateWorkspace(wid);
    await syncAllRecordsInWorkbook(wid);
    const reconciliation = await reconcileWorkbookTotals(wid);
    return res.json({
      calcSummary: {
        totalFormulaCells: calcSummary.totalFormulaCells,
        matchedCells: calcSummary.matchedCells,
        mismatchedCells: calcSummary.mismatchedCells,
        errorCells: calcSummary.errorCells,
        unsupportedFormulas: calcSummary.unsupportedFormulas,
        missingFiles: calcSummary.missingFiles,
        totalsChecksPassed: reconciliation.passed,
        totalsChecksFailed: reconciliation.failed,
      },
      totalsChecks: reconciliation.checks,
    });
  })
);

export default router;
