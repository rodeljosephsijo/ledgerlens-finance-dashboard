import { Router } from 'express';
import path from 'node:path';
import multer from 'multer';
import { config } from '../config.js';
import { requireAuth } from '../middleware/auth.js';
import { requireWorkbook } from '../middleware/workbookAccess.js';
import { asyncHandler, httpError } from '../middleware/errorHandler.js';
import { previewImportBatch, commitImportBatch } from '../services/import/pipeline.js';
import { ImportMapping } from '../models/ImportMapping.js';
import { ImportRun } from '../models/ImportRun.js';

const router = Router();
router.use(requireAuth);

const ALLOWED_EXT = new Set(['.xlsx', '.xls', '.csv', '.tsv']);

const upload = multer({
  storage: multer.memoryStorage(), // Strictly in-memory: unredacted uploads never touch disk.
  limits: {
    fileSize: config.maxUploadBytes,
    files: config.maxUploadFiles,
  },
  fileFilter(_req, file, cb) {
    const ext = path.extname(file.originalname || '').toLowerCase();
    if (!ALLOWED_EXT.has(ext)) {
      return cb(httpError(400, `Unsupported file type "${ext}". Upload .xlsx, .xls, or .csv files.`));
    }
    return cb(null, true);
  },
});

function parseJsonField(val, fallback = {}) {
  if (!val) return fallback;
  if (typeof val === 'object') return val;
  try {
    return JSON.parse(String(val));
  } catch {
    throw httpError(400, 'Invalid JSON metadata field.');
  }
}

router.post(
  '/:workbookId/imports/preview',
  requireWorkbook,
  upload.array('files', config.maxUploadFiles),
  asyncHandler(async (req, res) => {
    const files = req.files || [];
    if (files.length === 0) {
      throw httpError(400, 'Please upload at least one .xlsx or .csv file.');
    }
    const overrides = parseJsonField(req.body?.overrides, {});
    const preview = await previewImportBatch(req.workbook._id, files, overrides);

    // Strip internal raw maps before returning JSON response.
    return res.json({
      files: preview.files,
      sheets: preview.sheets,
      links: preview.links,
      missingFiles: preview.missingFiles,
      redactionEvents: preview.redactionEvents,
    });
  })
);

router.post(
  '/:workbookId/imports/commit',
  requireWorkbook,
  upload.array('files', config.maxUploadFiles),
  asyncHandler(async (req, res) => {
    const files = req.files || [];
    if (files.length === 0) {
      throw httpError(400, 'Please upload at least one .xlsx or .csv file.');
    }
    const decisions = parseJsonField(req.body?.decisions, {});
    const result = await commitImportBatch(req.workbook._id, files, decisions);
    return res.status(201).json(result);
  })
);

router.get(
  '/:workbookId/imports/mappings',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const mappings = await ImportMapping.find({ workbookId: req.workbook._id }).sort({ lastUsedAt: -1 }).lean();
    return res.json({ mappings });
  })
);

router.delete(
  '/:workbookId/imports/mappings/:mappingId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    await ImportMapping.deleteOne({ _id: req.params.mappingId, workbookId: req.workbook._id });
    return res.json({ ok: true });
  })
);

router.get(
  '/:workbookId/imports/runs',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const runs = await ImportRun.find({ workbookId: req.workbook._id }).sort({ createdAt: -1 }).limit(30).lean();
    return res.json({ runs });
  })
);

export default router;
