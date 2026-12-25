import { Router } from 'express';
import { z } from 'zod';
import { Category } from '../models/Category.js';
import { requireAuth } from '../middleware/auth.js';
import { requireWorkbook } from '../middleware/workbookAccess.js';
import { asyncHandler, httpError } from '../middleware/errorHandler.js';
import { normalizeHeader } from '../utils/security.js';

const router = Router();
router.use(requireAuth);

const catSchema = z.object({
  name: z.string().min(1).max(80),
  group: z.string().max(80).optional(),
  color: z.string().regex(/^#[0-9a-fA-F]{6}$/).optional(),
  code: z.string().max(40).nullable().optional(),
  notes: z.string().max(300).optional(),
});

router.get(
  '/:workbookId/categories',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const categories = await Category.find({ workbookId: req.workbook._id }).sort({ group: 1, name: 1 }).lean();
    return res.json({ categories });
  })
);

router.post(
  '/:workbookId/categories',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = catSchema.parse(req.body);
    const norm = normalizeHeader(parsed.name);
    const exists = await Category.findOne({ workbookId: req.workbook._id, normalizedName: norm });
    if (exists) throw httpError(409, `Category "${parsed.name}" already exists.`);

    const cat = await Category.create({
      workbookId: req.workbook._id,
      name: parsed.name.trim(),
      normalizedName: norm,
      group: parsed.group?.trim() || 'General',
      color: parsed.color || '#0d9488',
      code: parsed.code || null,
      notes: parsed.notes || '',
      source: 'user',
      editable: true,
    });
    return res.status(201).json({ category: cat });
  })
);

router.patch(
  '/:workbookId/categories/:categoryId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = catSchema.partial().parse(req.body);
    const cat = await Category.findOne({ _id: req.params.categoryId, workbookId: req.workbook._id });
    if (!cat) throw httpError(404, 'Category not found.');
    if (parsed.name !== undefined) {
      cat.name = parsed.name.trim();
      cat.normalizedName = normalizeHeader(parsed.name);
    }
    if (parsed.group !== undefined) cat.group = parsed.group.trim() || 'General';
    if (parsed.color !== undefined) cat.color = parsed.color;
    if (parsed.code !== undefined) cat.code = parsed.code;
    if (parsed.notes !== undefined) cat.notes = parsed.notes;
    await cat.save();
    return res.json({ category: cat });
  })
);

router.delete(
  '/:workbookId/categories/:categoryId',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const del = await Category.deleteOne({ _id: req.params.categoryId, workbookId: req.workbook._id });
    if (del.deletedCount === 0) throw httpError(404, 'Category not found.');
    return res.json({ ok: true });
  })
);

export default router;
