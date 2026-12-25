import { Router } from 'express';
import { z } from 'zod';
import { DashboardLayout } from '../models/DashboardLayout.js';
import { requireAuth } from '../middleware/auth.js';
import { requireWorkbook } from '../middleware/workbookAccess.js';
import { asyncHandler } from '../middleware/errorHandler.js';
import { buildDashboardData } from '../services/dashboard/aggregator.js';

const router = Router();
router.use(requireAuth);

router.get(
  '/:workbookId/dashboard',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const filters = {
      month: req.query.month ? String(req.query.month) : null,
      category: req.query.category ? String(req.query.category) : null,
      q: req.query.q ? String(req.query.q) : null,
    };
    const data = await buildDashboardData(req.user._id, req.workbook._id, filters);
    return res.json(data);
  })
);

const layoutSchema = z.object({
  widgets: z.array(
    z.object({
      id: z.string().min(1),
      visible: z.boolean(),
      order: z.number().int().min(0),
      size: z.enum(['sm', 'md', 'lg', 'full']).default('md'),
      height: z.enum(['compact', 'normal', 'tall']).default('normal'),
      config: z.record(z.any()).optional(),
    })
  ),
});

router.put(
  '/:workbookId/dashboard/layout',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const parsed = layoutSchema.parse(req.body);
    const layout = await DashboardLayout.findOneAndUpdate(
      { userId: req.user._id, workbookId: req.workbook._id },
      { $set: { widgets: parsed.widgets } },
      { upsert: true, new: true }
    ).lean();
    return res.json({ layout });
  })
);

export default router;
