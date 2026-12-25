import { Router } from 'express';
import { requireAuth } from '../middleware/auth.js';
import { requireWorkbook } from '../middleware/workbookAccess.js';
import { asyncHandler } from '../middleware/errorHandler.js';
import { exportWorkbookToXlsxBuffer } from '../services/export/excelExporter.js';

const router = Router();
router.use(requireAuth);

router.get(
  '/:workbookId/export/xlsx',
  requireWorkbook,
  asyncHandler(async (req, res) => {
    const buffer = await exportWorkbookToXlsxBuffer(req.workbook._id);
    const safeName = req.workbook.name.replace(/[^\w\- ]+/g, '_').trim() || 'finance_export';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${safeName}.xlsx"`);
    res.setHeader('Content-Length', buffer.length);
    return res.send(buffer);
  })
);

export default router;
