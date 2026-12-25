import mongoose from 'mongoose';
import { Workbook } from '../models/Workbook.js';
import { httpError } from './errorHandler.js';

export async function requireWorkbook(req, _res, next) {
  const { workbookId } = req.params;
  if (!mongoose.isValidObjectId(workbookId)) {
    return next(httpError(400, 'Invalid workbook ID.'));
  }
  const wb = await Workbook.findOne({ _id: workbookId, userId: req.user._id });
  if (!wb) {
    return next(httpError(404, 'Workbook not found.'));
  }
  req.workbook = wb;
  return next();
}
