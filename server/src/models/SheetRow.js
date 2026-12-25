import mongoose from 'mongoose';

const sheetRowSchema = new mongoose.Schema(
  {
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true, index: true },
    sheetId: { type: mongoose.Schema.Types.ObjectId, ref: 'Sheet', required: true, index: true },
    rowIndex: { type: Number, required: true }, // 0-based Excel row index
    kind: {
      type: String,
      enum: ['banner', 'header', 'data', 'totals', 'blank', 'summary'],
      default: 'data',
    },
    dedupKey: { type: String, default: null, index: true },
    rowHash: { type: String, default: '' },
    // Sparse map keyed by column letter ("A", "B", ...):
    // { v, origV, f, origF, t, z, l, hfStatus, errorCode, redacted }
    cells: { type: mongoose.Schema.Types.Mixed, default: {} },
  },
  { timestamps: true, minimize: false }
);

sheetRowSchema.index({ sheetId: 1, rowIndex: 1 }, { unique: true });

export const SheetRow = mongoose.model('SheetRow', sheetRowSchema);
