import mongoose from 'mongoose';

const workbookSchema = new mongoose.Schema(
  {
    userId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true, index: true },
    name: { type: String, required: true, trim: true, maxlength: 120 },
    defaultCurrency: { type: String, default: null },
    lastReconciledAt: { type: Date, default: null },
    lastCalcSummary: {
      totalFormulaCells: { type: Number, default: 0 },
      matchedCells: { type: Number, default: 0 },
      mismatchedCells: { type: Number, default: 0 },
      errorCells: { type: Number, default: 0 },
      unsupportedFormulas: { type: Number, default: 0 },
      missingFiles: { type: Number, default: 0 },
      totalsChecksPassed: { type: Number, default: 0 },
      totalsChecksFailed: { type: Number, default: 0 },
    },
  },
  { timestamps: true }
);

export const Workbook = mongoose.model('Workbook', workbookSchema);
