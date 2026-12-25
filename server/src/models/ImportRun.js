import mongoose from 'mongoose';

const importRunSchema = new mongoose.Schema(
  {
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true, index: true },
    fileNames: { type: [String], default: [] },
    sheetSummaries: { type: [mongoose.Schema.Types.Mixed], default: [] },
    counts: {
      inserted: { type: Number, default: 0 },
      updated: { type: Number, default: 0 },
      skipped: { type: Number, default: 0 },
      redacted: { type: Number, default: 0 },
    },
    totalsChecks: { type: [mongoose.Schema.Types.Mixed], default: [] },
    unresolvedLinks: { type: [mongoose.Schema.Types.Mixed], default: [] },
    calcSummary: { type: mongoose.Schema.Types.Mixed, default: {} },
  },
  { timestamps: true }
);

export const ImportRun = mongoose.model('ImportRun', importRunSchema);
