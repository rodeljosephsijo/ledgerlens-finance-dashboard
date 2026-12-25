import mongoose from 'mongoose';

const sourceFileSchema = new mongoose.Schema(
  {
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true, index: true },
    originalName: { type: String, required: true, trim: true },
    normalizedName: { type: String, required: true, lowercase: true, trim: true, index: true },
    fileType: { type: String, enum: ['xlsx', 'xls', 'csv'], required: true },
    fileHash: { type: String, required: true },
    sizeBytes: { type: Number, default: 0 },
    externalLinkTargets: { type: mongoose.Schema.Types.Mixed, default: {} }, // e.g. { "1": "Other.xlsx" }
    sheetCount: { type: Number, default: 0 },
    redactedCount: { type: Number, default: 0 },
  },
  { timestamps: true }
);

export const SourceFile = mongoose.model('SourceFile', sourceFileSchema);
