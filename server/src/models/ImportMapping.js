import mongoose from 'mongoose';

const importMappingSchema = new mongoose.Schema(
  {
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true, index: true },
    schemaSignature: { type: String, required: true, index: true },
    sheetNameHint: { type: String, default: '' },
    headerLabels: { type: [String], default: [] },
    mode: { type: String, enum: ['tabular', 'summary_kv', 'mixed'], default: 'tabular' },
    headerRowIndex: { type: Number, default: null },
    dateOrder: { type: String, enum: ['DMY', 'MDY'], default: 'DMY' },
    role: {
      type: String,
      enum: ['expenses', 'income', 'credit_cards', 'loans', 'custom'],
      default: 'custom',
    },
    subRole: { type: String, default: 'other' },
    columnMap: { type: mongoose.Schema.Types.Mixed, default: {} }, // normalizedHeader -> { canonicalField, keep, dataType }
    directionColumnHeader: { type: String, default: null },
    signConvention: { type: String, default: 'auto' },
    dedupKeyHeaders: { type: [String], default: [] },
    conflictMode: { type: String, enum: ['skip', 'update', 'replace'], default: 'skip' },
    lastUsedAt: { type: Date, default: Date.now },
    useCount: { type: Number, default: 1 },
  },
  { timestamps: true }
);

importMappingSchema.index({ workbookId: 1, schemaSignature: 1 }, { unique: true });

export const ImportMapping = mongoose.model('ImportMapping', importMappingSchema);
