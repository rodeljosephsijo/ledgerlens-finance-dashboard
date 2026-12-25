import mongoose from 'mongoose';

const recordSchema = new mongoose.Schema(
  {
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true, index: true },
    sheetId: { type: mongoose.Schema.Types.ObjectId, ref: 'Sheet', required: true, index: true },
    sheetRowId: { type: mongoose.Schema.Types.ObjectId, ref: 'SheetRow', required: true, unique: true },
    rowIndex: { type: Number, required: true },
    role: {
      type: String,
      enum: ['expenses', 'income', 'credit_cards', 'loans', 'custom'],
      required: true,
      index: true,
    },
    subRole: { type: String, default: 'other', index: true },
    sheetName: { type: String, default: '' },
    currency: { type: String, default: null },
    // Only fields actually supported by the sheet are populated (never fabricated).
    canonical: { type: mongoose.Schema.Types.Mixed, default: {} },
    // Preserves ALL unknown/unmapped columns + user-added custom fields.
    extra: { type: mongoose.Schema.Types.Mixed, default: {} },
    // Quick search index string built from visible cell values.
    searchText: { type: String, default: '' },
    dedupKey: { type: String, default: null, index: true },
    recordDate: { type: String, default: null, index: true }, // ISO YYYY-MM-DD or YYYY-MM
    monthKey: { type: String, default: null, index: true },   // YYYY-MM
    signedAmount: { type: Number, default: null },            // -outflow, +inflow for cashflow math
    absAmount: { type: Number, default: null },
    categoryLabel: { type: String, default: null, index: true },
    flowDirection: { type: String, enum: ['expense', 'income', 'transfer', 'neutral'], default: 'neutral', index: true },
  },
  { timestamps: true, minimize: false }
);

recordSchema.index({ workbookId: 1, role: 1, monthKey: 1 });
recordSchema.index({ workbookId: 1, sheetId: 1, rowIndex: 1 });

export const RecordModel = mongoose.model('Record', recordSchema);
