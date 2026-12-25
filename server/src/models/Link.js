import mongoose from 'mongoose';

const linkSchema = new mongoose.Schema(
  {
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true, index: true },
    type: {
      type: String,
      enum: ['formula', 'hyperlink', 'external_workbook', 'foreign_key'],
      required: true,
    },
    fromSheetId: { type: mongoose.Schema.Types.ObjectId, ref: 'Sheet', required: true, index: true },
    fromSheetName: { type: String, default: '' },
    fromRef: { type: String, required: true }, // cell ref or col letter
    toWorkbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', default: null, index: true },
    toWorkbookName: { type: String, default: null },
    toFileName: { type: String, default: null },
    toSheetId: { type: mongoose.Schema.Types.ObjectId, ref: 'Sheet', default: null },
    toSheetName: { type: String, default: null },
    toRef: { type: String, default: '' },
    status: {
      type: String,
      enum: ['resolved', 'missing_file', 'missing_sheet', 'broken_ref'],
      default: 'resolved',
      index: true,
    },
    formula: { type: String, default: null },
    confidence: { type: Number, default: 1 },
  },
  { timestamps: true }
);

export const Link = mongoose.model('Link', linkSchema);
