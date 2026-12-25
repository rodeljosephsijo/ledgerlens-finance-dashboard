import mongoose from 'mongoose';

const formulaIssueSchema = new mongoose.Schema(
  {
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true, index: true },
    sheetId: { type: mongoose.Schema.Types.ObjectId, ref: 'Sheet', default: null, index: true },
    sheetName: { type: String, default: '' },
    cellRef: { type: String, default: '' },
    formula: { type: String, default: null },
    originalValue: { type: mongoose.Schema.Types.Mixed, default: null },
    computedValue: { type: mongoose.Schema.Types.Mixed, default: null },
    diff: { type: Number, default: null },
    issueType: {
      type: String,
      enum: [
        'unsupported_function',
        'missing_external_file',
        'broken_reference',
        'circular_reference',
        'parse_error',
        'value_mismatch',
        'totals_mismatch',
        'security_redacted',
        'date_ambiguity',
      ],
      required: true,
      index: true,
    },
    severity: { type: String, enum: ['error', 'warning', 'info'], default: 'warning' },
    message: { type: String, required: true },
    details: { type: mongoose.Schema.Types.Mixed, default: {} },
  },
  { timestamps: true }
);

export const FormulaIssue = mongoose.model('FormulaIssue', formulaIssueSchema);
