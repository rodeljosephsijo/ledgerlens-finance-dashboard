import mongoose from 'mongoose';

const columnMetaSchema = new mongoose.Schema(
  {
    colIndex: { type: Number, required: true },
    colLetter: { type: String, required: true },
    header: { type: String, required: true },
    normalizedHeader: { type: String, default: '' },
    dataType: {
      type: String,
      enum: ['string', 'number', 'currency', 'percentage', 'date', 'boolean', 'select', 'formula', 'link', 'id', 'hyperlink', 'error', 'mixed', 'empty'],
      default: 'string',
    },
    canonicalField: { type: String, default: null }, // null = kept as unknown/extra column!
    keep: { type: Boolean, default: true },
    currency: { type: String, default: null },
    hasFormulas: { type: Boolean, default: false },
    formulaTemplate: { type: String, default: null },
    options: { type: [String], default: [] },
    width: { type: Number, default: null },
    numberFormat: { type: String, default: '' },
    isKeyCandidate: { type: Boolean, default: false },
    isRedacted: { type: Boolean, default: false },
    redactionReason: { type: String, default: null },
    isUserAdded: { type: Boolean, default: false },
  },
  { _id: false }
);

const sheetSchema = new mongoose.Schema(
  {
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true, index: true },
    sourceFileId: { type: mongoose.Schema.Types.ObjectId, ref: 'SourceFile', default: null, index: true },
    sourceFileName: { type: String, default: 'Created in LedgerLens' },
    name: { type: String, required: true },
    hfSheetName: { type: String, required: true }, // unique name inside HyperFormula instance
    sheetIndex: { type: Number, default: 0 },
    mode: { type: String, enum: ['tabular', 'summary_kv', 'mixed'], default: 'tabular' },
    schemaSignature: { type: String, default: '', index: true },
    layout: {
      headerRowIndex: { type: Number, default: null },
      dataStartRow: { type: Number, default: null },
      dataEndRow: { type: Number, default: null },
      totalsRowIndices: { type: [Number], default: [] },
      blankRowIndices: { type: [Number], default: [] },
      maxColIndex: { type: Number, default: 0 },
      maxRowIndex: { type: Number, default: 0 },
      frozenRows: { type: Number, default: 0 },
      frozenCols: { type: Number, default: 0 },
      mergedRanges: {
        type: [
          {
            s: { r: Number, c: Number },
            e: { r: Number, c: Number },
            _id: false,
          },
        ],
        default: [],
      },
      dateOrder: { type: String, enum: ['DMY', 'MDY'], default: 'DMY' },
      dateOrderAmbiguous: { type: Boolean, default: false },
    },
    mapping: {
      role: {
        type: String,
        enum: ['expenses', 'income', 'credit_cards', 'loans', 'custom'],
        default: 'custom',
      },
      subRole: {
        type: String,
        enum: [
          'expenses_list',
          'transactions_mixed',
          'income_list',
          'card_account',
          'card_bill',
          'loan_account',
          'loan_schedule',
          'categories',
          'accounts',
          'upcoming_dues',
          'summary',
          'other',
        ],
        default: 'other',
      },
      columns: { type: [columnMetaSchema], default: [] },
      directionColumn: { type: String, default: null }, // colLetter
      signConvention: {
        type: String,
        enum: ['auto', 'negative_is_outflow', 'positive_is_outflow', 'separate_debit_credit'],
        default: 'auto',
      },
      dedupKeyColumns: { type: [String], default: [] }, // colLetters
      conflictMode: { type: String, enum: ['skip', 'update', 'replace'], default: 'skip' },
    },
    extraFields: {
      type: [
        {
          key: String,
          label: String,
          colLetter: String,
          colIndex: Number,
          dataType: { type: String, default: 'string' },
          _id: false,
        },
      ],
      default: [],
    },
    currencyHint: { type: String, default: null },
    redactedColumns: { type: [String], default: [] },
    stats: {
      rowCount: { type: Number, default: 0 },
      dataRowCount: { type: Number, default: 0 },
      formulaCount: { type: Number, default: 0 },
      totalsRowCount: { type: Number, default: 0 },
    },
  },
  { timestamps: true }
);

sheetSchema.index({ workbookId: 1, hfSheetName: 1 }, { unique: true });

export const Sheet = mongoose.model('Sheet', sheetSchema);
