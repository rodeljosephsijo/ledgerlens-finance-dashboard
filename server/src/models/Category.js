import mongoose from 'mongoose';

const categorySchema = new mongoose.Schema(
  {
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true, index: true },
    code: { type: String, default: null, trim: true },
    name: { type: String, required: true, trim: true, maxlength: 80 },
    normalizedName: { type: String, required: true, lowercase: true, trim: true },
    group: { type: String, default: 'General', trim: true, maxlength: 80 },
    color: { type: String, default: '#0f766e' },
    notes: { type: String, default: '', maxlength: 300 },
    source: { type: String, enum: ['imported', 'user'], default: 'user' },
    editable: { type: Boolean, default: true },
  },
  { timestamps: true }
);

categorySchema.index({ workbookId: 1, normalizedName: 1 }, { unique: true });

export const Category = mongoose.model('Category', categorySchema);
