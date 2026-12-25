import mongoose from 'mongoose';

const widgetConfigSchema = new mongoose.Schema(
  {
    id: { type: String, required: true },
    visible: { type: Boolean, default: true },
    order: { type: Number, required: true },
    size: { type: String, enum: ['sm', 'md', 'lg', 'full'], default: 'md' },
    height: { type: String, enum: ['compact', 'normal', 'tall'], default: 'normal' },
    config: { type: mongoose.Schema.Types.Mixed, default: {} },
  },
  { _id: false }
);

const dashboardLayoutSchema = new mongoose.Schema(
  {
    userId: { type: mongoose.Schema.Types.ObjectId, ref: 'User', required: true },
    workbookId: { type: mongoose.Schema.Types.ObjectId, ref: 'Workbook', required: true },
    widgets: { type: [widgetConfigSchema], default: [] },
  },
  { timestamps: true }
);

dashboardLayoutSchema.index({ userId: 1, workbookId: 1 }, { unique: true });

export const DashboardLayout = mongoose.model('DashboardLayout', dashboardLayoutSchema);
