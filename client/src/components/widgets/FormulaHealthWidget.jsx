import React from 'react';
import { CheckCircle2, AlertTriangle, ArrowRight } from 'lucide-react';

export function FormulaHealthWidget({ data, onOpenDiagnostics }) {
  const cs = data.workbook.lastCalcSummary || {};
  const dc = data.diagnostics?.counts || {};
  const hasAlerts =
    (dc.error || 0) > 0 || (dc.warning || 0) > 0 || (cs.totalsChecksFailed || 0) > 0;

  return (
    <div className="flex flex-col justify-between gap-3 flex-1">
      <div className="flex items-start gap-3">
        {hasAlerts ? (
          <div className="w-9 h-9 rounded-full bg-amber-500/15 text-amber-600 dark:text-amber-400 flex items-center justify-center shrink-0">
            <AlertTriangle className="w-4 h-4" />
          </div>
        ) : (
          <div className="w-9 h-9 rounded-full bg-emerald-500/15 text-emerald-600 dark:text-emerald-400 flex items-center justify-center shrink-0">
            <CheckCircle2 className="w-4 h-4" />
          </div>
        )}
        <div className="text-xs space-y-1">
          <div className="font-semibold text-sm">
            {hasAlerts ? 'Review formula & reconciliation notes' : 'All formulas reconciled cleanly'}
          </div>
          <p className="text-[var(--text-secondary)] tabular-nums">
            {cs.matchedCells ?? 0}/{cs.totalFormulaCells ?? 0} formulas matched Excel cache ·{' '}
            {cs.totalsChecksPassed ?? 0} totals check(s) passed
            {cs.totalsChecksFailed > 0 ? `, ${cs.totalsChecksFailed} mismatch(es)` : ''}
          </p>
        </div>
      </div>

      <div className="flex flex-wrap gap-1.5 text-[11px]">
        {dc.unsupported > 0 && (
          <span className="px-2 py-0.5 rounded-full bg-amber-500/12 text-amber-700 dark:text-amber-300">
            {dc.unsupported} unsupported fn
          </span>
        )}
        {dc.missingFiles > 0 && (
          <span className="px-2 py-0.5 rounded-full bg-amber-500/12 text-amber-700 dark:text-amber-300">
            {dc.missingFiles} missing file
          </span>
        )}
        {dc.valueMismatches > 0 && (
          <span className="px-2 py-0.5 rounded-full bg-amber-500/12 text-amber-700 dark:text-amber-300">
            {dc.valueMismatches} value mismatch
          </span>
        )}
        {dc.redacted > 0 && (
          <span className="px-2 py-0.5 rounded-full bg-rose-500/12 text-rose-700 dark:text-rose-300">
            {dc.redacted} redacted
          </span>
        )}
      </div>

      <button
        type="button"
        onClick={onOpenDiagnostics}
        className="text-xs font-medium text-[var(--accent)] hover:underline inline-flex items-center gap-1 self-start cursor-pointer"
      >
        Inspect full report <ArrowRight className="w-3.5 h-3.5" />
      </button>
    </div>
  );
}
