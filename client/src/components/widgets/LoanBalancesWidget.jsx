import React from 'react';
import { Landmark } from 'lucide-react';
import { formatMoney } from '../../utils/format.js';

export function LoanBalancesWidget({ data }) {
  const currency = data.workbook.defaultCurrency;
  const loans = data.loans || [];

  return (
    <div className="space-y-3 overflow-y-auto flex-1">
      {loans.map((loan) => {
        const pct = loan.principal > 0 ? Math.min(100, Math.round((loan.paidOff / loan.principal) * 100)) : 0;
        const remainingMonths =
          loan.tenureMonths !== null && loan.emisPaid !== null
            ? Math.max(0, loan.tenureMonths - loan.emisPaid)
            : null;

        return (
          <div key={loan.loanId} className="ll-muted rounded-xl p-3.5 space-y-2">
            <div className="flex items-start justify-between gap-2">
              <div className="flex items-center gap-2 min-w-0">
                <Landmark className="w-4 h-4 text-[var(--accent)] shrink-0" />
                <div className="min-w-0">
                  <div className="text-sm font-semibold truncate">{loan.purpose}</div>
                  <div className="text-[11px] text-[var(--text-secondary)] truncate">
                    {loan.lender}
                    {remainingMonths !== null ? ` · ${remainingMonths} mo left` : ''}
                  </div>
                </div>
              </div>
              <div className="text-right shrink-0">
                <div className="text-sm font-semibold tabular-nums">{formatMoney(loan.outstanding, currency)}</div>
                <div className="text-[10px] text-[var(--text-secondary)] uppercase">Remaining</div>
              </div>
            </div>

            <div className="space-y-1">
              <div className="h-1.5 rounded-full bg-[var(--surface-card)] overflow-hidden">
                <div className="h-full rounded-full bg-sky-600 dark:bg-sky-400" style={{ width: `${pct}%` }} />
              </div>
              <div className="flex justify-between text-[11px] text-[var(--text-secondary)] tabular-nums">
                <span>{pct}% repaid ({formatMoney(loan.paidOff, currency)})</span>
                <span>{loan.emi > 0 ? `EMI ${formatMoney(loan.emi, currency)}` : `Orig ${formatMoney(loan.principal, currency)}`}</span>
              </div>
            </div>
          </div>
        );
      })}
    </div>
  );
}
