import React from 'react';
import { CalendarClock } from 'lucide-react';
import { formatDateShort, formatMoney } from '../../utils/format.js';

function statusBadge(status) {
  const s = String(status || '').toLowerCase();
  if (/paid|settled|done|closed/.test(s) && !/part|unpaid/.test(s)) {
    return 'bg-emerald-500/15 text-emerald-700 dark:text-emerald-300';
  }
  if (/part|partial/.test(s)) {
    return 'bg-amber-500/15 text-amber-700 dark:text-amber-300';
  }
  if (/unpaid|overdue/.test(s)) {
    return 'bg-rose-500/15 text-rose-700 dark:text-rose-300';
  }
  return 'bg-sky-500/15 text-sky-700 dark:text-sky-300';
}

export function UpcomingPaymentsWidget({ data }) {
  const currency = data.workbook.defaultCurrency;
  const items = data.upcomingPayments || [];

  return (
    <div className="ll-table-wrap flex-1" tabIndex={0} role="region" aria-label="Upcoming payments">
      <table className="w-full text-xs">
        <thead>
          <tr className="text-left text-[var(--text-secondary)]">
            <th className="px-2.5 py-2 font-medium">Due Date</th>
            <th className="px-2.5 py-2 font-medium">Type</th>
            <th className="px-2.5 py-2 font-medium">Source</th>
            <th className="px-2.5 py-2 font-medium">Status</th>
            <th className="px-2.5 py-2 font-medium text-right">Amount</th>
          </tr>
        </thead>
        <tbody>
          {items.map((item, idx) => (
            <tr key={`${item.recordId}-${idx}`} className="border-t border-[var(--border-subtle)]">
              <td className="px-2.5 py-2.5 whitespace-nowrap tabular-nums">
                <span className="inline-flex items-center gap-1.5">
                  <CalendarClock className="w-3.5 h-3.5 text-[var(--text-secondary)]" />
                  {formatDateShort(item.dueDate)}
                </span>
              </td>
              <td className="px-2.5 py-2.5 whitespace-nowrap font-medium">{item.kind}</td>
              <td className="px-2.5 py-2.5 text-[var(--text-secondary)] font-mono-num">{item.sourceId || item.id || '—'}</td>
              <td className="px-2.5 py-2.5">
                <span className={`px-2 py-0.5 rounded-full text-[11px] font-medium ${statusBadge(item.status)}`}>
                  {item.status}
                </span>
              </td>
              <td className="px-2.5 py-2.5 text-right font-mono-num font-semibold whitespace-nowrap">
                {formatMoney(item.amount, currency)}
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
