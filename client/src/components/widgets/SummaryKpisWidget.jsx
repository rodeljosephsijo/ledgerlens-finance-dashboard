import React from 'react';
import { formatMoney } from '../../utils/format.js';

export function SummaryKpisWidget({ data }) {
  const { kpis, capabilities, workbook } = data;
  const currency = workbook.defaultCurrency;

  const cards = [];
  if (capabilities.monthly_spend || kpis.totalSpend > 0) {
    cards.push({
      label: 'Total Spend',
      value: formatMoney(kpis.totalSpend, currency),
      tone: 'text-rose-600 dark:text-rose-400',
    });
  }
  if (kpis.totalIncome > 0) {
    cards.push({
      label: 'Income Recorded',
      value: formatMoney(kpis.totalIncome, currency),
      tone: 'text-emerald-600 dark:text-emerald-400',
    });
  }
  if (capabilities.cash_flow) {
    cards.push({
      label: 'Net Cash Flow',
      value: formatMoney(kpis.netCashFlow, currency),
      tone: kpis.netCashFlow >= 0 ? 'text-teal-700 dark:text-teal-300' : 'text-rose-600 dark:text-rose-400',
    });
  }
  if (capabilities.card_dues) {
    cards.push({
      label: 'Card Dues',
      value: formatMoney(kpis.totalCardDue, currency),
      tone: kpis.totalCardDue > 0 ? 'text-amber-600 dark:text-amber-400' : '',
    });
  }
  if (capabilities.loan_balances) {
    cards.push({
      label: 'Loan Balance',
      value: formatMoney(kpis.totalLoanOutstanding, currency),
      sub: kpis.totalMonthlyEmi > 0 ? `EMI ${formatMoney(kpis.totalMonthlyEmi, currency)}/mo` : null,
      tone: '',
    });
  }
  if (capabilities.upcoming_payments) {
    cards.push({
      label: 'Upcoming Dues',
      value: formatMoney(kpis.upcomingTotal, currency),
      sub: `${data.upcomingPayments.length} scheduled`,
      tone: '',
    });
  }

  return (
    <div className="grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-6 gap-3 flex-1 items-stretch">
      {cards.map((c) => (
        <div key={c.label} className="ll-muted rounded-xl p-3.5 flex flex-col justify-between">
          <div className="text-[11px] font-medium uppercase tracking-wider text-[var(--text-secondary)]">
            {c.label}
          </div>
          <div className={`text-lg sm:text-xl font-semibold tabular-nums mt-2 truncate ${c.tone}`}>
            {c.value}
          </div>
          {c.sub && <div className="text-[11px] text-[var(--text-secondary)] mt-0.5 tabular-nums">{c.sub}</div>}
        </div>
      ))}
    </div>
  );
}
