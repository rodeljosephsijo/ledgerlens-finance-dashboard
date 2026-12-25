/**
 * Widget registry and data-driven capability evaluator.
 * Every widget declares what data fields it needs; unsupported widgets are never shown!
 */
export const WIDGET_CATALOG = [
  { id: 'summary_kpis', title: 'Key Metrics', defaultSize: 'full', defaultHeight: 'compact' },
  { id: 'monthly_spend', title: 'Monthly Spend', defaultSize: 'lg', defaultHeight: 'normal' },
  { id: 'cash_flow', title: 'Income vs. Spend', defaultSize: 'lg', defaultHeight: 'normal' },
  { id: 'category_breakdown', title: 'Spend by Category', defaultSize: 'md', defaultHeight: 'normal' },
  { id: 'card_dues', title: 'Credit Card Dues', defaultSize: 'md', defaultHeight: 'normal' },
  { id: 'loan_balances', title: 'Loan Balances', defaultSize: 'md', defaultHeight: 'normal' },
  { id: 'upcoming_payments', title: 'Upcoming Payments', defaultSize: 'lg', defaultHeight: 'normal' },
  { id: 'formula_health', title: 'Formula & Import Health', defaultSize: 'md', defaultHeight: 'compact' },
];

export function evaluateDashboardCapabilities(sheets, records, issues) {
  const hasExpenseWithAmount = records.some(
    (r) => (r.role === 'expenses' || r.flowDirection === 'expense') && r.absAmount !== null && r.absAmount > 0 && r.flowDirection === 'expense'
  );
  const hasExpenseWithDate = records.some(
    (r) => r.flowDirection === 'expense' && r.absAmount !== null && r.absAmount > 0 && Boolean(r.monthKey)
  );
  const hasIncomeWithAmount = records.some(
    (r) => r.flowDirection === 'income' && r.absAmount !== null && r.absAmount > 0
  );
  const hasCategoryData = records.some(
    (r) => r.flowDirection === 'expense' && r.absAmount !== null && r.absAmount > 0 && Boolean(r.categoryLabel)
  );

  const hasCardBillRows = records.some(
    (r) =>
      r.role === 'credit_cards' &&
      (r.canonical?.outstandingAmount !== undefined ||
        r.canonical?.billedAmount !== undefined ||
        r.canonical?.paidAmount !== undefined)
  );
  const hasCardAccountRows = records.some((r) => r.role === 'credit_cards' && r.subRole === 'card_account');

  const hasLoanRows = records.some(
    (r) =>
      r.role === 'loans' &&
      (r.canonical?.outstandingAmount !== undefined ||
        r.canonical?.principal !== undefined ||
        r.canonical?.emiAmount !== undefined)
  );

  const hasUpcomingDuesSheet = records.some(
    (r) => r.subRole === 'upcoming_dues' && (r.canonical?.dueDate || r.recordDate)
  );
  const hasUnpaidCardDueDates = records.some((r) => {
    if (r.role !== 'credit_cards' || r.subRole !== 'card_bill') return false;
    const due = Number(r.canonical?.outstandingAmount ?? 0);
    return due > 0 && Boolean(r.canonical?.dueDate);
  });
  const hasLoanScheduleDueDates = records.some(
    (r) => r.role === 'loans' && r.subRole === 'loan_schedule' && Boolean(r.canonical?.dueDate)
  );

  const hasSummaryKpis = hasExpenseWithAmount || hasIncomeWithAmount || hasCardBillRows || hasLoanRows;
  const hasIssues = issues.length > 0 || sheets.some((s) => (s.stats?.formulaCount || 0) > 0);

  return {
    summary_kpis: hasSummaryKpis,
    monthly_spend: hasExpenseWithDate,
    cash_flow: hasExpenseWithAmount && hasIncomeWithAmount,
    category_breakdown: hasCategoryData,
    card_dues: hasCardBillRows || hasCardAccountRows,
    loan_balances: hasLoanRows,
    upcoming_payments: hasUpcomingDuesSheet || hasUnpaidCardDueDates || hasLoanScheduleDueDates,
    formula_health: hasIssues,
  };
}
