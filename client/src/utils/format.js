export function formatMoney(value, currency = null, opts = {}) {
  if (value === null || value === undefined || value === '' || Number.isNaN(Number(value))) {
    return '—';
  }
  const num = Number(value);
  const compact = Boolean(opts.compact);

  if (currency) {
    try {
      const locale = currency === 'INR' ? 'en-IN' : undefined;
      return new Intl.NumberFormat(locale, {
        style: 'currency',
        currency,
        maximumFractionDigits: compact ? 1 : Math.abs(num) % 1 === 0 ? 0 : 2,
        notation: compact ? 'compact' : 'standard',
      }).format(num);
    } catch {
      // fall through
    }
  }
  return new Intl.NumberFormat(undefined, {
    maximumFractionDigits: compact ? 1 : Math.abs(num) % 1 === 0 ? 0 : 2,
    notation: compact ? 'compact' : 'standard',
  }).format(num);
}

export function formatCellDisplay(value, opts = {}) {
  if (value === null || value === undefined || value === '') return '';
  if (typeof value === 'boolean') return value ? 'Yes' : 'No';
  if (typeof value === 'number') {
    if (opts.dataType === 'percentage') return `${(value * 100).toFixed(1)}%`;
    if (opts.dataType === 'currency') return formatMoney(value, opts.currency);
    return new Intl.NumberFormat(undefined, { maximumFractionDigits: 4 }).format(value);
  }
  return String(value);
}

export function formatMonthLabel(monthKey) {
  if (!monthKey || !/^\d{4}-\d{2}$/.test(monthKey)) return monthKey || '—';
  const [y, m] = monthKey.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, 1));
  return dt.toLocaleDateString(undefined, { month: 'short', year: 'numeric', timeZone: 'UTC' });
}

export function formatDateShort(dateStr) {
  if (!dateStr) return '—';
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(dateStr));
  if (!m) return String(dateStr);
  const dt = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  return dt.toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' });
}

export const ROLE_LABELS = {
  expenses: 'Expenses',
  income: 'Income',
  credit_cards: 'Credit Cards',
  loans: 'Loans',
  custom: 'Custom Table',
};

export const SUBROLE_OPTIONS = {
  expenses: [
    { value: 'expenses_list', label: 'Expenses List' },
    { value: 'transactions_mixed', label: 'Mixed Transactions (Exp + Inc)' },
  ],
  income: [
    { value: 'income_list', label: 'Income List' },
    { value: 'transactions_mixed', label: 'Mixed Transactions' },
  ],
  credit_cards: [
    { value: 'card_bill', label: 'Card Bills / Statements' },
    { value: 'card_account', label: 'Card Accounts / Metadata' },
  ],
  loans: [
    { value: 'loan_account', label: 'Loan Accounts' },
    { value: 'loan_schedule', label: 'Repayment / EMI Schedule' },
  ],
  custom: [
    { value: 'other', label: 'General Table' },
    { value: 'categories', label: 'Categories Reference' },
    { value: 'accounts', label: 'Accounts Reference' },
    { value: 'upcoming_dues', label: 'Upcoming Dues' },
    { value: 'summary', label: 'Summary / Dashboard Sheet' },
  ],
};

export const CANONICAL_FIELDS = [
  { value: '', label: 'Keep as extra column' },
  { value: 'id', label: 'ID / Reference' },
  { value: 'date', label: 'Date' },
  { value: 'dueDate', label: 'Due Date' },
  { value: 'statementMonth', label: 'Statement Month' },
  { value: 'amount', label: 'Amount' },
  { value: 'debitAmount', label: 'Debit / Outflow' },
  { value: 'creditAmount', label: 'Credit / Inflow' },
  { value: 'recordType', label: 'Type / Direction' },
  { value: 'categoryId', label: 'Category ID' },
  { value: 'category', label: 'Category' },
  { value: 'group', label: 'Group' },
  { value: 'accountId', label: 'Account ID' },
  { value: 'account', label: 'Account' },
  { value: 'description', label: 'Description / Note / Purpose' },
  { value: 'cardId', label: 'Card ID' },
  { value: 'cardName', label: 'Card Name / Nickname' },
  { value: 'network', label: 'Card Network' },
  { value: 'last4', label: 'Last 4 Digits' },
  { value: 'statementDay', label: 'Statement Day' },
  { value: 'dueDay', label: 'Due Day' },
  { value: 'creditLimit', label: 'Credit Limit' },
  { value: 'billedAmount', label: 'Billed Amount' },
  { value: 'paidAmount', label: 'Paid Amount' },
  { value: 'outstandingAmount', label: 'Outstanding / Balance Due' },
  { value: 'loanId', label: 'Loan ID' },
  { value: 'lender', label: 'Lender' },
  { value: 'principal', label: 'Original Principal' },
  { value: 'emiAmount', label: 'EMI / Installment' },
  { value: 'tenureMonths', label: 'Tenure (Months)' },
  { value: 'emisPaid', label: 'EMIs Paid' },
  { value: 'interestRate', label: 'Interest Rate' },
  { value: 'status', label: 'Status' },
  { value: 'sourceId', label: 'Source / Linked ID' },
];
