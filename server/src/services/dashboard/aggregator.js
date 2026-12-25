import { Sheet } from '../../models/Sheet.js';
import { RecordModel } from '../../models/Record.js';
import { Category } from '../../models/Category.js';
import { FormulaIssue } from '../../models/FormulaIssue.js';
import { Link } from '../../models/Link.js';
import { Workbook } from '../../models/Workbook.js';
import { DashboardLayout } from '../../models/DashboardLayout.js';
import { parseNumericValue, roundMoney } from '../../utils/numberUtils.js';
import { evaluateDashboardCapabilities, WIDGET_CATALOG } from './capabilities.js';

function normalizeId(val) {
  return val === null || val === undefined ? '' : String(val).trim().toLowerCase();
}

export async function buildDashboardData(userId, workbookId, filters = {}) {
  const [workbook, sheets, allRecords, categories, issues, links, layoutDoc] = await Promise.all([
    Workbook.findById(workbookId).lean(),
    Sheet.find({ workbookId }).sort({ sheetIndex: 1 }).lean(),
    RecordModel.find({ workbookId }).sort({ rowIndex: 1 }).lean(),
    Category.find({ workbookId }).lean(),
    FormulaIssue.find({ workbookId }).sort({ severity: 1, createdAt: -1 }).lean(),
    Link.find({ workbookId }).lean(),
    DashboardLayout.findOne({ userId, workbookId }).lean(),
  ]);

  const capabilities = evaluateDashboardCapabilities(sheets, allRecords, issues);

  // Filter records by optional month / category / date range for spend/cashflow charts.
  const monthFilter = filters.month || null;
  const categoryFilter = filters.category ? filters.category.toLowerCase() : null;
  const searchFilter = filters.q ? filters.q.toLowerCase() : null;

  const filteredRecords = allRecords.filter((r) => {
    if (monthFilter && r.monthKey && r.monthKey !== monthFilter) return false;
    if (monthFilter && !r.monthKey && (r.role === 'expenses' || r.role === 'income')) return false;
    if (categoryFilter && (r.categoryLabel || '').toLowerCase() !== categoryFilter) return false;
    if (searchFilter && !r.searchText.includes(searchFilter)) return false;
    return true;
  });

  // Available months and categories for filter dropdowns.
  const availableMonths = Array.from(
    new Set(allRecords.filter((r) => r.monthKey && (r.flowDirection === 'expense' || r.flowDirection === 'income')).map((r) => r.monthKey))
  ).sort();

  const categoryColorMap = new Map(categories.map((c) => [c.normalizedName, c.color]));

  // 1) KPI Totals
  let totalSpend = 0;
  let totalIncome = 0;
  const monthlyMap = new Map(); // YYYY-MM -> { month, spend, income, net }
  const catMap = new Map(); // categoryName -> { category, amount, count, color }

  for (const r of filteredRecords) {
    if (r.flowDirection === 'expense' && r.absAmount !== null) {
      totalSpend += r.absAmount;
      if (r.monthKey) {
        const cur = monthlyMap.get(r.monthKey) || { month: r.monthKey, spend: 0, income: 0, net: 0 };
        cur.spend = roundMoney(cur.spend + r.absAmount);
        cur.net = roundMoney(cur.income - cur.spend);
        monthlyMap.set(r.monthKey, cur);
      }
      if (r.categoryLabel) {
        const key = r.categoryLabel.toLowerCase();
        const cur = catMap.get(key) || {
          category: r.categoryLabel,
          amount: 0,
          count: 0,
          color: categoryColorMap.get(key) || '#0d9488',
        };
        cur.amount = roundMoney(cur.amount + r.absAmount);
        cur.count += 1;
        catMap.set(key, cur);
      }
    } else if (r.flowDirection === 'income' && r.absAmount !== null) {
      totalIncome += r.absAmount;
      if (r.monthKey) {
        const cur = monthlyMap.get(r.monthKey) || { month: r.monthKey, spend: 0, income: 0, net: 0 };
        cur.income = roundMoney(cur.income + r.absAmount);
        cur.net = roundMoney(cur.income - cur.spend);
        monthlyMap.set(r.monthKey, cur);
      }
    }
  }

  totalSpend = roundMoney(totalSpend);
  totalIncome = roundMoney(totalIncome);
  const netCashFlow = roundMoney(totalIncome - totalSpend);

  const monthlySeries = Array.from(monthlyMap.values()).sort((a, b) => a.month.localeCompare(b.month));
  const categorySeries = Array.from(catMap.values()).sort((a, b) => b.amount - a.amount);

  // 2) Credit Cards & Dues
  const cardAccountsById = new Map();
  const cardBills = [];
  for (const r of allRecords) {
    if (r.role !== 'credit_cards') continue;
    const c = r.canonical || {};
    if (r.subRole === 'card_account') {
      const id = c.cardId || c.id || r._id;
      const acct = {
        id: String(id),
        name: c.cardName || c.account || String(id),
        network: c.network || null,
        last4: c.last4 ? String(c.last4).slice(-4) : null,
        statementDay: c.statementDay ?? null,
        dueDay: c.dueDay ?? null,
        creditLimit: parseNumericValue(c.creditLimit),
        outstanding: parseNumericValue(c.outstandingAmount) ?? 0,
        billed: parseNumericValue(c.billedAmount) ?? 0,
        paid: parseNumericValue(c.paidAmount) ?? 0,
      };
      cardAccountsById.set(normalizeId(id), acct);
    } else {
      const billed = parseNumericValue(c.billedAmount) ?? 0;
      const paid = parseNumericValue(c.paidAmount) ?? 0;
      const explicitOut = parseNumericValue(c.outstandingAmount);
      const outstanding = explicitOut !== null ? explicitOut : Math.max(0, roundMoney(billed - paid));
      cardBills.push({
        recordId: String(r._id),
        sheetId: String(r.sheetId),
        billId: c.id || null,
        cardId: c.cardId || null,
        statementMonth: c.statementMonth || r.monthKey || null,
        dueDate: c.dueDate || r.recordDate || null,
        billed: roundMoney(billed),
        paid: roundMoney(paid),
        outstanding: roundMoney(outstanding),
        status: c.status || (outstanding <= 0 ? 'Paid' : paid > 0 ? 'Part-paid' : 'Unpaid'),
      });
    }
  }

  let totalCardDue = 0;
  let totalCardBilled = 0;
  let totalCardPaid = 0;
  const cardRollup = new Map();
  for (const bill of cardBills) {
    totalCardDue += bill.outstanding;
    totalCardBilled += bill.billed;
    totalCardPaid += bill.paid;
    const key = normalizeId(bill.cardId || bill.billId || 'card');
    const acct = cardAccountsById.get(key);
    const label = acct ? `${acct.name}${acct.last4 ? ` ••${acct.last4}` : ''}` : (bill.cardId || 'Card');
    const cur = cardRollup.get(key) || {
      cardId: bill.cardId || key,
      label,
      network: acct?.network || null,
      last4: acct?.last4 || null,
      billed: 0,
      paid: 0,
      outstanding: 0,
      nextDueDate: null,
    };
    cur.billed = roundMoney(cur.billed + bill.billed);
    cur.paid = roundMoney(cur.paid + bill.paid);
    cur.outstanding = roundMoney(cur.outstanding + bill.outstanding);
    if (bill.outstanding > 0 && bill.dueDate && (!cur.nextDueDate || bill.dueDate < cur.nextDueDate)) {
      cur.nextDueDate = bill.dueDate;
    }
    cardRollup.set(key, cur);
  }
  // Include card accounts with no separate bill rows yet
  for (const [key, acct] of cardAccountsById.entries()) {
    if (!cardRollup.has(key)) {
      cardRollup.set(key, {
        cardId: acct.id,
        label: `${acct.name}${acct.last4 ? ` ••${acct.last4}` : ''}`,
        network: acct.network,
        last4: acct.last4,
        billed: acct.billed,
        paid: acct.paid,
        outstanding: acct.outstanding,
        nextDueDate: null,
      });
      totalCardDue += acct.outstanding;
    }
  }

  // 3) Loans & Balances
  const loans = [];
  const loanSchedule = [];
  let totalLoanPrincipal = 0;
  let totalLoanOutstanding = 0;
  let totalMonthlyEmi = 0;

  for (const r of allRecords) {
    if (r.role !== 'loans') continue;
    const c = r.canonical || {};
    if (r.subRole === 'loan_schedule') {
      loanSchedule.push({
        recordId: String(r._id),
        sheetId: String(r.sheetId),
        loanId: c.loanId || null,
        purpose: c.description || c.loanId || 'EMI',
        dueDate: c.dueDate || r.recordDate || null,
        amount: roundMoney(parseNumericValue(c.emiAmount ?? c.amount) ?? 0),
        status: c.status || 'Upcoming',
      });
    } else {
      const principal = roundMoney(parseNumericValue(c.principal) ?? 0);
      const emi = roundMoney(parseNumericValue(c.emiAmount) ?? 0);
      const emisPaid = parseNumericValue(c.emisPaid);
      const tenure = parseNumericValue(c.tenureMonths);
      const explicitOut = parseNumericValue(c.outstandingAmount);
      const outstanding =
        explicitOut !== null
          ? roundMoney(explicitOut)
          : principal > 0 && emisPaid !== null && emi > 0
            ? roundMoney(Math.max(0, principal - emi * emisPaid))
            : principal;

      totalLoanPrincipal += principal;
      totalLoanOutstanding += outstanding;
      totalMonthlyEmi += emi;

      loans.push({
        recordId: String(r._id),
        sheetId: String(r.sheetId),
        loanId: c.loanId || c.id || String(r._id),
        lender: c.lender || 'Lender',
        purpose: c.description || c.lender || 'Loan',
        principal,
        outstanding,
        paidOff: roundMoney(Math.max(0, principal - outstanding)),
        emi,
        tenureMonths: tenure,
        emisPaid,
        startDate: c.date || null,
      });
    }
  }

  // 4) Upcoming Payments (prefer explicit upcoming_dues sheet; otherwise derive from unpaid bills + loan EMIs)
  const explicitDues = allRecords
    .filter((r) => r.subRole === 'upcoming_dues')
    .map((r) => {
      const c = r.canonical || {};
      return {
        recordId: String(r._id),
        sheetId: String(r.sheetId),
        id: c.id || null,
        kind: c.recordType || 'Payment',
        sourceId: c.sourceId || null,
        dueDate: c.dueDate || r.recordDate || null,
        amount: roundMoney(parseNumericValue(c.outstandingAmount ?? c.amount) ?? 0),
        status: c.status || 'Upcoming',
      };
    });

  let upcomingPayments = explicitDues;
  if (upcomingPayments.length === 0) {
    const derived = [];
    for (const bill of cardBills) {
      if (bill.outstanding > 0 && bill.dueDate) {
        derived.push({
          recordId: bill.recordId,
          sheetId: bill.sheetId,
          id: bill.billId,
          kind: 'Credit card',
          sourceId: bill.cardId,
          dueDate: bill.dueDate,
          amount: bill.outstanding,
          status: bill.status,
        });
      }
    }
    for (const emi of loanSchedule) {
      if (emi.dueDate && !/paid|settled|closed/i.test(emi.status)) {
        derived.push({
          recordId: emi.recordId,
          sheetId: emi.sheetId,
          id: emi.loanId,
          kind: 'Loan EMI',
          sourceId: emi.purpose,
          dueDate: emi.dueDate,
          amount: emi.amount,
          status: emi.status,
        });
      }
    }
    upcomingPayments = derived;
  }
  upcomingPayments.sort((a, b) => String(a.dueDate || '9999').localeCompare(String(b.dueDate || '9999')));

  // 5) Merge saved widget layout with catalog + capability visibility.
  const savedMap = new Map((layoutDoc?.widgets || []).map((w) => [w.id, w]));
  const widgets = WIDGET_CATALOG.map((meta, idx) => {
    const saved = savedMap.get(meta.id);
    return {
      id: meta.id,
      title: meta.title,
      supported: Boolean(capabilities[meta.id]),
      visible: saved ? saved.visible : true,
      order: saved ? saved.order : idx,
      size: saved?.size || meta.defaultSize,
      height: saved?.height || meta.defaultHeight,
      config: saved?.config || {},
    };
  }).sort((a, b) => a.order - b.order);

  // 6) Diagnostics summary
  const issueCounts = {
    error: issues.filter((i) => i.severity === 'error').length,
    warning: issues.filter((i) => i.severity === 'warning').length,
    info: issues.filter((i) => i.severity === 'info').length,
    unsupported: issues.filter((i) => i.issueType === 'unsupported_function').length,
    missingFiles: issues.filter((i) => i.issueType === 'missing_external_file').length,
    brokenRefs: issues.filter((i) => i.issueType === 'broken_reference' || i.issueType === 'circular_reference').length,
    valueMismatches: issues.filter((i) => i.issueType === 'value_mismatch').length,
    totalsMismatches: issues.filter((i) => i.issueType === 'totals_mismatch').length,
    redacted: issues.filter((i) => i.issueType === 'security_redacted').length,
  };

  return {
    workbook: {
      id: String(workbook._id),
      name: workbook.name,
      defaultCurrency: workbook.defaultCurrency,
      lastReconciledAt: workbook.lastReconciledAt,
      lastCalcSummary: workbook.lastCalcSummary || {},
    },
    capabilities,
    widgets,
    filters: {
      month: monthFilter,
      category: filters.category || null,
      q: filters.q || null,
      availableMonths,
      availableCategories: categories.map((c) => ({ id: String(c._id), name: c.name, group: c.group, color: c.color })),
    },
    kpis: {
      totalSpend,
      totalIncome,
      netCashFlow,
      totalCardDue: roundMoney(totalCardDue),
      totalCardBilled: roundMoney(totalCardBilled),
      totalCardPaid: roundMoney(totalCardPaid),
      totalLoanPrincipal: roundMoney(totalLoanPrincipal),
      totalLoanOutstanding: roundMoney(totalLoanOutstanding),
      totalMonthlyEmi: roundMoney(totalMonthlyEmi),
      upcomingTotal: roundMoney(upcomingPayments.reduce((s, p) => s + (p.amount || 0), 0)),
      sheetCount: sheets.length,
      recordCount: allRecords.length,
      linkCount: links.length,
    },
    monthlySeries,
    categorySeries,
    cards: Array.from(cardRollup.values()),
    cardBills,
    loans,
    upcomingPayments,
    diagnostics: {
      counts: issueCounts,
      topIssues: issues.slice(0, 8),
      unresolvedLinks: links.filter((l) => l.status !== 'resolved').slice(0, 8),
    },
  };
}
