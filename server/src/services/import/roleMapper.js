import { normalizeHeader } from '../../utils/security.js';

/**
 * Generic semantic dictionary for suggesting canonical fields and sheet roles.
 * Never hardcodes any specific workbook's sheet names, columns, or categories.
 */
const FIELD_PATTERNS = {
  id: [/^(id|record\s*id|row\s*id|txn\s*id|transaction\s*id|entry\s*id|ref|ref\s*id|reference|bill\s*id|statement\s*id|loan\s*id|emi\s*id|due\s*id|card\s*id|account\s*id|category\s*id|cat\s*id)$/i],
  date: [/\b(txn\s*date|transaction\s*date|entry\s*date|posting\s*date|value\s*date|start\s*date|date)\b/i],
  dueDate: [/\b(due\s*date|payment\s*due|next\s*due|maturity\s*date|payable\s*by)\b/i],
  statementMonth: [/\b(statement\s*month|billing\s*month|bill\s*month|billing\s*period|statement\s*period|month|period)\b/i],
  amount: [/^(amount|amt|value|total\s*amount|txn\s*amount|transaction\s*amount|net\s*amount|sum|spend|expense\s*amount|income\s*amount)$/i, /\b(amount|amt)\b(?!.*\b(emi|billed|paid|due|outstanding|principal|debit|credit)\b)/i],
  debitAmount: [/\b(debit|withdrawal|outflow|spent|paid\s*out|dr\s*amount|dr)\b/i],
  creditAmount: [/\b(credit|deposit|inflow|received|cr\s*amount|cr)\b/i],
  recordType: [/\b(type|txn\s*type|transaction\s*type|flow|direction|dr\s*cr|kind|entry\s*type)\b/i],
  categoryId: [/\b(category\s*id|cat\s*id|cat\s*code)\b/i],
  category: [/\b(category\s*name|category|expense\s*type|spending\s*group|bucket|tag)\b/i],
  group: [/\b(group|parent\s*category|super\s*category|section|class)\b/i],
  accountId: [/\b(account\s*id|acct\s*id|acc\s*id|bank\s*id)\b/i],
  account: [/\b(account\s*name|account|bank|wallet|source\s*account|payment\s*method|mode)\b/i],
  description: [/\b(note|notes|description|desc|memo|narration|particulars|merchant|payee|vendor|details|purpose|remarks)\b/i],
  cardId: [/\b(card\s*id|cc\s*id)\b/i],
  cardName: [/\b(nickname|card\s*name|card\s*label|card\s*holder|issuer)\b/i],
  network: [/\b(network|brand|scheme|card\s*type)\b/i],
  last4: [/\b(last\s*4|last\s*four|ending\s*digits?|masked\s*number|card\s*suffix|digits)\b/i],
  statementDay: [/\b(statement\s*day|billing\s*day|bill\s*gen\s*day|cycle\s*day)\b/i],
  dueDay: [/\b(due\s*day|payment\s*day)\b/i],
  creditLimit: [/\b(credit\s*limit|limit)\b/i],
  billedAmount: [/\b(billed|bill\s*amount|statement\s*amount|statement\s*total|total\s*due|invoice\s*amount)\b/i],
  paidAmount: [/\b(paid\s*amount|amount\s*paid|paid|repaid|settled)\b/i],
  outstandingAmount: [/\b(outstanding|outstanding\s*principal|outstanding\s*balance|balance\s*due|remaining\s*balance|remaining|amount\s*due|unpaid|current\s*balance|balance)\b/i],
  loanId: [/\b(loan\s*id|facility\s*id)\b/i],
  lender: [/\b(lender|creditor|institution|financier|bank\s*name)\b/i],
  principal: [/\b(original\s*principal|principal\s*amount|loan\s*amount|sanctioned|principal)\b/i],
  emiAmount: [/\b(emi\s*amount|emi|monthly\s*installment|installment|monthly\s*payment)\b/i],
  tenureMonths: [/\b(tenure|term|months|duration|total\s*emis?|installments?)\b/i],
  emisPaid: [/\b(emis?\s*paid|installments?\s*paid|payments?\s*made|paid\s*count)\b/i],
  interestRate: [/\b(interest\s*rate|apr|roi|rate)\b/i],
  status: [/\b(status|state|payment\s*status|paid\s*status)\b/i],
  sourceId: [/\b(source\s*id|linked\s*id|origin\s*id|ref\s*id)\b/i],
  editable: [/\b(editable|locked|system)\b/i],
};

function matchField(col) {
  if (col.isRedacted) return null;
  const h = col.normalizedHeader || normalizeHeader(col.header);
  if (!h) return null;

  // Ordered priority checks so specific names beat generic names.
  const orderedFields = [
    'dueDate',
    'statementMonth',
    'categoryId',
    'accountId',
    'cardId',
    'loanId',
    'sourceId',
    'emiAmount',
    'emisPaid',
    'tenureMonths',
    'billedAmount',
    'outstandingAmount',
    'paidAmount',
    'debitAmount',
    'creditAmount',
    'principal',
    'creditLimit',
    'interestRate',
    'statementDay',
    'dueDay',
    'last4',
    'network',
    'cardName',
    'lender',
    'recordType',
    'category',
    'group',
    'account',
    'description',
    'status',
    'editable',
    'date',
    'amount',
    'id',
  ];

  for (const field of orderedFields) {
    // Avoid mapping numeric "paid" as date, or hyperlink columns as amounts.
    if (field === 'paidAmount' && col.dataType === 'date') continue;
    if ((field === 'amount' || field === 'billedAmount' || field === 'paidAmount' || field === 'outstandingAmount' || field === 'principal' || field === 'emiAmount') && (col.dataType === 'string' || col.dataType === 'hyperlink' || col.dataType === 'date')) {
      continue;
    }
    if ((field === 'date' || field === 'dueDate') && col.dataType === 'currency') continue;
    if (field === 'cardName' && col.dataType === 'currency') continue;

    if (FIELD_PATTERNS[field].some((re) => re.test(h))) {
      return field;
    }
  }
  return null;
}

/**
 * Suggest sheet role (strictly one of the 5 user-specified roles), subRole,
 * canonical column mappings, directionColumn, signConvention, and dedup key candidates.
 */
export function suggestSheetMapping(parsedSheet, structure, columns) {
  if (structure.mode !== 'tabular') {
    return {
      role: 'custom',
      subRole: 'summary',
      columns: columns.map((c) => ({ ...c, canonicalField: null, keep: true })),
      directionColumn: null,
      signConvention: 'auto',
      dedupKeyColumns: [],
      confidence: 0.9,
    };
  }

  const nameNorm = normalizeHeader(parsedSheet.name);
  const usedFields = new Set();
  const mappedColumns = columns.map((col) => {
    let field = matchField(col);
    // Avoid assigning duplicate canonical fields unless distinct columns warrant keeping as extra.
    if (field && usedFields.has(field)) {
      field = null;
    } else if (field) {
      usedFields.add(field);
    }
    return {
      ...col,
      canonicalField: field,
      keep: true, // Always keep unknown columns!
    };
  });

  const hasField = (f) => mappedColumns.some((c) => c.canonicalField === f);
  const findCol = (f) => mappedColumns.find((c) => c.canonicalField === f);

  // Sample distinct values in direction/recordType column (if present).
  const dirCol = findCol('recordType');
  let directionValues = [];
  if (dirCol) {
    const set = new Set();
    for (const r of structure.dataRowIndices || []) {
      const val = parsedSheet.rows.get(r)?.[dirCol.colLetter]?.v;
      if (val !== null && val !== undefined && String(val).trim() !== '') {
        set.add(String(val).trim().toLowerCase());
      }
    }
    directionValues = Array.from(set);
  }

  const hasMixedFlow = directionValues.some((v) => /income|credit|deposit|salary|inflow|receipt/i.test(v))
    && directionValues.some((v) => /expense|debit|withdraw|spend|outflow|payment/i.test(v));
  const hasSeparateDebitCredit = hasField('debitAmount') && hasField('creditAmount');

  // Score the 5 roles generically from schema & column signals (+ mild sheet name hint).
  let role = 'custom';
  let subRole = 'other';
  let confidence = 0.5;

  const isCardAccountSchema =
    hasField('last4') ||
    hasField('network') ||
    hasField('statementDay') ||
    hasField('creditLimit') ||
    (hasField('cardId') && hasField('cardName') && !hasField('billedAmount') && !hasField('statementMonth') && !hasField('dueDate'));
  const isCardBillSchema =
    !isCardAccountSchema &&
    (hasField('billedAmount') || hasField('cardId') || /\b(card\s*bill|statement)\b/.test(nameNorm)) &&
    (hasField('billedAmount') || hasField('outstandingAmount') || hasField('statementMonth') || hasField('dueDate'));
  const hasScheduleSignal =
    /\b(schedule|amortiz|repayment|installment|emi\s*schedule)\b/.test(nameNorm) ||
    (hasField('dueDate') && hasField('emiAmount') && !hasField('tenureMonths') && !hasField('emisPaid'));
  const isLoanScheduleSchema =
    hasField('emiAmount') && hasField('dueDate') && (hasScheduleSignal || !hasField('principal'));
  const isLoanAccountSchema =
    !isLoanScheduleSchema &&
    (hasField('loanId') || hasField('tenureMonths') || hasField('emisPaid') || (hasField('principal') && hasField('emiAmount')));
  const isUpcomingDuesSchema = hasField('dueDate') && (hasField('outstandingAmount') || hasField('amount')) && hasField('sourceId');
  const isCategoryRefSchema = (hasField('category') || hasField('categoryId') || /\bcategor/.test(nameNorm)) && !hasField('amount') && !hasField('debitAmount') && !hasField('date');
  const isAccountRefSchema =
    (hasField('accountId') || /\baccounts?|wallets?|bank\s*accounts?\b/.test(nameNorm)) &&
    !hasField('date') &&
    !hasField('debitAmount') &&
    !hasField('billedAmount') &&
    !hasField('emiAmount') &&
    !hasField('tenureMonths');

  if (isUpcomingDuesSchema || (/\bupcoming|dues|reminders?\b/.test(nameNorm) && hasField('dueDate'))) {
    role = 'custom';
    subRole = 'upcoming_dues';
    confidence = 0.88;
  } else if (isAccountRefSchema) {
    role = 'custom';
    subRole = 'accounts';
    confidence = 0.88;
  } else if (isCardBillSchema) {
    role = 'credit_cards';
    subRole = 'card_bill';
    confidence = 0.92;
  } else if (isCardAccountSchema) {
    role = 'credit_cards';
    subRole = 'card_account';
    confidence = 0.92;
  } else if (isLoanScheduleSchema) {
    role = 'loans';
    subRole = 'loan_schedule';
    confidence = 0.92;
  } else if (isLoanAccountSchema) {
    role = 'loans';
    subRole = 'loan_account';
    confidence = 0.93;
  } else if (isCategoryRefSchema) {
    role = 'custom';
    subRole = 'categories';
    confidence = 0.86;
  } else if ((hasField('amount') || hasSeparateDebitCredit) && (hasField('date') || hasField('category') || hasField('description'))) {
    if (/\bincome|salary|earnings|revenue|receipts?\b/.test(nameNorm) && !hasMixedFlow) {
      role = 'income';
      subRole = 'income_list';
      confidence = 0.86;
    } else if (hasMixedFlow || hasSeparateDebitCredit) {
      role = 'expenses';
      subRole = 'transactions_mixed';
      confidence = 0.89;
    } else if (/\bexpense|spend|ledger|transaction|cashbook|bank|statement|register|log\b/.test(nameNorm)) {
      role = 'expenses';
      subRole = 'expenses_list';
      confidence = 0.84;
    } else {
      role = 'expenses';
      subRole = 'expenses_list';
      confidence = 0.65;
    }
  } else {
    role = 'custom';
    subRole = 'other';
    confidence = 0.55;
  }

  // Detect sign convention for monetary amount column.
  let signConvention = 'auto';
  if (hasSeparateDebitCredit) {
    signConvention = 'separate_debit_credit';
  } else {
    const amtCol = findCol('amount');
    if (amtCol) {
      let negCount = 0;
      let posCount = 0;
      for (const r of structure.dataRowIndices || []) {
        const val = parsedSheet.rows.get(r)?.[amtCol.colLetter]?.v;
        if (typeof val === 'number') {
          if (val < 0) negCount += 1;
          else if (val > 0) posCount += 1;
        }
      }
      if (negCount > 0 && (hasMixedFlow || negCount >= posCount)) {
        signConvention = 'negative_is_outflow';
      } else if (role === 'expenses' && negCount === 0 && posCount > 0 && !hasMixedFlow) {
        signConvention = 'positive_is_outflow';
      }
    }
  }

  // Suggest dedup key columns: prefer unique ID column, else natural composite key.
  const keyCandidate = mappedColumns.find((c) => c.isKeyCandidate && c.canonicalField === 'id')
    || mappedColumns.find((c) => c.isKeyCandidate);

  let dedupKeyColumns = [];
  if (keyCandidate) {
    dedupKeyColumns = [keyCandidate.colLetter];
  } else {
    const natural = ['date', 'dueDate', 'statementMonth', 'amount', 'debitAmount', 'creditAmount', 'description', 'category', 'cardId', 'loanId']
      .map((f) => findCol(f)?.colLetter)
      .filter(Boolean);
    dedupKeyColumns = natural.slice(0, 4);
  }

  // Ensure card bill `outstandingAmount` maps cleanly if named e.g. "Outstanding".
  return {
    role,
    subRole,
    columns: mappedColumns,
    directionColumn: dirCol ? dirCol.colLetter : null,
    signConvention,
    dedupKeyColumns,
    conflictMode: 'skip',
    confidence,
  };
}
