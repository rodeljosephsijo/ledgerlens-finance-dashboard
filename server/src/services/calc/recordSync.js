import { Sheet } from '../../models/Sheet.js';
import { SheetRow } from '../../models/SheetRow.js';
import { RecordModel } from '../../models/Record.js';
import { Category } from '../../models/Category.js';
import { parseDateCandidate, toMonthKey } from '../../utils/dateUtils.js';
import { parseNumericValue, roundMoney } from '../../utils/numberUtils.js';
import { normalizeHeader, safeKey } from '../../utils/security.js';

const CATEGORY_PALETTE = [
  '#0d9488', '#2563eb', '#d97706', '#dc2626', '#7c3aed',
  '#059669', '#db2777', '#0891b2', '#65a30d', '#ea580c',
];

function classifyFlowDirection(role, rawType, rawAmount, signConvention, debitVal, creditVal) {
  // Only expense/income ledger sheets contribute to cash-flow spend/income aggregates.
  // Custom tables (like upcoming dues), credit cards, and loans stay 'neutral' to avoid double-counting!
  if (role !== 'expenses' && role !== 'income') {
    return 'neutral';
  }

  if (signConvention === 'separate_debit_credit') {
    if ((debitVal ?? 0) > 0 && !(creditVal > 0)) return 'expense';
    if ((creditVal ?? 0) > 0 && !(debitVal > 0)) return 'income';
  }

  if (rawType !== null && rawType !== undefined && String(rawType).trim() !== '') {
    const t = String(rawType).trim().toLowerCase();
    if (/\b(transfer|self|contra|move|internal)\b/.test(t)) return 'transfer';
    if (/\b(income|salary|credit|cr|deposit|inflow|receipt|dividend|interest|refund|bonus|earning)\b/.test(t)) {
      return 'income';
    }
    if (/\b(expense|debit|dr|withdraw|outflow|spend|payment|purchase|bill|charge|emi)\b/.test(t)) {
      return 'expense';
    }
  }

  if (role === 'income') return 'income';
  if (signConvention === 'negative_is_outflow' && rawAmount !== null) {
    return rawAmount > 0 ? 'income' : 'expense';
  }
  return 'expense';
}

function getEffectiveCellDisplay(cell, colMeta, dateOrder) {
  if (!cell) return null;
  if (cell.redacted) return cell.v;
  const raw = cell.v ?? cell.origV;
  if (raw === null || raw === undefined || raw === '') return null;
  if (colMeta?.dataType === 'date') {
    return parseDateCandidate(raw, cell.z, dateOrder) || cell.displayV || String(raw);
  }
  return cell.displayV ?? raw;
}

/**
 * Rebuild indexed `Record` documents for a single sheet (or entire workbook) from `SheetRow`s,
 * and auto-discover categories from category sheets or category columns without deleting user-added categories!
 */
export async function syncRecordsForSheet(sheetDoc) {
  const rows = await SheetRow.find({ sheetId: sheetDoc._id, kind: 'data' }).sort({ rowIndex: 1 }).lean();
  const cols = sheetDoc.mapping?.columns || [];
  const role = sheetDoc.mapping?.role || 'custom';
  const subRole = sheetDoc.mapping?.subRole || 'other';
  const dateOrder = sheetDoc.layout?.dateOrder || 'DMY';
  const signConvention = sheetDoc.mapping?.signConvention || 'auto';
  const dirColLetter = sheetDoc.mapping?.directionColumn || null;

  const discoveredCategories = new Map(); // norm -> { name, group, code, notes }
  const bulkOps = [];
  const activeRowIds = new Set();

  for (const row of rows) {
    const canonical = {};
    const extra = {};
    const searchTokens = [];

    for (const col of cols) {
      if (col.isRedacted && col.redactionReason === 'sensitive_secret_column') continue;
      if (col.keep === false && !col.canonicalField) continue;

      const cell = row.cells?.[col.colLetter];
      const val = getEffectiveCellDisplay(cell, col, dateOrder);
      if (val !== null && val !== undefined && String(val).trim() !== '') {
        searchTokens.push(String(val));
      }

      if (col.canonicalField) {
        canonical[safeKey(col.canonicalField)] = val;
      } else {
        extra[safeKey(col.header)] = val;
      }
    }

    // Also include any user-added extra fields.
    for (const ef of sheetDoc.extraFields || []) {
      const cell = row.cells?.[ef.colLetter];
      if (!cell) continue;
      const val = cell.displayV ?? cell.v;
      extra[safeKey(ef.label)] = val ?? null;
      if (val !== null && val !== undefined) searchTokens.push(String(val));
    }

    // Compute normalized monetary direction & amounts without ever inventing missing fields.
    const rawAmt = parseNumericValue(canonical.amount);
    const debitVal = parseNumericValue(canonical.debitAmount);
    const creditVal = parseNumericValue(canonical.creditAmount);
    const rawDir = dirColLetter ? (row.cells?.[dirColLetter]?.displayV ?? row.cells?.[dirColLetter]?.v) : canonical.recordType;

    const flowDirection = classifyFlowDirection(role, rawDir, rawAmt, signConvention, debitVal, creditVal);
    let signedAmount = null;
    let absAmount = null;

    if (signConvention === 'separate_debit_credit' && (debitVal !== null || creditVal !== null)) {
      const d = Math.abs(debitVal || 0);
      const c = Math.abs(creditVal || 0);
      if (d > 0 && c === 0) {
        signedAmount = -roundMoney(d);
        absAmount = roundMoney(d);
      } else if (c > 0 && d === 0) {
        signedAmount = roundMoney(c);
        absAmount = roundMoney(c);
      } else {
        signedAmount = roundMoney(c - d);
        absAmount = roundMoney(Math.abs(c - d));
      }
    } else if (rawAmt !== null) {
      absAmount = roundMoney(Math.abs(rawAmt));
      if (flowDirection === 'expense') {
        signedAmount = -absAmount;
      } else if (flowDirection === 'income') {
        signedAmount = absAmount;
      } else {
        signedAmount = roundMoney(rawAmt);
      }
    } else if (canonical.outstandingAmount !== undefined) {
      const outVal = parseNumericValue(canonical.outstandingAmount);
      if (outVal !== null) {
        absAmount = roundMoney(Math.abs(outVal));
        signedAmount = roundMoney(outVal);
      }
    } else if (canonical.emiAmount !== undefined) {
      const emiVal = parseNumericValue(canonical.emiAmount);
      if (emiVal !== null) {
        absAmount = roundMoney(Math.abs(emiVal));
        signedAmount = -absAmount;
      }
    }

    // Resolve primary date / monthKey for timelines & filters.
    const primaryDate =
      (typeof canonical.date === 'string' && canonical.date) ||
      (typeof canonical.dueDate === 'string' && canonical.dueDate) ||
      (typeof canonical.statementMonth === 'string' && canonical.statementMonth) ||
      null;
    const monthKey = toMonthKey(primaryDate);

    // Resolve category label if present.
    const categoryLabel =
      canonical.category !== null && canonical.category !== undefined && String(canonical.category).trim() !== ''
        ? String(canonical.category).trim()
        : null;

    if (subRole === 'categories' && categoryLabel) {
      discoveredCategories.set(normalizeHeader(categoryLabel), {
        name: categoryLabel,
        code: canonical.categoryId || canonical.id || null,
        group: canonical.group || 'General',
        notes: canonical.description || '',
      });
    } else if (categoryLabel && (role === 'expenses' || role === 'income')) {
      const norm = normalizeHeader(categoryLabel);
      if (norm && !discoveredCategories.has(norm)) {
        discoveredCategories.set(norm, {
          name: categoryLabel,
          code: canonical.categoryId || null,
          group: 'Imported',
          notes: '',
        });
      }
    }

    activeRowIds.add(String(row._id));
    bulkOps.push({
      updateOne: {
        filter: { sheetRowId: row._id },
        update: {
          $set: {
            workbookId: sheetDoc.workbookId,
            sheetId: sheetDoc._id,
            sheetRowId: row._id,
            rowIndex: row.rowIndex,
            role,
            subRole,
            sheetName: sheetDoc.name,
            currency: sheetDoc.currencyHint || null,
            canonical,
            extra,
            searchText: searchTokens.join(' ').toLowerCase(),
            dedupKey: row.dedupKey || null,
            recordDate: primaryDate,
            monthKey,
            signedAmount,
            absAmount,
            categoryLabel,
            flowDirection,
          },
        },
        upsert: true,
      },
    });
  }

  // Upsert preserves stable Record _ids across recalculations and custom field edits!
  if (bulkOps.length > 0) {
    await RecordModel.bulkWrite(bulkOps, { ordered: false });
  }
  await RecordModel.deleteMany({
    sheetId: sheetDoc._id,
    sheetRowId: { $nin: rows.map((r) => r._id) },
  });

  // Upsert discovered categories without overwriting user edits.
  if (discoveredCategories.size > 0) {
    const existingCats = await Category.find({ workbookId: sheetDoc.workbookId }).select('normalizedName').lean();
    const existingSet = new Set(existingCats.map((c) => c.normalizedName));
    let colorIdx = existingCats.length;
    const inserts = [];

    for (const [norm, meta] of discoveredCategories.entries()) {
      if (existingSet.has(norm)) continue;
      existingSet.add(norm);
      inserts.push({
        workbookId: sheetDoc.workbookId,
        normalizedName: norm,
        name: meta.name,
        code: meta.code ? String(meta.code) : null,
        group: String(meta.group || 'General'),
        notes: String(meta.notes || ''),
        color: CATEGORY_PALETTE[colorIdx % CATEGORY_PALETTE.length],
        source: 'imported',
        editable: true,
      });
      colorIdx += 1;
    }
    if (inserts.length > 0) {
      await Category.insertMany(inserts, { ordered: false }).catch(() => {});
    }
  }

  return bulkOps.length;
}

export async function syncAllRecordsInWorkbook(workbookId) {
  const sheets = await Sheet.find({ workbookId });
  let total = 0;
  for (const s of sheets) {
    total += await syncRecordsForSheet(s);
  }
  return total;
}
