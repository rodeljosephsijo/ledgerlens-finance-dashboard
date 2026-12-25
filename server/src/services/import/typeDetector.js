import { detectDateOrder, isDateFormat, parseDateCandidate } from '../../utils/dateUtils.js';
import { detectCurrency, parseNumericValue } from '../../utils/numberUtils.js';
import { normalizeHeader, isSensitiveSecretHeader, isFullCardNumberHeader } from '../../utils/security.js';
import { isErrorString } from '../../utils/excelCoords.js';

/**
 * Infer data type, currency, date order ambiguity, formula usage, and key candidacy per column.
 */
export function detectColumnTypes(parsedSheet, columns, structure) {
  const dataRows = structure.dataRowIndices || [];
  let sheetCurrencyCounts = {};
  let sheetDateAmbiguous = false;
  let sheetDateOrder = 'DMY';

  const enriched = columns.map((col) => {
    const cells = dataRows
      .map((r) => parsedSheet.rows.get(r)?.[col.colLetter])
      .filter((c) => c !== undefined && c !== null);

    const nonEmpty = cells.filter(
      (c) => (c.v !== null && c.v !== undefined && String(c.v).trim() !== '') || Boolean(c.f) || Boolean(c.l)
    );
    const formats = nonEmpty.map((c) => c.z || '').filter(Boolean);
    const sampleRaw = nonEmpty.map((c) => c.displayV ?? c.v).filter((v) => v !== null && v !== undefined && v !== '');

    const hasFormulas = nonEmpty.some((c) => Boolean(c.f));
    const hasHyperlinks = nonEmpty.some((c) => Boolean(c.l));
    const hasErrors = nonEmpty.some((c) => c.t === 'e' || isErrorString(c.v));
    const isRedacted =
      isSensitiveSecretHeader(col.header) ||
      isFullCardNumberHeader(col.header) ||
      nonEmpty.some((c) => Boolean(c.redacted));

    const currency = detectCurrency(col.header, formats, sampleRaw);
    if (currency) {
      sheetCurrencyCounts[currency] = (sheetCurrencyCounts[currency] || 0) + 1;
    }

    const headerNorm = normalizeHeader(col.header);
    const headerSuggestsDate = /\b(date|dob|due|month|statement\s*month|period|paid\s*on|timestamp)\b/i.test(headerNorm);
    const headerSuggestsId = /\b(id|code|ref|reference|number|no|sku|txn|bill|emi|loan|card|account)\b/i.test(headerNorm)
      && !/\b(amount|balance|total|count|months|day|days|digits|last\s*4|limit|rate|tenure|paid)\b/i.test(headerNorm);
    const headerSuggestsMoney = /\b(amount|amt|price|cost|spend|expense|income|salary|debit|credit|billed|paid|outstanding|due|balance|principal|emi|limit|fee|tax|value|inr|usd|eur|gbp)\b/i.test(headerNorm)
      && !/\b(id|status|date|day|days|months|count|emis?\s*paid|paid\s*on|note|notes|type|category)\b/i.test(headerNorm);

    let dataType = 'empty';
    let columnDateOrder = 'DMY';
    let columnDateAmbiguous = false;

    if (nonEmpty.length === 0) {
      dataType = isRedacted ? 'string' : 'empty';
    } else if (hasHyperlinks && nonEmpty.filter((c) => Boolean(c.l)).length >= nonEmpty.length * 0.6) {
      dataType = 'hyperlink';
    } else {
      let numCount = 0;
      let percentCount = 0;
      let dateCount = 0;
      let boolCount = 0;
      let errCount = 0;
      let strCount = 0;

      const dateStrings = [];
      for (const c of nonEmpty) {
        if (c.t === 'e' || isErrorString(c.v)) {
          errCount += 1;
          continue;
        }
        if (c.t === 'b' || (typeof c.v === 'string' && /^(true|false|yes|no|y|n)$/i.test(c.v.trim()))) {
          boolCount += 1;
          continue;
        }
        if (c.t === 'n' && isDateFormat(c.z)) {
          dateCount += 1;
          continue;
        }
        if (typeof c.v === 'string') {
          dateStrings.push(c.v);
        }
        const dt = parseDateCandidate(c.v, c.z, 'DMY');
        if (dt && (typeof c.v !== 'number' || isDateFormat(c.z))) {
          dateCount += 1;
          continue;
        }
        if (typeof c.z === 'string' && c.z.includes('%')) {
          percentCount += 1;
          continue;
        }
        if (typeof c.v === 'string' && c.v.trim().endsWith('%') && parseNumericValue(c.v) !== null) {
          percentCount += 1;
          continue;
        }
        const num = parseNumericValue(c.v);
        if (num !== null) {
          numCount += 1;
          continue;
        }
        strCount += 1;
      }

      const total = nonEmpty.length;
      if (errCount >= total * 0.6) {
        dataType = 'error';
      } else if (dateCount >= total * 0.6 || (headerSuggestsDate && dateCount >= total * 0.4)) {
        dataType = 'date';
        const dOrder = detectDateOrder(dateStrings);
        columnDateOrder = dOrder.order;
        columnDateAmbiguous = dOrder.ambiguous;
        if (dOrder.ambiguous) sheetDateAmbiguous = true;
        if (dOrder.order === 'MDY') sheetDateOrder = 'MDY';
      } else if (percentCount >= total * 0.6) {
        dataType = 'percentage';
      } else if (boolCount >= total * 0.7) {
        dataType = 'boolean';
      } else if (numCount >= total * 0.6) {
        dataType = currency || headerSuggestsMoney ? 'currency' : 'number';
      } else if (strCount >= total * 0.6) {
        const distinct = new Set(nonEmpty.map((c) => String(c.displayV ?? c.v ?? '').trim().toLowerCase()));
        if (headerSuggestsId && distinct.size === nonEmpty.length && nonEmpty.length >= 1) {
          dataType = 'id';
        } else {
          dataType = 'string';
        }
      } else if (hasErrors && errCount > 0 && numCount + dateCount + strCount === 0) {
        dataType = 'error';
      } else {
        dataType = 'mixed';
      }
    }

    // Unique non-empty values indicate candidate primary key column.
    const stringVals = nonEmpty.map((c) => String(c.displayV ?? c.v ?? '').trim()).filter(Boolean);
    const uniqueCount = new Set(stringVals.map((s) => s.toLowerCase())).size;
    const isKeyCandidate =
      !isRedacted &&
      nonEmpty.length >= 1 &&
      uniqueCount === stringVals.length &&
      (dataType === 'id' || headerSuggestsId) &&
      dataType !== 'currency' &&
      dataType !== 'date';

    return {
      ...col,
      normalizedHeader: headerNorm,
      dataType,
      currency,
      hasFormulas,
      numberFormat: formats[0] || '',
      isKeyCandidate,
      isRedacted,
      redactionReason: isSensitiveSecretHeader(col.header)
        ? 'sensitive_secret_column'
        : isFullCardNumberHeader(col.header)
          ? 'full_card_number_masked'
          : nonEmpty.some((c) => Boolean(c.redacted))
            ? 'full_card_number_masked'
            : null,
      dateOrder: columnDateOrder,
      dateOrderAmbiguous: columnDateAmbiguous,
      sampleValues: nonEmpty.slice(0, 3).map((c) => (c.redacted ? c.v : (c.displayV ?? c.v))),
    };
  });

  // Dominant currency across columns of this sheet.
  let currencyHint = null;
  let maxCount = 0;
  for (const [code, count] of Object.entries(sheetCurrencyCounts)) {
    if (count > maxCount) {
      maxCount = count;
      currencyHint = code;
    }
  }

  return {
    columns: enriched,
    currencyHint,
    dateOrder: sheetDateOrder,
    dateOrderAmbiguous: sheetDateAmbiguous,
  };
}
