import { colIndexToLetter } from '../../utils/excelCoords.js';
import { isDateFormat } from '../../utils/dateUtils.js';

const TOTAL_LABEL_RE = /^(?:grand\s+|sub\s*|net\s+)?(total|subtotal|sum|average|avg|min|max|median|balance|ending\s+balance|closing\s+balance|amount\s+total)s?\b/i;
const AGG_FORMULA_RE = /\b(SUM|SUMIF|SUMIFS|SUBTOTAL|AVERAGE|AVERAGEIF|AVERAGEIFS|COUNT|COUNTA|COUNTIF|COUNTIFS|MIN|MAX)\s*\(/i;

function isCellNonEmpty(cell) {
  if (!cell) return false;
  if (cell.f) return true;
  if (cell.v === null || cell.v === undefined) return false;
  return String(cell.v).trim() !== '';
}

function buildMergeMap(merges) {
  const wideRowMerges = new Map(); // row -> max col span
  const mergedCellSet = new Set();
  for (const m of merges || []) {
    const colSpan = m.e.c - m.s.c + 1;
    const prev = wideRowMerges.get(m.s.r) || 1;
    if (colSpan > prev) wideRowMerges.set(m.s.r, colSpan);
    for (let r = m.s.r; r <= m.e.r; r += 1) {
      for (let c = m.s.c; c <= m.e.c; c += 1) {
        if (r !== m.s.r || c !== m.s.c) mergedCellSet.add(`${r}:${c}`);
      }
    }
  }
  return { wideRowMerges, mergedCellSet };
}

function getRowValues(parsedSheet, rowIndex) {
  const rowMap = parsedSheet.rows.get(rowIndex);
  if (!rowMap) return [];
  return Object.values(rowMap).filter(isCellNonEmpty);
}

function isRowTextLike(cell) {
  if (!cell || cell.f) return false;
  if (cell.t === 'n' || cell.t === 'b' || cell.t === 'e') return false;
  const s = String(cell.v ?? '').trim();
  if (!s) return false;
  // Pure formatted numbers/currency aren't headers.
  if (/^[₹$€£¥+\-\s()0-9.,%]+$/.test(s)) return false;
  // ISO or slash dates aren't headers.
  if (/^\d{4}-\d{2}-\d{2}$/.test(s) || /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(s)) return false;
  return s.length <= 60;
}

function looksLikeDataCell(cell) {
  if (!cell) return false;
  if (cell.f) return true;
  if (cell.t === 'n' || cell.t === 'b') return true;
  if (cell.t === 'n' && isDateFormat(cell.z)) return true;
  const s = String(cell.v ?? '').trim();
  if (!s) return false;
  if (/^\d{4}-\d{2}(-\d{2})?$/.test(s)) return true;
  if (/^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(s)) return true;
  if (/^[A-Z]{2,6}[-_]\d+$/i.test(s)) return true;
  if (/^[₹$€£¥(\-\s]*\d[\d,]*(\.\d+)?\)?%?$/.test(s)) return true;
  return false;
}

function scoreHeaderCandidate(parsedSheet, r, maxWidth, mergeMap) {
  const cells = getRowValues(parsedSheet, r);
  if (cells.length < 2) return -100;

  // Reject wide merged title banner rows.
  const wideSpan = mergeMap.wideRowMerges.get(r) || 1;
  if (wideSpan >= Math.max(3, Math.floor(maxWidth * 0.6))) return -80;

  // Reject rows dominated by formulas (usually KPI/summary rows, not headers).
  const formulaRatio = cells.filter((c) => Boolean(c.f)).length / cells.length;
  if (formulaRatio > 0.35) return -50;

  const textCells = cells.filter(isRowTextLike);
  const textRatio = textCells.length / cells.length;
  if (textRatio < 0.55) return -30;

  const uniqueTexts = new Set(textCells.map((c) => String(c.v).trim().toLowerCase()));
  const uniqueRatio = textCells.length > 0 ? uniqueTexts.size / textCells.length : 0;

  // Width coverage relative to widest row in sheet.
  const widthRatio = maxWidth > 0 ? cells.length / maxWidth : 0;

  // Look ahead for consecutive populated rows resembling data.
  let nextRowScore = 0;
  let populatedAfter = 0;
  for (let nr = r + 1; nr <= Math.min(parsedSheet.maxRowIndex, r + 6); nr += 1) {
    const nextCells = getRowValues(parsedSheet, nr);
    if (nextCells.length >= Math.max(2, Math.floor(cells.length * 0.5))) {
      populatedAfter += 1;
      if (nr === r + 1) {
        const dataRatio = nextCells.filter(looksLikeDataCell).length / nextCells.length;
        const avgNextWidth = nextCells.length / cells.length;
        nextRowScore += dataRatio * 35 + Math.min(avgNextWidth, 1.2) * 15;
        // Penalize if the next row also looks 100% like short bold headers without numbers/dates/formulas.
        const nextFormulas = nextCells.filter((c) => Boolean(c.f)).length;
        if (dataRatio === 0 && nextFormulas === 0) nextRowScore -= 5;
      }
    }
  }

  // Visual hints: bold text, fill color, frozen row boundary.
  const boldRatio = cells.filter((c) => c.bold).length / cells.length;
  const fillRatio = cells.filter((c) => Boolean(c.fillColor)).length / cells.length;
  const frozenBonus = parsedSheet.frozenRows === r + 1 ? 12 : 0;

  // Earlier rows get a gentle tie-breaker bonus.
  const positionBonus = Math.max(0, 8 - r * 0.35);

  // Average header text length (headers are concise).
  const avgLen = textCells.reduce((acc, c) => acc + String(c.v).trim().length, 0) / Math.max(1, textCells.length);
  const lengthBonus = avgLen <= 28 ? 8 : avgLen <= 45 ? 2 : -10;

  // Penalty if this row looks like a totals row.
  const hasTotalLabel = cells.some((c) => TOTAL_LABEL_RE.test(String(c.v ?? '').trim()));
  const totalPenalty = hasTotalLabel ? -40 : 0;

  return (
    widthRatio * 40 +
    textRatio * 30 +
    uniqueRatio * 20 +
    nextRowScore +
    populatedAfter * 4 +
    boldRatio * 10 +
    fillRatio * 10 +
    frozenBonus +
    positionBonus +
    lengthBonus +
    totalPenalty
  );
}

/**
 * Detect whether a sheet is `tabular`, `summary_kv`, or `mixed`, plus its header row & totals rows.
 */
export function detectSheetStructure(parsedSheet, overrideHeaderRowIndex = undefined) {
  const mergeMap = buildMergeMap(parsedSheet.merges);

  const populatedRows = [];
  let maxWidth = 0;
  for (let r = 0; r <= parsedSheet.maxRowIndex; r += 1) {
    const cells = getRowValues(parsedSheet, r);
    if (cells.length > 0) {
      populatedRows.push(r);
      if (cells.length > maxWidth) maxWidth = cells.length;
    }
  }

  // Empty sheet
  if (populatedRows.length === 0) {
    return {
      mode: 'summary_kv',
      headerRowIndex: null,
      dataStartRow: null,
      dataEndRow: null,
      totalsRowIndices: [],
      blankRowIndices: [],
      headerConfidence: 0,
      candidateScores: [],
    };
  }

  // Check if sheet is dominated by 2-column key-value / dashboard / KPI layout.
  const twoColOrLessRatio = populatedRows.filter((r) => getRowValues(parsedSheet, r).length <= 2).length / populatedRows.length;
  const formulaRowCount = populatedRows.filter((r) => getRowValues(parsedSheet, r).some((c) => Boolean(c.f))).length;
  const hyperlinkRowCount = populatedRows.filter((r) => getRowValues(parsedSheet, r).some((c) => Boolean(c.l))).length;

  let headerRowIndex = null;
  let headerConfidence = 0;
  const candidateScores = [];

  if (overrideHeaderRowIndex !== undefined) {
    headerRowIndex = overrideHeaderRowIndex;
    headerConfidence = 1;
  } else {
    const scanLimit = Math.min(parsedSheet.maxRowIndex, 35);
    let bestScore = -Infinity;
    for (let r = 0; r <= scanLimit; r += 1) {
      const s = scoreHeaderCandidate(parsedSheet, r, maxWidth, mergeMap);
      if (s > -100) candidateScores.push({ rowIndex: r, score: Math.round(s * 10) / 10 });
      if (s > bestScore) {
        bestScore = s;
        headerRowIndex = r;
      }
    }

    // Determine whether this is truly a tabular sheet or a summary/KPI/mixed sheet.
    const isNarrowDashboard =
      maxWidth <= 2 &&
      (formulaRowCount >= 2 || hyperlinkRowCount >= 2 || populatedRows.length >= 6) &&
      twoColOrLessRatio >= 0.85;

    // Also check if rows below candidate header share consistent width and lack alternating mini-tables.
    const headerCells = headerRowIndex !== null ? getRowValues(parsedSheet, headerRowIndex) : [];
    const headerWidth = headerCells.length;

    let multiSectionSignal = false;
    if (headerRowIndex !== null && maxWidth <= 3) {
      let midRowHeaders = 0;
      for (let r = headerRowIndex + 2; r <= parsedSheet.maxRowIndex; r += 1) {
        const rc = getRowValues(parsedSheet, r);
        if (rc.length >= 2 && rc.every((c) => isRowTextLike(c))) midRowHeaders += 1;
      }
      if (midRowHeaders >= 2) multiSectionSignal = true;
    }

    if (isNarrowDashboard || bestScore < 65 || headerWidth < 2 || multiSectionSignal) {
      return {
        mode: formulaRowCount > 0 && maxWidth <= 3 ? 'summary_kv' : 'mixed',
        headerRowIndex: null,
        dataStartRow: null,
        dataEndRow: null,
        totalsRowIndices: [],
        blankRowIndices: findBlankRows(parsedSheet, 0, parsedSheet.maxRowIndex),
        headerConfidence: 0,
        candidateScores: candidateScores.slice(0, 5),
      };
    }

    headerConfidence = Math.min(1, Math.max(0.4, bestScore / 135));
  }

  // Handle explicit null override (user switches sheet to summary/non-tabular mode).
  if (headerRowIndex === null) {
    return {
      mode: 'summary_kv',
      headerRowIndex: null,
      dataStartRow: null,
      dataEndRow: null,
      totalsRowIndices: [],
      blankRowIndices: findBlankRows(parsedSheet, 0, parsedSheet.maxRowIndex),
      headerConfidence: 1,
      candidateScores: candidateScores.slice(0, 5),
    };
  }

  // Classify rows below header: data, blank, or totals.
  const dataStartRow = headerRowIndex + 1;
  const blankRowIndices = [];
  const totalsRowIndices = [];
  const dataRowIndices = [];

  for (let r = dataStartRow; r <= parsedSheet.maxRowIndex; r += 1) {
    const cells = getRowValues(parsedSheet, r);
    if (cells.length === 0) {
      blankRowIndices.push(r);
      continue;
    }

    const rowLooksTotal = isTotalsRow(cells, headerRowIndex, r, parsedSheet.maxRowIndex, dataRowIndices.length);
    if (rowLooksTotal) {
      totalsRowIndices.push(r);
    } else {
      dataRowIndices.push(r);
    }
  }

  const dataEndRow = dataRowIndices.length > 0 ? dataRowIndices[dataRowIndices.length - 1] : dataStartRow - 1;

  return {
    mode: 'tabular',
    headerRowIndex,
    dataStartRow,
    dataEndRow,
    totalsRowIndices,
    blankRowIndices,
    dataRowIndices,
    headerConfidence: Math.round(headerConfidence * 100) / 100,
    candidateScores: candidateScores.slice(0, 5),
  };
}

function findBlankRows(parsedSheet, start, end) {
  const blanks = [];
  for (let r = start; r <= end; r += 1) {
    if (getRowValues(parsedSheet, r).length === 0) blanks.push(r);
  }
  return blanks;
}

function isTotalsRow(cells, headerRowIndex, rowIndex, maxRowIndex, dataRowsSeen) {
  if (dataRowsSeen < 1) return false;

  const hasAggFormula = cells.some((c) => c.f && AGG_FORMULA_RE.test(c.f));
  const textLabelMatch = cells.some((c) => {
    if (c.f || c.t === 'n') return false;
    const s = String(c.v ?? '').trim();
    return s.length > 0 && s.length <= 30 && TOTAL_LABEL_RE.test(s);
  });

  // Strong indicator: explicit total/subtotal label + either agg formula or near end of sheet.
  if (textLabelMatch && (hasAggFormula || rowIndex >= maxRowIndex - 3)) return true;

  // Another strong indicator: label in first 2 text cols saying Total/Grand Total/Subtotal even with empty formula cells.
  const firstTwoLabels = cells
    .filter((c) => c.colIndex <= 2 && !c.f && c.t !== 'n')
    .map((c) => String(c.v ?? '').trim());
  if (firstTwoLabels.some((s) => /^(grand\s+)?(sub\s*)?total$/i.test(s) || /^totals?$/i.test(s))) {
    return true;
  }

  // Aggregation formula without label when it sits near the bottom and references multiple rows above.
  if (hasAggFormula && rowIndex >= maxRowIndex - 2) {
    const formulaSpanMatch = cells.some((c) => {
      if (!c.f) return false;
      const m = /\b(SUM|SUBTOTAL|AVERAGE)\s*\(\s*\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)/i.exec(c.f);
      if (!m) return false;
      const r1 = Number(m[2]) - 1;
      const r2 = Number(m[3]) - 1;
      return r1 >= headerRowIndex && r2 < rowIndex && r2 >= r1;
    });
    if (formulaSpanMatch) return true;
  }

  return false;
}

/**
 * Extract normalized column headers list for a detected tabular header row.
 */
export function extractColumnsFromHeader(parsedSheet, headerRowIndex) {
  if (headerRowIndex === null || headerRowIndex === undefined) return [];
  const rowMap = parsedSheet.rows.get(headerRowIndex) || {};
  const cols = [];
  for (let c = 0; c <= parsedSheet.maxColIndex; c += 1) {
    const colLetter = colIndexToLetter(c);
    const cell = rowMap[colLetter];
    const hasDataInCol = checkColumnHasData(parsedSheet, colLetter, headerRowIndex + 1);
    const rawHeader = cell ? String(cell.displayV ?? cell.v ?? '').trim() : '';
    if (!rawHeader && !hasDataInCol) continue;
    cols.push({
      colIndex: c,
      colLetter,
      header: rawHeader || `Column ${colLetter}`,
    });
  }
  return cols;
}

function checkColumnHasData(parsedSheet, colLetter, startRow) {
  for (let r = startRow; r <= parsedSheet.maxRowIndex; r += 1) {
    const cell = parsedSheet.rows.get(r)?.[colLetter];
    if (isCellNonEmpty(cell)) return true;
  }
  return false;
}
