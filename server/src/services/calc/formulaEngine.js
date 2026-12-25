import { HyperFormula, DetailedCellError } from 'hyperformula';
import {
  analyzeFormula,
  colIndexToLetter,
  colLetterToIndex,
  coordsToCellRef,
  expandRangeEndRowInFormula,
  isErrorString,
  normalizeFormulaForHyperFormula,
  rewriteFormulaReferences,
} from '../../utils/excelCoords.js';
import { excelSerialToIso, isDateFormat, isoToExcelSerial } from '../../utils/dateUtils.js';
import { parseNumericValue, roundMoney } from '../../utils/numberUtils.js';
import { Sheet } from '../../models/Sheet.js';
import { SheetRow } from '../../models/SheetRow.js';
import { SourceFile } from '../../models/SourceFile.js';
import { Link } from '../../models/Link.js';
import { FormulaIssue } from '../../models/FormulaIssue.js';
import { Workbook } from '../../models/Workbook.js';

let cachedSupportedFns = null;
export function getSupportedFunctions() {
  if (!cachedSupportedFns) {
    try {
      const list = HyperFormula.getRegisteredFunctionNames('enGB');
      cachedSupportedFns = new Set(list.map((f) => String(f).toUpperCase()));
    } catch {
      cachedSupportedFns = new Set([
        'SUM', 'SUMIF', 'SUMIFS', 'AVERAGE', 'COUNT', 'COUNTA', 'COUNTIF', 'COUNTIFS',
        'MIN', 'MAX', 'IF', 'IFERROR', 'AND', 'OR', 'NOT', 'VLOOKUP', 'HLOOKUP', 'INDEX', 'MATCH',
        'ROUND', 'ABS', 'INT', 'MOD', 'DATE', 'YEAR', 'MONTH', 'DAY', 'TODAY', 'SUBTOTAL',
      ]);
    }
  }
  return cachedSupportedFns;
}

function normalizeFileName(name) {
  return String(name || '').split(/[\\/]/).pop().toLowerCase().trim();
}

function isHfError(val) {
  return val instanceof DetailedCellError || (val && typeof val === 'object' && 'type' in val && 'value' in val && String(val.value).startsWith('#'));
}

function normalizeForCompare(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return val;
  if (typeof val === 'boolean') return val;
  const s = String(val).trim();
  if (s === '') return null;
  return s;
}

function valuesMatch(a, b) {
  const na = normalizeForCompare(a);
  const nb = normalizeForCompare(b);
  if (na === null && nb === null) return true;
  if (na === null || nb === null) {
    // Treat 0 and empty as mismatch only if significant; Excel empty referenced cell = 0
    if ((na === 0 && nb === null) || (na === null && nb === 0)) return true;
    return false;
  }
  if (typeof na === 'number' && typeof nb === 'number') {
    return Math.abs(na - nb) <= 0.01;
  }
  // If one is numeric string and the other number
  const pa = parseNumericValue(na);
  const pb = parseNumericValue(nb);
  if (pa !== null && pb !== null) {
    return Math.abs(pa - pb) <= 0.01;
  }
  return String(na).toLowerCase() === String(nb).toLowerCase();
}

/**
 * Make a collision-safe unique HyperFormula sheet name within a workbook.
 */
export function allocateHfSheetName(baseName, usedNamesSet) {
  const clean = String(baseName || 'Sheet').replace(/[\[\]*?:/\\]/g, '_').trim() || 'Sheet';
  if (!usedNamesSet.has(clean.toLowerCase())) {
    usedNamesSet.add(clean.toLowerCase());
    return clean;
  }
  let n = 2;
  while (usedNamesSet.has(`${clean}_${n}`.toLowerCase())) {
    n += 1;
  }
  const candidate = `${clean}_${n}`;
  usedNamesSet.add(candidate.toLowerCase());
  return candidate;
}

function toHfInputValue(cell) {
  if (!cell) return null;
  const v = cell.origV ?? cell.v;
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  if (typeof v === 'boolean') return v;
  if (cell.t === 'e' || isErrorString(v)) return String(v);
  // If cell is explicitly numeric formatted string, pass number to HF
  if (cell.t === 'n') {
    const num = parseNumericValue(v);
    if (num !== null) return num;
  }
  return String(v);
}

/**
 * Rebuild and recalculate the entire workspace with HyperFormula.
 * Updates `sheetRows` computed values, replaces formula/reference `formulaIssues`,
 * and updates `workbook.lastCalcSummary`.
 * Preserves existing `security_redacted` and `date_ambiguity` issues!
 */
export async function recalculateWorkspace(workbookId) {
  const [sheets, allRows, sourceFiles, existingLinks] = await Promise.all([
    Sheet.find({ workbookId }).sort({ sheetIndex: 1, createdAt: 1 }),
    SheetRow.find({ workbookId }).sort({ rowIndex: 1 }),
    SourceFile.find({ workbookId }).lean(),
    Link.find({ workbookId }),
  ]);

  if (sheets.length === 0) {
    return {
      totalFormulaCells: 0,
      matchedCells: 0,
      mismatchedCells: 0,
      errorCells: 0,
      unsupportedFormulas: 0,
      missingFiles: 0,
      issues: [],
    };
  }

  const fileById = new Map(sourceFiles.map((f) => [String(f._id), f]));
  const rowsBySheet = new Map();
  for (const r of allRows) {
    const sid = String(r.sheetId);
    if (!rowsBySheet.has(sid)) rowsBySheet.set(sid, []);
    rowsBySheet.get(sid).push(r);
  }

  // Lookup maps for sheet name rewriting across files.
  const sheetByFileAndName = new Map();
  const sheetsByName = new Map();
  for (const s of sheets) {
    const fn = normalizeFileName(s.sourceFileName);
    const sn = s.name.toLowerCase();
    sheetByFileAndName.set(`${fn}::${sn}`, s);
    if (!sheetsByName.has(sn)) sheetsByName.set(sn, []);
    sheetsByName.get(sn).push(s);
  }

  const supportedFns = getSupportedFunctions();
  const hf = HyperFormula.buildEmpty({
    licenseKey: 'gpl-v3',
    precisionRounding: 10,
    smartRounding: false,
    evaluateNullToZero: true,
    useArrayArithmetic: false,
    leapYear1900: true,
    nullDate: { year: 1899, month: 12, day: 30 },
  });

  const hfIdBySheetId = new Map();
  const sheetContentBySheetId = new Map();

  for (const s of sheets) {
    hf.addSheet(s.hfSheetName);
    hfIdBySheetId.set(String(s._id), hf.getSheetId(s.hfSheetName));
  }

  const newIssues = [];
  const formulaMeta = []; // track every formula cell for post-calc verification
  const missingFilesSet = new Set();
  let unsupportedCount = 0;

  for (const s of sheets) {
    const sid = String(s._id);
    const sRows = rowsBySheet.get(sid) || [];
    const srcFile = fileById.get(String(s.sourceFileId));
    const extTargets = srcFile?.externalLinkTargets || {};
    const maxR = Math.max(s.layout?.maxRowIndex ?? 0, sRows.reduce((m, r) => Math.max(m, r.rowIndex), 0));
    const maxC = Math.max(
      s.layout?.maxColIndex ?? 0,
      sRows.reduce((m, r) => {
        const cols = Object.keys(r.cells || {}).map(colLetterToIndex);
        return Math.max(m, ...cols, 0);
      }, 0)
    );

    const grid = Array.from({ length: maxR + 1 }, () => Array(maxC + 1).fill(null));
    const rowByIdx = new Map(sRows.map((r) => [r.rowIndex, r]));

    for (const rowDoc of sRows) {
      for (const [colLetter, cell] of Object.entries(rowDoc.cells || {})) {
        const c = colLetterToIndex(colLetter);
        const r = rowDoc.rowIndex;
        if (r > maxR || c > maxC) continue;
        const cellRef = coordsToCellRef(r, c);

        if (cell.f) {
          const analysis = analyzeFormula(cell.f);
          const unsupportedFns = analysis.functions.filter((fn) => !supportedFns.has(fn));
          let hasUnresolvedExternal = false;
          let unresolvedFileNames = [];

          // Attempt rewriting cross-sheet and external workbook references to hfSheetNames.
          const rewritten = rewriteFormulaReferences(cell.f, {
            resolveExternal: (fileToken, targetSheetName) => {
              const realFile = extTargets[fileToken] || fileToken;
              const match = sheetByFileAndName.get(`${normalizeFileName(realFile)}::${targetSheetName.toLowerCase()}`);
              if (match) return match.hfSheetName;
              hasUnresolvedExternal = true;
              unresolvedFileNames.push(`${realFile} (${targetSheetName})`);
              missingFilesSet.add(normalizeFileName(realFile));
              return null;
            },
            resolveSheet: (targetSheetName) => {
              const sameFile = sheetByFileAndName.get(`${normalizeFileName(s.sourceFileName)}::${targetSheetName.toLowerCase()}`);
              if (sameFile) return sameFile.hfSheetName;
              const any = sheetsByName.get(targetSheetName.toLowerCase())?.[0];
              if (any) return any.hfSheetName;
              return null;
            },
          });

          const missingSheetRefs = analysis.sheetRefs.filter((sr) => {
            const sameFile = sheetByFileAndName.get(`${normalizeFileName(s.sourceFileName)}::${sr.sheetName.toLowerCase()}`);
            const any = sheetsByName.get(sr.sheetName.toLowerCase())?.[0];
            return !sameFile && !any;
          });

          if (hasUnresolvedExternal) {
            // Preserve Excel cached value inside HF so dependent formulas don't silently zero out.
            grid[r][c] = toHfInputValue(cell);
            formulaMeta.push({
              sheetDoc: s, rowDoc, colLetter, cell, cellRef, status: 'fallback_missing_file',
            });
            newIssues.push({
              workbookId,
              sheetId: s._id,
              sheetName: s.name,
              cellRef,
              formula: cell.f,
              originalValue: cell.origV ?? null,
              computedValue: cell.origV ?? null,
              issueType: 'missing_external_file',
              severity: 'warning',
              message: `Missing linked workbook reference: ${unresolvedFileNames.join(', ')}. Using cached value.`,
              details: { missingTargets: unresolvedFileNames },
            });
            continue;
          }

          if (unsupportedFns.length > 0) {
            unsupportedCount += 1;
            grid[r][c] = toHfInputValue(cell);
            formulaMeta.push({
              sheetDoc: s, rowDoc, colLetter, cell, cellRef, status: 'fallback_unsupported',
            });
            newIssues.push({
              workbookId,
              sheetId: s._id,
              sheetName: s.name,
              cellRef,
              formula: cell.f,
              originalValue: cell.origV ?? null,
              computedValue: cell.origV ?? null,
              issueType: 'unsupported_function',
              severity: 'warning',
              message: `Unsupported formula function(s) in HyperFormula: ${unsupportedFns.join(', ')}. Keeping cached value.`,
              details: { functions: unsupportedFns },
            });
            continue;
          }

          if (analysis.errorLiterals.length > 0) {
            grid[r][c] = rewritten;
            formulaMeta.push({
              sheetDoc: s, rowDoc, colLetter, cell, cellRef, status: 'error_literal',
            });
            newIssues.push({
              workbookId,
              sheetId: s._id,
              sheetName: s.name,
              cellRef,
              formula: cell.f,
              originalValue: cell.origV ?? null,
              computedValue: analysis.errorLiterals[0],
              issueType: 'broken_reference',
              severity: 'error',
              message: `Formula contains broken Excel error literal (${analysis.errorLiterals.join(', ')}).`,
              details: { errorLiterals: analysis.errorLiterals },
            });
            continue;
          }

          if (missingSheetRefs.length > 0) {
            grid[r][c] = rewritten;
            formulaMeta.push({
              sheetDoc: s, rowDoc, colLetter, cell, cellRef, status: 'missing_sheet',
            });
            newIssues.push({
              workbookId,
              sheetId: s._id,
              sheetName: s.name,
              cellRef,
              formula: cell.f,
              originalValue: cell.origV ?? null,
              computedValue: '#REF!',
              issueType: 'broken_reference',
              severity: 'error',
              message: `References missing sheet(s): ${missingSheetRefs.map((m) => m.sheetName).join(', ')}.`,
              details: { missingSheets: missingSheetRefs.map((m) => m.sheetName) },
            });
            continue;
          }

          grid[r][c] = normalizeFormulaForHyperFormula(rewritten);
          formulaMeta.push({
            sheetDoc: s, rowDoc, colLetter, cell, cellRef, status: 'calculated',
          });
        } else {
          // Non-formula cell
          const val = cell.v ?? cell.origV;
          if (val === null || val === undefined || val === '') {
            grid[r][c] = null;
          } else if (typeof val === 'number' && Number.isFinite(val)) {
            grid[r][c] = val;
          } else if (typeof val === 'boolean') {
            grid[r][c] = val;
          } else {
            grid[r][c] = String(val);
          }
        }
      }
    }

    sheetContentBySheetId.set(sid, { grid, rowByIdx, maxR, maxC });
    hf.setSheetContent(hfIdBySheetId.get(sid), grid);
  }

  let matchedCells = 0;
  let mismatchedCells = 0;
  let errorCells = 0;
  const dirtyRows = new Map(); // rowId -> rowDoc

  for (const meta of formulaMeta) {
    const { sheetDoc, rowDoc, colLetter, cell, cellRef, status } = meta;
    const hfId = hfIdBySheetId.get(String(sheetDoc._id));
    const c = colLetterToIndex(colLetter);
    const r = rowDoc.rowIndex;

    if (status === 'fallback_missing_file' || status === 'fallback_unsupported') {
      cell.hfStatus = status;
      rowDoc.markModified('cells');
      dirtyRows.set(String(rowDoc._id), rowDoc);
      continue;
    }

    let computed = hf.getCellValue({ sheet: hfId, row: r, col: c });
    let errCode = null;
    if (isHfError(computed)) {
      errCode = computed.value || '#ERROR!';
      computed = errCode;
      errorCells += 1;
      cell.hfStatus = 'error';
      cell.errorCode = errCode;

      if (status !== 'error_literal' && status !== 'missing_sheet') {
        const isCycle = /CYCLE/i.test(errCode);
        newIssues.push({
          workbookId,
          sheetId: sheetDoc._id,
          sheetName: sheetDoc.name,
          cellRef,
          formula: cell.f,
          originalValue: cell.origV ?? null,
          computedValue: errCode,
          issueType: isCycle ? 'circular_reference' : 'broken_reference',
          severity: 'error',
          message: isCycle
            ? `Circular reference detected (${errCode}).`
            : `Formula evaluated to error ${errCode}.`,
        });
      }
    } else {
      cell.hfStatus = 'ok';
      cell.errorCode = null;
      if (typeof computed === 'number' && !Number.isInteger(computed)) {
        computed = Math.round((computed + Number.EPSILON) * 1e6) / 1e6;
      }

      // Compare HyperFormula calculated value vs original Excel cached value.
      const hasOrig = cell.origV !== null && cell.origV !== undefined && cell.origV !== '';
      if (hasOrig && !isErrorString(cell.origV)) {
        if (valuesMatch(cell.origV, computed)) {
          matchedCells += 1;
        } else {
          mismatchedCells += 1;
          const origNum = parseNumericValue(cell.origV);
          const compNum = parseNumericValue(computed);
          const diff = origNum !== null && compNum !== null ? roundMoney(compNum - origNum) : null;
          newIssues.push({
            workbookId,
            sheetId: sheetDoc._id,
            sheetName: sheetDoc.name,
            cellRef,
            formula: cell.f,
            originalValue: cell.origV,
            computedValue: computed,
            diff,
            issueType: 'value_mismatch',
            severity: 'warning',
            message: `Calculated value (${computed}) differs from original Excel cached value (${cell.origV}).`,
          });
        }
      } else {
        matchedCells += 1;
      }
    }

    // Store computed value and ISO display value (for date-formatted cells).
    cell.v = computed;
    if (typeof computed === 'number' && isDateFormat(cell.z)) {
      cell.displayV = excelSerialToIso(computed) || computed;
    } else {
      cell.displayV = computed;
    }

    rowDoc.markModified('cells');
    dirtyRows.set(String(rowDoc._id), rowDoc);
  }

  // Persist mutated SheetRows.
  const bulkOps = [];
  for (const rowDoc of dirtyRows.values()) {
    bulkOps.push({
      updateOne: {
        filter: { _id: rowDoc._id },
        update: { $set: { cells: rowDoc.cells } },
      },
    });
  }
  if (bulkOps.length > 0) {
    await SheetRow.bulkWrite(bulkOps);
  }

  // Refresh calculation issues (keep security_redacted and date_ambiguity!).
  await FormulaIssue.deleteMany({
    workbookId,
    issueType: {
      $in: [
        'unsupported_function',
        'missing_external_file',
        'broken_reference',
        'circular_reference',
        'parse_error',
        'value_mismatch',
      ],
    },
  });

  if (newIssues.length > 0) {
    await FormulaIssue.insertMany(newIssues);
  }

  // Also refresh resolved status on existing external_workbook / formula links if files were added!
  const linkUpdates = [];
  for (const lnk of existingLinks) {
    if (lnk.type === 'external_workbook' && lnk.status !== 'resolved' && lnk.toFileName && lnk.toSheetName) {
      const resolved = sheetByFileAndName.get(`${normalizeFileName(lnk.toFileName)}::${lnk.toSheetName.toLowerCase()}`);
      if (resolved) {
        linkUpdates.push({
          updateOne: {
            filter: { _id: lnk._id },
            update: { $set: { status: 'resolved', toSheetId: resolved._id } },
          },
        });
      }
    }
  }
  if (linkUpdates.length > 0) {
    await Link.bulkWrite(linkUpdates);
  }

  const summary = {
    totalFormulaCells: formulaMeta.length,
    matchedCells,
    mismatchedCells,
    errorCells,
    unsupportedFormulas: unsupportedCount,
    missingFiles: missingFilesSet.size,
  };

  await Workbook.updateOne(
    { _id: workbookId },
    {
      $set: {
        lastReconciledAt: new Date(),
        'lastCalcSummary.totalFormulaCells': summary.totalFormulaCells,
        'lastCalcSummary.matchedCells': summary.matchedCells,
        'lastCalcSummary.mismatchedCells': summary.mismatchedCells,
        'lastCalcSummary.errorCells': summary.errorCells,
        'lastCalcSummary.unsupportedFormulas': summary.unsupportedFormulas,
        'lastCalcSummary.missingFiles': summary.missingFiles,
      },
    }
  );

  return { ...summary, issues: newIssues };
}

/**
 * Shift relative row numbers inside a copied row formula (e.g. from row 10 -> row 11).
 * Leaves `$row` absolute references untouched.
 */
export function cloneFormulaToRow(rawFormula, fromRow1, toRow1) {
  const delta = toRow1 - fromRow1;
  if (!rawFormula || delta === 0) return rawFormula;
  const hasEq = rawFormula.startsWith('=');
  const body = hasEq ? rawFormula.slice(1) : rawFormula;

  let out = '';
  let inStr = false;
  let i = 0;
  while (i < body.length) {
    const ch = body[i];
    if (ch === '"') {
      out += ch;
      if (inStr && body[i + 1] === '"') {
        out += '"';
        i += 2;
        continue;
      }
      inStr = !inStr;
      i += 1;
      continue;
    }
    if (!inStr) {
      const m = /^(\$?[A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/.exec(body.slice(i));
      if (m) {
        const prev = i > 0 ? body[i - 1] : '';
        if (!/[A-Za-z0-9_]/.test(prev)) {
          const isAbsRow = m[2] === '$';
          const oldR = Number(m[3]);
          const nextR = isAbsRow ? oldR : Math.max(1, oldR + delta);
          out += `${m[1]}${m[2]}${nextR}`;
          i += m[0].length;
          continue;
        }
      }
    }
    out += ch;
    i += 1;
  }
  return hasEq ? `=${out}` : out;
}

/**
 * Expand all formulas across the workspace referencing this sheet's dataEndRow
 * when a new record row is appended at the bottom of the sheet.
 */
export async function expandFormulasForAppendedRow(workbookId, targetSheet, oldEndRow0, newEndRow0) {
  const oldEndRow1 = oldEndRow0 + 1;
  const newEndRow1 = newEndRow0 + 1;
  if (newEndRow1 <= oldEndRow1) return 0;

  const allRows = await SheetRow.find({ workbookId });
  const targetNames = new Set([targetSheet.name.toLowerCase(), targetSheet.hfSheetName.toLowerCase()]);
  let updatedCount = 0;
  const ops = [];

  for (const rowDoc of allRows) {
    const isLocalTarget = String(rowDoc.sheetId) === String(targetSheet._id);
    let dirty = false;
    for (const cell of Object.values(rowDoc.cells || {})) {
      if (!cell.f) continue;
      const res = expandRangeEndRowInFormula(cell.f, {
        isTargetSheet: (sn) => targetNames.has(String(sn).toLowerCase()),
        isLocalTarget,
        oldEndRow1,
        newEndRow1,
      });
      if (res.changed) {
        cell.f = res.formula;
        dirty = true;
        updatedCount += 1;
      }
    }
    if (dirty) {
      ops.push({
        updateOne: {
          filter: { _id: rowDoc._id },
          update: { $set: { cells: rowDoc.cells } },
        },
      });
    }
  }

  if (ops.length > 0) await SheetRow.bulkWrite(ops);
  return updatedCount;
}

/**
 * Helper to coerce an edited cell input value into SheetRow cell fields.
 */
export function applyValueToCell(cell, inputValue, columnMeta = null) {
  const next = { ...(cell || {}) };

  if (typeof inputValue === 'string' && inputValue.trim().startsWith('=')) {
    next.f = inputValue.trim();
    next.errorCode = null;
    next.hfStatus = 'pending';
    return next;
  }

  // User entered a literal value (clears formula on that cell).
  next.f = null;
  next.errorCode = null;
  next.hfStatus = 'manual';

  if (inputValue === null || inputValue === undefined || inputValue === '') {
    next.v = null;
    next.displayV = null;
    next.origV = null;
    next.t = 'z';
    next.w = '';
    return next;
  }

  const isDateCol = columnMeta?.dataType === 'date' || isDateFormat(next.z);
  if (isDateCol && typeof inputValue === 'string') {
    const serial = isoToExcelSerial(inputValue);
    if (serial !== null) {
      next.v = serial;
      next.origV = serial;
      next.displayV = inputValue.slice(0, 10);
      next.t = 'n';
      next.z = next.z || 'yyyy-mm-dd';
      next.w = inputValue.slice(0, 10);
      return next;
    }
  }

  if (typeof inputValue === 'number' && Number.isFinite(inputValue)) {
    next.v = inputValue;
    next.origV = inputValue;
    next.displayV = inputValue;
    next.t = 'n';
    next.w = String(inputValue);
    return next;
  }

  if (columnMeta?.dataType === 'number' || columnMeta?.dataType === 'currency' || columnMeta?.dataType === 'percentage') {
    const parsed = parseNumericValue(inputValue);
    if (parsed !== null) {
      next.v = parsed;
      next.origV = parsed;
      next.displayV = parsed;
      next.t = 'n';
      next.w = String(parsed);
      return next;
    }
  }

  next.v = String(inputValue);
  next.origV = String(inputValue);
  next.displayV = String(inputValue);
  next.t = 's';
  next.w = String(inputValue);
  return next;
}
