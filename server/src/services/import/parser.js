import path from 'node:path';
import * as XLSX from 'xlsx';
import { colIndexToLetter, isErrorString } from '../../utils/excelCoords.js';
import { decodeCsvText, detectCsvDelimiter } from '../../utils/csvDetect.js';
import { isDateFormat, excelSerialToIso } from '../../utils/dateUtils.js';
import { sanitizeCellInput, sha256 } from '../../utils/security.js';

function decodeXmlEntities(str) {
  return String(str || '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function getCfbEntryText(cfb, targetPath) {
  const normalized = targetPath.replace(/\\/g, '/').replace(/^\/+/, '').toLowerCase();
  const entry = cfb.FileIndex.find((f) => {
    const full = String(f.name || '').toLowerCase();
    return full === normalized || full.endsWith(`/${normalized}`);
  });
  if (!entry) return null;
  try {
    // Locate full path from CFB.find if available.
    const found = XLSX.CFB.find(cfb, targetPath);
    if (found?.content) return Buffer.from(found.content).toString('utf8');
  } catch {
    // fallback below
  }
  if (entry.content) return Buffer.from(entry.content).toString('utf8');
  return null;
}

/**
 * Extract OOXML external link index -> filename map (e.g. { "1": "2026_Budget.xlsx" }).
 * Lets us resolve `[1]Sheet1!A1` references to actual companion workbook filenames.
 */
function extractExternalLinkTargets(buffer, fileType) {
  const targets = {};
  if (fileType !== 'xlsx') return targets;
  try {
    const cfb = XLSX.CFB.read(buffer, { type: 'buffer' });
    const workbookXml = getCfbEntryText(cfb, 'xl/workbook.xml');
    const wbRelsXml = getCfbEntryText(cfb, 'xl/_rels/workbook.xml.rels');
    if (!workbookXml || !wbRelsXml) return targets;

    const rIdToTarget = {};
    const relRe = /<Relationship\b[^>]*>/gi;
    let m;
    while ((m = relRe.exec(wbRelsXml)) !== null) {
      const idM = /Id="([^"]+)"/i.exec(m[0]);
      const tgtM = /Target="([^"]+)"/i.exec(m[0]);
      if (idM && tgtM) rIdToTarget[idM[1]] = decodeXmlEntities(tgtM[1]);
    }

    const extRefRe = /<externalReference\b[^>]*r:id="([^"]+)"[^>]*\/?>/gi;
    let idx = 1;
    while ((m = extRefRe.exec(workbookXml)) !== null) {
      const relTarget = rIdToTarget[m[1]];
      if (relTarget) {
        const cleanTarget = relTarget.replace(/^\/?xl\//i, '').replace(/^\//, '');
        const dir = path.posix.dirname(cleanTarget);
        const base = path.posix.basename(cleanTarget);
        const extRelsPath = `xl/${dir}/_rels/${base}.rels`;
        const extRelsXml = getCfbEntryText(cfb, extRelsPath);
        if (extRelsXml) {
          const extTargetM = /Target="([^"]+)"/i.exec(extRelsXml);
          if (extTargetM) {
            let rawTarget = decodeXmlEntities(extTargetM[1]);
            try {
              rawTarget = decodeURIComponent(rawTarget);
            } catch {
              // keep raw target
            }
            const fileName = rawTarget.replace(/^file:\/+/i, '').split(/[\\/]/).pop() || rawTarget;
            targets[String(idx)] = fileName;
          }
        }
      }
      idx += 1;
    }
  } catch {
    // Non-fatal: some minimal xlsx files have no externalLinks parts.
  }
  return targets;
}

function normalizeHyperlink(linkObj) {
  if (!linkObj || !linkObj.Target) return null;
  const target = String(linkObj.Target).trim();
  const tooltip = linkObj.Tooltip ? String(linkObj.Tooltip) : '';
  return { target, tooltip };
}

function getFileType(fileName) {
  const ext = path.extname(fileName || '').toLowerCase();
  if (ext === '.csv' || ext === '.tsv') return 'csv';
  if (ext === '.xls') return 'xls';
  return 'xlsx';
}

function parseWorksheet(ws, name, sheetIndex, frozenInfo = { frozenRows: 0, frozenCols: 0 }) {
  const ref = ws['!ref'];
  const merges = (ws['!merges'] || []).map((m) => ({
    s: { r: m.s.r, c: m.s.c },
    e: { r: m.e.r, c: m.e.c },
  }));

  if (!ref) {
    return {
      name,
      sheetIndex,
      maxRowIndex: 0,
      maxColIndex: 0,
      merges,
      frozenRows: frozenInfo.frozenRows,
      frozenCols: frozenInfo.frozenCols,
      rows: new Map(),
      cellCount: 0,
      formulaCount: 0,
    };
  }

  const range = XLSX.utils.decode_range(ref);
  let maxRowIndex = range.e.r;
  let maxColIndex = range.e.c;
  for (const m of merges) {
    if (m.e.r > maxRowIndex) maxRowIndex = m.e.r;
    if (m.e.c > maxColIndex) maxColIndex = m.e.c;
  }

  const rows = new Map(); // rowIndex -> { [colLetter]: cellObj }
  let cellCount = 0;
  let formulaCount = 0;

  for (const addr of Object.keys(ws)) {
    if (addr[0] === '!') continue;
    const cell = ws[addr];
    if (!cell) continue;
    const decoded = XLSX.utils.decode_cell(addr);
    const { r, c } = decoded;
    if (r > maxRowIndex) maxRowIndex = r;
    if (c > maxColIndex) maxColIndex = c;

    const colLetter = colIndexToLetter(c);
    const hasFormula = typeof cell.f === 'string' && cell.f.trim().length > 0;
    const rawFormula = hasFormula ? (cell.f.trim().startsWith('=') ? cell.f.trim() : `=${cell.f.trim()}`) : null;
    if (hasFormula) formulaCount += 1;

    let origValue = cell.v ?? null;
    let cellType = cell.t || 's';
    let errorCode = null;
    const fmt = typeof cell.z === 'string' ? cell.z : '';
    const link = normalizeHyperlink(cell.l);

    if (cellType === 'e') {
      errorCode = cell.w || (typeof cell.v === 'string' ? cell.v : '#ERROR!');
      origValue = errorCode;
    } else if (typeof origValue === 'string' && isErrorString(origValue)) {
      errorCode = origValue.trim();
    }

    // Track display ISO date separately if Excel date serial, keeping raw number in `v` for HyperFormula.
    let displayValue = origValue;
    if (cellType === 'n' && typeof origValue === 'number' && isDateFormat(fmt)) {
      const iso = excelSerialToIso(origValue);
      if (iso) displayValue = iso;
    }

    // Check style hints (fill/bold) if present.
    const style = cell.s || {};
    const bold = Boolean(style?.font?.bold);
    const hasFill = Boolean(style?.fill?.fgColor?.rgb && style.fill.fgColor.rgb !== 'FFFFFFFF' && style.fill.fgColor.rgb !== '00000000');
    const fillColor = hasFill ? `#${style.fill.fgColor.rgb.slice(-6)}` : null;

    if (!rows.has(r)) rows.set(r, {});
    rows.get(r)[colLetter] = {
      colIndex: c,
      colLetter,
      v: origValue,
      displayV: displayValue,
      origV: origValue,
      w: cell.w ?? null,
      f: rawFormula,
      origF: rawFormula,
      t: cellType,
      z: fmt,
      l: link,
      errorCode,
      bold,
      fillColor,
      redacted: false,
      redactionReason: null,
    };
    cellCount += 1;
  }

  return {
    name,
    sheetIndex,
    maxRowIndex,
    maxColIndex,
    merges,
    frozenRows: frozenInfo.frozenRows,
    frozenCols: frozenInfo.frozenCols,
    rows,
    cellCount,
    formulaCount,
  };
}

function extractFrozenPanes(buffer, fileType, sheetCount) {
  const result = Array.from({ length: sheetCount }, () => ({ frozenRows: 0, frozenCols: 0 }));
  if (fileType !== 'xlsx') return result;
  try {
    const cfb = XLSX.CFB.read(buffer, { type: 'buffer' });
    for (let i = 0; i < sheetCount; i += 1) {
      const xml = getCfbEntryText(cfb, `xl/worksheets/sheet${i + 1}.xml`);
      if (!xml) continue;
      const paneM = /<pane\b[^>]*state="frozen"[^>]*>/i.exec(xml);
      if (paneM) {
        const yM = /ySplit="(\d+(?:\.\d+)?)"/i.exec(paneM[0]);
        const xM = /xSplit="(\d+(?:\.\d+)?)"/i.exec(paneM[0]);
        result[i] = {
          frozenRows: yM ? Math.round(Number(yM[1])) : 0,
          frozenCols: xM ? Math.round(Number(xM[1])) : 0,
        };
      }
    }
  } catch {
    // non-fatal
  }
  return result;
}

/**
 * Parse one uploaded .xlsx/.xls/.csv buffer using SheetJS (strictly in memory).
 */
export function parseWorkbookBuffer(buffer, originalName) {
  const fileType = getFileType(originalName);
  const fileHash = sha256(buffer);
  const externalLinkTargets = extractExternalLinkTargets(buffer, fileType);

  let wb;
  if (fileType === 'csv') {
    const delim = detectCsvDelimiter(buffer);
    const text = decodeCsvText(buffer);
    wb = XLSX.read(text, {
      type: 'string',
      FS: delim,
      raw: false,
      cellFormula: false,
      cellNF: true,
      cellDates: false,
    });
  } else {
    wb = XLSX.read(buffer, {
      type: 'buffer',
      cellFormula: true,
      cellNF: true,
      cellStyles: true,
      cellDates: false,
      cellHTML: false,
      sheetStubs: false,
    });
  }

  const frozenList = extractFrozenPanes(buffer, fileType, wb.SheetNames.length);
  const baseName = path.basename(originalName, path.extname(originalName)) || 'Sheet1';

  const sheets = wb.SheetNames.map((rawName, idx) => {
    const ws = wb.Sheets[rawName];
    const displayName = fileType === 'csv' && wb.SheetNames.length === 1 ? baseName : rawName;
    return parseWorksheet(ws, displayName, idx, frozenList[idx]);
  });

  return {
    originalName,
    normalizedName: originalName.toLowerCase(),
    fileType,
    fileHash,
    sizeBytes: buffer.length,
    externalLinkTargets,
    sheets,
  };
}

/**
 * Apply security redaction across all cells in a parsed sheet based on header row and content.
 * Runs BEFORE persisting anything to MongoDB or returning preview payloads!
 */
export function redactParsedSheet(parsedSheet, headerRowIndex) {
  const headerRow = headerRowIndex !== null && headerRowIndex !== undefined
    ? parsedSheet.rows.get(headerRowIndex) || {}
    : {};

  const headerByCol = {};
  for (const [colLetter, cell] of Object.entries(headerRow)) {
    headerByCol[colLetter] = cell.displayV ?? cell.v ?? '';
  }

  const redactedColumns = new Set();
  const redactionEvents = [];

  for (const [rowIndex, rowCells] of parsedSheet.rows.entries()) {
    for (const [colLetter, cell] of Object.entries(rowCells)) {
      const headerLabel = rowIndex === headerRowIndex ? '' : (headerByCol[colLetter] || '');
      const check = sanitizeCellInput({
        value: cell.displayV ?? cell.v,
        formula: cell.f,
        header: headerLabel,
      });

      if (check.columnBlocked) {
        redactedColumns.add(colLetter);
      }

      if (check.redacted || check.columnBlocked) {
        const hadMeaningfulValue =
          (cell.v !== null && cell.v !== undefined && cell.v !== '') || Boolean(cell.f);
        if (check.columnBlocked && rowIndex === headerRowIndex) {
          continue;
        }
        cell.v = check.value;
        cell.displayV = check.value;
        cell.origV = check.value;
        cell.w = check.value === null ? '' : String(check.value);
        cell.f = check.formula;
        cell.origF = check.formula;
        cell.t = check.value === null ? 'z' : 's';
        cell.redacted = true;
        cell.redactionReason = check.reason;

        if (hadMeaningfulValue && check.redacted) {
          redactionEvents.push({
            sheetName: parsedSheet.name,
            cellRef: `${colLetter}${rowIndex + 1}`,
            reason: check.reason,
            message: check.message,
          });
        }
      }
    }
  }

  return {
    redactedColumns: Array.from(redactedColumns),
    redactionEvents,
  };
}
