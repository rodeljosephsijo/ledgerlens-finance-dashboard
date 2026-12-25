import * as XLSX from 'xlsx';
import { colIndexToLetter, colLetterToIndex, coordsToCellRef, isErrorString } from '../../utils/excelCoords.js';
import { Sheet } from '../../models/Sheet.js';
import { SheetRow } from '../../models/SheetRow.js';

function sanitizeSheetTabName(name, used) {
  let clean = String(name || 'Sheet').replace(/[\[\]*?:/\\]/g, '_').slice(0, 31).trim() || 'Sheet';
  if (!used.has(clean.toLowerCase())) {
    used.add(clean.toLowerCase());
    return clean;
  }
  let n = 2;
  while (used.has(`${clean.slice(0, 28)}_${n}`.toLowerCase())) n += 1;
  const candidate = `${clean.slice(0, 28)}_${n}`;
  used.add(candidate.toLowerCase());
  return candidate;
}

/**
 * Export an entire workbook back to .xlsx using SheetJS, preserving:
 * - all sheets (including custom/summary/unknown sheets & columns)
 * - live formulas (stripping leading '=') AND freshly computed HyperFormula cached values
 * - merged cells & hyperlinks
 * - user edits, added rows, and custom extra fields
 */
export async function exportWorkbookToXlsxBuffer(workbookId) {
  const sheets = await Sheet.find({ workbookId }).sort({ sheetIndex: 1 }).lean();
  const rows = await SheetRow.find({ workbookId }).sort({ rowIndex: 1 }).lean();

  const rowsBySheet = new Map();
  for (const r of rows) {
    const sid = String(r.sheetId);
    if (!rowsBySheet.has(sid)) rowsBySheet.set(sid, []);
    rowsBySheet.get(sid).push(r);
  }

  const wb = XLSX.utils.book_new();
  const usedNames = new Set();

  for (const s of sheets) {
    const ws = {};
    const sRows = rowsBySheet.get(String(s._id)) || [];
    let maxR = 0;
    let maxC = 0;

    for (const rowDoc of sRows) {
      const r = rowDoc.rowIndex;
      if (r > maxR) maxR = r;
      for (const [colLetter, cell] of Object.entries(rowDoc.cells || {})) {
        const c = colLetterToIndex(colLetter);
        if (c > maxC) maxC = c;
        const addr = coordsToCellRef(r, c);

        // Skip sensitive redacted columns if somehow flagged empty.
        const val = cell.v ?? cell.origV;
        const hasFormula = typeof cell.f === 'string' && cell.f.trim().length > 0;

        let outCell = null;
        if (hasFormula) {
          const cleanFormula = cell.f.trim().replace(/^=/, '');
          if (typeof val === 'number' && Number.isFinite(val)) {
            outCell = { t: 'n', v: val, f: cleanFormula };
          } else if (typeof val === 'boolean') {
            outCell = { t: 'b', v: val, f: cleanFormula };
          } else if (isErrorString(val) || cell.errorCode) {
            outCell = { t: 's', v: String(cell.errorCode || val || '#ERROR!'), f: cleanFormula };
          } else {
            outCell = { t: 's', v: val === null || val === undefined ? '' : String(val), f: cleanFormula };
          }
        } else if (val === null || val === undefined || val === '') {
          continue;
        } else if (typeof val === 'number' && Number.isFinite(val)) {
          outCell = { t: 'n', v: val };
        } else if (typeof val === 'boolean') {
          outCell = { t: 'b', v: val };
        } else {
          outCell = { t: 's', v: String(val) };
        }

        if (cell.z) outCell.z = cell.z;
        if (cell.style?.bold || cell.style?.bg || cell.style?.color) {
          outCell.s = {
            ...(cell.style.bold ? { font: { bold: true } } : {}),
            ...(cell.style.bg
              ? { fill: { patternType: 'solid', fgColor: { rgb: cell.style.bg.replace('#', '').toUpperCase() } } }
              : {}),
          };
        }
        if (cell.l?.target) {
          outCell.l = {
            Target: cell.l.target,
            ...(cell.l.tooltip ? { Tooltip: cell.l.tooltip } : {}),
          };
        }
        ws[addr] = outCell;
      }
    }

    // Ensure any user-added custom field headers exist on header row.
    if (s.layout?.headerRowIndex !== null && s.layout?.headerRowIndex !== undefined) {
      const hr = s.layout.headerRowIndex;
      for (const ef of s.extraFields || []) {
        const c = colLetterToIndex(ef.colLetter);
        if (c > maxC) maxC = c;
        const addr = `${colIndexToLetter(c)}${hr + 1}`;
        if (!ws[addr]) ws[addr] = { t: 's', v: ef.label };
      }
    }

    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });

    if (s.layout?.mergedRanges?.length > 0) {
      ws['!merges'] = s.layout.mergedRanges.map((m) => ({
        s: { r: m.s.r, c: m.s.c },
        e: { r: m.e.r, c: m.e.c },
      }));
    }

    const tabName = sanitizeSheetTabName(s.name, usedNames);
    XLSX.utils.book_append_sheet(wb, ws, tabName);
  }

  if (wb.SheetNames.length === 0) {
    const emptyWs = XLSX.utils.aoa_to_sheet([['No sheets imported yet']]);
    XLSX.utils.book_append_sheet(wb, emptyWs, 'Empty');
  }

  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx', cellStyles: true });
}
