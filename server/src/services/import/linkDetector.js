import { analyzeFormula, unquoteSheetName } from '../../utils/excelCoords.js';

function parseInternalHyperlinkTarget(target) {
  if (!target || typeof target !== 'string') return null;
  if (!target.startsWith('#')) return null;
  const body = target.slice(1).trim();
  // LibreOffice style: #'Transactions'.A1 or #'Card Bills'.A2
  let m = /^'((?:[^']|'')+)'\.([A-Za-z]{1,3}\d+(?::[A-Za-z]{1,3}\d+)?)$/.exec(body);
  if (m) return { sheetName: m[1].replace(/''/g, "'"), cellRef: m[2] };
  // Excel style: 'Sheet Name'!A1 or Sheet1!A1
  m = /^'((?:[^']|'')+)'!([A-Za-z]{1,3}\d+(?::[A-Za-z]{1,3}\d+)?)$/.exec(body);
  if (m) return { sheetName: m[1].replace(/''/g, "'"), cellRef: m[2] };
  m = /^([A-Za-z0-9_ .]+)[!\.]([A-Za-z]{1,3}\d+(?::[A-Za-z]{1,3}\d+)?)$/.exec(body);
  if (m) return { sheetName: unquoteSheetName(m[1]), cellRef: m[2] };
  return null;
}

function normalizeFileName(name) {
  return String(name || '').split(/[\\/]/).pop().toLowerCase().trim();
}

/**
 * Detect formula cross-sheet links, cross-file external links, hyperlinks,
 * and foreign-key relational joins across all sheets in the batch + existing workbook sheets.
 */
export function detectAllLinks(allParsedSheets, existingSheets = [], existingFiles = []) {
  // Map fileName (lowercase) -> Set of sheet names in that file
  const sheetsByName = new Map();
  const sheetsByFileAndName = new Map();

  const registerSheet = (fileName, sheetName, meta) => {
    const sn = sheetName.toLowerCase();
    const fn = normalizeFileName(fileName);
    if (!sheetsByName.has(sn)) sheetsByName.set(sn, []);
    sheetsByName.get(sn).push(meta);
    sheetsByFileAndName.set(`${fn}::${sn}`, meta);
  };

  for (const s of existingSheets) {
    registerSheet(s.sourceFileName, s.name, { source: 'existing', sheetId: s._id, name: s.name, fileName: s.sourceFileName });
  }
  for (const p of allParsedSheets) {
    registerSheet(p.fileName, p.name, { source: 'batch', tempKey: p.tempKey, name: p.name, fileName: p.fileName });
  }

  const knownFiles = new Set([
    ...existingFiles.map((f) => normalizeFileName(f.originalName)),
    ...allParsedSheets.map((p) => normalizeFileName(p.fileName)),
  ]);

  const links = [];
  const missingFiles = new Map(); // normalizedFileName -> { fileName, referencedFrom[] }

  for (const sheet of allParsedSheets) {
    const seenEdge = new Set();
    const pushLink = (edge) => {
      const key = `${edge.type}|${edge.fromRef}|${edge.toFileName || ''}|${edge.toSheetName || ''}|${edge.toRef}|${edge.status}`;
      if (seenEdge.has(key)) return;
      seenEdge.add(key);
      links.push(edge);
    };

    const extMap = sheet.externalLinkTargets || {};

    for (const [r, rowCells] of sheet.rows.entries()) {
      for (const [colLetter, cell] of Object.entries(rowCells)) {
        const fromRef = `${colLetter}${r + 1}`;

        // 1) Formula links (cross-sheet and external workbook)
        if (cell.f) {
          const parsed = analyzeFormula(cell.f);

          for (const ext of parsed.externalRefs) {
            const resolvedFileName = extMap[ext.fileToken] || ext.fileToken;
            const normFile = normalizeFileName(resolvedFileName);
            const normSheet = ext.sheetName.toLowerCase();
            const exact = sheetsByFileAndName.get(`${normFile}::${normSheet}`);
            const filePresent = knownFiles.has(normFile);

            if (exact) {
              pushLink({
                type: 'external_workbook',
                fromTempKey: sheet.tempKey,
                fromSheetName: sheet.name,
                fromRef,
                toFileName: resolvedFileName,
                toTempKey: exact.tempKey || null,
                toSheetId: exact.sheetId || null,
                toSheetName: exact.name,
                toRef: ext.target,
                status: 'resolved',
                formula: cell.f,
                confidence: 1,
              });
            } else {
              const status = filePresent ? 'missing_sheet' : 'missing_file';
              pushLink({
                type: 'external_workbook',
                fromTempKey: sheet.tempKey,
                fromSheetName: sheet.name,
                fromRef,
                toFileName: resolvedFileName,
                toTempKey: null,
                toSheetId: null,
                toSheetName: ext.sheetName,
                toRef: ext.target,
                status,
                formula: cell.f,
                confidence: 1,
              });
              if (!filePresent) {
                if (!missingFiles.has(normFile)) {
                  missingFiles.set(normFile, { fileName: resolvedFileName, referencedFrom: [] });
                }
                missingFiles.get(normFile).referencedFrom.push({
                  sheetName: sheet.name,
                  cellRef: fromRef,
                  targetSheet: ext.sheetName,
                  targetRef: ext.target,
                });
              }
            }
          }

          for (const sr of parsed.sheetRefs) {
            const normSheet = sr.sheetName.toLowerCase();
            const sameFileMatch = sheetsByFileAndName.get(`${normalizeFileName(sheet.fileName)}::${normSheet}`);
            const anyMatch = sheetsByName.get(normSheet)?.[0];
            const match = sameFileMatch || anyMatch;

            pushLink({
              type: 'formula',
              fromTempKey: sheet.tempKey,
              fromSheetName: sheet.name,
              fromRef,
              toFileName: match ? match.fileName : null,
              toTempKey: match?.tempKey || null,
              toSheetId: match?.sheetId || null,
              toSheetName: match ? match.name : sr.sheetName,
              toRef: sr.target,
              status: match ? 'resolved' : 'missing_sheet',
              formula: cell.f,
              confidence: 1,
            });
          }
        }

        // 2) Hyperlinks (internal cross-sheet jumps)
        if (cell.l?.target) {
          const internal = parseInternalHyperlinkTarget(cell.l.target);
          if (internal) {
            const normSheet = internal.sheetName.toLowerCase();
            const match = sheetsByFileAndName.get(`${normalizeFileName(sheet.fileName)}::${normSheet}`)
              || sheetsByName.get(normSheet)?.[0];
            pushLink({
              type: 'hyperlink',
              fromTempKey: sheet.tempKey,
              fromSheetName: sheet.name,
              fromRef,
              toFileName: match ? match.fileName : null,
              toTempKey: match?.tempKey || null,
              toSheetId: match?.sheetId || null,
              toSheetName: match ? match.name : internal.sheetName,
              toRef: internal.cellRef,
              status: match ? 'resolved' : 'missing_sheet',
              formula: null,
              confidence: 1,
            });
          }
        }
      }
    }
  }

  // 3) Relational foreign-key joins (even when no formula links exist, e.g. CSV <-> XLSX or ID columns)
  const pkCatalog = [];
  for (const sheet of allParsedSheets) {
    if (sheet.structure?.mode !== 'tabular') continue;
    for (const col of sheet.mapping?.columns || []) {
      if (!col.isKeyCandidate) continue;
      const values = new Set();
      for (const r of sheet.structure.dataRowIndices || []) {
        const val = sheet.rows.get(r)?.[col.colLetter]?.displayV ?? sheet.rows.get(r)?.[col.colLetter]?.v;
        const s = String(val ?? '').trim();
        if (s && s.length >= 2) values.add(s);
      }
      if (values.size >= 1) {
        pkCatalog.push({
          tempKey: sheet.tempKey,
          sheetName: sheet.name,
          fileName: sheet.fileName,
          colLetter: col.colLetter,
          header: col.header,
          values,
        });
      }
    }
  }

  for (const sheet of allParsedSheets) {
    if (sheet.structure?.mode !== 'tabular') continue;
    for (const col of sheet.mapping?.columns || []) {
      if (col.isRedacted || col.dataType === 'currency' || col.dataType === 'number' || col.dataType === 'date' || col.dataType === 'boolean') continue;
      const colVals = [];
      for (const r of sheet.structure.dataRowIndices || []) {
        const val = sheet.rows.get(r)?.[col.colLetter]?.displayV ?? sheet.rows.get(r)?.[col.colLetter]?.v;
        const s = String(val ?? '').trim();
        if (s && s.length >= 2) colVals.push(s);
      }
      if (colVals.length === 0) continue;

      let bestMatch = null;
      for (const pk of pkCatalog) {
        if (pk.tempKey === sheet.tempKey && pk.colLetter === col.colLetter) continue;
        // Skip self-sheet PK matching unless clearly referencing another column.
        if (pk.tempKey === sheet.tempKey) continue;
        const hits = colVals.filter((v) => pk.values.has(v)).length;
        const ratio = hits / colVals.length;
        if (hits >= 1 && ratio >= 0.5 && (!bestMatch || ratio > bestMatch.ratio)) {
          bestMatch = { pk, ratio };
        }
      }

      if (bestMatch) {
        links.push({
          type: 'foreign_key',
          fromTempKey: sheet.tempKey,
          fromSheetName: sheet.name,
          fromRef: `${col.colLetter} (${col.header})`,
          toFileName: bestMatch.pk.fileName,
          toTempKey: bestMatch.pk.tempKey,
          toSheetId: null,
          toSheetName: bestMatch.pk.sheetName,
          toRef: `${bestMatch.pk.colLetter} (${bestMatch.pk.header})`,
          status: 'resolved',
          formula: null,
          confidence: Math.round(bestMatch.ratio * 100) / 100,
        });
      }
    }
  }

  return {
    links,
    missingFiles: Array.from(missingFiles.values()),
  };
}
