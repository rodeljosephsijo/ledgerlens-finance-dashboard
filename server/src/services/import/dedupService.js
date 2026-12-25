import { normalizeHeader, sha256 } from '../../utils/security.js';
import { ImportMapping } from '../../models/ImportMapping.js';
import { Sheet } from '../../models/Sheet.js';
import { SheetRow } from '../../models/SheetRow.js';

/**
 * Deterministic schema signature based on normalized column headers (order-insensitive)
 * and sheet mode, so re-importing next month's export under a new filename matches the saved mapping!
 */
export function computeSchemaSignature(mode, columns, sheetName = '') {
  if (mode !== 'tabular' || !columns || columns.length === 0) {
    return sha256(`non-tabular:${normalizeHeader(sheetName)}`);
  }
  const normCols = columns
    .map((c) => normalizeHeader(c.header))
    .filter(Boolean)
    .sort();
  return sha256(`tabular:${normCols.join('|')}`);
}

export function computeRowHash(rowCells, excludeCols = new Set()) {
  const keys = Object.keys(rowCells || {})
    .filter((k) => !excludeCols.has(k))
    .sort();
  const payload = keys.map((k) => {
    const c = rowCells[k];
    const v = c?.f ? `F:${c.f}` : `V:${c?.displayV ?? c?.v ?? ''}`;
    return `${k}=${v}`;
  });
  return sha256(payload.join('|'));
}

export function computeDedupKey(rowCells, dedupKeyColumns, occurrence = 0) {
  if (dedupKeyColumns && dedupKeyColumns.length > 0) {
    const parts = dedupKeyColumns.map((colLetter) => {
      const c = rowCells?.[colLetter];
      return String(c?.displayV ?? c?.v ?? '').trim().toLowerCase();
    });
    const joined = parts.join('|');
    if (joined.replace(/\|/g, '') !== '') {
      // Append occurrence only if > 0 so two legitimate identical same-day entries remain distinct
      // while matching rows on re-import keep the exact same key!
      return sha256(occurrence === 0 ? `k:${joined}` : `k:${joined}#${occurrence}`);
    }
  }
  const hash = computeRowHash(rowCells);
  return sha256(occurrence === 0 ? `h:${hash}` : `h:${hash}#${occurrence}`);
}

/**
 * Assign deterministic dedup keys across all data rows of a sheet, tracking duplicate occurrences
 * inside the same file.
 */
export function buildRowDedupKeys(parsedSheet, dataRowIndices, dedupKeyColumns) {
  const seenCounts = new Map();
  const result = new Map(); // rowIndex -> { dedupKey, rowHash }

  for (const r of dataRowIndices) {
    const cells = parsedSheet.rows.get(r) || {};
    const baseParts = (dedupKeyColumns || []).map((colLetter) => {
      const c = cells[colLetter];
      return String(c?.displayV ?? c?.v ?? '').trim().toLowerCase();
    });
    const rawBase = baseParts.join('|');
    const baseSig = rawBase.replace(/\|/g, '') ? `k:${rawBase}` : `h:${computeRowHash(cells)}`;
    const occ = seenCounts.get(baseSig) || 0;
    seenCounts.set(baseSig, occ + 1);

    result.set(r, {
      dedupKey: computeDedupKey(cells, dedupKeyColumns, occ),
      rowHash: computeRowHash(cells),
    });
  }

  return result;
}

/**
 * Look up saved mapping for a sheet by exact schemaSignature first, then sheet name hint.
 */
export async function findSavedMapping(workbookId, schemaSignature, sheetName, columns) {
  const bySig = await ImportMapping.findOne({ workbookId, schemaSignature }).lean();
  if (bySig) return { mapping: bySig, matchType: 'schema' };

  if (sheetName && columns?.length > 0) {
    const byName = await ImportMapping.findOne({
      workbookId,
      sheetNameHint: sheetName,
    }).sort({ lastUsedAt: -1 }).lean();
    if (byName) return { mapping: byName, matchType: 'sheet_name' };
  }
  return null;
}

/**
 * Apply saved mapping onto freshly detected columns (preserving any brand-new unknown columns!).
 */
export function applySavedMapping(saved, detectedColumns) {
  const colMap = saved.columnMap || {};
  const mappedColumns = detectedColumns.map((col) => {
    const norm = col.normalizedHeader || normalizeHeader(col.header);
    const savedCol = colMap[norm];
    if (!savedCol) {
      return { ...col, canonicalField: col.canonicalField ?? null, keep: true };
    }
    return {
      ...col,
      canonicalField: col.isRedacted ? null : (savedCol.canonicalField ?? null),
      keep: savedCol.keep !== false,
      dataType: savedCol.dataType || col.dataType,
    };
  });

  const dirCol = saved.directionColumnHeader
    ? mappedColumns.find((c) => (c.normalizedHeader || normalizeHeader(c.header)) === saved.directionColumnHeader)?.colLetter || null
    : null;

  const dedupKeyColumns = (saved.dedupKeyHeaders || [])
    .map((h) => mappedColumns.find((c) => (c.normalizedHeader || normalizeHeader(c.header)) === h)?.colLetter)
    .filter(Boolean);

  return {
    role: saved.role || 'custom',
    subRole: saved.subRole || 'other',
    columns: mappedColumns,
    directionColumn: dirCol,
    signConvention: saved.signConvention || 'auto',
    dedupKeyColumns,
    conflictMode: saved.conflictMode || 'skip',
    dateOrder: saved.dateOrder || 'DMY',
  };
}

/**
 * Compute re-import preview counts (new / changed / duplicates) against existing MongoDB rows.
 */
export async function computeReimportDiff(workbookId, sheetName, schemaSignature, parsedSheet, dataRowIndices, dedupKeyColumns) {
  const existingSheet = await Sheet.findOne({
    workbookId,
    $or: [{ schemaSignature }, { name: sheetName }],
  }).lean();

  if (!existingSheet) {
    return {
      existingSheetId: null,
      existingSheetName: null,
      newRows: dataRowIndices.length,
      changedRows: 0,
      duplicateRows: 0,
    };
  }

  const existingRows = await SheetRow.find({ sheetId: existingSheet._id, kind: 'data' })
    .select('dedupKey rowHash')
    .lean();
  const byKey = new Map();
  for (const er of existingRows) {
    if (er.dedupKey) byKey.set(er.dedupKey, er.rowHash);
  }

  const incoming = buildRowDedupKeys(parsedSheet, dataRowIndices, dedupKeyColumns);
  let newRows = 0;
  let changedRows = 0;
  let duplicateRows = 0;

  for (const r of dataRowIndices) {
    const { dedupKey, rowHash } = incoming.get(r);
    if (!byKey.has(dedupKey)) {
      newRows += 1;
    } else if (byKey.get(dedupKey) !== rowHash) {
      changedRows += 1;
    } else {
      duplicateRows += 1;
    }
  }

  return {
    existingSheetId: String(existingSheet._id),
    existingSheetName: existingSheet.name,
    newRows,
    changedRows,
    duplicateRows,
  };
}

export async function saveImportMapping(workbookId, sheetDoc) {
  const columnMap = {};
  for (const col of sheetDoc.mapping.columns || []) {
    if (col.isUserAdded) continue;
    const norm = col.normalizedHeader || normalizeHeader(col.header);
    columnMap[norm] = {
      canonicalField: col.canonicalField ?? null,
      keep: col.keep !== false,
      dataType: col.dataType,
    };
  }

  const findNormByLetter = (letter) => {
    const c = (sheetDoc.mapping.columns || []).find((col) => col.colLetter === letter);
    return c ? (c.normalizedHeader || normalizeHeader(c.header)) : null;
  };

  const payload = {
    workbookId,
    schemaSignature: sheetDoc.schemaSignature,
    sheetNameHint: sheetDoc.name,
    headerLabels: (sheetDoc.mapping.columns || []).filter((c) => !c.isUserAdded).map((c) => c.header),
    mode: sheetDoc.mode,
    headerRowIndex: sheetDoc.layout.headerRowIndex,
    dateOrder: sheetDoc.layout.dateOrder || 'DMY',
    role: sheetDoc.mapping.role,
    subRole: sheetDoc.mapping.subRole,
    columnMap,
    directionColumnHeader: sheetDoc.mapping.directionColumn ? findNormByLetter(sheetDoc.mapping.directionColumn) : null,
    signConvention: sheetDoc.mapping.signConvention || 'auto',
    dedupKeyHeaders: (sheetDoc.mapping.dedupKeyColumns || []).map(findNormByLetter).filter(Boolean),
    conflictMode: sheetDoc.mapping.conflictMode || 'skip',
    lastUsedAt: new Date(),
  };

  await ImportMapping.findOneAndUpdate(
    { workbookId, schemaSignature: sheetDoc.schemaSignature },
    { $set: payload, $inc: { useCount: 1 } },
    { upsert: true, new: true }
  );
}
