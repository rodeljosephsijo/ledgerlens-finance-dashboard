import { parseWorkbookBuffer, redactParsedSheet } from './parser.js';
import { detectSheetStructure, extractColumnsFromHeader } from './structureDetector.js';
import { detectColumnTypes } from './typeDetector.js';
import { suggestSheetMapping } from './roleMapper.js';
import { detectAllLinks } from './linkDetector.js';
import {
  applySavedMapping,
  buildRowDedupKeys,
  computeRowHash,
  computeSchemaSignature,
  computeReimportDiff,
  findSavedMapping,
  saveImportMapping,
} from './dedupService.js';
import { allocateHfSheetName, recalculateWorkspace } from '../calc/formulaEngine.js';
import { reconcileWorkbookTotals } from '../calc/reconciler.js';
import { syncAllRecordsInWorkbook } from '../calc/recordSync.js';
import { SourceFile } from '../../models/SourceFile.js';
import { Sheet } from '../../models/Sheet.js';
import { SheetRow } from '../../models/SheetRow.js';
import { Link } from '../../models/Link.js';
import { FormulaIssue } from '../../models/FormulaIssue.js';
import { ImportRun } from '../../models/ImportRun.js';
import { Workbook } from '../../models/Workbook.js';
import { colIndexToLetter } from '../../utils/excelCoords.js';

function buildPreviewRows(parsedSheet, maxRows = 12) {
  const limit = Math.min(parsedSheet.maxRowIndex + 1, maxRows);
  const rows = [];
  for (let r = 0; r < limit; r += 1) {
    const rowMap = parsedSheet.rows.get(r) || {};
    const cells = {};
    for (let c = 0; c <= Math.min(parsedSheet.maxColIndex, 20); c += 1) {
      const colLetter = colIndexToLetter(c);
      const cell = rowMap[colLetter];
      if (!cell) continue;
      cells[colLetter] = {
        v: cell.redacted ? cell.v : (cell.displayV ?? cell.v),
        f: cell.f || null,
        hasLink: Boolean(cell.l),
        redacted: Boolean(cell.redacted),
        errorCode: cell.errorCode || null,
      };
    }
    rows.push({ rowIndex: r, cells });
  }
  return rows;
}

/**
 * Analyze one or more uploaded buffers and build a rich preview payload (NO writes to DB!).
 * Supports optional `overrides` map keyed by `tempKey` so the preview dynamically re-evaluates
 * when the user changes a header row, date order, or dedup key.
 */
export async function previewImportBatch(workbookId, files, overridesByKey = {}) {
  const [existingSheets, existingFiles] = await Promise.all([
    Sheet.find({ workbookId }).lean(),
    SourceFile.find({ workbookId }).lean(),
  ]);

  const parsedFiles = files.map((f) => parseWorkbookBuffer(f.buffer, f.originalname));
  const allParsedSheets = [];
  const allRedactionEvents = [];

  for (let fi = 0; fi < parsedFiles.length; fi += 1) {
    const pf = parsedFiles[fi];
    for (const ps of pf.sheets) {
      const tempKey = `${fi}::${ps.sheetIndex}::${ps.name}`;
      const override = overridesByKey[tempKey] || {};
      const headerOverride =
        override.headerRowIndex !== undefined ? override.headerRowIndex : undefined;

      const structure = detectSheetStructure(ps, headerOverride);
      const redaction = redactParsedSheet(ps, structure.headerRowIndex);
      allRedactionEvents.push(...redaction.redactionEvents);

      const rawCols = extractColumnsFromHeader(ps, structure.headerRowIndex);
      const typed = detectColumnTypes(ps, rawCols, structure);
      const suggested = suggestSheetMapping(ps, structure, typed.columns);
      const schemaSignature = computeSchemaSignature(structure.mode, typed.columns, ps.name);

      const savedMatch = await findSavedMapping(workbookId, schemaSignature, ps.name, typed.columns);
      const mapping = savedMatch
        ? { ...suggested, ...applySavedMapping(savedMatch.mapping, typed.columns) }
        : suggested;

      // Apply explicit dedup/date overrides from caller if provided during re-preview.
      const effectiveDedupCols = Array.isArray(override.dedupKeyColumns)
        ? override.dedupKeyColumns
        : mapping.dedupKeyColumns;
      const effectiveDateOrder = override.dateOrder || savedMatch?.mapping?.dateOrder || typed.dateOrder;

      const reimportDiff =
        structure.mode === 'tabular'
          ? await computeReimportDiff(
              workbookId,
              ps.name,
              schemaSignature,
              ps,
              structure.dataRowIndices || [],
              effectiveDedupCols
            )
          : { existingSheetId: null, existingSheetName: null, newRows: ps.rows.size, changedRows: 0, duplicateRows: 0 };

      allParsedSheets.push({
        tempKey,
        fileIndex: fi,
        fileName: pf.originalName,
        fileType: pf.fileType,
        fileHash: pf.fileHash,
        sizeBytes: pf.sizeBytes,
        externalLinkTargets: pf.externalLinkTargets,
        name: ps.name,
        sheetIndex: ps.sheetIndex,
        maxRowIndex: ps.maxRowIndex,
        maxColIndex: ps.maxColIndex,
        merges: ps.merges,
        frozenRows: ps.frozenRows,
        frozenCols: ps.frozenCols,
        rows: ps.rows,
        formulaCount: ps.formulaCount,
        cellCount: ps.cellCount,
        structure,
        mapping: {
          ...mapping,
          dedupKeyColumns: effectiveDedupCols,
        },
        schemaSignature,
        savedMappingMatched: Boolean(savedMatch),
        savedMappingMatchType: savedMatch?.matchType || null,
        currencyHint: typed.currencyHint,
        dateOrder: effectiveDateOrder,
        dateOrderAmbiguous: typed.dateOrderAmbiguous,
        redactedColumns: redaction.redactedColumns,
        redactionEvents: redaction.redactionEvents,
        reimportDiff,
      });
    }
  }

  const linkReport = detectAllLinks(allParsedSheets, existingSheets, existingFiles);

  // Strip raw Maps before returning JSON preview.
  const previewSheets = allParsedSheets.map((s) => ({
    tempKey: s.tempKey,
    fileIndex: s.fileIndex,
    fileName: s.fileName,
    name: s.name,
    sheetIndex: s.sheetIndex,
    mode: s.structure.mode,
    headerRowIndex: s.structure.headerRowIndex,
    headerConfidence: s.structure.headerConfidence,
    candidateScores: s.structure.candidateScores,
    dataStartRow: s.structure.dataStartRow,
    dataEndRow: s.structure.dataEndRow,
    totalsRowIndices: s.structure.totalsRowIndices,
    dataRowCount: (s.structure.dataRowIndices || []).length,
    totalRowCount: s.maxRowIndex + 1,
    totalColCount: s.maxColIndex + 1,
    formulaCount: s.formulaCount,
    mergedRangeCount: s.merges.length,
    merges: s.merges,
    schemaSignature: s.schemaSignature,
    savedMappingMatched: s.savedMappingMatched,
    savedMappingMatchType: s.savedMappingMatchType,
    currencyHint: s.currencyHint,
    dateOrder: s.dateOrder,
    dateOrderAmbiguous: s.dateOrderAmbiguous,
    redactedColumns: s.redactedColumns,
    redactionEvents: s.redactionEvents,
    mapping: s.mapping,
    reimportDiff: s.reimportDiff,
    previewRows: buildPreviewRows(s, 14),
  }));

  return {
    files: parsedFiles.map((pf, idx) => ({
      fileIndex: idx,
      originalName: pf.originalName,
      fileType: pf.fileType,
      sizeBytes: pf.sizeBytes,
      sheetCount: pf.sheets.length,
      externalLinkTargets: pf.externalLinkTargets,
    })),
    sheets: previewSheets,
    links: linkReport.links,
    missingFiles: linkReport.missingFiles,
    redactionEvents: allRedactionEvents,
    rawParsedFiles: parsedFiles, // used internally by commit if called directly in tests
    rawParsedSheets: allParsedSheets,
  };
}

/**
 * Commit an import batch into MongoDB with user-confirmed mappings, save mapping profiles,
 * run HyperFormula recalculation, sync records/categories, and reconcile totals!
 */
export async function commitImportBatch(workbookId, files, userDecisions = {}) {
  const existingSheets = await Sheet.find({ workbookId }).lean();
  const existingFiles = await SourceFile.find({ workbookId }).lean();
  const usedHfNames = new Set(existingSheets.map((s) => s.hfSheetName.toLowerCase()));

  const parsedFiles = files.map((f) => parseWorkbookBuffer(f.buffer, f.originalname));
  const sourceFileDocs = [];

  for (const pf of parsedFiles) {
    // Reuse source file doc if same filename + hash exists? Create fresh audit record for clean tracking.
    const existingSameFile = await SourceFile.findOne({
      workbookId,
      normalizedName: pf.normalizedName,
    });
    if (existingSameFile) {
      existingSameFile.fileHash = pf.fileHash;
      existingSameFile.sizeBytes = pf.sizeBytes;
      existingSameFile.externalLinkTargets = {
        ...(existingSameFile.externalLinkTargets || {}),
        ...(pf.externalLinkTargets || {}),
      };
      existingSameFile.sheetCount = pf.sheets.length;
      await existingSameFile.save();
      sourceFileDocs.push(existingSameFile);
    } else {
      const sf = await SourceFile.create({
        workbookId,
        originalName: pf.originalName,
        normalizedName: pf.normalizedName,
        fileType: pf.fileType,
        fileHash: pf.fileHash,
        sizeBytes: pf.sizeBytes,
        externalLinkTargets: pf.externalLinkTargets || {},
        sheetCount: pf.sheets.length,
      });
      sourceFileDocs.push(sf);
    }
  }

  const processedSheets = [];
  const tempKeyToSheetDoc = new Map();
  let insertedRowsTotal = 0;
  let updatedRowsTotal = 0;
  let skippedRowsTotal = 0;
  let redactedTotal = 0;
  const securityIssues = [];
  const ambiguityIssues = [];
  const sheetSummaries = [];

  for (let fi = 0; fi < parsedFiles.length; fi += 1) {
    const pf = parsedFiles[fi];
    const sfDoc = sourceFileDocs[fi];

    for (const ps of pf.sheets) {
      const tempKey = `${fi}::${ps.sheetIndex}::${ps.name}`;
      const decision = userDecisions[tempKey] || userDecisions[ps.name] || {};

      // Never drop sheets silently; default to keeping every sheet.
      const headerOverride =
        decision.headerRowIndex !== undefined ? decision.headerRowIndex : undefined;
      const structure = detectSheetStructure(ps, headerOverride);

      // Override totals rows if user manually edited them in preview.
      if (Array.isArray(decision.totalsRowIndices) && structure.mode === 'tabular') {
        structure.totalsRowIndices = decision.totalsRowIndices.map(Number);
        const totalsSet = new Set(structure.totalsRowIndices);
        structure.dataRowIndices = [];
        for (let r = structure.dataStartRow; r <= ps.maxRowIndex; r += 1) {
          const rowMap = ps.rows.get(r);
          const hasContent = rowMap && Object.values(rowMap).some((c) => c.f || (c.v !== null && c.v !== undefined && String(c.v).trim() !== ''));
          if (!hasContent) continue;
          if (!totalsSet.has(r)) structure.dataRowIndices.push(r);
        }
        structure.dataEndRow =
          structure.dataRowIndices.length > 0
            ? structure.dataRowIndices[structure.dataRowIndices.length - 1]
            : structure.dataStartRow - 1;
      }

      // SECURITY REDACTION RUNS BEFORE ANYTHING TOUCHES MONGODB!
      const redaction = redactParsedSheet(ps, structure.headerRowIndex);
      redactedTotal += redaction.redactionEvents.length;
      if (redaction.redactionEvents.length > 0) {
        sfDoc.redactedCount = (sfDoc.redactedCount || 0) + redaction.redactionEvents.length;
        await sfDoc.save();
      }

      const rawCols = extractColumnsFromHeader(ps, structure.headerRowIndex);
      const typed = detectColumnTypes(ps, rawCols, structure);
      const suggested = suggestSheetMapping(ps, structure, typed.columns);
      const schemaSignature = computeSchemaSignature(structure.mode, typed.columns, ps.name);

      const savedMatch = await findSavedMapping(workbookId, schemaSignature, ps.name, typed.columns);
      let finalMapping = savedMatch
        ? { ...suggested, ...applySavedMapping(savedMatch.mapping, typed.columns) }
        : suggested;

      // Apply user-confirmed decision overrides.
      if (decision.role) finalMapping.role = decision.role;
      if (decision.subRole) finalMapping.subRole = decision.subRole;
      if (decision.directionColumn !== undefined) finalMapping.directionColumn = decision.directionColumn;
      if (decision.signConvention) finalMapping.signConvention = decision.signConvention;
      if (Array.isArray(decision.dedupKeyColumns)) finalMapping.dedupKeyColumns = decision.dedupKeyColumns;
      if (decision.conflictMode) finalMapping.conflictMode = decision.conflictMode;

      if (Array.isArray(decision.columns) && decision.columns.length > 0) {
        const byLetter = new Map(decision.columns.map((c) => [c.colLetter, c]));
        finalMapping.columns = finalMapping.columns.map((col) => {
          const uc = byLetter.get(col.colLetter);
          if (!uc) return { ...col, keep: true };
          return {
            ...col,
            canonicalField: col.isRedacted ? null : (uc.canonicalField || null),
            keep: uc.keep !== false,
            dataType: uc.dataType || col.dataType,
          };
        });
      }

      const dateOrder = decision.dateOrder || typed.dateOrder || 'DMY';

      // Match existing sheet for duplicate-free re-import (by schemaSignature or same sourceFile + name).
      const existingSheetDoc = await Sheet.findOne({
        workbookId,
        $or: [
          { sourceFileId: sfDoc._id, name: ps.name },
          { schemaSignature, name: ps.name },
        ],
      });

      const isReimport = Boolean(existingSheetDoc);
      const conflictMode = decision.conflictMode || finalMapping.conflictMode || 'skip';
      let sheetDoc;

      if (existingSheetDoc) {
        existingSheetDoc.sourceFileId = sfDoc._id;
        existingSheetDoc.sourceFileName = pf.originalName;
        existingSheetDoc.mode = structure.mode;
        existingSheetDoc.schemaSignature = schemaSignature;
        existingSheetDoc.layout = {
          headerRowIndex: structure.headerRowIndex,
          dataStartRow: structure.dataStartRow,
          dataEndRow: structure.dataEndRow,
          totalsRowIndices: structure.totalsRowIndices || [],
          blankRowIndices: structure.blankRowIndices || [],
          maxColIndex: Math.max(ps.maxColIndex, existingSheetDoc.layout?.maxColIndex || 0),
          maxRowIndex: ps.maxRowIndex,
          frozenRows: ps.frozenRows,
          frozenCols: ps.frozenCols,
          mergedRanges: ps.merges,
          dateOrder,
          dateOrderAmbiguous: typed.dateOrderAmbiguous,
        };
        existingSheetDoc.mapping = finalMapping;
        existingSheetDoc.currencyHint = decision.currencyHint || typed.currencyHint || existingSheetDoc.currencyHint;
        existingSheetDoc.redactedColumns = redaction.redactedColumns;
        sheetDoc = await existingSheetDoc.save();
      } else {
        const hfSheetName = allocateHfSheetName(ps.name, usedHfNames);
        sheetDoc = await Sheet.create({
          workbookId,
          sourceFileId: sfDoc._id,
          sourceFileName: pf.originalName,
          name: ps.name,
          hfSheetName,
          sheetIndex: existingSheets.length + processedSheets.length,
          mode: structure.mode,
          schemaSignature,
          layout: {
            headerRowIndex: structure.headerRowIndex,
            dataStartRow: structure.dataStartRow,
            dataEndRow: structure.dataEndRow,
            totalsRowIndices: structure.totalsRowIndices || [],
            blankRowIndices: structure.blankRowIndices || [],
            maxColIndex: ps.maxColIndex,
            maxRowIndex: ps.maxRowIndex,
            frozenRows: ps.frozenRows,
            frozenCols: ps.frozenCols,
            mergedRanges: ps.merges,
            dateOrder,
            dateOrderAmbiguous: typed.dateOrderAmbiguous,
          },
          mapping: finalMapping,
          currencyHint: decision.currencyHint || typed.currencyHint || null,
          redactedColumns: redaction.redactedColumns,
        });
      }

      // Persist SheetRows with duplicate handling.
      const totalsSet = new Set(structure.totalsRowIndices || []);
      const blankSet = new Set(structure.blankRowIndices || []);
      const dataRowIndices = structure.dataRowIndices || [];
      const dataSet = new Set(dataRowIndices);

      let sInserted = 0;
      let sUpdated = 0;
      let sSkipped = 0;

      if (!isReimport || conflictMode === 'replace' || structure.mode !== 'tabular') {
        await SheetRow.deleteMany({ sheetId: sheetDoc._id });
        const dedupMap =
          structure.mode === 'tabular'
            ? buildRowDedupKeys(ps, dataRowIndices, finalMapping.dedupKeyColumns)
            : new Map();

        const docs = [];
        for (let r = 0; r <= ps.maxRowIndex; r += 1) {
          const cells = ps.rows.get(r);
          if (!cells || Object.keys(cells).length === 0) continue;

          let kind = 'summary';
          if (structure.mode === 'tabular') {
            if (r < structure.headerRowIndex) kind = 'banner';
            else if (r === structure.headerRowIndex) kind = 'header';
            else if (totalsSet.has(r)) kind = 'totals';
            else if (blankSet.has(r)) kind = 'blank';
            else if (dataSet.has(r)) kind = 'data';
            else kind = 'summary';
          }

          const dk = dedupMap.get(r);
          docs.push({
            workbookId,
            sheetId: sheetDoc._id,
            rowIndex: r,
            kind,
            dedupKey: dk?.dedupKey || null,
            rowHash: dk?.rowHash || computeRowHash(cells),
            cells,
          });
          if (kind === 'data' || structure.mode !== 'tabular') sInserted += 1;
        }
        if (docs.length > 0) await SheetRow.insertMany(docs);
      } else {
        // Re-import in `skip` or `update` mode: preserve existing rows and avoid duplicates!
        const existingRows = await SheetRow.find({ sheetId: sheetDoc._id }).sort({ rowIndex: 1 });
        const existingDataByKey = new Map();
        let maxExistingRow = existingRows.reduce((m, er) => Math.max(m, er.rowIndex), structure.headerRowIndex ?? 0);

        for (const er of existingRows) {
          if (er.kind === 'data' && er.dedupKey) {
            existingDataByKey.set(er.dedupKey, er);
          }
        }

        const dedupMap = buildRowDedupKeys(ps, dataRowIndices, finalMapping.dedupKeyColumns);
        const existingTotals = existingRows.filter((er) => er.kind === 'totals');
        const nextNewRows = [];

        for (const r of dataRowIndices) {
          const cells = ps.rows.get(r) || {};
          const { dedupKey, rowHash } = dedupMap.get(r);
          const match = existingDataByKey.get(dedupKey);

          if (match) {
            if (conflictMode === 'update' && match.rowHash !== rowHash) {
              match.cells = cells;
              match.rowHash = rowHash;
              match.markModified('cells');
              await match.save();
              sUpdated += 1;
            } else {
              sSkipped += 1;
            }
          } else {
            nextNewRows.push({ cells, dedupKey, rowHash });
          }
        }

        if (nextNewRows.length > 0) {
          // Insert new rows BEFORE existing totals rows if any exist.
          const oldEndData = existingRows
            .filter((er) => er.kind === 'data')
            .reduce((m, er) => Math.max(m, er.rowIndex), structure.headerRowIndex ?? 0);
          const insertStart = existingTotals.length > 0 ? oldEndData + 1 : maxExistingRow + 1;

          if (existingTotals.length > 0) {
            // Move existing totals rows down cleanly.
            for (const tr of [...existingTotals].sort((a, b) => b.rowIndex - a.rowIndex)) {
              tr.rowIndex += nextNewRows.length;
              await tr.save();
            }
          }

          const toInsert = nextNewRows.map((nr, i) => ({
            workbookId,
            sheetId: sheetDoc._id,
            rowIndex: insertStart + i,
            kind: 'data',
            dedupKey: nr.dedupKey,
            rowHash: nr.rowHash,
            cells: nr.cells,
          }));
          await SheetRow.insertMany(toInsert);
          sInserted += toInsert.length;

          const updatedTotals = existingTotals.map((tr) => tr.rowIndex);
          sheetDoc.layout.dataEndRow = insertStart + nextNewRows.length - 1;
          sheetDoc.layout.totalsRowIndices = updatedTotals;
          sheetDoc.layout.maxRowIndex = Math.max(
            sheetDoc.layout.maxRowIndex,
            sheetDoc.layout.dataEndRow,
            ...updatedTotals
          );
          await sheetDoc.save();
        }
      }

      // Refresh sheet stats.
      const finalRows = await SheetRow.find({ sheetId: sheetDoc._id }).select('kind cells').lean();
      sheetDoc.stats = {
        rowCount: finalRows.length,
        dataRowCount: finalRows.filter((fr) => fr.kind === 'data').length,
        formulaCount: finalRows.reduce(
          (acc, fr) => acc + Object.values(fr.cells || {}).filter((c) => Boolean(c.f)).length,
          0
        ),
        totalsRowCount: finalRows.filter((fr) => fr.kind === 'totals').length,
      };
      await sheetDoc.save();

      // Save mapping profile for duplicate-free future re-imports!
      if (structure.mode === 'tabular') {
        await saveImportMapping(workbookId, sheetDoc);
      }

      for (const rev of redaction.redactionEvents) {
        securityIssues.push({
          workbookId,
          sheetId: sheetDoc._id,
          sheetName: sheetDoc.name,
          cellRef: rev.cellRef,
          issueType: 'security_redacted',
          severity: 'warning',
          message: rev.message,
          details: { reason: rev.reason },
        });
      }
      if (typed.dateOrderAmbiguous) {
        ambiguityIssues.push({
          workbookId,
          sheetId: sheetDoc._id,
          sheetName: sheetDoc.name,
          cellRef: '',
          issueType: 'date_ambiguity',
          severity: 'info',
          message: `Dates on "${sheetDoc.name}" are ambiguous (DD/MM vs MM/DD). Using ${dateOrder}.`,
        });
      }

      insertedRowsTotal += sInserted;
      updatedRowsTotal += sUpdated;
      skippedRowsTotal += sSkipped;

      sheetSummaries.push({
        sheetId: String(sheetDoc._id),
        name: sheetDoc.name,
        sourceFileName: pf.originalName,
        mode: sheetDoc.mode,
        role: sheetDoc.mapping.role,
        subRole: sheetDoc.mapping.subRole,
        inserted: sInserted,
        updated: sUpdated,
        skipped: sSkipped,
        redacted: redaction.redactionEvents.length,
      });

      const enriched = {
        ...ps,
        tempKey,
        fileName: pf.originalName,
        structure,
        mapping: finalMapping,
      };
      processedSheets.push(enriched);
      tempKeyToSheetDoc.set(tempKey, sheetDoc);
    }
  }

  // Persist detected links (cross-sheet formulas, external links, hyperlinks, foreign-key joins).
  const linkReport = detectAllLinks(processedSheets, existingSheets, existingFiles);
  const sheetIdsInBatch = Array.from(tempKeyToSheetDoc.values()).map((d) => d._id);
  await Link.deleteMany({ workbookId, fromSheetId: { $in: sheetIdsInBatch } });

  const linkDocs = linkReport.links
    .map((lnk) => {
      const fromDoc = tempKeyToSheetDoc.get(lnk.fromTempKey);
      if (!fromDoc) return null;
      const toDoc = lnk.toTempKey ? tempKeyToSheetDoc.get(lnk.toTempKey) : null;
      return {
        workbookId,
        type: lnk.type,
        fromSheetId: fromDoc._id,
        fromSheetName: fromDoc.name,
        fromRef: lnk.fromRef,
        toFileName: lnk.toFileName || null,
        toSheetId: toDoc?._id || lnk.toSheetId || null,
        toSheetName: lnk.toSheetName || null,
        toRef: lnk.toRef || '',
        status: lnk.status,
        formula: lnk.formula || null,
        confidence: lnk.confidence ?? 1,
      };
    })
    .filter(Boolean);
  if (linkDocs.length > 0) {
    await Link.insertMany(linkDocs);
  }

  // Update workbook default currency if unset and detected on imported sheets.
  const wbDoc = await Workbook.findById(workbookId);
  if (wbDoc && !wbDoc.defaultCurrency) {
    const firstCurrency = Array.from(tempKeyToSheetDoc.values()).find((d) => d.currencyHint)?.currencyHint || null;
    if (firstCurrency) {
      wbDoc.defaultCurrency = firstCurrency;
      await wbDoc.save();
    }
  }

  // Persist security & date ambiguity notices.
  if (securityIssues.length > 0) {
    await FormulaIssue.insertMany(securityIssues);
  }
  if (ambiguityIssues.length > 0) {
    await FormulaIssue.deleteMany({
      workbookId,
      sheetId: { $in: sheetIdsInBatch },
      issueType: 'date_ambiguity',
    });
    await FormulaIssue.insertMany(ambiguityIssues);
  }

  // Recalculate workspace formulas with HyperFormula!
  const calcSummary = await recalculateWorkspace(workbookId);

  // Sync canonical records & categories from calculated SheetRows!
  await syncAllRecordsInWorkbook(workbookId);

  // Reconcile imported totals against original Excel cells!
  const reconciliation = await reconcileWorkbookTotals(workbookId);

  // Record audit entry.
  const importRun = await ImportRun.create({
    workbookId,
    fileNames: parsedFiles.map((pf) => pf.originalName),
    sheetSummaries,
    counts: {
      inserted: insertedRowsTotal,
      updated: updatedRowsTotal,
      skipped: skippedRowsTotal,
      redacted: redactedTotal,
    },
    totalsChecks: reconciliation.checks,
    unresolvedLinks: linkDocs.filter((l) => l.status !== 'resolved'),
    calcSummary: {
      ...calcSummary,
      issues: undefined,
      totalsChecksPassed: reconciliation.passed,
      totalsChecksFailed: reconciliation.failed,
    },
  });

  return {
    importRunId: String(importRun._id),
    sheets: sheetSummaries,
    counts: importRun.counts,
    calcSummary: {
      totalFormulaCells: calcSummary.totalFormulaCells,
      matchedCells: calcSummary.matchedCells,
      mismatchedCells: calcSummary.mismatchedCells,
      errorCells: calcSummary.errorCells,
      unsupportedFormulas: calcSummary.unsupportedFormulas,
      missingFiles: calcSummary.missingFiles,
      totalsChecksPassed: reconciliation.passed,
      totalsChecksFailed: reconciliation.failed,
    },
    totalsChecks: reconciliation.checks,
    missingFiles: linkReport.missingFiles,
    linksCount: linkDocs.length,
    securityRedactions: securityIssues.length,
  };
}
