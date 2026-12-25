import { Link } from '../../models/Link.js';
import { recalculateWorkspace } from './formulaEngine.js';
import { syncAllRecordsInWorkbook } from './recordSync.js';
import { reconcileWorkbookTotals } from './reconciler.js';

/**
 * Recalculate a workbook AND cascade updates to any sibling workbooks that
 * reference it via cross-workbook links (BFS with cycle protection).
 */
export async function recalculateWithDependents(rootWorkbookId, { skipRootSync = false, maxDepth = 4 } = {}) {
  const visited = new Set();
  const queue = [{ id: String(rootWorkbookId), depth: 0 }];
  let rootCalcSummary = null;
  let rootReconciliation = null;
  const cascadedWorkbookIds = [];

  while (queue.length > 0) {
    const { id, depth } = queue.shift();
    if (visited.has(id) || depth > maxDepth) continue;
    visited.add(id);

    const calcSummary = await recalculateWorkspace(id);
    if (!(depth === 0 && skipRootSync)) {
      await syncAllRecordsInWorkbook(id);
    }
    const reconciliation = await reconcileWorkbookTotals(id);

    if (depth === 0) {
      rootCalcSummary = calcSummary;
      rootReconciliation = reconciliation;
    } else {
      cascadedWorkbookIds.push(id);
    }

    // Find any sibling workbooks linking TO this workbook.
    const depIds = await Link.distinct('workbookId', {
      toWorkbookId: id,
      status: 'resolved',
      workbookId: { $ne: id },
    });
    for (const dep of depIds) {
      const depStr = String(dep);
      if (!visited.has(depStr)) {
        queue.push({ id: depStr, depth: depth + 1 });
      }
    }
  }

  return {
    calcSummary: {
      totalFormulaCells: rootCalcSummary?.totalFormulaCells ?? 0,
      matchedCells: rootCalcSummary?.matchedCells ?? 0,
      mismatchedCells: rootCalcSummary?.mismatchedCells ?? 0,
      errorCells: rootCalcSummary?.errorCells ?? 0,
      unsupportedFormulas: rootCalcSummary?.unsupportedFormulas ?? 0,
      missingFiles: rootCalcSummary?.missingFiles ?? 0,
      totalsChecksPassed: rootReconciliation?.passed ?? 0,
      totalsChecksFailed: rootReconciliation?.failed ?? 0,
    },
    reconciliation: rootReconciliation,
    cascadedWorkbookIds,
  };
}
