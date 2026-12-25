import React, { useEffect, useMemo, useState } from 'react';
import { Link2, CheckCircle2 } from 'lucide-react';
import { Modal } from './Modal.jsx';
import { api } from '../api/client.js';
import { useToast } from './Toast.jsx';

function colIdxToLetter(index) {
  let col = index;
  let letter = '';
  while (col >= 0) {
    letter = String.fromCharCode((col % 26) + 65) + letter;
    col = Math.floor(col / 26) - 1;
  }
  return letter;
}

/**
 * Guided Cross-File & Cross-Sheet Link Builder.
 * Lets users link ANY result, amount, date, aggregate SUM/AVG/COUNT, or lookup field
 * from another workbook/file or sheet without typing Excel formula syntax manually!
 */
export function LinkBuilderModal({ open, onClose, workbookId, destSheet, selectedCell, onApplied }) {
  const { notify } = useToast();
  const [catalog, setCatalog] = useState([]);
  const [mode, setMode] = useState('cell'); // cell | aggregate | lookup
  const [sourceWorkbookId, setSourceWorkbookId] = useState('');
  const [sourceSheetId, setSourceSheetId] = useState('');
  const [previewData, setPreviewData] = useState(null);

  // cell mode
  const [sourceCellRef, setSourceCellRef] = useState('');
  // aggregate mode
  const [aggregateFn, setAggregateFn] = useState('SUM');
  const [sourceColLetter, setSourceColLetter] = useState('');
  const [filterColLetter, setFilterColLetter] = useState('');
  const [filterValue, setFilterValue] = useState('');
  // lookup mode
  const [localKeyColLetter, setLocalKeyColLetter] = useState('');
  const [sourceKeyColLetter, setSourceKeyColLetter] = useState('');
  const [sourceReturnColLetter, setSourceReturnColLetter] = useState('');
  const [newFieldLabel, setNewFieldLabel] = useState('');

  const [busy, setBusy] = useState(false);

  useEffect(() => {
    if (!open) return;
    api
      .getLinkTargets()
      .then((res) => {
        const wbs = res.workbooks || [];
        setCatalog(wbs);
        if (wbs.length > 0) {
          const otherWb = wbs.find((w) => w.workbookId !== workbookId) || wbs[0];
          setSourceWorkbookId(otherWb.workbookId);
          setSourceSheetId(otherWb.sheets[0]?.sheetId || '');
        }
      })
      .catch((err) => notify(err.message || 'Could not load linkable files.', 'error'));
    if (destSheet?.mapping?.columns?.[0]) {
      setLocalKeyColLetter(destSheet.mapping.columns[0].colLetter);
    }
    setSourceCellRef('');
    setNewFieldLabel('');
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, workbookId]);

  const activeSrcWb = useMemo(
    () => catalog.find((w) => w.workbookId === sourceWorkbookId) || null,
    [catalog, sourceWorkbookId]
  );
  const activeSrcSheet = useMemo(
    () => activeSrcWb?.sheets.find((s) => s.sheetId === sourceSheetId) || null,
    [activeSrcWb, sourceSheetId]
  );

  useEffect(() => {
    if (!open || !sourceWorkbookId || !sourceSheetId) {
      setPreviewData(null);
      return;
    }
    api
      .previewLinkTarget(sourceWorkbookId, sourceSheetId)
      .then((data) => {
        setPreviewData(data);
        const cols = data.sheet?.mapping?.columns || [];
        if (cols.length > 0) {
          setSourceKeyColLetter(cols[0].colLetter);
          const numCol = cols.find((c) => c.dataType === 'currency' || c.dataType === 'number') || cols[1] || cols[0];
          setSourceColLetter(numCol.colLetter);
          setSourceReturnColLetter(numCol.colLetter);
        }
      })
      .catch(() => setPreviewData(null));
  }, [open, sourceWorkbookId, sourceSheetId]);

  const formulaPreview = useMemo(() => {
    if (!activeSrcWb || !activeSrcSheet) return '';
    const isSame = activeSrcWb.workbookId === workbookId;
    const prefix = isSame
      ? `'${activeSrcSheet.name.replace(/'/g, "''")}'!`
      : `'[${activeSrcWb.workbookName.replace(/[\[\]]/g, '')}]${activeSrcSheet.name.replace(/'/g, "''")}'!`;
    const r1 = (activeSrcSheet.dataStartRow ?? 1) + 1;
    const r2 = Math.max(r1, (activeSrcSheet.dataEndRow ?? activeSrcSheet.maxRowIndex ?? r1) + 1);

    if (mode === 'cell') return sourceCellRef ? `=${prefix}${sourceCellRef}` : '';
    if (mode === 'aggregate') {
      if (!sourceColLetter) return '';
      if (aggregateFn === 'SUMIF') {
        return `=SUMIF(${prefix}$${filterColLetter || sourceColLetter}$${r1}:$${filterColLetter || sourceColLetter}$${r2},"${filterValue}",${prefix}$${sourceColLetter}$${r1}:$${sourceColLetter}$${r2})`;
      }
      if (aggregateFn === 'COUNTIF') {
        return `=COUNTIF(${prefix}$${filterColLetter || sourceColLetter}$${r1}:$${filterColLetter || sourceColLetter}$${r2},"${filterValue}")`;
      }
      return `=${aggregateFn}(${prefix}$${sourceColLetter}$${r1}:$${sourceColLetter}$${r2})`;
    }
    if (!localKeyColLetter || !sourceKeyColLetter || !sourceReturnColLetter) return '';
    const firstR1 = (destSheet?.layout?.headerRowIndex ?? 0) + 2;
    return `=IFERROR(INDEX(${prefix}$${sourceReturnColLetter}$${r1}:$${sourceReturnColLetter}$${r2},MATCH(${localKeyColLetter}${firstR1},${prefix}$${sourceKeyColLetter}$${r1}:$${sourceKeyColLetter}$${r2},0)),"")`;
  }, [activeSrcWb, activeSrcSheet, workbookId, mode, sourceCellRef, aggregateFn, sourceColLetter, filterColLetter, filterValue, localKeyColLetter, sourceKeyColLetter, sourceReturnColLetter, destSheet]);

  const handleApply = async (e) => {
    e.preventDefault();
    if (!destSheet || !activeSrcWb || !activeSrcSheet) return;
    if ((mode === 'cell' || mode === 'aggregate') && !selectedCell) {
      notify('Select a destination cell on the sheet first.', 'warning');
      return;
    }
    setBusy(true);
    try {
      const payload = {
        targetSheetId: destSheet._id,
        mode,
        sourceWorkbookId,
        sourceSheetId,
        destRowIndex: mode === 'lookup' ? undefined : selectedCell?.rowIndex,
        destColLetter: mode === 'lookup' ? undefined : selectedCell?.colLetter,
        sourceCellRef: mode === 'cell' ? sourceCellRef : undefined,
        aggregateFn: mode === 'aggregate' ? aggregateFn : undefined,
        sourceColLetter: mode === 'aggregate' ? sourceColLetter : undefined,
        filterColLetter: mode === 'aggregate' && (aggregateFn === 'SUMIF' || aggregateFn === 'COUNTIF') ? filterColLetter : undefined,
        filterValue: mode === 'aggregate' && (aggregateFn === 'SUMIF' || aggregateFn === 'COUNTIF') ? filterValue : undefined,
        localKeyColLetter: mode === 'lookup' ? localKeyColLetter : undefined,
        sourceKeyColLetter: mode === 'lookup' ? sourceKeyColLetter : undefined,
        sourceReturnColLetter: mode === 'lookup' ? sourceReturnColLetter : undefined,
        newFieldLabel: mode === 'lookup' ? newFieldLabel.trim() || `${activeSrcSheet.name} Link` : undefined,
        applyToAllRows: true,
      };
      const res = await api.applyLink(workbookId, payload);
      notify(`Live link applied (${res.formula}). Updating source data now recalculates this automatically!`, 'success', 6000);
      await onApplied?.();
      onClose();
    } catch (err) {
      notify(err.message || 'Could not apply link.', 'error');
    } finally {
      setBusy(false);
    }
  };

  return (
    <Modal
      open={open}
      onClose={onClose}
      title="Link data from another file or sheet"
      size="lg"
      footer={
        <>
          <button type="button" onClick={onClose} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
            Cancel
          </button>
          <button
            type="button"
            disabled={busy || !formulaPreview}
            onClick={handleApply}
            className="ll-btn-primary px-4 py-1.5 text-sm inline-flex items-center gap-1.5 cursor-pointer"
          >
            <CheckCircle2 className="w-4 h-4" />
            {busy ? 'Linking…' : 'Insert Live Link'}
          </button>
        </>
      }
    >
      <div className="space-y-4 text-xs">
        <div className="flex flex-wrap items-center justify-between gap-2 p-2.5 rounded-lg ll-muted">
          <div className="flex items-center gap-2">
            <Link2 className="w-4 h-4 text-[var(--accent)]" />
            <span>
              Destination:{' '}
              <strong>
                {destSheet?.name}
                {mode !== 'lookup' && selectedCell ? `!${selectedCell.colLetter}${selectedCell.rowIndex + 1}` : ' (new linked column)'}
              </strong>
            </span>
          </div>
          <div className="flex p-0.5 rounded-md bg-[var(--surface-card)] border border-[var(--border-subtle)]">
            {[
              { id: 'cell', label: 'Cell Result / Amount / Date' },
              { id: 'aggregate', label: 'Sum / Avg / Count' },
              { id: 'lookup', label: 'Lookup Column (VLOOKUP)' },
            ].map((m) => (
              <button
                key={m.id}
                type="button"
                onClick={() => setMode(m.id)}
                className={`px-2.5 py-1 rounded text-[11px] font-medium cursor-pointer ${
                  mode === m.id ? 'bg-teal-600/15 text-teal-800 dark:text-teal-200' : 'text-[var(--text-secondary)]'
                }`}
              >
                {m.label}
              </button>
            ))}
          </div>
        </div>

        {/* Step 1: Choose Source File & Sheet */}
        <div className="grid sm:grid-cols-2 gap-3">
          <div>
            <label className="block font-medium text-[var(--text-secondary)] mb-1">1. Source File / Workbook</label>
            <select
              value={sourceWorkbookId}
              onChange={(e) => {
                const wid = e.target.value;
                setSourceWorkbookId(wid);
                const found = catalog.find((w) => w.workbookId === wid);
                setSourceSheetId(found?.sheets[0]?.sheetId || '');
              }}
              className="ll-input w-full px-3 py-2 text-xs cursor-pointer"
            >
              {catalog.map((w) => (
                <option key={w.workbookId} value={w.workbookId}>
                  {w.workbookName} {w.workbookId === workbookId ? '(current workbook)' : '(external file)'}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="block font-medium text-[var(--text-secondary)] mb-1">2. Source Sheet</label>
            <select
              value={sourceSheetId}
              onChange={(e) => setSourceSheetId(e.target.value)}
              className="ll-input w-full px-3 py-2 text-xs cursor-pointer"
            >
              {(activeSrcWb?.sheets || []).map((s) => (
                <option key={s.sheetId} value={s.sheetId}>
                  {s.name}
                </option>
              ))}
            </select>
          </div>
        </div>

        {/* Mode-specific picker */}
        {mode === 'cell' && previewData && (
          <div className="space-y-2">
            <div className="flex items-center justify-between">
              <span className="font-medium text-[var(--text-secondary)]">
                3. Click any cell (amount, date, or formula result) to link:
              </span>
              {sourceCellRef && (
                <span className="font-mono-num px-2 py-0.5 rounded bg-teal-500/15 text-teal-800 dark:text-teal-200 font-semibold">
                  Selected: {sourceCellRef}
                </span>
              )}
            </div>
            <div className="ll-table-wrap rounded-lg border border-[var(--border-subtle)] max-h-60" tabIndex={0} role="region" aria-label="Source cell picker">
              <table className="text-xs w-full">
                <thead>
                  <tr>
                    <th className="px-2 py-1 text-[var(--text-secondary)] border-r border-[var(--border-subtle)]">#</th>
                    {Array.from({ length: Math.min((previewData.sheet.layout?.maxColIndex ?? 0) + 1, 10) }, (_, c) => (
                      <th key={c} className="px-2 py-1 font-mono-num text-[var(--text-secondary)] border-r border-[var(--border-subtle)]">
                        {colIdxToLetter(c)}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {previewData.rows.map((r) => (
                    <tr key={r.rowIndex} className="border-t border-[var(--border-subtle)]">
                      <td className="px-2 py-1 font-mono-num text-[var(--text-secondary)] border-r border-[var(--border-subtle)]">
                        {r.rowIndex + 1}
                      </td>
                      {Array.from({ length: Math.min((previewData.sheet.layout?.maxColIndex ?? 0) + 1, 10) }, (_, c) => {
                        const cl = colIdxToLetter(c);
                        const cell = r.cells?.[cl];
                        const ref = `${cl}${r.rowIndex + 1}`;
                        const active = sourceCellRef === ref;
                        return (
                          <td
                            key={cl}
                            onClick={() => setSourceCellRef(ref)}
                            className={`px-2 py-1 border-r border-[var(--border-subtle)] cursor-pointer whitespace-nowrap max-w-[160px] truncate ${
                              active ? 'bg-teal-600 text-white font-semibold' : 'hover:bg-teal-500/10'
                            }`}
                          >
                            {cell ? String(cell.displayV ?? cell.v ?? '') : ''}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {mode === 'aggregate' && activeSrcSheet && (
          <div className="grid sm:grid-cols-2 lg:grid-cols-4 gap-3">
            <div>
              <label className="block font-medium text-[var(--text-secondary)] mb-1">Function</label>
              <select
                value={aggregateFn}
                onChange={(e) => setAggregateFn(e.target.value)}
                className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
              >
                {['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MIN', 'MAX', 'SUMIF', 'COUNTIF'].map((fn) => (
                  <option key={fn} value={fn}>{fn}</option>
                ))}
              </select>
            </div>
            <div>
              <label className="block font-medium text-[var(--text-secondary)] mb-1">Source Column</label>
              <select
                value={sourceColLetter}
                onChange={(e) => setSourceColLetter(e.target.value)}
                className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
              >
                {(activeSrcSheet.columns || []).map((c) => (
                  <option key={c.colLetter} value={c.colLetter}>
                    {c.colLetter} — {c.header}
                  </option>
                ))}
              </select>
            </div>
            {(aggregateFn === 'SUMIF' || aggregateFn === 'COUNTIF') && (
              <>
                <div>
                  <label className="block font-medium text-[var(--text-secondary)] mb-1">Where Column</label>
                  <select
                    value={filterColLetter}
                    onChange={(e) => setFilterColLetter(e.target.value)}
                    className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
                  >
                    <option value="">Same column</option>
                    {(activeSrcSheet.columns || []).map((c) => (
                      <option key={c.colLetter} value={c.colLetter}>
                        {c.colLetter} — {c.header}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-medium text-[var(--text-secondary)] mb-1">Equals Value</label>
                  <input
                    type="text"
                    value={filterValue}
                    onChange={(e) => setFilterValue(e.target.value)}
                    placeholder="e.g. Expense, Groceries"
                    className="ll-input w-full px-2.5 py-2 text-xs"
                  />
                </div>
              </>
            )}
          </div>
        )}

        {mode === 'lookup' && activeSrcSheet && (
          <div className="grid sm:grid-cols-2 gap-3">
            <div>
              <label className="block font-medium text-[var(--text-secondary)] mb-1">Match column in {destSheet?.name}</label>
              <select
                value={localKeyColLetter}
                onChange={(e) => setLocalKeyColLetter(e.target.value)}
                className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
              >
                {(destSheet?.mapping?.columns || []).map((c) => (
                  <option key={c.colLetter} value={c.colLetter}>
                    {c.colLetter} — {c.header}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block font-medium text-[var(--text-secondary)] mb-1">Matching ID/key column in {activeSrcSheet.name}</label>
              <select
                value={sourceKeyColLetter}
                onChange={(e) => setSourceKeyColLetter(e.target.value)}
                className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
              >
                {(activeSrcSheet.columns || []).map((c) => (
                  <option key={c.colLetter} value={c.colLetter}>
                    {c.colLetter} — {c.header}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block font-medium text-[var(--text-secondary)] mb-1">Pull value from column</label>
              <select
                value={sourceReturnColLetter}
                onChange={(e) => setSourceReturnColLetter(e.target.value)}
                className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
              >
                {(activeSrcSheet.columns || []).map((c) => (
                  <option key={c.colLetter} value={c.colLetter}>
                    {c.colLetter} — {c.header}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block font-medium text-[var(--text-secondary)] mb-1">New column name</label>
              <input
                type="text"
                value={newFieldLabel}
                onChange={(e) => setNewFieldLabel(e.target.value)}
                placeholder={`e.g. ${activeSrcSheet.name} Value`}
                className="ll-input w-full px-2.5 py-2 text-xs"
              />
            </div>
          </div>
        )}

        {/* Formula Preview */}
        {formulaPreview && (
          <div className="p-3 rounded-lg bg-violet-500/8 border border-violet-500/25 space-y-1">
            <div className="text-[10px] font-semibold uppercase tracking-wider text-violet-700 dark:text-violet-300">
              Live formula to insert (auto-updates when source changes!)
            </div>
            <div className="font-mono-num text-xs break-all">{formulaPreview}</div>
          </div>
        )}
      </div>
    </Modal>
  );
}
