import React, { useEffect, useMemo, useState } from 'react';
import {
  Plus,
  Trash2,
  Link2,
  AlertTriangle,
  Lock,
  Columns3,
  Save,
  Settings2,
} from 'lucide-react';
import { api } from '../api/client.js';
import { useToast } from './Toast.jsx';
import { Modal } from './Modal.jsx';
import { ROLE_LABELS, SUBROLE_OPTIONS } from '../utils/format.js';

function colIdxToLetter(index) {
  let col = index;
  let letter = '';
  while (col >= 0) {
    letter = String.fromCharCode((col % 26) + 65) + letter;
    col = Math.floor(col / 26) - 1;
  }
  return letter;
}

export function SheetViewerPage({ workbookId, onChanged }) {
  const { notify } = useToast();

  const [sheets, setSheets] = useState([]);
  const [activeSheetId, setActiveSheetId] = useState(null);
  const [detail, setDetail] = useState(null);
  const [loading, setLoading] = useState(true);

  const [selectedCell, setSelectedCell] = useState(null); // { rowIndex, colLetter }
  const [formulaInput, setFormulaInput] = useState('');
  const [savingCell, setSavingCell] = useState(false);

  const [fieldModal, setFieldModal] = useState(false);
  const [newFieldLabel, setNewFieldLabel] = useState('');
  const [newFieldType, setNewFieldType] = useState('string');

  const [mappingModal, setMappingModal] = useState(false);
  const [editRole, setEditRole] = useState('custom');
  const [editSubRole, setEditSubRole] = useState('other');

  const loadSheets = async () => {
    setLoading(true);
    try {
      const res = await api.listSheets(workbookId);
      const list = res.sheets || [];
      setSheets(list);
      setActiveSheetId((prev) => (prev && list.some((s) => s._id === prev) ? prev : list[0]?._id || null));
    } catch (err) {
      notify(err.message || 'Could not load sheets.', 'error');
    } finally {
      setLoading(false);
    }
  };

  const loadSheetDetail = async (sid) => {
    if (!sid) {
      setDetail(null);
      return;
    }
    try {
      const res = await api.getSheet(workbookId, sid);
      setDetail(res);
      setSelectedCell(null);
      setFormulaInput('');
    } catch (err) {
      notify(err.message || 'Could not load sheet.', 'error');
    }
  };

  useEffect(() => {
    loadSheets();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookId]);

  useEffect(() => {
    loadSheetDetail(activeSheetId);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookId, activeSheetId]);

  const rowMap = useMemo(() => {
    const m = new Map();
    for (const r of detail?.rows || []) m.set(r.rowIndex, r);
    return m;
  }, [detail]);

  const issueByCell = useMemo(() => {
    const m = new Map();
    for (const iss of detail?.issues || []) {
      if (iss.cellRef) m.set(iss.cellRef.toUpperCase(), iss);
    }
    return m;
  }, [detail]);

  // Build merge lookup maps so real Excel merged spans render accurately!
  const { mergeAnchorMap, mergeCoveredSet } = useMemo(() => {
    const anchor = new Map();
    const covered = new Set();
    for (const mr of detail?.sheet?.layout?.mergedRanges || []) {
      anchor.set(`${mr.s.r}:${mr.s.c}`, {
        rowSpan: mr.e.r - mr.s.r + 1,
        colSpan: mr.e.c - mr.s.c + 1,
      });
      for (let r = mr.s.r; r <= mr.e.r; r += 1) {
        for (let c = mr.s.c; c <= mr.e.c; c += 1) {
          if (r !== mr.s.r || c !== mr.s.c) covered.add(`${r}:${c}`);
        }
      }
    }
    return { mergeAnchorMap: anchor, mergeCoveredSet: covered };
  }, [detail]);

  const maxRow = useMemo(() => {
    if (!detail) return 0;
    const fromRows = detail.rows.reduce((m, r) => Math.max(m, r.rowIndex), 0);
    return Math.max(detail.sheet.layout?.maxRowIndex || 0, fromRows);
  }, [detail]);

  const maxCol = useMemo(() => {
    if (!detail) return 0;
    let mc = detail.sheet.layout?.maxColIndex || 0;
    for (const r of detail.rows) {
      for (const cellObj of Object.values(r.cells || {})) {
        const idx = cellObj?.colIndex;
        if (typeof idx === 'number' && idx > mc) mc = idx;
      }
    }
    return Math.min(mc, 25);
  }, [detail]);

  const selectCell = (rowIndex, colLetter) => {
    const cell = rowMap.get(rowIndex)?.cells?.[colLetter];
    setSelectedCell({ rowIndex, colLetter, cell });
    setFormulaInput(cell?.f ? cell.f : cell?.displayV ?? cell?.v ?? '');
  };

  const handleSaveCell = async (e) => {
    e.preventDefault();
    if (!selectedCell || !activeSheetId) return;
    setSavingCell(true);
    try {
      let val = formulaInput;
      // Preserve numeric input when literal number entered
      if (typeof val === 'string' && !val.startsWith('=') && val.trim() !== '' && /^-?\d+(\.\d+)?$/.test(val.trim())) {
        val = Number(val.trim());
      }
      const res = await api.editCell(workbookId, activeSheetId, {
        rowIndex: selectedCell.rowIndex,
        colLetter: selectedCell.colLetter,
        value: val === '' ? null : val,
      });
      setDetail((d) => (d ? { ...d, rows: res.rows } : d));
      if (res.redactionNotice) notify(res.redactionNotice, 'warning', 6000);
      else notify('Cell updated — dependent sheets recalculated via HyperFormula.', 'success');
      await onChanged?.();
      await loadSheetDetail(activeSheetId);
    } catch (err) {
      notify(err.message || 'Could not update cell.', 'error');
    } finally {
      setSavingCell(false);
    }
  };

  const handleAddRow = async () => {
    if (!activeSheetId) return;
    try {
      await api.addSheetRow(workbookId, activeSheetId, {});
      notify('Blank row appended with cloned row formulas.', 'success');
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not add row.', 'error');
    }
  };

  const handleDeleteRow = async (rowIndex) => {
    if (!activeSheetId) return;
    try {
      await api.deleteSheetRow(workbookId, activeSheetId, rowIndex);
      notify(`Row ${rowIndex + 1} removed and formulas updated.`, 'info');
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not delete row.', 'error');
    }
  };

  const handleAddField = async (e) => {
    e.preventDefault();
    if (!newFieldLabel.trim() || !activeSheetId) return;
    try {
      await api.addCustomField(workbookId, activeSheetId, {
        label: newFieldLabel.trim(),
        dataType: newFieldType,
      });
      setNewFieldLabel('');
      setFieldModal(false);
      notify('Custom field column added and included in Excel export.', 'success');
      await loadSheetDetail(activeSheetId);
      await loadSheets();
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not add field.', 'error');
    }
  };

  const handleSaveMapping = async (e) => {
    e.preventDefault();
    if (!activeSheetId) return;
    try {
      await api.updateSheetMapping(workbookId, activeSheetId, {
        role: editRole,
        subRole: editSubRole,
      });
      setMappingModal(false);
      notify('Sheet mapping updated and dashboard synced.', 'success');
      await loadSheets();
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not update mapping.', 'error');
    }
  };

  if (loading) {
    return <div className="ll-card p-10 text-center text-sm text-[var(--text-secondary)]">Loading sheets…</div>;
  }

  if (sheets.length === 0) {
    return (
      <div className="ll-card p-10 text-center text-sm text-[var(--text-secondary)]">
        No sheets imported yet. Upload an Excel or CSV file to inspect formulas and live grid cells.
      </div>
    );
  }

  const sheet = detail?.sheet;

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">Sheets &amp; Formulas</h1>
          <p className="text-sm text-[var(--text-secondary)] mt-1">
            Click any cell to inspect or edit its literal value or Excel formula. Changes cascade live across linked sheets.
          </p>
        </div>
        {sheet && (
          <div className="flex flex-wrap gap-2">
            {sheet.mode === 'tabular' && (
              <>
                <button
                  type="button"
                  onClick={() => setFieldModal(true)}
                  className="ll-btn-ghost px-3 py-1.5 text-xs font-medium inline-flex items-center gap-1.5 cursor-pointer"
                >
                  <Columns3 className="w-3.5 h-3.5" /> Add Field
                </button>
                <button
                  type="button"
                  onClick={handleAddRow}
                  className="ll-btn-ghost px-3 py-1.5 text-xs font-medium inline-flex items-center gap-1.5 cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" /> Add Row
                </button>
              </>
            )}
            <button
              type="button"
              onClick={() => {
                setEditRole(sheet.mapping?.role || 'custom');
                setEditSubRole(sheet.mapping?.subRole || 'other');
                setMappingModal(true);
              }}
              className="ll-btn-ghost px-3 py-1.5 text-xs font-medium inline-flex items-center gap-1.5 cursor-pointer"
            >
              <Settings2 className="w-3.5 h-3.5" /> Mapping
            </button>
          </div>
        )}
      </div>

      {/* Sheet Tab Bar */}
      <div className="flex gap-1.5 overflow-x-auto pb-1">
        {sheets.map((s) => (
          <button
            key={s._id}
            type="button"
            onClick={() => setActiveSheetId(s._id)}
            className={`px-3.5 py-2 rounded-lg text-xs font-medium whitespace-nowrap border transition cursor-pointer shrink-0 ${
              s._id === activeSheetId
                ? 'border-[var(--accent)] bg-teal-600/12 dark:bg-teal-400/15 text-teal-800 dark:text-teal-200'
                : 'border-[var(--border-subtle)] bg-[var(--surface-card)] text-[var(--text-secondary)] hover:text-[var(--text-primary)]'
            }`}
          >
            {s.name}
            <span className="ml-1.5 text-[10px] opacity-70">{ROLE_LABELS[s.mapping?.role]}</span>
            {s.stats?.formulaCount > 0 && (
              <span className="ml-1.5 text-[10px] px-1 rounded bg-violet-500/12 text-violet-700 dark:text-violet-300">
                {s.stats.formulaCount} fx
              </span>
            )}
          </button>
        ))}
      </div>

      {/* Formula Bar */}
      {sheet && (
        <form onSubmit={handleSaveCell} className="ll-card p-2.5 flex flex-wrap items-center gap-2">
          <div className="px-2.5 py-1.5 rounded-md ll-muted font-mono-num text-xs font-semibold min-w-[4.5rem] text-center">
            {selectedCell ? `${selectedCell.colLetter}${selectedCell.rowIndex + 1}` : '—'}
          </div>
          <span className="text-xs font-mono-num text-violet-600 dark:text-violet-400 font-semibold">fx</span>
          <input
            type="text"
            disabled={!selectedCell}
            value={formulaInput}
            onChange={(e) => setFormulaInput(e.target.value)}
            placeholder={selectedCell ? 'Enter value or =FORMULA(...)' : 'Select a cell to view or edit formula'}
            aria-label="Formula bar"
            className="ll-input flex-1 min-w-[200px] px-3 py-1.5 text-xs font-mono-num"
          />
          {selectedCell && (
            <button
              type="submit"
              disabled={savingCell}
              className="ll-btn-primary px-3 py-1.5 text-xs inline-flex items-center gap-1.5 cursor-pointer"
            >
              <Save className="w-3.5 h-3.5" /> {savingCell ? 'Saving…' : 'Apply'}
            </button>
          )}
          {selectedCell?.cell?.origV !== undefined && selectedCell?.cell?.f && (
            <span className="text-[11px] text-[var(--text-secondary)] px-2">
              Original cache: <strong className="font-mono-num">{String(selectedCell.cell.origV)}</strong>
            </span>
          )}
        </form>
      )}

      {/* Spreadsheet Grid */}
      {sheet && (
        <section className="ll-card overflow-hidden">
          <div className="ll-table-wrap max-h-[62dvh]" tabIndex={0} role="region" aria-label={`Spreadsheet ${sheet.name}`}>
            <table className="text-xs w-full">
              <thead>
                <tr>
                  <th className="sheet-grid-cell px-2 py-1.5 w-12 text-center font-mono-num text-[var(--text-secondary)]">#</th>
                  {Array.from({ length: maxCol + 1 }, (_, c) => (
                    <th key={c} className="sheet-grid-cell px-2.5 py-1.5 text-left font-mono-num text-[var(--text-secondary)] min-w-[100px]">
                      {colIdxToLetter(c)}
                    </th>
                  ))}
                  {sheet.mode === 'tabular' && (
                    <th className="sheet-grid-cell px-2 py-1.5 w-10 text-center text-[var(--text-secondary)]" />
                  )}
                </tr>
              </thead>
              <tbody>
                {Array.from({ length: maxRow + 1 }, (_, r) => {
                  const rowDoc = rowMap.get(r);
                  const kind = rowDoc?.kind || 'blank';
                  const rowBg =
                    kind === 'header'
                      ? 'bg-teal-600/12 dark:bg-teal-400/15 font-semibold'
                      : kind === 'totals'
                        ? 'bg-amber-500/10 font-semibold'
                        : kind === 'banner'
                          ? 'bg-[var(--surface-muted)]/60 font-semibold'
                          : '';

                  return (
                    <tr key={r} className={rowBg}>
                      <td className="sheet-grid-cell px-2 py-1.5 text-center font-mono-num text-[11px] text-[var(--text-secondary)] bg-[var(--surface-muted)]/40">
                        {r + 1}
                      </td>
                      {Array.from({ length: maxCol + 1 }, (_, c) => {
                        if (mergeCoveredSet.has(`${r}:${c}`)) return null;
                        const span = mergeAnchorMap.get(`${r}:${c}`);
                        const colLetter = colIdxToLetter(c);
                        const cell = rowDoc?.cells?.[colLetter];
                        const ref = `${colLetter}${r + 1}`;
                        const issue = issueByCell.get(ref);
                        const isSelected = selectedCell?.rowIndex === r && selectedCell?.colLetter === colLetter;
                        const display = cell ? (cell.displayV ?? cell.v) : '';

                        return (
                          <td
                            key={c}
                            rowSpan={span?.rowSpan}
                            colSpan={span?.colSpan}
                            onClick={() => selectCell(r, colLetter)}
                            title={
                              issue
                                ? issue.message
                                : cell?.f
                                  ? `Formula: ${cell.f}`
                                  : cell?.l?.target
                                    ? `Link: ${cell.l.target}`
                                    : undefined
                            }
                            className={`sheet-grid-cell px-2.5 py-1.5 whitespace-nowrap max-w-[260px] truncate cursor-pointer transition ${
                              isSelected ? 'ring-2 ring-inset ring-[var(--accent)] bg-teal-500/8' : ''
                            } ${issue ? 'bg-amber-500/10' : ''} ${cell?.errorCode ? 'text-rose-600 dark:text-rose-400' : ''}`}
                          >
                            <div className="flex items-center gap-1 min-w-0">
                              {cell?.f && (
                                <span className="text-[9px] font-mono-num text-violet-600 dark:text-violet-300 shrink-0">fx</span>
                              )}
                              {cell?.redacted && (
                                <Lock className="w-3 h-3 text-rose-500 shrink-0" aria-label="Redacted for security" />
                              )}
                              {issue && (
                                <AlertTriangle className="w-3 h-3 text-amber-500 shrink-0" aria-label={issue.message} />
                              )}
                              <span className={`truncate ${typeof display === 'number' ? 'font-mono-num ml-auto' : ''}`}>
                                {display === null || display === undefined ? '' : String(display)}
                              </span>
                            </div>
                          </td>
                        );
                      })}
                      {sheet.mode === 'tabular' && (
                        <td className="sheet-grid-cell px-1.5 py-1 text-center">
                          {kind === 'data' && (
                            <button
                              type="button"
                              onClick={() => handleDeleteRow(r)}
                              aria-label={`Delete row ${r + 1}`}
                              className="p-1 rounded hover:bg-rose-500/10 text-[var(--text-secondary)] hover:text-rose-600 cursor-pointer"
                            >
                              <Trash2 className="w-3 h-3" />
                            </button>
                          )}
                        </td>
                      )}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {/* Linked Sheets Summary */}
      {detail && (detail.outgoingLinks.length > 0 || detail.incomingLinks.length > 0) && (
        <section className="ll-card p-4 space-y-2.5 text-xs">
          <h2 className="font-semibold flex items-center gap-1.5">
            <Link2 className="w-4 h-4 text-[var(--accent)]" />
            Sheet Links ({detail.outgoingLinks.length} outgoing · {detail.incomingLinks.length} incoming)
          </h2>
          <div className="flex flex-wrap gap-2">
            {detail.outgoingLinks.slice(0, 12).map((l) => (
              <button
                key={l._id}
                type="button"
                disabled={!l.toSheetId}
                onClick={() => l.toSheetId && setActiveSheetId(l.toSheetId)}
                className={`px-2.5 py-1 rounded-full border text-[11px] transition ${
                  l.status === 'resolved'
                    ? 'border-[var(--border-subtle)] ll-muted hover:border-[var(--accent)] cursor-pointer'
                    : 'border-amber-500/35 bg-amber-500/10 text-amber-800 dark:text-amber-200 cursor-default'
                }`}
              >
                {l.fromRef} → {l.toFileName && l.type === 'external_workbook' ? `[${l.toFileName}]` : ''}
                {l.toSheetName}!{l.toRef}
              </button>
            ))}
          </div>
        </section>
      )}

      {/* Add Custom Field Modal */}
      <Modal
        open={fieldModal}
        onClose={() => setFieldModal(false)}
        title={`Add custom field to ${sheet?.name || ''}`}
        size="sm"
        footer={
          <>
            <button type="button" onClick={() => setFieldModal(false)} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
              Cancel
            </button>
            <button type="submit" form="add-field-form" className="ll-btn-primary px-4 py-1.5 text-sm cursor-pointer">
              Add Field
            </button>
          </>
        }
      >
        <form id="add-field-form" onSubmit={handleAddField} className="space-y-3.5">
          <div>
            <label htmlFor="nf-label" className="block text-xs font-medium mb-1">Field name</label>
            <input
              id="nf-label"
              type="text"
              required
              autoFocus
              value={newFieldLabel}
              onChange={(e) => setNewFieldLabel(e.target.value)}
              placeholder="e.g. Receipt URL, Tax Deductible, Tags"
              className="ll-input w-full px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label htmlFor="nf-type" className="block text-xs font-medium mb-1">Data type</label>
            <select
              id="nf-type"
              value={newFieldType}
              onChange={(e) => setNewFieldType(e.target.value)}
              className="ll-input w-full px-3 py-2 text-sm cursor-pointer"
            >
              <option value="string">Text</option>
              <option value="number">Number</option>
              <option value="currency">Currency</option>
              <option value="date">Date</option>
              <option value="boolean">Yes / No</option>
            </select>
          </div>
        </form>
      </Modal>

      {/* Edit Mapping Modal */}
      <Modal
        open={mappingModal}
        onClose={() => setMappingModal(false)}
        title={`Edit sheet mapping — ${sheet?.name || ''}`}
        size="sm"
        footer={
          <>
            <button type="button" onClick={() => setMappingModal(false)} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
              Cancel
            </button>
            <button type="submit" form="map-form" className="ll-btn-primary px-4 py-1.5 text-sm cursor-pointer">
              Save Mapping
            </button>
          </>
        }
      >
        <form id="map-form" onSubmit={handleSaveMapping} className="space-y-3.5">
          <div>
            <label htmlFor="em-role" className="block text-xs font-medium mb-1">Sheet role</label>
            <select
              id="em-role"
              value={editRole}
              onChange={(e) => {
                const nr = e.target.value;
                setEditRole(nr);
                setEditSubRole(SUBROLE_OPTIONS[nr]?.[0]?.value || 'other');
              }}
              className="ll-input w-full px-3 py-2 text-sm cursor-pointer"
            >
              <option value="expenses">Expenses</option>
              <option value="income">Income</option>
              <option value="credit_cards">Credit Cards</option>
              <option value="loans">Loans</option>
              <option value="custom">Custom Table</option>
            </select>
          </div>
          <div>
            <label htmlFor="em-subrole" className="block text-xs font-medium mb-1">Sub-role</label>
            <select
              id="em-subrole"
              value={editSubRole}
              onChange={(e) => setEditSubRole(e.target.value)}
              className="ll-input w-full px-3 py-2 text-sm cursor-pointer"
            >
              {(SUBROLE_OPTIONS[editRole] || SUBROLE_OPTIONS.custom).map((o) => (
                <option key={o.value} value={o.value}>{o.label}</option>
              ))}
            </select>
          </div>
        </form>
      </Modal>
    </div>
  );
}
