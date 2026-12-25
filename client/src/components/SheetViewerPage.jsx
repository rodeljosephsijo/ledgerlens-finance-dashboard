import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Plus,
  Trash2,
  Link2,
  AlertTriangle,
  Lock,
  Columns3,
  Save,
  Settings2,
  Table2,
  LayoutGrid,
  Copy,
  Bold,
  Undo2,
  Redo2,
  Sigma,
  Search,
  ChevronLeft,
  ChevronRight,
  Pencil,
  MoreHorizontal,
  Upload,
  Check,
} from 'lucide-react';
import { api } from '../api/client.js';
import { useToast } from './Toast.jsx';
import { Modal } from './Modal.jsx';
import { NewSheetModal } from './NewSheetModal.jsx';
import { LinkBuilderModal } from './LinkBuilderModal.jsx';
import { formatMoney, ROLE_LABELS, SUBROLE_OPTIONS } from '../utils/format.js';

function colIdxToLetter(index) {
  let col = index;
  let letter = '';
  while (col >= 0) {
    letter = String.fromCharCode((col % 26) + 65) + letter;
    col = Math.floor(col / 26) - 1;
  }
  return letter;
}

function colLetterToIdx(letter) {
  let res = 0;
  const s = String(letter || '').toUpperCase();
  for (let i = 0; i < s.length; i += 1) {
    res = res * 26 + (s.charCodeAt(i) - 64);
  }
  return res - 1;
}

const HIGHLIGHT_SWATCHES = [
  { label: 'None', value: null, preview: 'transparent' },
  { label: 'Mint', value: '#ccfbf1', preview: '#ccfbf1' },
  { label: 'Sun', value: '#fef3c7', preview: '#fef3c7' },
  { label: 'Sky', value: '#e0f2fe', preview: '#e0f2fe' },
  { label: 'Rose', value: '#ffe4e6', preview: '#ffe4e6' },
];

export function SheetViewerPage({ workbookId, onChanged, onNavigate }) {
  const { notify } = useToast();

  const [sheets, setSheets] = useState([]);
  const [activeSheetId, setActiveSheetId] = useState(null);
  const [detail, setDetail] = useState(null);
  const [loading, setLoading] = useState(true);
  const [viewMode, setViewMode] = useState('table'); // 'table' | 'simple'

  // Pagination & search (keeps 1,500+ row workbooks buttery fast!)
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(100);
  const [searchQ, setSearchQ] = useState('');

  // Selection, inline editing, formula bar, & undo/redo
  const [selectedCell, setSelectedCell] = useState(null); // { rowIndex, colLetter, cell }
  const [inlineEditing, setInlineEditing] = useState(null); // { rowIndex, colLetter, draft }
  const [formulaInput, setFormulaInput] = useState('');
  const [formulaSuggestOpen, setFormulaSuggestOpen] = useState(false);
  const [formulaCatalog, setFormulaCatalog] = useState([]);
  const [savingCell, setSavingCell] = useState(false);
  const [undoStack, setUndoStack] = useState([]);
  const [redoStack, setRedoStack] = useState([]);
  const inlineInputRef = useRef(null);
  const formulaBarRef = useRef(null);

  // Modals
  const [newSheetOpen, setNewSheetOpen] = useState(false);
  const [linkModalOpen, setLinkModalOpen] = useState(false);
  const [renameModal, setRenameModal] = useState(false);
  const [renameVal, setRenameVal] = useState('');
  const [deleteSheetModal, setDeleteSheetModal] = useState(false);

  const [fieldModal, setFieldModal] = useState(false);
  const [editingField, setEditingField] = useState(null); // null = add new, colObj = edit existing
  const [fieldLabel, setFieldLabel] = useState('');
  const [fieldType, setFieldType] = useState('string');
  const [fieldOptionsText, setFieldOptionsText] = useState('');
  const [fieldFormula, setFieldFormula] = useState('');
  const [applyFormulaRows, setApplyFormulaRows] = useState(true);

  const [totalsModal, setTotalsModal] = useState(false);
  const [totalsDraft, setTotalsDraft] = useState({});

  const [mappingModal, setMappingModal] = useState(false);
  const [editRole, setEditRole] = useState('custom');
  const [editSubRole, setEditSubRole] = useState('other');

  // Simple UI Add/Edit Entry Modal
  const [entryModal, setEntryModal] = useState(false);
  const [entryRow, setEntryRow] = useState(null); // null = add, rowObj = edit
  const [entryValues, setEntryValues] = useState({});
  const [entrySaving, setEntrySaving] = useState(false);

  // Load formula catalog once per workbook
  useEffect(() => {
    api
      .getFormulaCatalog(workbookId)
      .then((res) => setFormulaCatalog(res.featured || []))
      .catch(() => {});
  }, [workbookId]);

  const loadSheets = async (preferId = undefined) => {
    setLoading(true);
    try {
      const res = await api.listSheets(workbookId);
      const list = res.sheets || [];
      setSheets(list);
      setActiveSheetId((prev) => {
        if (preferId && list.some((s) => s._id === preferId)) return preferId;
        if (prev && list.some((s) => s._id === prev)) return prev;
        return list[0]?._id || null;
      });
    } catch (err) {
      notify(err.message || 'Could not load sheets.', 'error');
    } finally {
      setLoading(false);
    }
  };

  const loadSheetDetail = async (sid, opts = {}) => {
    if (!sid) {
      setDetail(null);
      return;
    }
    try {
      const res = await api.getSheet(workbookId, sid, {
        page: opts.page ?? page,
        limit: opts.limit ?? pageSize,
        q: (opts.q ?? searchQ).trim() || undefined,
      });
      setDetail(res);
    } catch (err) {
      notify(err.message || 'Could not load sheet.', 'error');
    }
  };

  useEffect(() => {
    loadSheets();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookId]);

  useEffect(() => {
    setPage(1);
    setSelectedCell(null);
    setInlineEditing(null);
    setFormulaInput('');
    setUndoStack([]);
    setRedoStack([]);
  }, [activeSheetId]);

  useEffect(() => {
    const t = setTimeout(() => {
      if (activeSheetId) loadSheetDetail(activeSheetId, { page, limit: pageSize, q: searchQ });
    }, searchQ ? 180 : 0);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookId, activeSheetId, page, pageSize, searchQ]);

  useEffect(() => {
    if (inlineEditing && inlineInputRef.current) {
      inlineInputRef.current.focus();
      inlineInputRef.current.select();
    }
  }, [inlineEditing]);

  const sheet = detail?.sheet || null;
  const rows = detail?.rows || [];
  const pagination = detail?.pagination || { page: 1, pageSize: 100, totalPages: 1, totalDataRows: 0 };

  const rowMap = useMemo(() => {
    const m = new Map();
    for (const r of rows) m.set(r.rowIndex, r);
    return m;
  }, [rows]);

  const dataRowsVisible = useMemo(() => rows.filter((r) => r.kind === 'data'), [rows]);
  const colByLetter = useMemo(() => {
    const m = new Map();
    for (const c of sheet?.mapping?.columns || []) m.set(c.colLetter, c);
    return m;
  }, [sheet]);

  const issueByCell = useMemo(() => {
    const m = new Map();
    for (const iss of detail?.issues || []) {
      if (iss.cellRef) m.set(iss.cellRef.toUpperCase(), iss);
    }
    return m;
  }, [detail]);

  const { mergeAnchorMap, mergeCoveredSet } = useMemo(() => {
    const anchor = new Map();
    const covered = new Set();
    for (const mr of sheet?.layout?.mergedRanges || []) {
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
  }, [sheet]);

  const visibleRowIndices = useMemo(() => {
    if (!sheet) return [];
    if (rows.length > 0 && pagination.paginated) return rows.map((r) => r.rowIndex);
    const maxR = Math.max(sheet.layout?.maxRowIndex || 0, rows.reduce((m, r) => Math.max(m, r.rowIndex), 0));
    return Array.from({ length: Math.min(maxR + 1, 500) }, (_, i) => i);
  }, [sheet, rows, pagination.paginated]);

  const maxCol = useMemo(() => {
    if (!sheet) return 0;
    let mc = sheet.layout?.maxColIndex || 0;
    for (const r of rows) {
      for (const cellObj of Object.values(r.cells || {})) {
        if (typeof cellObj?.colIndex === 'number' && cellObj.colIndex > mc) mc = cellObj.colIndex;
      }
    }
    return Math.min(mc, 30);
  }, [sheet, rows]);

  const parseDraftValue = (raw) => {
    if (raw === '' || raw === null || raw === undefined) return null;
    if (typeof raw === 'string' && !raw.startsWith('=') && /^-?\d+(\.\d+)?$/.test(raw.trim())) {
      return Number(raw.trim());
    }
    return raw;
  };

  const commitCellValue = async (rowIndex, colLetter, rawDraft, { pushUndo = true } = {}) => {
    if (!activeSheetId) return;
    const prevCell = rowMap.get(rowIndex)?.cells?.[colLetter];
    const prevRaw = prevCell?.f ? prevCell.f : prevCell?.displayV ?? prevCell?.v ?? null;
    const nextVal = parseDraftValue(rawDraft);

    if (String(prevRaw ?? '') === String(nextVal ?? '')) return;

    setSavingCell(true);
    try {
      const res = await api.editCell(workbookId, activeSheetId, {
        rowIndex,
        colLetter,
        value: nextVal,
      });
      if (pushUndo) {
        setUndoStack((s) => [...s.slice(-24), { rowIndex, colLetter, prev: prevRaw, next: nextVal }]);
        setRedoStack([]);
      }
      if (res.redactionNotice) notify(res.redactionNotice, 'warning', 6000);
      else if (res.cascadedWorkbookCount > 0) {
        notify(`Saved & auto-updated ${res.cascadedWorkbookCount} linked workbook(s)!`, 'success');
      }
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not update cell.', 'error');
    } finally {
      setSavingCell(false);
    }
  };

  const handleUndo = async () => {
    if (undoStack.length === 0) return;
    const last = undoStack[undoStack.length - 1];
    setUndoStack((s) => s.slice(0, -1));
    setRedoStack((s) => [...s, last]);
    await commitCellValue(last.rowIndex, last.colLetter, last.prev, { pushUndo: false });
    notify(`Undid change on ${last.colLetter}${last.rowIndex + 1}.`, 'info', 2500);
  };

  const handleRedo = async () => {
    if (redoStack.length === 0) return;
    const next = redoStack[redoStack.length - 1];
    setRedoStack((s) => s.slice(0, -1));
    setUndoStack((s) => [...s, next]);
    await commitCellValue(next.rowIndex, next.colLetter, next.next, { pushUndo: false });
    notify(`Redid change on ${next.colLetter}${next.rowIndex + 1}.`, 'info', 2500);
  };

  const selectCell = (rowIndex, colLetter) => {
    // Click-to-reference! If formula bar is actively typing a formula ending with operator/(/,
    // clicking another cell inserts its reference instead of losing the formula draft!
    if (
      formulaInput.startsWith('=') &&
      /[=+\-*/,(:\s]$/.test(formulaInput) &&
      selectedCell &&
      !(selectedCell.rowIndex === rowIndex && selectedCell.colLetter === colLetter)
    ) {
      const ref = `${colLetter}${rowIndex + 1}`;
      setFormulaInput((prev) => `${prev}${ref}`);
      formulaBarRef.current?.focus();
      return;
    }

    const cell = rowMap.get(rowIndex)?.cells?.[colLetter];
    setSelectedCell({ rowIndex, colLetter, cell });
    setFormulaInput(cell?.f ? cell.f : cell?.displayV ?? cell?.v ?? '');
    setFormulaSuggestOpen(false);
  };

  const handleSaveFormulaBar = async (e) => {
    e.preventDefault();
    if (!selectedCell) return;
    await commitCellValue(selectedCell.rowIndex, selectedCell.colLetter, formulaInput);
    setFormulaSuggestOpen(false);
  };

  // Paste tab-separated Excel/Sheets blocks directly into the table!
  const handleGridPaste = async (e) => {
    if (!selectedCell || inlineEditing || !activeSheetId) return;
    const text = e.clipboardData?.getData('text/plain') || '';
    if (!text.includes('\t') && !text.includes('\n')) return;
    e.preventDefault();

    const lines = text.replace(/\r/g, '').split('\n').filter((l) => l.length > 0);
    const startColIdx = selectedCell.cell?.colIndex ?? colLetterToIdx(selectedCell.colLetter);
    const edits = [];
    for (let rOff = 0; rOff < lines.length; rOff += 1) {
      const cols = lines[rOff].split('\t');
      for (let cOff = 0; cOff < cols.length; cOff += 1) {
        edits.push({
          rowIndex: selectedCell.rowIndex + rOff,
          colLetter: colIdxToLetter(startColIdx + cOff),
          value: parseDraftValue(cols[cOff]),
        });
      }
    }
    if (edits.length === 0) return;
    try {
      const res = await api.batchEditCells(workbookId, activeSheetId, edits);
      notify(`Pasted ${res.updatedCount} cell(s) and recalculated formulas.`, 'success');
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Paste failed.', 'error');
    }
  };

  // Keyboard navigation across the spreadsheet grid
  const handleGridKeyDown = (e) => {
    if (!selectedCell || inlineEditing || e.target.tagName === 'INPUT' || e.target.tagName === 'SELECT') return;
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
      e.preventDefault();
      if (e.shiftKey) handleRedo();
      else handleUndo();
      return;
    }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'y') {
      e.preventDefault();
      handleRedo();
      return;
    }
    const pos = visibleRowIndices.indexOf(selectedCell.rowIndex);
    const colIdx = selectedCell.cell?.colIndex ?? colLetterToIdx(selectedCell.colLetter);

    if (e.key === 'Enter' || e.key === 'F2') {
      e.preventDefault();
      const raw = selectedCell.cell?.f ? selectedCell.cell.f : selectedCell.cell?.displayV ?? selectedCell.cell?.v ?? '';
      setInlineEditing({ rowIndex: selectedCell.rowIndex, colLetter: selectedCell.colLetter, draft: String(raw) });
    } else if (e.key === 'ArrowDown' && pos >= 0 && pos < visibleRowIndices.length - 1) {
      e.preventDefault();
      selectCell(visibleRowIndices[pos + 1], selectedCell.colLetter);
    } else if (e.key === 'ArrowUp' && pos > 0) {
      e.preventDefault();
      selectCell(visibleRowIndices[pos - 1], selectedCell.colLetter);
    } else if ((e.key === 'ArrowRight' || e.key === 'Tab') && colIdx < maxCol) {
      e.preventDefault();
      selectCell(selectedCell.rowIndex, colIdxToLetter(colIdx + 1));
    } else if (e.key === 'ArrowLeft' && colIdx > 0) {
      e.preventDefault();
      selectCell(selectedCell.rowIndex, colIdxToLetter(colIdx - 1));
    } else if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      commitCellValue(selectedCell.rowIndex, selectedCell.colLetter, null);
    } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      setInlineEditing({ rowIndex: selectedCell.rowIndex, colLetter: selectedCell.colLetter, draft: e.key });
    }
  };

  // Cell style toggle (bold / highlight)
  const applyStyle = async (patch) => {
    if (!selectedCell || !activeSheetId) return;
    try {
      await api.styleCell(workbookId, activeSheetId, {
        rowIndex: selectedCell.rowIndex,
        colLetter: selectedCell.colLetter,
        style: patch,
      });
      await loadSheetDetail(activeSheetId);
    } catch (err) {
      notify(err.message || 'Could not apply style.', 'error');
    }
  };

  // Sheet actions
  const handleCreateSheet = async (payload) => {
    try {
      const res = await api.createSheet(workbookId, payload);
      notify(`Created sheet "${res.sheet.name}".`, 'success');
      await loadSheets(res.sheet._id);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not create sheet.', 'error');
    }
  };

  const handleRenameSheet = async (e) => {
    e.preventDefault();
    if (!sheet || !renameVal.trim()) return;
    try {
      await api.renameSheet(workbookId, sheet._id, renameVal.trim());
      setRenameModal(false);
      notify(`Renamed sheet to "${renameVal.trim()}".`, 'success');
      await loadSheets(sheet._id);
      await loadSheetDetail(sheet._id);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Rename failed.', 'error');
    }
  };

  const handleDuplicateSheet = async () => {
    if (!sheet) return;
    try {
      const res = await api.duplicateSheet(workbookId, sheet._id);
      notify(`Duplicated sheet as "${res.sheet.name}".`, 'success');
      await loadSheets(res.sheet._id);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Duplicate failed.', 'error');
    }
  };

  const handleDeleteSheet = async () => {
    if (!sheet) return;
    try {
      await api.deleteSheet(workbookId, sheet._id);
      setDeleteSheetModal(false);
      notify(`Deleted sheet "${sheet.name}".`, 'info');
      await loadSheets(null);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Delete failed.', 'error');
    }
  };

  // Row actions
  const handleAddRow = async (insertAtRowIndex = undefined) => {
    if (!activeSheetId) return;
    try {
      await api.addSheetRow(workbookId, activeSheetId, {}, insertAtRowIndex);
      notify('Row added with live formulas cloned.', 'success');
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not add row.', 'error');
    }
  };

  const handleDuplicateRow = async (rowIndex) => {
    if (!activeSheetId) return;
    try {
      await api.duplicateSheetRow(workbookId, activeSheetId, rowIndex);
      notify(`Duplicated row ${rowIndex + 1}.`, 'success');
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not duplicate row.', 'error');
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

  // Field (column) create / edit / delete
  const openAddField = () => {
    setEditingField(null);
    setFieldLabel('');
    setFieldType('string');
    setFieldOptionsText('');
    setFieldFormula('');
    setApplyFormulaRows(true);
    setFieldModal(true);
  };

  const openEditField = (col) => {
    setEditingField(col);
    setFieldLabel(col.header);
    setFieldType(col.dataType || 'string');
    setFieldOptionsText((col.options || []).join(', '));
    setFieldFormula(col.formulaTemplate || '');
    setApplyFormulaRows(false);
    setFieldModal(true);
  };

  const handleSaveField = async (e) => {
    e.preventDefault();
    if (!fieldLabel.trim() || !activeSheetId) return;
    const options =
      fieldType === 'select'
        ? fieldOptionsText.split(',').map((o) => o.trim()).filter(Boolean)
        : [];
    try {
      if (editingField) {
        await api.editField(workbookId, activeSheetId, editingField.colLetter, {
          header: fieldLabel.trim(),
          dataType: fieldType,
          options,
          formulaTemplate: fieldFormula.trim() || null,
          applyFormulaToRows: Boolean(fieldFormula.trim() && applyFormulaRows),
        });
        notify(`Updated field "${fieldLabel.trim()}".`, 'success');
      } else {
        await api.addCustomField(workbookId, activeSheetId, {
          label: fieldLabel.trim(),
          dataType: fieldType,
          options,
          formulaTemplate: fieldFormula.trim() || null,
          applyFormulaToRows: applyFormulaRows,
        });
        notify(`Added field "${fieldLabel.trim()}" (saved to Excel export too).`, 'success');
      }
      setFieldModal(false);
      await loadSheets(activeSheetId);
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not save field.', 'error');
    }
  };

  const handleDeleteField = async () => {
    if (!editingField || !activeSheetId) return;
    try {
      await api.deleteField(workbookId, activeSheetId, editingField.colLetter);
      setFieldModal(false);
      notify(`Deleted column "${editingField.header}".`, 'info');
      await loadSheets(activeSheetId);
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not delete field.', 'error');
    }
  };

  // Totals row builder
  const openTotalsModal = () => {
    const initial = {};
    for (const c of sheet?.mapping?.columns || []) {
      initial[c.colLetter] = c.dataType === 'currency' || c.dataType === 'number' ? 'SUM' : 'NONE';
    }
    setTotalsDraft(initial);
    setTotalsModal(true);
  };

  const handleSaveTotals = async (e) => {
    e.preventDefault();
    if (!activeSheetId) return;
    try {
      await api.setTotalsRow(workbookId, activeSheetId, { aggregations: totalsDraft, label: 'TOTAL' });
      setTotalsModal(false);
      notify('Live totals row added/updated with Excel formulas.', 'success');
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not save totals row.', 'error');
    }
  };

  // Simple UI Add / Edit Entry Form
  const openSimpleAdd = () => {
    setEntryRow(null);
    setEntryValues({});
    setEntryModal(true);
  };

  const openSimpleEdit = (rowDoc) => {
    setEntryRow(rowDoc);
    const vals = {};
    for (const col of sheet?.mapping?.columns || []) {
      const c = rowDoc.cells?.[col.colLetter];
      vals[col.colLetter] = c?.f ? c.f : c?.displayV ?? c?.v ?? '';
    }
    setEntryValues(vals);
    setEntryModal(true);
  };

  const handleSaveSimpleEntry = async (e) => {
    e.preventDefault();
    if (!activeSheetId) return;
    setEntrySaving(true);
    try {
      if (entryRow) {
        const edits = Object.entries(entryValues).map(([colLetter, v]) => ({
          rowIndex: entryRow.rowIndex,
          colLetter,
          value: parseDraftValue(v),
        }));
        await api.batchEditCells(workbookId, activeSheetId, edits);
        notify('Entry updated & dependent formulas recalculated.', 'success');
      } else {
        await api.addSheetRow(workbookId, activeSheetId, entryValues);
        notify('Entry added & dependent formulas updated.', 'success');
      }
      setEntryModal(false);
      await loadSheetDetail(activeSheetId);
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not save entry.', 'error');
    } finally {
      setEntrySaving(false);
    }
  };

  // Formula autocomplete matches
  const formulaSuggestions = useMemo(() => {
    if (!formulaInput.startsWith('=')) return [];
    const tail = formulaInput.slice(1).match(/([A-Za-z]+)$/)?.[1]?.toUpperCase() || '';
    if (!tail) return [];
    return formulaCatalog.filter((f) => f.name.startsWith(tail)).slice(0, 6);
  }, [formulaInput, formulaCatalog]);

  if (loading) {
    return <div className="ll-card p-10 text-center text-sm text-[var(--text-secondary)]">Loading sheets…</div>;
  }

  return (
    <div className="space-y-4">
      {/* Header */}
      <div className="flex flex-wrap items-end justify-between gap-3">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">Sheets &amp; Data</h1>
          <p className="text-xs text-[var(--text-secondary)] mt-1">
            Full Excel replacement: edit inline in <strong>Table View</strong> or switch to <strong>Simple UI</strong> cards &amp; forms. Formulas and cross-file links stay live.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {sheet && (
            <div className="flex p-0.5 rounded-lg ll-muted border border-[var(--border-subtle)] text-xs font-medium">
              <button
                type="button"
                onClick={() => setViewMode('table')}
                className={`px-3 py-1.5 rounded-md inline-flex items-center gap-1.5 cursor-pointer ${
                  viewMode === 'table' ? 'bg-[var(--surface-card)] shadow-xs text-[var(--text-primary)]' : 'text-[var(--text-secondary)]'
                }`}
              >
                <Table2 className="w-3.5 h-3.5" /> Table
              </button>
              <button
                type="button"
                onClick={() => setViewMode('simple')}
                className={`px-3 py-1.5 rounded-md inline-flex items-center gap-1.5 cursor-pointer ${
                  viewMode === 'simple' ? 'bg-[var(--surface-card)] shadow-xs text-[var(--text-primary)]' : 'text-[var(--text-secondary)]'
                }`}
              >
                <LayoutGrid className="w-3.5 h-3.5" /> Simple UI
              </button>
            </div>
          )}

          <button
            type="button"
            onClick={() => setNewSheetOpen(true)}
            className="ll-btn-primary px-3 py-1.5 text-xs inline-flex items-center gap-1.5 cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" /> New Sheet
          </button>
        </div>
      </div>

      {/* Empty State */}
      {sheets.length === 0 ? (
        <div className="ll-card p-10 text-center space-y-4">
          <p className="text-sm text-[var(--text-secondary)]">
            No sheets yet. Create a brand-new sheet with custom fields and formulas, or import an existing Excel/CSV workbook.
          </p>
          <div className="flex flex-wrap justify-center gap-2.5">
            <button
              type="button"
              onClick={() => setNewSheetOpen(true)}
              className="ll-btn-primary px-4 py-2 text-sm inline-flex items-center gap-1.5 cursor-pointer"
            >
              <Plus className="w-4 h-4" /> Create Blank Sheet / Table
            </button>
            {onNavigate && (
              <button
                type="button"
                onClick={() => onNavigate('import')}
                className="ll-btn-ghost px-4 py-2 text-sm inline-flex items-center gap-1.5 cursor-pointer"
              >
                <Upload className="w-4 h-4" /> Import Excel or CSV
              </button>
            )}
          </div>
        </div>
      ) : (
        <>
          {/* Sheet Tab Bar */}
          <div className="flex items-center gap-1.5 overflow-x-auto pb-1">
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

          {/* Action Toolbar */}
          {sheet && (
            <div className="ll-card p-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex flex-wrap items-center gap-1.5">
                {sheet.mode === 'tabular' && (
                  <>
                    <button
                      type="button"
                      onClick={viewMode === 'simple' ? openSimpleAdd : () => handleAddRow()}
                      className="ll-btn-primary px-2.5 py-1.5 inline-flex items-center gap-1 cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" /> {viewMode === 'simple' ? 'Add Entry' : 'Add Row'}
                    </button>
                    <button
                      type="button"
                      onClick={openAddField}
                      className="ll-btn-ghost px-2.5 py-1.5 inline-flex items-center gap-1 cursor-pointer"
                    >
                      <Columns3 className="w-3.5 h-3.5" /> Add Field
                    </button>
                    <button
                      type="button"
                      onClick={openTotalsModal}
                      className="ll-btn-ghost px-2.5 py-1.5 inline-flex items-center gap-1 cursor-pointer"
                    >
                      <Sigma className="w-3.5 h-3.5" /> Totals Row
                    </button>
                  </>
                )}

                <button
                  type="button"
                  onClick={() => setLinkModalOpen(true)}
                  className="ll-btn-ghost px-2.5 py-1.5 inline-flex items-center gap-1 border-violet-500/30 text-violet-700 dark:text-violet-300 cursor-pointer"
                >
                  <Link2 className="w-3.5 h-3.5" /> Link from File / Sheet
                </button>

                {viewMode === 'table' && (
                  <>
                    <span className="h-5 w-px bg-[var(--border-subtle)] mx-1" />
                    <button
                      type="button"
                      disabled={undoStack.length === 0}
                      onClick={handleUndo}
                      title="Undo (Ctrl+Z)"
                      aria-label="Undo"
                      className="p-1.5 rounded hover:bg-[var(--surface-muted)] disabled:opacity-35 cursor-pointer"
                    >
                      <Undo2 className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      disabled={redoStack.length === 0}
                      onClick={handleRedo}
                      title="Redo (Ctrl+Y)"
                      aria-label="Redo"
                      className="p-1.5 rounded hover:bg-[var(--surface-muted)] disabled:opacity-35 cursor-pointer"
                    >
                      <Redo2 className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      disabled={!selectedCell}
                      onClick={() => applyStyle({ bold: !selectedCell?.cell?.style?.bold })}
                      title="Toggle Bold"
                      aria-label="Toggle bold"
                      className={`p-1.5 rounded disabled:opacity-35 cursor-pointer ${
                        selectedCell?.cell?.style?.bold ? 'bg-[var(--surface-muted)] font-bold' : 'hover:bg-[var(--surface-muted)]'
                      }`}
                    >
                      <Bold className="w-3.5 h-3.5" />
                    </button>
                    <div className="flex items-center gap-1 px-1" role="group" aria-label="Cell highlight color">
                      {HIGHLIGHT_SWATCHES.map((sw) => (
                        <button
                          key={sw.label}
                          type="button"
                          disabled={!selectedCell}
                          title={`Highlight: ${sw.label}`}
                          aria-label={`Highlight ${sw.label}`}
                          onClick={() => applyStyle({ bg: sw.value })}
                          style={{ backgroundColor: sw.preview }}
                          className="w-4 h-4 rounded-sm border border-[var(--border-subtle)] disabled:opacity-35 cursor-pointer"
                        />
                      ))}
                    </div>
                  </>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-1.5">
                <div className="relative">
                  <Search className="w-3.5 h-3.5 text-[var(--text-secondary)] absolute left-2 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="search"
                    value={searchQ}
                    onChange={(e) => { setSearchQ(e.target.value); setPage(1); }}
                    placeholder="Filter rows…"
                    aria-label="Filter sheet rows"
                    className="ll-input pl-7 pr-2.5 py-1 text-xs w-36 sm:w-44"
                  />
                </div>
                <button
                  type="button"
                  onClick={() => { setRenameVal(sheet.name); setRenameModal(true); }}
                  title="Rename sheet"
                  aria-label="Rename sheet"
                  className="p-1.5 rounded hover:bg-[var(--surface-muted)] text-[var(--text-secondary)] cursor-pointer"
                >
                  <Pencil className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  onClick={handleDuplicateSheet}
                  title="Duplicate sheet"
                  aria-label="Duplicate sheet"
                  className="p-1.5 rounded hover:bg-[var(--surface-muted)] text-[var(--text-secondary)] cursor-pointer"
                >
                  <Copy className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setEditRole(sheet.mapping?.role || 'custom');
                    setEditSubRole(sheet.mapping?.subRole || 'other');
                    setMappingModal(true);
                  }}
                  title="Sheet mapping & dashboard role"
                  aria-label="Sheet mapping"
                  className="p-1.5 rounded hover:bg-[var(--surface-muted)] text-[var(--text-secondary)] cursor-pointer"
                >
                  <Settings2 className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  onClick={() => setDeleteSheetModal(true)}
                  title="Delete sheet"
                  aria-label="Delete sheet"
                  className="p-1.5 rounded hover:bg-rose-500/10 text-[var(--text-secondary)] hover:text-rose-600 cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          )}

          {/* Formula Bar (Table View) */}
          {sheet && viewMode === 'table' && (
            <div className="relative">
              <form onSubmit={handleSaveFormulaBar} className="ll-card p-2 flex flex-wrap items-center gap-2">
                <div className="px-2.5 py-1.5 rounded-md ll-muted font-mono-num text-xs font-semibold min-w-[4rem] text-center">
                  {selectedCell ? `${selectedCell.colLetter}${selectedCell.rowIndex + 1}` : '—'}
                </div>
                <span className="text-xs font-mono-num text-violet-600 dark:text-violet-400 font-semibold">fx</span>
                <input
                  ref={formulaBarRef}
                  type="text"
                  disabled={!selectedCell}
                  value={formulaInput}
                  onChange={(e) => {
                    setFormulaInput(e.target.value);
                    setFormulaSuggestOpen(true);
                  }}
                  onFocus={() => setFormulaSuggestOpen(true)}
                  placeholder={selectedCell ? 'Type value or =SUM(A2:A10), =IF(...), click cells to reference' : 'Click any cell (double-click to edit inline, Ctrl+V to paste from Excel)'}
                  aria-label="Formula bar"
                  className="ll-input flex-1 min-w-[200px] px-3 py-1.5 text-xs font-mono-num"
                />
                {selectedCell && (
                  <button
                    type="submit"
                    disabled={savingCell}
                    className="ll-btn-primary px-3 py-1.5 text-xs inline-flex items-center gap-1 cursor-pointer"
                  >
                    <Save className="w-3.5 h-3.5" /> {savingCell ? 'Saving…' : 'Apply'}
                  </button>
                )}
              </form>

              {/* Live HyperFormula Function Autocomplete */}
              {formulaSuggestOpen && formulaSuggestions.length > 0 && (
                <div className="absolute left-20 top-full mt-1 z-30 w-80 ll-card shadow-lg overflow-hidden divide-y divide-[var(--border-subtle)] text-xs">
                  {formulaSuggestions.map((fn) => (
                    <button
                      key={fn.name}
                      type="button"
                      onClick={() => {
                        setFormulaInput((prev) => prev.replace(/([A-Za-z]+)$/, `${fn.name}(`));
                        setFormulaSuggestOpen(false);
                        formulaBarRef.current?.focus();
                      }}
                      className="w-full text-left px-3 py-2 hover:bg-[var(--surface-muted)] cursor-pointer"
                    >
                      <div className="font-mono-num font-semibold text-violet-700 dark:text-violet-300">{fn.syntax}</div>
                      <div className="text-[11px] text-[var(--text-secondary)]">{fn.desc}</div>
                    </button>
                  ))}
                </div>
              )}
            </div>
          )}

          {/* ===================== TABLE VIEW (Excel-like Grid) ===================== */}
          {sheet && viewMode === 'table' && (
            <section
              className="ll-card overflow-hidden outline-none"
              tabIndex={0}
              onKeyDown={handleGridKeyDown}
              onPaste={handleGridPaste}
            >
              <div className="ll-table-wrap max-h-[60dvh]" role="region" aria-label={`Spreadsheet ${sheet.name}`}>
                <table className="text-xs w-full">
                  <thead>
                    <tr>
                      <th className="sheet-grid-cell px-2 py-1.5 w-12 text-center font-mono-num text-[var(--text-secondary)]">#</th>
                      {Array.from({ length: maxCol + 1 }, (_, c) => {
                        const cl = colIdxToLetter(c);
                        const meta = colByLetter.get(cl);
                        return (
                          <th
                            key={cl}
                            style={meta?.width ? { minWidth: meta.width } : undefined}
                            className="sheet-grid-cell px-2 py-1.5 text-left font-mono-num text-[var(--text-secondary)] min-w-[110px]"
                          >
                            <div className="flex items-center justify-between gap-1">
                              <span>{cl}</span>
                              {meta && (
                                <button
                                  type="button"
                                  onClick={() => openEditField(meta)}
                                  title={`Edit field "${meta.header}"`}
                                  aria-label={`Edit column ${meta.header}`}
                                  className="p-0.5 rounded hover:bg-[var(--surface-card)] text-[var(--text-secondary)] hover:text-[var(--text-primary)] cursor-pointer"
                                >
                                  <MoreHorizontal className="w-3 h-3" />
                                </button>
                              )}
                            </div>
                          </th>
                        );
                      })}
                      {sheet.mode === 'tabular' && (
                        <th className="sheet-grid-cell px-1.5 py-1.5 w-16 text-center text-[var(--text-secondary)]">
                          <button
                            type="button"
                            onClick={openAddField}
                            title="Add new field column"
                            aria-label="Add column"
                            className="p-0.5 rounded hover:bg-[var(--surface-card)] cursor-pointer"
                          >
                            <Plus className="w-3.5 h-3.5" />
                          </button>
                        </th>
                      )}
                    </tr>
                  </thead>
                  <tbody>
                    {visibleRowIndices.map((r) => {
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
                          <td className="sheet-grid-cell px-1.5 py-1.5 text-center font-mono-num text-[11px] text-[var(--text-secondary)] bg-[var(--surface-muted)]/40 select-none">
                            {r + 1}
                          </td>
                          {Array.from({ length: maxCol + 1 }, (_, c) => {
                            if (mergeCoveredSet.has(`${r}:${c}`)) return null;
                            const span = mergeAnchorMap.get(`${r}:${c}`);
                            const cl = colIdxToLetter(c);
                            const cell = rowDoc?.cells?.[cl];
                            const colMeta = colByLetter.get(cl);
                            const ref = `${cl}${r + 1}`;
                            const issue = issueByCell.get(ref);
                            const isSelected = selectedCell?.rowIndex === r && selectedCell?.colLetter === cl;
                            const isEditing = inlineEditing?.rowIndex === r && inlineEditing?.colLetter === cl;
                            const display = cell ? (cell.displayV ?? cell.v) : '';
                            const cellStyle = {};
                            if (cell?.style?.bg) {
                              cellStyle.backgroundColor = cell.style.bg;
                              cellStyle.color = '#0f172a';
                            }

                            return (
                              <td
                                key={cl}
                                rowSpan={span?.rowSpan}
                                colSpan={span?.colSpan}
                                style={cellStyle}
                                onClick={() => selectCell(r, cl)}
                                onDoubleClick={() => {
                                  const raw = cell?.f ? cell.f : cell?.displayV ?? cell?.v ?? '';
                                  setSelectedCell({ rowIndex: r, colLetter: cl, cell });
                                  setInlineEditing({ rowIndex: r, colLetter: cl, draft: String(raw) });
                                }}
                                title={
                                  issue
                                    ? issue.message
                                    : cell?.f
                                      ? `Formula: ${cell.f} (double-click to edit)`
                                      : 'Click to select, double-click to edit'
                                }
                                className={`sheet-grid-cell px-2 py-1.5 whitespace-nowrap max-w-[260px] truncate cursor-pointer ${
                                  isSelected && !isEditing ? 'ring-2 ring-inset ring-[var(--accent)]' : ''
                                } ${issue ? 'bg-amber-500/12' : ''} ${cell?.errorCode ? 'text-rose-600 dark:text-rose-400' : ''} ${
                                  cell?.style?.bold ? 'font-semibold' : ''
                                }`}
                              >
                                {isEditing ? (
                                  colMeta?.dataType === 'select' && colMeta.options?.length > 0 && kind === 'data' ? (
                                    <select
                                      ref={inlineInputRef}
                                      value={inlineEditing.draft}
                                      onChange={async (e) => {
                                        const v = e.target.value;
                                        setInlineEditing(null);
                                        await commitCellValue(r, cl, v);
                                      }}
                                      onBlur={() => setInlineEditing(null)}
                                      className="w-full bg-[var(--surface-card)] text-[var(--text-primary)] px-1 py-0.5 text-xs outline-none rounded"
                                    >
                                      <option value="">—</option>
                                      {colMeta.options.map((opt) => (
                                        <option key={opt} value={opt}>{opt}</option>
                                      ))}
                                    </select>
                                  ) : (
                                    <input
                                      ref={inlineInputRef}
                                      type="text"
                                      value={inlineEditing.draft}
                                      onChange={(e) => setInlineEditing((prev) => ({ ...prev, draft: e.target.value }))}
                                      onBlur={async () => {
                                        const d = inlineEditing.draft;
                                        setInlineEditing(null);
                                        await commitCellValue(r, cl, d);
                                      }}
                                      onKeyDown={async (e) => {
                                        if (e.key === 'Enter') {
                                          e.preventDefault();
                                          const d = inlineEditing.draft;
                                          setInlineEditing(null);
                                          await commitCellValue(r, cl, d);
                                          selectCell(r + 1, cl);
                                        } else if (e.key === 'Tab') {
                                          e.preventDefault();
                                          const d = inlineEditing.draft;
                                          setInlineEditing(null);
                                          await commitCellValue(r, cl, d);
                                          selectCell(r, colIdxToLetter(c + (e.shiftKey ? -1 : 1)));
                                        } else if (e.key === 'Escape') {
                                          e.preventDefault();
                                          setInlineEditing(null);
                                        }
                                      }}
                                      className="w-full bg-[var(--surface-card)] text-[var(--text-primary)] px-1 py-0 text-xs font-mono-num outline-none"
                                    />
                                  )
                                ) : (
                                  <div className="flex items-center gap-1 min-w-0">
                                    {cell?.f && (
                                      <span className="text-[9px] font-mono-num text-violet-600 dark:text-violet-300 shrink-0">
                                        {cell.f.includes('[') ? '🔗' : 'fx'}
                                      </span>
                                    )}
                                    {cell?.redacted && (
                                      <Lock className="w-3 h-3 text-rose-500 shrink-0" aria-label="Redacted" />
                                    )}
                                    {issue && (
                                      <AlertTriangle className="w-3 h-3 text-amber-500 shrink-0" aria-label={issue.message} />
                                    )}
                                    <span className={`truncate ${typeof display === 'number' ? 'font-mono-num ml-auto' : ''}`}>
                                      {display === null || display === undefined ? '' : String(display)}
                                    </span>
                                  </div>
                                )}
                              </td>
                            );
                          })}
                          {sheet.mode === 'tabular' && (
                            <td className="sheet-grid-cell px-1 py-1 text-center whitespace-nowrap">
                              {kind === 'data' && (
                                <div className="inline-flex items-center gap-0.5">
                                  <button
                                    type="button"
                                    onClick={() => handleDuplicateRow(r)}
                                    title="Duplicate row"
                                    aria-label={`Duplicate row ${r + 1}`}
                                    className="p-0.5 rounded hover:bg-[var(--surface-muted)] text-[var(--text-secondary)] cursor-pointer"
                                  >
                                    <Copy className="w-3 h-3" />
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleDeleteRow(r)}
                                    title="Delete row"
                                    aria-label={`Delete row ${r + 1}`}
                                    className="p-0.5 rounded hover:bg-rose-500/10 text-[var(--text-secondary)] hover:text-rose-600 cursor-pointer"
                                  >
                                    <Trash2 className="w-3 h-3" />
                                  </button>
                                </div>
                              )}
                            </td>
                          )}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>

              {/* Pagination Footer */}
              <div className="px-4 py-2.5 border-t border-[var(--border-subtle)] flex flex-wrap items-center justify-between gap-2 text-xs text-[var(--text-secondary)]">
                <span className="tabular-nums">
                  {pagination.paginated
                    ? `Showing page ${pagination.page} of ${pagination.totalPages} (${pagination.totalDataRows} data rows)`
                    : `${rows.length} row(s) loaded`}
                  {' · Double-click any cell to edit · Ctrl+V pastes Excel ranges'}
                </span>
                {pagination.totalPages > 1 && (
                  <div className="flex items-center gap-2">
                    <select
                      value={pageSize}
                      onChange={(e) => { setPageSize(Number(e.target.value)); setPage(1); }}
                      className="ll-input px-2 py-1 text-xs cursor-pointer"
                    >
                      <option value={50}>50 / page</option>
                      <option value={100}>100 / page</option>
                      <option value={200}>200 / page</option>
                    </select>
                    <button
                      type="button"
                      disabled={page <= 1}
                      onClick={() => setPage((p) => Math.max(1, p - 1))}
                      className="ll-btn-ghost p-1 disabled:opacity-40 cursor-pointer"
                      aria-label="Previous page"
                    >
                      <ChevronLeft className="w-4 h-4" />
                    </button>
                    <span className="tabular-nums">{page} / {pagination.totalPages}</span>
                    <button
                      type="button"
                      disabled={page >= pagination.totalPages}
                      onClick={() => setPage((p) => Math.min(pagination.totalPages, p + 1))}
                      className="ll-btn-ghost p-1 disabled:opacity-40 cursor-pointer"
                      aria-label="Next page"
                    >
                      <ChevronRight className="w-4 h-4" />
                    </button>
                  </div>
                )}
              </div>
            </section>
          )}

          {/* ===================== SIMPLE UI VIEW (Cards & Clean Forms) ===================== */}
          {sheet && viewMode === 'simple' && (
            <div className="space-y-4">
              {sheet.mode !== 'tabular' ? (
                <div className="grid sm:grid-cols-2 lg:grid-cols-3 gap-3">
                  {rows.map((r) => {
                    const label = r.cells?.A?.displayV ?? r.cells?.A?.v ?? `Row ${r.rowIndex + 1}`;
                    const val = r.cells?.B?.displayV ?? r.cells?.B?.v;
                    const fx = r.cells?.B?.f;
                    return (
                      <div key={r.rowIndex} className="ll-card p-4 space-y-1.5">
                        <div className="text-xs text-[var(--text-secondary)] flex items-center justify-between gap-2">
                          <span className="truncate font-medium">{String(label)}</span>
                          {fx && <span className="text-[10px] px-1.5 py-0.5 rounded bg-violet-500/12 text-violet-700 dark:text-violet-300">fx</span>}
                        </div>
                        <div className="text-lg font-semibold tabular-nums">
                          {typeof val === 'number' ? formatMoney(val, sheet.currencyHint) : String(val ?? '—')}
                        </div>
                        {fx && (
                          <div className="text-[10px] font-mono-num text-[var(--text-secondary)] truncate">{fx}</div>
                        )}
                      </div>
                    );
                  })}
                </div>
              ) : dataRowsVisible.length === 0 ? (
                <div className="ll-card p-10 text-center space-y-3">
                  <p className="text-sm text-[var(--text-secondary)]">No entries yet.</p>
                  <button type="button" onClick={openSimpleAdd} className="ll-btn-primary px-4 py-2 text-sm inline-flex items-center gap-1.5 cursor-pointer">
                    <Plus className="w-4 h-4" /> Add First Entry
                  </button>
                </div>
              ) : (
                <>
                  <div className="grid sm:grid-cols-2 xl:grid-cols-3 gap-3">
                    {dataRowsVisible.map((rowDoc) => (
                      <article key={rowDoc.rowIndex} className="ll-card p-4 flex flex-col justify-between gap-3">
                        <div className="space-y-2">
                          {(sheet.mapping?.columns || [])
                            .filter((col) => !(col.isRedacted && col.redactionReason === 'sensitive_secret_column'))
                            .map((col) => {
                              const cell = rowDoc.cells?.[col.colLetter];
                              const val = cell?.displayV ?? cell?.v;
                              return (
                                <div key={col.colLetter} className="flex items-start justify-between gap-3 text-xs">
                                  <span className="text-[var(--text-secondary)] shrink-0 flex items-center gap-1">
                                    {col.header}
                                    {cell?.f && (
                                      <span className="text-[9px] px-1 rounded bg-violet-500/12 text-violet-700 dark:text-violet-300">
                                        {cell.f.includes('[') ? 'link' : 'fx'}
                                      </span>
                                    )}
                                  </span>
                                  <span className={`text-right font-medium break-words min-w-0 ${typeof val === 'number' ? 'font-mono-num' : ''}`}>
                                    {col.dataType === 'currency' && typeof val === 'number'
                                      ? formatMoney(val, col.currency || sheet.currencyHint)
                                      : val === null || val === undefined || val === ''
                                        ? '—'
                                        : String(val)}
                                  </span>
                                </div>
                              );
                            })}
                        </div>
                        <div className="pt-2 border-t border-[var(--border-subtle)] flex items-center justify-end gap-1.5">
                          <button
                            type="button"
                            onClick={() => openSimpleEdit(rowDoc)}
                            className="ll-btn-ghost px-2.5 py-1 text-xs inline-flex items-center gap-1 cursor-pointer"
                          >
                            <Pencil className="w-3 h-3" /> Edit
                          </button>
                          <button
                            type="button"
                            onClick={() => handleDuplicateRow(rowDoc.rowIndex)}
                            className="ll-btn-ghost px-2 py-1 text-xs cursor-pointer"
                            title="Duplicate"
                            aria-label="Duplicate entry"
                          >
                            <Copy className="w-3 h-3" />
                          </button>
                          <button
                            type="button"
                            onClick={() => handleDeleteRow(rowDoc.rowIndex)}
                            className="p-1.5 rounded-md border border-[var(--border-subtle)] hover:bg-rose-500/10 text-[var(--text-secondary)] hover:text-rose-600 cursor-pointer"
                            title="Delete"
                            aria-label="Delete entry"
                          >
                            <Trash2 className="w-3 h-3" />
                          </button>
                        </div>
                      </article>
                    ))}
                  </div>
                  {pagination.totalPages > 1 && (
                    <div className="flex items-center justify-center gap-3 text-xs">
                      <button
                        type="button"
                        disabled={page <= 1}
                        onClick={() => setPage((p) => Math.max(1, p - 1))}
                        className="ll-btn-ghost px-3 py-1.5 disabled:opacity-40 cursor-pointer"
                      >
                        Previous
                      </button>
                      <span className="tabular-nums text-[var(--text-secondary)]">
                        Page {page} of {pagination.totalPages}
                      </span>
                      <button
                        type="button"
                        disabled={page >= pagination.totalPages}
                        onClick={() => setPage((p) => Math.min(pagination.totalPages, p + 1))}
                        className="ll-btn-ghost px-3 py-1.5 disabled:opacity-40 cursor-pointer"
                      >
                        Next
                      </button>
                    </div>
                  )}
                </>
              )}
            </div>
          )}

          {/* Cross-sheet / Cross-file Links Strip */}
          {detail && (detail.outgoingLinks.length > 0 || detail.incomingLinks.length > 0) && (
            <section className="ll-card p-3.5 space-y-2 text-xs">
              <div className="font-semibold flex items-center gap-1.5">
                <Link2 className="w-3.5 h-3.5 text-[var(--accent)]" />
                Live Links ({detail.outgoingLinks.length} outgoing · {detail.incomingLinks.length} incoming)
              </div>
              <div className="flex flex-wrap gap-1.5">
                {detail.outgoingLinks.slice(0, 10).map((l) => (
                  <button
                    key={l._id}
                    type="button"
                    onClick={() => l.toSheetId && !l.toWorkbookId && setActiveSheetId(l.toSheetId)}
                    className={`px-2 py-0.5 rounded-full border text-[11px] ${
                      l.status === 'resolved'
                        ? 'border-[var(--border-subtle)] ll-muted cursor-pointer hover:border-[var(--accent)]'
                        : 'border-amber-500/35 bg-amber-500/10 text-amber-800 dark:text-amber-200'
                    }`}
                  >
                    {l.fromRef} → {l.toWorkbookName && l.type === 'external_workbook' ? `[${l.toWorkbookName}]` : ''}
                    {l.toSheetName}!{l.toRef}
                  </button>
                ))}
              </div>
            </section>
          )}
        </>
      )}

      {/* Modals */}
      <NewSheetModal open={newSheetOpen} onClose={() => setNewSheetOpen(false)} onCreate={handleCreateSheet} />

      <LinkBuilderModal
        open={linkModalOpen}
        onClose={() => setLinkModalOpen(false)}
        workbookId={workbookId}
        destSheet={sheet}
        selectedCell={selectedCell}
        onApplied={async () => {
          await loadSheets(activeSheetId);
          await loadSheetDetail(activeSheetId);
          await onChanged?.();
        }}
      />

      {/* Field Add / Edit Modal */}
      <Modal
        open={fieldModal}
        onClose={() => setFieldModal(false)}
        title={editingField ? `Edit field "${editingField.header}" (${editingField.colLetter})` : 'Add new field / column'}
        size="sm"
        footer={
          <div className="flex w-full items-center justify-between gap-2">
            {editingField ? (
              <button
                type="button"
                onClick={handleDeleteField}
                className="px-3 py-1.5 text-xs font-medium rounded-lg border border-rose-500/30 text-rose-600 hover:bg-rose-500/10 cursor-pointer"
              >
                Delete Column
              </button>
            ) : (
              <span />
            )}
            <div className="flex gap-2">
              <button type="button" onClick={() => setFieldModal(false)} className="ll-btn-ghost px-3 py-1.5 text-sm cursor-pointer">
                Cancel
              </button>
              <button type="submit" form="field-modal-form" className="ll-btn-primary px-4 py-1.5 text-sm cursor-pointer">
                {editingField ? 'Save' : 'Add Field'}
              </button>
            </div>
          </div>
        }
      >
        <form id="field-modal-form" onSubmit={handleSaveField} className="space-y-3 text-xs">
          <div>
            <label htmlFor="fm-label" className="block font-medium mb-1">Field name</label>
            <input
              id="fm-label"
              type="text"
              required
              autoFocus
              value={fieldLabel}
              onChange={(e) => setFieldLabel(e.target.value)}
              placeholder="e.g. Receipt URL, Tax %, Balance"
              className="ll-input w-full px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label htmlFor="fm-type" className="block font-medium mb-1">Data type</label>
            <select
              id="fm-type"
              value={fieldType}
              onChange={(e) => setFieldType(e.target.value)}
              className="ll-input w-full px-3 py-2 text-sm cursor-pointer"
            >
              <option value="string">Text</option>
              <option value="number">Number</option>
              <option value="currency">Currency</option>
              <option value="percentage">Percent</option>
              <option value="date">Date</option>
              <option value="boolean">Yes / No</option>
              <option value="select">Dropdown</option>
              <option value="formula">Formula (fx)</option>
            </select>
          </div>
          {fieldType === 'select' && (
            <div>
              <label htmlFor="fm-opts" className="block font-medium mb-1">Dropdown options (comma-separated)</label>
              <input
                id="fm-opts"
                type="text"
                value={fieldOptionsText}
                onChange={(e) => setFieldOptionsText(e.target.value)}
                placeholder="Paid, Pending, Overdue"
                className="ll-input w-full px-3 py-2 text-sm"
              />
            </div>
          )}
          <div>
            <label htmlFor="fm-formula" className="block font-medium mb-1">Auto-formula template (optional)</label>
            <input
              id="fm-formula"
              type="text"
              value={fieldFormula}
              onChange={(e) => setFieldFormula(e.target.value)}
              placeholder="e.g. =D2-E2 (row refs shift automatically)"
              className="ll-input w-full px-3 py-2 text-xs font-mono-num"
            />
            {fieldFormula.trim() && (
              <label className="flex items-center gap-2 mt-2 text-[11px] text-[var(--text-secondary)]">
                <input
                  type="checkbox"
                  checked={applyFormulaRows}
                  onChange={(e) => setApplyFormulaRows(e.target.checked)}
                />
                Apply this formula to all existing data rows
              </label>
            )}
          </div>
        </form>
      </Modal>

      {/* Totals Row Builder Modal */}
      <Modal
        open={totalsModal}
        onClose={() => setTotalsModal(false)}
        title="Live Excel Totals Row"
        size="sm"
        footer={
          <>
            <button type="button" onClick={() => setTotalsModal(false)} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
              Cancel
            </button>
            <button type="submit" form="totals-form" className="ll-btn-primary px-4 py-1.5 text-sm inline-flex items-center gap-1 cursor-pointer">
              <Check className="w-4 h-4" /> Apply Totals
            </button>
          </>
        }
      >
        <form id="totals-form" onSubmit={handleSaveTotals} className="space-y-2.5 text-xs">
          <p className="text-[var(--text-secondary)]">
            Choose an Excel aggregation formula for each column. It updates automatically whenever rows change.
          </p>
          {(sheet?.mapping?.columns || []).map((col) => (
            <div key={col.colLetter} className="flex items-center justify-between gap-3">
              <span className="font-medium truncate">{col.colLetter} — {col.header}</span>
              <select
                value={totalsDraft[col.colLetter] || 'NONE'}
                onChange={(e) => setTotalsDraft((d) => ({ ...d, [col.colLetter]: e.target.value }))}
                className="ll-input px-2 py-1 text-xs cursor-pointer"
              >
                <option value="NONE">None</option>
                <option value="SUM">SUM</option>
                <option value="AVERAGE">AVERAGE</option>
                <option value="COUNT">COUNT</option>
                <option value="MIN">MIN</option>
                <option value="MAX">MAX</option>
              </select>
            </div>
          ))}
        </form>
      </Modal>

      {/* Simple UI Entry Add/Edit Modal */}
      <Modal
        open={entryModal}
        onClose={() => setEntryModal(false)}
        title={entryRow ? `Edit Row ${entryRow.rowIndex + 1}` : `Add Entry — ${sheet?.name || ''}`}
        size="md"
        footer={
          <>
            <button type="button" onClick={() => setEntryModal(false)} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
              Cancel
            </button>
            <button type="submit" form="simple-entry-form" disabled={entrySaving} className="ll-btn-primary px-4 py-1.5 text-sm cursor-pointer">
              {entrySaving ? 'Saving…' : 'Save Entry'}
            </button>
          </>
        }
      >
        <form id="simple-entry-form" onSubmit={handleSaveSimpleEntry} className="grid sm:grid-cols-2 gap-3.5 text-xs">
          {(sheet?.mapping?.columns || [])
            .filter((col) => !(col.isRedacted && col.redactionReason === 'sensitive_secret_column'))
            .map((col) => {
              const val = entryValues[col.colLetter] ?? '';
              return (
                <div key={col.colLetter}>
                  <label htmlFor={`se-${col.colLetter}`} className="flex items-center gap-1.5 font-medium text-[var(--text-secondary)] mb-1">
                    {col.header}
                    {(col.hasFormulas || col.dataType === 'formula') && (
                      <span className="text-[10px] px-1 rounded bg-violet-500/12 text-violet-700 dark:text-violet-300">fx</span>
                    )}
                  </label>
                  {col.dataType === 'select' && col.options?.length > 0 ? (
                    <select
                      id={`se-${col.colLetter}`}
                      value={val}
                      onChange={(e) => setEntryValues((v) => ({ ...v, [col.colLetter]: e.target.value }))}
                      className="ll-input w-full px-3 py-2 text-sm cursor-pointer"
                    >
                      <option value="">Select…</option>
                      {col.options.map((o) => (
                        <option key={o} value={o}>{o}</option>
                      ))}
                    </select>
                  ) : col.dataType === 'boolean' ? (
                    <select
                      id={`se-${col.colLetter}`}
                      value={val === true ? 'true' : val === false ? 'false' : String(val)}
                      onChange={(e) =>
                        setEntryValues((v) => ({
                          ...v,
                          [col.colLetter]: e.target.value === 'true' ? true : e.target.value === 'false' ? false : '',
                        }))
                      }
                      className="ll-input w-full px-3 py-2 text-sm cursor-pointer"
                    >
                      <option value="">—</option>
                      <option value="true">Yes</option>
                      <option value="false">No</option>
                    </select>
                  ) : (
                    <input
                      id={`se-${col.colLetter}`}
                      type={col.dataType === 'date' && !String(val).startsWith('=') ? 'date' : 'text'}
                      value={val}
                      placeholder={col.hasFormulas && !entryRow ? 'Auto-calculated (or type =formula)' : 'Value or =formula'}
                      onChange={(e) => setEntryValues((v) => ({ ...v, [col.colLetter]: e.target.value }))}
                      className={`ll-input w-full px-3 py-2 text-sm ${String(val).startsWith('=') ? 'font-mono-num text-xs' : ''}`}
                    />
                  )}
                </div>
              );
            })}
        </form>
      </Modal>

      {/* Rename Sheet Modal */}
      <Modal
        open={renameModal}
        onClose={() => setRenameModal(false)}
        title="Rename sheet"
        size="sm"
        footer={
          <>
            <button type="button" onClick={() => setRenameModal(false)} className="ll-btn-ghost px-3 py-1.5 text-sm cursor-pointer">Cancel</button>
            <button type="submit" form="ren-sheet-form" className="ll-btn-primary px-4 py-1.5 text-sm cursor-pointer">Save</button>
          </>
        }
      >
        <form id="ren-sheet-form" onSubmit={handleRenameSheet}>
          <input
            type="text"
            autoFocus
            required
            value={renameVal}
            onChange={(e) => setRenameVal(e.target.value)}
            className="ll-input w-full px-3 py-2 text-sm"
          />
        </form>
      </Modal>

      {/* Delete Sheet Modal */}
      <Modal
        open={deleteSheetModal}
        onClose={() => setDeleteSheetModal(false)}
        title="Delete sheet?"
        size="sm"
        footer={
          <>
            <button type="button" autoFocus onClick={() => setDeleteSheetModal(false)} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
              Cancel
            </button>
            <button
              type="button"
              onClick={handleDeleteSheet}
              className="px-4 py-1.5 text-sm font-medium rounded-lg bg-rose-600 hover:bg-rose-700 text-white cursor-pointer"
            >
              Delete Sheet
            </button>
          </>
        }
      >
        <p className="text-sm text-[var(--text-secondary)]">
          Permanently delete <strong className="text-[var(--text-primary)]">{sheet?.name}</strong> and all of its rows?
        </p>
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
        <form
          id="map-form"
          onSubmit={async (e) => {
            e.preventDefault();
            try {
              await api.updateSheetMapping(workbookId, sheet._id, { role: editRole, subRole: editSubRole });
              setMappingModal(false);
              notify('Sheet mapping updated & dashboard synced.', 'success');
              await loadSheets(sheet._id);
              await onChanged?.();
            } catch (err) {
              notify(err.message || 'Update failed.', 'error');
            }
          }}
          className="space-y-3"
        >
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
