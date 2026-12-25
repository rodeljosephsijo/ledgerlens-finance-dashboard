import React, { useEffect, useMemo, useState } from 'react';
import {
  Search,
  Plus,
  Pencil,
  Trash2,
  ChevronLeft,
  ChevronRight,
  ArrowUpDown,
} from 'lucide-react';
import { api } from '../api/client.js';
import { useToast } from './Toast.jsx';
import { Modal } from './Modal.jsx';
import { formatDateShort, formatMoney, ROLE_LABELS } from '../utils/format.js';

export function RecordsPage({ workbookId, defaultCurrency, onChanged }) {
  const { notify } = useToast();

  const [sheets, setSheets] = useState([]);
  const [categories, setCategories] = useState([]);
  const [records, setRecords] = useState([]);
  const [total, setTotal] = useState(0);
  const [totalPages, setTotalPages] = useState(1);
  const [loading, setLoading] = useState(true);

  const [role, setRole] = useState('all');
  const [sheetId, setSheetId] = useState('all');
  const [category, setCategory] = useState('all');
  const [q, setQ] = useState('');
  const [sortBy, setSortBy] = useState('recordDate');
  const [sortDir, setSortDir] = useState('desc');
  const [page, setPage] = useState(1);

  const [formOpen, setFormOpen] = useState(false);
  const [editingRec, setEditingRec] = useState(null);
  const [targetSheetId, setTargetSheetId] = useState('');
  const [formValues, setFormValues] = useState({});
  const [saving, setSaving] = useState(false);

  const [deleteRec, setDeleteRec] = useState(null);

  const tabularSheets = useMemo(() => sheets.filter((s) => s.mode === 'tabular'), [sheets]);

  const loadMeta = async () => {
    const [sRes, cRes] = await Promise.all([api.listSheets(workbookId), api.listCategories(workbookId)]);
    setSheets(sRes.sheets || []);
    setCategories(cRes.categories || []);
    const firstTab = (sRes.sheets || []).find((s) => s.mode === 'tabular');
    if (firstTab && !targetSheetId) setTargetSheetId(firstTab._id);
  };

  const loadRecords = async () => {
    setLoading(true);
    try {
      const res = await api.listRecords(workbookId, {
        role,
        sheetId,
        category,
        q,
        sortBy,
        sortDir,
        page,
        limit: 40,
      });
      setRecords(res.records || []);
      setTotal(res.total || 0);
      setTotalPages(res.totalPages || 1);
    } catch (err) {
      notify(err.message || 'Could not load records.', 'error');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadMeta();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookId]);

  useEffect(() => {
    const t = setTimeout(loadRecords, 180);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookId, role, sheetId, category, q, sortBy, sortDir, page]);

  const activeFormSheet = useMemo(
    () => sheets.find((s) => s._id === (editingRec ? editingRec.sheetId : targetSheetId)) || null,
    [sheets, editingRec, targetSheetId]
  );

  const openAdd = () => {
    setEditingRec(null);
    const preferred =
      (sheetId !== 'all' && tabularSheets.find((s) => s._id === sheetId)) ||
      tabularSheets.find((s) => s.mapping?.role === 'expenses') ||
      tabularSheets[0];
    setTargetSheetId(preferred?._id || '');
    setFormValues({});
    setFormOpen(true);
  };

  const openEdit = (rec) => {
    setEditingRec(rec);
    const sheet = sheets.find((s) => s._id === rec.sheetId);
    const vals = {};
    for (const col of sheet?.mapping?.columns || []) {
      if (col.isRedacted && col.redactionReason === 'sensitive_secret_column') continue;
      if (col.canonicalField && rec.canonical && col.canonicalField in rec.canonical) {
        vals[col.colLetter] = rec.canonical[col.canonicalField] ?? '';
      } else if (rec.extra && col.header in rec.extra) {
        vals[col.colLetter] = rec.extra[col.header] ?? '';
      } else {
        vals[col.colLetter] = '';
      }
    }
    setFormValues(vals);
    setFormOpen(true);
  };

  const handleSave = async (e) => {
    e.preventDefault();
    if (!activeFormSheet) return;
    setSaving(true);
    try {
      let res;
      if (editingRec) {
        res = await api.updateRecord(workbookId, editingRec._id, formValues);
        notify('Record updated and all dependent formulas recalculated.', 'success');
      } else {
        res = await api.createRecord(workbookId, { sheetId: activeFormSheet._id, values: formValues });
        notify('Record added and all dependent formulas updated.', 'success');
      }
      if (res.redactionNotices?.length > 0) {
        notify(res.redactionNotices[0], 'warning', 7000);
      }
      setFormOpen(false);
      await loadRecords();
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Could not save record.', 'error');
    } finally {
      setSaving(false);
    }
  };

  const handleConfirmDelete = async () => {
    if (!deleteRec) return;
    try {
      await api.deleteRecord(workbookId, deleteRec._id);
      setDeleteRec(null);
      notify('Record deleted and formulas recalculated.', 'info');
      await loadRecords();
      await onChanged?.();
    } catch (err) {
      notify(err.message || 'Delete failed.', 'error');
    }
  };

  const toggleSort = (col) => {
    if (sortBy === col) setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    else {
      setSortBy(col);
      setSortDir('asc');
    }
  };

  const describeRecord = (rec) => {
    const c = rec.canonical || {};
    return (
      c.description ||
      c.cardName ||
      c.lender ||
      c.category ||
      c.account ||
      c.id ||
      Object.values(rec.extra || {}).find((v) => v !== null && v !== undefined && String(v).trim() !== '') ||
      `Row ${rec.rowIndex + 1}`
    );
  };

  const extraColumnsPreview = (rec) => {
    const entries = Object.entries(rec.extra || {}).filter(([, v]) => v !== null && v !== undefined && String(v).trim() !== '');
    if (entries.length === 0) return null;
    return entries.slice(0, 3).map(([k, v]) => `${k}: ${String(v)}`).join(' · ');
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">Records</h1>
          <p className="text-sm text-[var(--text-secondary)] mt-1">
            Search, filter, add, edit, or delete records across all imported sheets. Edits immediately update linked formulas.
          </p>
        </div>
        <button
          type="button"
          onClick={openAdd}
          disabled={tabularSheets.length === 0}
          className="ll-btn-primary px-4 py-2 text-sm inline-flex items-center gap-2 cursor-pointer"
        >
          <Plus className="w-4 h-4" />
          Add Record
        </button>
      </div>

      {/* Filters Bar */}
      <div className="ll-card p-3.5 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5">
        <div className="relative lg:col-span-2">
          <Search className="w-4 h-4 text-[var(--text-secondary)] absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="search"
            value={q}
            onChange={(e) => { setQ(e.target.value); setPage(1); }}
            placeholder="Search descriptions, IDs, notes, extra fields…"
            aria-label="Search records"
            className="ll-input w-full pl-9 pr-3 py-2 text-sm"
          />
        </div>

        <select
          value={role}
          onChange={(e) => { setRole(e.target.value); setPage(1); }}
          aria-label="Filter by role"
          className="ll-input px-3 py-2 text-sm cursor-pointer"
        >
          <option value="all">All types</option>
          {Object.entries(ROLE_LABELS).map(([k, v]) => (
            <option key={k} value={k}>{v}</option>
          ))}
        </select>

        <select
          value={sheetId}
          onChange={(e) => { setSheetId(e.target.value); setPage(1); }}
          aria-label="Filter by sheet"
          className="ll-input px-3 py-2 text-sm cursor-pointer"
        >
          <option value="all">All sheets</option>
          {tabularSheets.map((s) => (
            <option key={s._id} value={s._id}>{s.name}</option>
          ))}
        </select>

        <select
          value={category}
          onChange={(e) => { setCategory(e.target.value); setPage(1); }}
          aria-label="Filter by category"
          className="ll-input px-3 py-2 text-sm cursor-pointer"
        >
          <option value="all">All categories</option>
          {categories.map((c) => (
            <option key={c._id} value={c.name}>{c.name}</option>
          ))}
        </select>
      </div>

      {/* Table */}
      <section className="ll-card overflow-hidden">
        {loading ? (
          <div className="p-10 text-center text-sm text-[var(--text-secondary)]">Loading records…</div>
        ) : records.length === 0 ? (
          <div className="p-10 text-center text-sm text-[var(--text-secondary)]">
            {tabularSheets.length === 0
              ? 'No tabular sheets imported yet. Upload a workbook or CSV to get started.'
              : 'No records match your current filters.'}
          </div>
        ) : (
          <div className="ll-table-wrap" tabIndex={0} role="region" aria-label="Records table">
            <table className="w-full text-sm">
              <thead>
                <tr className="text-left text-xs text-[var(--text-secondary)]">
                  <th className="px-4 py-2.5 font-medium" aria-sort={sortBy === 'recordDate' ? (sortDir === 'asc' ? 'ascending' : 'descending') : undefined}>
                    <button type="button" onClick={() => toggleSort('recordDate')} className="inline-flex items-center gap-1 hover:text-[var(--text-primary)] cursor-pointer">
                      Date <ArrowUpDown className="w-3 h-3" />
                    </button>
                  </th>
                  <th className="px-4 py-2.5 font-medium">Details / Extra Fields</th>
                  <th className="px-4 py-2.5 font-medium" aria-sort={sortBy === 'sheetName' ? (sortDir === 'asc' ? 'ascending' : 'descending') : undefined}>
                    <button type="button" onClick={() => toggleSort('sheetName')} className="inline-flex items-center gap-1 hover:text-[var(--text-primary)] cursor-pointer">
                      Sheet <ArrowUpDown className="w-3 h-3" />
                    </button>
                  </th>
                  <th className="px-4 py-2.5 font-medium" aria-sort={sortBy === 'categoryLabel' ? (sortDir === 'asc' ? 'ascending' : 'descending') : undefined}>
                    <button type="button" onClick={() => toggleSort('categoryLabel')} className="inline-flex items-center gap-1 hover:text-[var(--text-primary)] cursor-pointer">
                      Category <ArrowUpDown className="w-3 h-3" />
                    </button>
                  </th>
                  <th className="px-4 py-2.5 font-medium text-right" aria-sort={sortBy === 'signedAmount' ? (sortDir === 'asc' ? 'ascending' : 'descending') : undefined}>
                    <button type="button" onClick={() => toggleSort('signedAmount')} className="inline-flex items-center gap-1 hover:text-[var(--text-primary)] cursor-pointer">
                      Amount <ArrowUpDown className="w-3 h-3" />
                    </button>
                  </th>
                  <th className="px-4 py-2.5 font-medium text-right w-24">Actions</th>
                </tr>
              </thead>
              <tbody>
                {records.map((rec) => {
                  const extraTxt = extraColumnsPreview(rec);
                  const isExp = rec.flowDirection === 'expense';
                  const isInc = rec.flowDirection === 'income';
                  return (
                    <tr key={rec._id} className="border-t border-[var(--border-subtle)] hover:bg-[var(--surface-muted)]/35 transition">
                      <td className="px-4 py-3 whitespace-nowrap text-xs text-[var(--text-secondary)] tabular-nums">
                        {formatDateShort(rec.recordDate)}
                      </td>
                      <td className="px-4 py-3 min-w-[200px]">
                        <div className="font-medium text-sm">{String(describeRecord(rec))}</div>
                        {extraTxt && (
                          <div className="text-[11px] text-[var(--text-secondary)] truncate max-w-md mt-0.5">
                            {extraTxt}
                          </div>
                        )}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap">
                        <span className="text-xs px-2 py-0.5 rounded-md ll-muted font-medium">{rec.sheetName}</span>
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap text-xs">
                        {rec.categoryLabel ? (
                          <span className="px-2 py-0.5 rounded-full bg-teal-500/12 text-teal-800 dark:text-teal-200 font-medium">
                            {rec.categoryLabel}
                          </span>
                        ) : (
                          <span className="text-[var(--text-secondary)]">—</span>
                        )}
                      </td>
                      <td
                        className={`px-4 py-3 text-right whitespace-nowrap font-mono-num text-xs font-medium ${
                          isInc
                            ? 'text-emerald-600 dark:text-emerald-400'
                            : isExp
                              ? 'text-rose-600 dark:text-rose-400'
                              : ''
                        }`}
                      >
                        {rec.signedAmount !== null
                          ? formatMoney(isExp ? -Math.abs(rec.absAmount) : rec.signedAmount, rec.currency || defaultCurrency)
                          : '—'}
                      </td>
                      <td className="px-4 py-3 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => openEdit(rec)}
                            aria-label="Edit record"
                            className="p-1.5 rounded-md hover:bg-[var(--surface-muted)] text-[var(--text-secondary)] hover:text-[var(--text-primary)] cursor-pointer"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => setDeleteRec(rec)}
                            aria-label="Delete record"
                            className="p-1.5 rounded-md hover:bg-rose-500/10 text-[var(--text-secondary)] hover:text-rose-600 cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}

        {/* Pagination */}
        <div className="px-4 py-3 border-t border-[var(--border-subtle)] flex items-center justify-between text-xs text-[var(--text-secondary)]">
          <span className="tabular-nums">{total} record(s)</span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={page <= 1}
              onClick={() => setPage((p) => Math.max(1, p - 1))}
              className="ll-btn-ghost p-1 disabled:opacity-40 cursor-pointer"
              aria-label="Previous page"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <span className="tabular-nums">Page {page} / {totalPages}</span>
            <button
              type="button"
              disabled={page >= totalPages}
              onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
              className="ll-btn-ghost p-1 disabled:opacity-40 cursor-pointer"
              aria-label="Next page"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>
        </div>
      </section>

      {/* Add / Edit Record Modal */}
      <Modal
        open={formOpen}
        onClose={() => setFormOpen(false)}
        title={editingRec ? `Edit record (${editingRec.sheetName})` : 'Add new record'}
        size="md"
        footer={
          <>
            <button type="button" onClick={() => setFormOpen(false)} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
              Cancel
            </button>
            <button type="submit" form="record-form" disabled={saving} className="ll-btn-primary px-4 py-1.5 text-sm cursor-pointer">
              {saving ? 'Saving…' : editingRec ? 'Save & Recalculate' : 'Add & Recalculate'}
            </button>
          </>
        }
      >
        <form id="record-form" onSubmit={handleSave} className="space-y-4">
          {!editingRec && (
            <div>
              <label htmlFor="rec-target-sheet" className="block text-xs font-medium text-[var(--text-secondary)] mb-1">
                Target Sheet
              </label>
              <select
                id="rec-target-sheet"
                value={targetSheetId}
                onChange={(e) => {
                  setTargetSheetId(e.target.value);
                  setFormValues({});
                }}
                className="ll-input w-full px-3 py-2 text-sm cursor-pointer"
              >
                {tabularSheets.map((s) => (
                  <option key={s._id} value={s._id}>
                    {s.name} ({ROLE_LABELS[s.mapping?.role] || 'Custom'})
                  </option>
                ))}
              </select>
            </div>
          )}

          {activeFormSheet && (
            <>
              {activeFormSheet.mapping?.signConvention === 'negative_is_outflow' && (
                <div className="text-[11px] px-3 py-2 rounded-lg bg-teal-500/10 border border-teal-500/20 text-teal-800 dark:text-teal-200">
                  This sheet uses signed amounts: enter <strong>negative</strong> numbers for expenses (e.g. <code className="font-mono-num">-450</code>) and positive for income.
                </div>
              )}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              {(activeFormSheet.mapping?.columns || [])
                .filter((col) => !(col.isRedacted && col.redactionReason === 'sensitive_secret_column'))
                .map((col) => {
                  const isCat = col.canonicalField === 'category' && categories.length > 0 && !col.hasFormulas;
                  const inputType =
                    col.dataType === 'date'
                      ? 'date'
                      : col.dataType === 'number' || col.dataType === 'currency'
                        ? 'text'
                        : 'text';
                  return (
                    <div key={col.colLetter}>
                      <label htmlFor={`rf-${col.colLetter}`} className="flex items-center gap-1.5 text-xs font-medium text-[var(--text-secondary)] mb-1">
                        <span>{col.header}</span>
                        {col.hasFormulas && (
                          <span className="text-[10px] px-1.5 py-0.5 rounded bg-violet-500/12 text-violet-700 dark:text-violet-300">
                            auto fx
                          </span>
                        )}
                        {col.isUserAdded && (
                          <span className="text-[10px] px-1.5 py-0.5 rounded bg-sky-500/12 text-sky-700 dark:text-sky-300">
                            custom
                          </span>
                        )}
                      </label>
                      {isCat ? (
                        <>
                          <input
                            id={`rf-${col.colLetter}`}
                            list={`cats-${col.colLetter}`}
                            type="text"
                            value={formValues[col.colLetter] ?? ''}
                            onChange={(e) => setFormValues((v) => ({ ...v, [col.colLetter]: e.target.value }))}
                            className="ll-input w-full px-3 py-2 text-sm"
                          />
                          <datalist id={`cats-${col.colLetter}`}>
                            {categories.map((c) => (
                              <option key={c._id} value={c.name} />
                            ))}
                          </datalist>
                        </>
                      ) : (
                        <input
                          id={`rf-${col.colLetter}`}
                          type={inputType}
                          placeholder={col.hasFormulas && !editingRec ? 'Leave blank to auto-calculate' : undefined}
                          value={formValues[col.colLetter] ?? ''}
                          onChange={(e) => setFormValues((v) => ({ ...v, [col.colLetter]: e.target.value }))}
                          className="ll-input w-full px-3 py-2 text-sm"
                        />
                      )}
                    </div>
                  );
                })}
              </div>
            </>
          )}
          <p className="text-[11px] text-[var(--text-secondary)]">
            Security note: CVVs, PINs, passwords, and full card numbers are automatically blocked or masked before saving.
          </p>
        </form>
      </Modal>

      {/* Delete Confirmation Modal */}
      <Modal
        open={Boolean(deleteRec)}
        onClose={() => setDeleteRec(null)}
        title="Delete record?"
        size="sm"
        footer={
          <>
            <button type="button" autoFocus onClick={() => setDeleteRec(null)} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
              Cancel
            </button>
            <button
              type="button"
              onClick={handleConfirmDelete}
              className="px-4 py-1.5 text-sm font-medium rounded-lg bg-rose-600 hover:bg-rose-700 text-white cursor-pointer"
            >
              Delete
            </button>
          </>
        }
      >
        <p className="text-sm text-[var(--text-secondary)]">
          Remove <strong className="text-[var(--text-primary)]">{deleteRec ? String(describeRecord(deleteRec)) : ''}</strong> from <strong>{deleteRec?.sheetName}</strong>? Linked totals and summary formulas will automatically recalculate.
        </p>
      </Modal>
    </div>
  );
}
