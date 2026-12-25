import React, { useMemo, useRef, useState } from 'react';
import {
  Upload,
  FileSpreadsheet,
  X,
  AlertTriangle,
  CheckCircle2,
  ShieldAlert,
  Link2,
  Sparkles,
  ArrowRight,
  Layers,
  RefreshCw,
} from 'lucide-react';
import { api } from '../api/client.js';
import { useToast } from './Toast.jsx';
import { CANONICAL_FIELDS, ROLE_LABELS, SUBROLE_OPTIONS } from '../utils/format.js';

function colIdxToLetter(index) {
  let col = index;
  let letter = '';
  while (col >= 0) {
    letter = String.fromCharCode((col % 26) + 65) + letter;
    col = Math.floor(col / 26) - 1;
  }
  return letter;
}

export function ImportPage({ workbookId, onImportComplete, onNavigate }) {
  const { notify } = useToast();
  const fileInputRef = useRef(null);

  const [files, setFiles] = useState([]);
  const [dragging, setDragging] = useState(false);
  const [analyzing, setAnalyzing] = useState(false);
  const [committing, setCommitting] = useState(false);
  const [preview, setPreview] = useState(null);
  const [selectedKey, setSelectedKey] = useState(null);
  const [decisions, setDecisions] = useState({});
  const [commitResult, setCommitResult] = useState(null);

  const addFiles = (fileList) => {
    const allowed = Array.from(fileList || []).filter((f) => /\.(xlsx|xls|csv|tsv)$/i.test(f.name));
    if (allowed.length === 0) {
      notify('Please select .xlsx, .xls, or .csv files.', 'warning');
      return;
    }
    setFiles((prev) => {
      const seen = new Set(prev.map((f) => `${f.name}:${f.size}`));
      const next = [...prev];
      for (const f of allowed) {
        if (!seen.has(`${f.name}:${f.size}`)) next.push(f);
      }
      return next.slice(0, 10);
    });
    setCommitResult(null);
  };

  const removeFile = (idx) => {
    setFiles((prev) => prev.filter((_, i) => i !== idx));
    setPreview(null);
    setDecisions({});
  };

  const initDecisionsFromPreview = (prevData) => {
    const map = {};
    for (const s of prevData.sheets) {
      map[s.tempKey] = {
        headerRowIndex: s.headerRowIndex,
        totalsRowIndices: s.totalsRowIndices || [],
        role: s.mapping.role,
        subRole: s.mapping.subRole,
        directionColumn: s.mapping.directionColumn,
        signConvention: s.mapping.signConvention,
        dedupKeyColumns: s.mapping.dedupKeyColumns || [],
        conflictMode: s.mapping.conflictMode || 'skip',
        dateOrder: s.dateOrder || 'DMY',
        currencyHint: s.currencyHint || '',
        columns: s.mapping.columns.map((c) => ({
          colLetter: c.colLetter,
          canonicalField: c.canonicalField || '',
          keep: c.keep !== false,
          dataType: c.dataType,
        })),
      };
    }
    return map;
  };

  const runPreview = async (overrides = {}) => {
    if (files.length === 0) return;
    setAnalyzing(true);
    setCommitResult(null);
    try {
      const data = await api.previewImport(workbookId, files, overrides);
      setPreview(data);
      const nextDec = initDecisionsFromPreview(data);
      // Merge any unchanged sheet decisions when re-previewing a single header row change
      setDecisions((prev) => {
        if (Object.keys(overrides).length === 0) return nextDec;
        const merged = { ...nextDec };
        for (const [k, v] of Object.entries(prev)) {
          if (!overrides[k] && merged[k]) merged[k] = v;
        }
        return merged;
      });
      setSelectedKey((prev) => (prev && data.sheets.some((s) => s.tempKey === prev) ? prev : data.sheets[0]?.tempKey || null));
    } catch (err) {
      notify(err.message || 'Failed to analyze file(s).', 'error');
    } finally {
      setAnalyzing(false);
    }
  };

  const updateDecision = (tempKey, patch) => {
    setDecisions((prev) => ({
      ...prev,
      [tempKey]: { ...prev[tempKey], ...patch },
    }));
  };

  const updateColumnDecision = (tempKey, colLetter, patch) => {
    setDecisions((prev) => {
      const cur = prev[tempKey];
      return {
        ...prev,
        [tempKey]: {
          ...cur,
          columns: cur.columns.map((c) => (c.colLetter === colLetter ? { ...c, ...patch } : c)),
        },
      };
    });
  };

  const handleHeaderRowOverride = async (tempKey, nextVal) => {
    const headerRowIndex = nextVal === 'none' ? null : Number(nextVal);
    await runPreview({
      [tempKey]: {
        headerRowIndex,
      },
    });
  };

  const handleToggleDedupCol = (tempKey, colLetter) => {
    const cur = decisions[tempKey]?.dedupKeyColumns || [];
    const next = cur.includes(colLetter) ? cur.filter((c) => c !== colLetter) : [...cur, colLetter];
    updateDecision(tempKey, { dedupKeyColumns: next });
  };

  const handleCommit = async () => {
    if (!preview || files.length === 0) return;
    setCommitting(true);
    try {
      const res = await api.commitImport(workbookId, files, decisions);
      setCommitResult(res);
      notify(
        `Imported ${res.counts.inserted} row(s)${res.counts.skipped ? `, skipped ${res.counts.skipped} duplicate(s)` : ''}.`,
        'success'
      );
      await onImportComplete?.();
    } catch (err) {
      notify(err.message || 'Import failed.', 'error');
    } finally {
      setCommitting(false);
    }
  };

  const activeSheet = useMemo(
    () => preview?.sheets.find((s) => s.tempKey === selectedKey) || null,
    [preview, selectedKey]
  );
  const activeDec = activeSheet ? decisions[activeSheet.tempKey] : null;

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">Import Workbooks &amp; CSV</h1>
          <p className="text-sm text-[var(--text-secondary)] mt-1">
            Upload one or more <code className="font-mono-num text-xs">.xlsx</code> or <code className="font-mono-num text-xs">.csv</code> files. Review detection, confirm mappings, and preserve every formula &amp; unknown column.
          </p>
        </div>
      </div>

      {/* Upload Dropzone */}
      {!commitResult && (
        <section className="ll-card p-5 space-y-4">
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDragging(true);
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragging(false);
              addFiles(e.dataTransfer.files);
            }}
            onClick={() => fileInputRef.current?.click()}
            role="button"
            tabIndex={0}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') fileInputRef.current?.click();
            }}
            className={`border-2 border-dashed rounded-xl p-8 text-center cursor-pointer transition ${
              dragging
                ? 'border-[var(--accent)] bg-teal-500/8'
                : 'border-[var(--border-subtle)] hover:border-[var(--accent)]/60 hover:bg-[var(--surface-muted)]/40'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.csv,.tsv"
              multiple
              className="sr-only"
              onChange={(e) => {
                addFiles(e.target.files);
                e.target.value = '';
              }}
            />
            <div className="w-11 h-11 rounded-xl bg-teal-600/12 dark:bg-teal-400/15 text-teal-700 dark:text-teal-300 flex items-center justify-center mx-auto mb-3">
              <Upload className="w-5 h-5" />
            </div>
            <p className="text-sm font-medium">Drop Excel or CSV files here, or click to browse</p>
            <p className="text-xs text-[var(--text-secondary)] mt-1">
              Upload linked companion workbooks together so cross-file formulas resolve automatically. Up to 10 files (20 MB each).
            </p>
          </div>

          {files.length > 0 && (
            <div className="space-y-3">
              <div className="flex flex-wrap gap-2">
                {files.map((f, idx) => (
                  <div
                    key={`${f.name}-${idx}`}
                    className="inline-flex items-center gap-2 px-3 py-1.5 rounded-lg ll-muted text-xs font-medium"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-teal-600 dark:text-teal-400" />
                    <span>{f.name}</span>
                    <span className="text-[var(--text-secondary)] tabular-nums">
                      {(f.size / 1024).toFixed(1)} KB
                    </span>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        removeFile(idx);
                      }}
                      aria-label={`Remove ${f.name}`}
                      className="text-[var(--text-secondary)] hover:text-rose-500 cursor-pointer"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))}
              </div>
              <div className="flex flex-wrap items-center gap-3">
                <button
                  type="button"
                  onClick={() => runPreview({})}
                  disabled={analyzing}
                  className="ll-btn-primary px-4 py-2 text-sm inline-flex items-center gap-2 cursor-pointer"
                >
                  {analyzing ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Sparkles className="w-4 h-4" />}
                  {analyzing ? 'Analyzing sheets & formulas…' : preview ? 'Re-analyze Files' : 'Analyze & Preview'}
                </button>
                {preview && (
                  <button
                    type="button"
                    onClick={handleCommit}
                    disabled={committing}
                    className="px-4 py-2 text-sm font-medium rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white inline-flex items-center gap-2 cursor-pointer"
                  >
                    <CheckCircle2 className="w-4 h-4" />
                    {committing ? 'Importing & calculating…' : `Confirm & Import ${preview.sheets.length} Sheet(s)`}
                  </button>
                )}
              </div>
            </div>
          )}
        </section>
      )}

      {/* Post-Import Reconciliation Report */}
      {commitResult && (
        <section className="ll-card p-6 space-y-5">
          <div className="flex flex-wrap items-start justify-between gap-4">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-full bg-emerald-500/15 text-emerald-600 dark:text-emerald-400 flex items-center justify-center shrink-0">
                <CheckCircle2 className="w-5 h-5" />
              </div>
              <div>
                <h2 className="text-lg font-semibold">Import Complete &amp; Recalculated</h2>
                <p className="text-xs text-[var(--text-secondary)] mt-0.5">
                  Saved column mappings to prevent duplicates on future re-imports.
                </p>
              </div>
            </div>
            <div className="flex flex-wrap gap-2">
              <button
                type="button"
                onClick={() => onNavigate('dashboard')}
                className="ll-btn-primary px-4 py-2 text-sm inline-flex items-center gap-1.5 cursor-pointer"
              >
                Open Dashboard <ArrowRight className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={() => onNavigate('diagnostics')}
                className="ll-btn-ghost px-3.5 py-2 text-sm cursor-pointer"
              >
                View Formula Health
              </button>
              <button
                type="button"
                onClick={() => {
                  setCommitResult(null);
                  setPreview(null);
                  setFiles([]);
                }}
                className="ll-btn-ghost px-3.5 py-2 text-sm cursor-pointer"
              >
                Import More
              </button>
            </div>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
            {[
              { label: 'Rows Inserted', value: commitResult.counts.inserted },
              { label: 'Rows Updated', value: commitResult.counts.updated },
              { label: 'Duplicates Skipped', value: commitResult.counts.skipped },
              { label: 'Security Redactions', value: commitResult.counts.redacted },
            ].map((s) => (
              <div key={s.label} className="ll-muted rounded-xl p-3.5">
                <div className="text-[11px] font-medium text-[var(--text-secondary)] uppercase tracking-wider">{s.label}</div>
                <div className="text-2xl font-semibold tabular-nums mt-1">{s.value}</div>
              </div>
            ))}
          </div>

          {/* Calculation Summary */}
          <div className="grid sm:grid-cols-3 gap-3 text-xs">
            <div className="border border-[var(--border-subtle)] rounded-lg p-3">
              <div className="text-[var(--text-secondary)]">Formula Cells Checked</div>
              <div className="font-semibold text-sm mt-0.5 tabular-nums">
                {commitResult.calcSummary.matchedCells} matched / {commitResult.calcSummary.totalFormulaCells} total
              </div>
              {commitResult.calcSummary.mismatchedCells > 0 && (
                <div className="text-amber-600 dark:text-amber-400 mt-1">
                  {commitResult.calcSummary.mismatchedCells} value mismatch(es) vs cached Excel cells
                </div>
              )}
            </div>
            <div className="border border-[var(--border-subtle)] rounded-lg p-3">
              <div className="text-[var(--text-secondary)]">Unsupported / Errors</div>
              <div className="font-semibold text-sm mt-0.5 tabular-nums">
                {commitResult.calcSummary.unsupportedFormulas} unsupported · {commitResult.calcSummary.errorCells} error(s)
              </div>
            </div>
            <div className="border border-[var(--border-subtle)] rounded-lg p-3">
              <div className="text-[var(--text-secondary)]">Missing Linked Files</div>
              <div className="font-semibold text-sm mt-0.5 tabular-nums">
                {commitResult.calcSummary.missingFiles} missing
              </div>
              {commitResult.missingFiles?.length > 0 && (
                <div className="text-amber-600 dark:text-amber-400 mt-1 truncate">
                  {commitResult.missingFiles.map((m) => m.fileName).join(', ')}
                </div>
              )}
            </div>
          </div>

          {/* Totals Reconciliation */}
          {commitResult.totalsChecks?.length > 0 && (
            <div className="space-y-2">
              <h3 className="text-sm font-semibold">Imported Totals vs. Original Excel Cells</h3>
              <div className="ll-table-wrap rounded-lg border border-[var(--border-subtle)]" tabIndex={0} role="region" aria-label="Totals reconciliation">
                <table className="w-full text-xs">
                  <thead>
                    <tr className="text-left text-[var(--text-secondary)]">
                      <th className="px-3 py-2 font-medium">Sheet / Cell</th>
                      <th className="px-3 py-2 font-medium">Target</th>
                      <th className="px-3 py-2 font-medium text-right">Imported Sum</th>
                      <th className="px-3 py-2 font-medium text-right">Original Excel</th>
                      <th className="px-3 py-2 font-medium text-right">Diff</th>
                      <th className="px-3 py-2 font-medium">Status</th>
                    </tr>
                  </thead>
                  <tbody>
                    {commitResult.totalsChecks.map((tc, i) => (
                      <tr key={i} className="border-t border-[var(--border-subtle)]">
                        <td className="px-3 py-2 font-mono-num">{tc.sheetName}!{tc.cellRef}</td>
                        <td className="px-3 py-2">{tc.columnHeader}</td>
                        <td className="px-3 py-2 text-right tabular-nums">{tc.importedSum}</td>
                        <td className="px-3 py-2 text-right tabular-nums">{tc.originalExcelTotal ?? tc.calculatedTotal}</td>
                        <td className="px-3 py-2 text-right tabular-nums">{tc.diff}</td>
                        <td className="px-3 py-2">
                          <span
                            className={`inline-flex px-2 py-0.5 rounded-full text-[11px] font-medium ${
                              tc.status === 'match'
                                ? 'bg-emerald-500/15 text-emerald-700 dark:text-emerald-300'
                                : 'bg-amber-500/15 text-amber-700 dark:text-amber-300'
                            }`}
                          >
                            {tc.status === 'match' ? 'Match' : 'Mismatch'}
                          </span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </section>
      )}

      {/* Interactive Preview & Mapping Editor */}
      {preview && !commitResult && (
        <div className="space-y-4">
          {/* Batch Alerts */}
          {(preview.missingFiles?.length > 0 || preview.redactionEvents?.length > 0) && (
            <div className="grid md:grid-cols-2 gap-3">
              {preview.missingFiles?.length > 0 && (
                <div className="p-3.5 rounded-xl bg-amber-500/10 border border-amber-500/25 flex items-start gap-2.5 text-xs">
                  <AlertTriangle className="w-4 h-4 text-amber-600 dark:text-amber-400 shrink-0 mt-0.5" />
                  <div>
                    <div className="font-semibold text-amber-800 dark:text-amber-200">
                      Missing linked file(s) detected
                    </div>
                    <p className="text-amber-700 dark:text-amber-300 mt-0.5">
                      {preview.missingFiles.map((m) => m.fileName).join(', ')} — upload them together to resolve cross-file formulas, or import now and cached values will be preserved.
                    </p>
                  </div>
                </div>
              )}
              {preview.redactionEvents?.length > 0 && (
                <div className="p-3.5 rounded-xl bg-rose-500/10 border border-rose-500/25 flex items-start gap-2.5 text-xs">
                  <ShieldAlert className="w-4 h-4 text-rose-600 dark:text-rose-400 shrink-0 mt-0.5" />
                  <div>
                    <div className="font-semibold text-rose-800 dark:text-rose-200">
                      {preview.redactionEvents.length} sensitive value(s) blocked/masked
                    </div>
                    <p className="text-rose-700 dark:text-rose-300 mt-0.5">
                      Detected CVVs, PINs, passwords, or full card numbers were stripped or masked to last 4 digits before preview &amp; storage.
                    </p>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* Sheet Tabs Selector */}
          <div className="flex flex-wrap gap-2">
            {preview.sheets.map((s) => {
              const dec = decisions[s.tempKey];
              const isSelected = s.tempKey === selectedKey;
              return (
                <button
                  key={s.tempKey}
                  type="button"
                  onClick={() => setSelectedKey(s.tempKey)}
                  className={`px-3.5 py-2 rounded-xl border text-left transition cursor-pointer ${
                    isSelected
                      ? 'border-[var(--accent)] bg-teal-600/10 dark:bg-teal-400/12'
                      : 'border-[var(--border-subtle)] bg-[var(--surface-card)] hover:bg-[var(--surface-muted)]/60'
                  }`}
                >
                  <div className="flex items-center gap-2 text-xs font-semibold">
                    <Layers className="w-3.5 h-3.5 text-[var(--accent)]" />
                    <span>{s.name}</span>
                    {s.savedMappingMatched && (
                      <span className="text-[10px] px-1.5 py-0.5 rounded bg-emerald-500/15 text-emerald-700 dark:text-emerald-300">
                        Saved
                      </span>
                    )}
                  </div>
                  <div className="text-[11px] text-[var(--text-secondary)] mt-0.5">
                    {ROLE_LABELS[dec?.role || s.mapping.role]} · {s.mode === 'tabular' ? `${s.dataRowCount} rows` : 'Summary'}
                    {s.formulaCount > 0 ? ` · ${s.formulaCount} fx` : ''}
                  </div>
                </button>
              );
            })}
          </div>

          {/* Active Sheet Configuration */}
          {activeSheet && activeDec && (
            <div className="ll-card p-5 space-y-5">
              <div className="flex flex-wrap items-start justify-between gap-4 border-b border-[var(--border-subtle)] pb-4">
                <div>
                  <div className="flex flex-wrap items-center gap-2">
                    <h2 className="text-lg font-semibold">{activeSheet.name}</h2>
                    <span className="text-xs px-2 py-0.5 rounded-md ll-muted text-[var(--text-secondary)]">
                      {activeSheet.fileName}
                    </span>
                    {activeSheet.mergedRangeCount > 0 && (
                      <span className="text-xs px-2 py-0.5 rounded-md bg-sky-500/12 text-sky-700 dark:text-sky-300">
                        {activeSheet.mergedRangeCount} merged range(s)
                      </span>
                    )}
                    {activeSheet.currencyHint && (
                      <span className="text-xs px-2 py-0.5 rounded-md bg-teal-500/12 text-teal-700 dark:text-teal-300">
                        Currency: {activeSheet.currencyHint}
                      </span>
                    )}
                  </div>
                  <p className="text-xs text-[var(--text-secondary)] mt-1">
                    {activeSheet.mode === 'tabular'
                      ? `Header row ${activeSheet.headerRowIndex + 1} · ${activeSheet.dataRowCount} data rows · ${activeSheet.totalsRowIndices.length} totals row(s) excluded from sums`
                      : 'Non-tabular summary/dashboard sheet — every cell, formula, and link will be preserved.'}
                  </p>
                </div>

                {/* Re-import diff badge */}
                {activeSheet.reimportDiff?.existingSheetId && (
                  <div className="px-3 py-2 rounded-lg bg-emerald-500/10 border border-emerald-500/25 text-xs">
                    <div className="font-semibold text-emerald-800 dark:text-emerald-200">Re-import detected</div>
                    <div className="text-emerald-700 dark:text-emerald-300 tabular-nums">
                      {activeSheet.reimportDiff.newRows} new · {activeSheet.reimportDiff.changedRows} changed · {activeSheet.reimportDiff.duplicateRows} duplicates
                    </div>
                  </div>
                )}
              </div>

              {/* Controls Grid */}
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3.5 text-xs">
                <div>
                  <label className="block font-medium text-[var(--text-secondary)] mb-1">Map Sheet To</label>
                  <select
                    value={activeDec.role}
                    onChange={(e) => {
                      const nextRole = e.target.value;
                      updateDecision(activeSheet.tempKey, {
                        role: nextRole,
                        subRole: SUBROLE_OPTIONS[nextRole]?.[0]?.value || 'other',
                      });
                    }}
                    className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
                  >
                    <option value="expenses">Expenses</option>
                    <option value="income">Income</option>
                    <option value="credit_cards">Credit Cards</option>
                    <option value="loans">Loans</option>
                    <option value="custom">Custom Table</option>
                  </select>
                </div>

                <div>
                  <label className="block font-medium text-[var(--text-secondary)] mb-1">Sheet Type / Sub-role</label>
                  <select
                    value={activeDec.subRole}
                    onChange={(e) => updateDecision(activeSheet.tempKey, { subRole: e.target.value })}
                    className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
                  >
                    {(SUBROLE_OPTIONS[activeDec.role] || SUBROLE_OPTIONS.custom).map((o) => (
                      <option key={o.value} value={o.value}>
                        {o.label}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="block font-medium text-[var(--text-secondary)] mb-1">Header Row</label>
                  <select
                    value={activeSheet.headerRowIndex === null ? 'none' : String(activeSheet.headerRowIndex)}
                    onChange={(e) => handleHeaderRowOverride(activeSheet.tempKey, e.target.value)}
                    className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
                  >
                    <option value="none">None (Summary / KPI sheet)</option>
                    {Array.from({ length: Math.min(20, activeSheet.totalRowCount) }, (_, i) => (
                      <option key={i} value={String(i)}>
                        Row {i + 1}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="block font-medium text-[var(--text-secondary)] mb-1">Duplicate Handling</label>
                  <select
                    value={activeDec.conflictMode}
                    onChange={(e) => updateDecision(activeSheet.tempKey, { conflictMode: e.target.value })}
                    className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
                  >
                    <option value="skip">Skip duplicates (recommended)</option>
                    <option value="update">Update changed rows</option>
                    <option value="replace">Replace entire sheet data</option>
                  </select>
                </div>

                {(activeDec.role === 'expenses' || activeDec.role === 'income') && (
                  <>
                    <div>
                      <label className="block font-medium text-[var(--text-secondary)] mb-1">Sign Convention</label>
                      <select
                        value={activeDec.signConvention}
                        onChange={(e) => updateDecision(activeSheet.tempKey, { signConvention: e.target.value })}
                        className="ll-input w-full px-2.5 py-2 text-xs cursor-pointer"
                      >
                        <option value="auto">Auto-detect</option>
                        <option value="negative_is_outflow">Negative = outflow, positive = inflow</option>
                        <option value="positive_is_outflow">All positive = outflow</option>
                        <option value="separate_debit_credit">Separate Debit &amp; Credit columns</option>
                      </select>
                    </div>
                    <div>
                      <label className="block font-medium text-[var(--text-secondary)] mb-1">Currency (optional)</label>
                      <input
                        type="text"
                        value={activeDec.currencyHint}
                        onChange={(e) => updateDecision(activeSheet.tempKey, { currencyHint: e.target.value.toUpperCase() })}
                        placeholder="e.g. INR, USD, EUR"
                        maxLength={6}
                        className="ll-input w-full px-2.5 py-2 text-xs"
                      />
                    </div>
                  </>
                )}

                {activeSheet.dateOrderAmbiguous && (
                  <div>
                    <label className="block font-medium text-amber-600 dark:text-amber-400 mb-1">Date Format (ambiguous!)</label>
                    <select
                      value={activeDec.dateOrder}
                      onChange={(e) => updateDecision(activeSheet.tempKey, { dateOrder: e.target.value })}
                      className="ll-input w-full px-2.5 py-2 text-xs border-amber-500/40 cursor-pointer"
                    >
                      <option value="DMY">DD/MM/YYYY</option>
                      <option value="MDY">MM/DD/YYYY</option>
                    </select>
                  </div>
                )}
              </div>

              {/* Column Mapping Table */}
              {activeSheet.mode === 'tabular' && activeSheet.mapping.columns.length > 0 && (
                <div className="space-y-2">
                  <h3 className="text-sm font-semibold">Column Mapping &amp; Duplicate Keys</h3>
                  <div className="ll-table-wrap rounded-lg border border-[var(--border-subtle)]" tabIndex={0} role="region" aria-label="Column mapping table">
                    <table className="w-full text-xs">
                      <thead>
                        <tr className="text-left text-[var(--text-secondary)]">
                          <th className="px-3 py-2 font-medium">Col</th>
                          <th className="px-3 py-2 font-medium">Header</th>
                          <th className="px-3 py-2 font-medium">Type</th>
                          <th className="px-3 py-2 font-medium">Sample</th>
                          <th className="px-3 py-2 font-medium">Map to Field</th>
                          <th className="px-3 py-2 font-medium text-center">Dedup Key</th>
                          <th className="px-3 py-2 font-medium text-center">Keep</th>
                        </tr>
                      </thead>
                      <tbody>
                        {activeSheet.mapping.columns.map((col) => {
                          const decCol = activeDec.columns.find((c) => c.colLetter === col.colLetter);
                          const isKey = (activeDec.dedupKeyColumns || []).includes(col.colLetter);
                          return (
                            <tr key={col.colLetter} className="border-t border-[var(--border-subtle)]">
                              <td className="px-3 py-2 font-mono-num text-[var(--text-secondary)]">{col.colLetter}</td>
                              <td className="px-3 py-2 font-medium">
                                {col.header}
                                {col.hasFormulas && (
                                  <span className="ml-1.5 text-[10px] px-1.5 py-0.5 rounded bg-violet-500/12 text-violet-700 dark:text-violet-300">fx</span>
                                )}
                                {col.isRedacted && (
                                  <span className="ml-1.5 text-[10px] px-1.5 py-0.5 rounded bg-rose-500/12 text-rose-700 dark:text-rose-300">
                                    {col.redactionReason === 'sensitive_secret_column' ? 'Blocked' : 'Masked'}
                                  </span>
                                )}
                              </td>
                              <td className="px-3 py-2 capitalize text-[var(--text-secondary)]">{col.dataType}</td>
                              <td className="px-3 py-2 text-[var(--text-secondary)] max-w-[160px] truncate">
                                {col.redactionReason === 'sensitive_secret_column'
                                  ? '— redacted —'
                                  : (col.sampleValues || []).join(', ')}
                              </td>
                              <td className="px-3 py-2">
                                <select
                                  disabled={col.isRedacted && col.redactionReason === 'sensitive_secret_column'}
                                  value={decCol?.canonicalField || ''}
                                  onChange={(e) =>
                                    updateColumnDecision(activeSheet.tempKey, col.colLetter, { canonicalField: e.target.value })
                                  }
                                  className="ll-input px-2 py-1 text-xs cursor-pointer"
                                >
                                  {CANONICAL_FIELDS.map((cf) => (
                                    <option key={cf.value} value={cf.value}>
                                      {cf.label}
                                    </option>
                                  ))}
                                </select>
                              </td>
                              <td className="px-3 py-2 text-center">
                                <input
                                  type="checkbox"
                                  disabled={col.isRedacted}
                                  checked={isKey}
                                  onChange={() => handleToggleDedupCol(activeSheet.tempKey, col.colLetter)}
                                  aria-label={`Use ${col.header} as duplicate detection key`}
                                />
                              </td>
                              <td className="px-3 py-2 text-center">
                                <input
                                  type="checkbox"
                                  checked={decCol?.keep !== false}
                                  onChange={(e) =>
                                    updateColumnDecision(activeSheet.tempKey, col.colLetter, { keep: e.target.checked })
                                  }
                                  aria-label={`Keep column ${col.header}`}
                                />
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {/* Sample Sheet Rows Preview */}
              <div className="space-y-2">
                <h3 className="text-sm font-semibold">Cell Preview (first {activeSheet.previewRows.length} rows)</h3>
                <div className="ll-table-wrap rounded-lg border border-[var(--border-subtle)] max-h-80" tabIndex={0} role="region" aria-label="Sheet cell preview">
                  <table className="text-xs w-full">
                    <thead>
                      <tr>
                        <th className="px-2 py-1.5 text-left font-mono-num text-[var(--text-secondary)] border-r border-[var(--border-subtle)] w-10">#</th>
                        {Array.from({ length: Math.min(activeSheet.totalColCount, 20) }, (_, c) => {
                          const colLetter = colIdxToLetter(c);
                          return (
                            <th key={colLetter} className="px-2.5 py-1.5 text-left font-mono-num text-[var(--text-secondary)] border-r border-[var(--border-subtle)]">
                              {colLetter}
                            </th>
                          );
                        })}
                      </tr>
                    </thead>
                    <tbody>
                      {activeSheet.previewRows.map((row) => {
                        const isHeader = activeSheet.headerRowIndex === row.rowIndex;
                        const isTotal = activeSheet.totalsRowIndices.includes(row.rowIndex);
                        return (
                          <tr
                            key={row.rowIndex}
                            className={`border-t border-[var(--border-subtle)] ${
                              isHeader
                                ? 'bg-teal-600/12 dark:bg-teal-400/15 font-semibold'
                                : isTotal
                                  ? 'bg-amber-500/10 font-semibold'
                                  : ''
                            }`}
                          >
                            <td className="px-2 py-1.5 font-mono-num text-[var(--text-secondary)] border-r border-[var(--border-subtle)]">
                              {row.rowIndex + 1}
                              {isHeader ? ' H' : isTotal ? ' Σ' : ''}
                            </td>
                            {Array.from({ length: Math.min(activeSheet.totalColCount, 20) }, (_, c) => {
                              const colLetter = colIdxToLetter(c);
                              const cell = row.cells?.[colLetter];
                              return (
                                <td
                                  key={colLetter}
                                  title={cell?.f ? `Formula: ${cell.f}` : undefined}
                                  className="px-2.5 py-1.5 border-r border-[var(--border-subtle)] whitespace-nowrap max-w-[200px] truncate"
                                >
                                  {cell?.f && (
                                    <span className="text-[9px] text-violet-600 dark:text-violet-300 mr-1 font-mono-num">fx</span>
                                  )}
                                  {cell?.redacted ? (
                                    <span className="text-rose-600 dark:text-rose-400 italic">
                                      {cell.v === null ? 'redacted' : String(cell.v)}
                                    </span>
                                  ) : (
                                    <span>{cell?.v === null || cell?.v === undefined ? '' : String(cell.v)}</span>
                                  )}
                                </td>
                              );
                            })}
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Links touching this sheet */}
              {preview.links.filter((l) => l.fromTempKey === activeSheet.tempKey || l.toTempKey === activeSheet.tempKey).length > 0 && (
                <div className="space-y-2">
                  <h3 className="text-sm font-semibold flex items-center gap-1.5">
                    <Link2 className="w-4 h-4 text-[var(--accent)]" />
                    Detected Cross-Sheet &amp; File Links
                  </h3>
                  <div className="flex flex-wrap gap-2">
                    {preview.links
                      .filter((l) => l.fromTempKey === activeSheet.tempKey || l.toTempKey === activeSheet.tempKey)
                      .slice(0, 14)
                      .map((l, idx) => (
                        <span
                          key={idx}
                          className={`text-[11px] px-2.5 py-1 rounded-full border ${
                            l.status === 'resolved'
                              ? 'border-[var(--border-subtle)] ll-muted'
                              : 'border-amber-500/35 bg-amber-500/10 text-amber-800 dark:text-amber-200'
                          }`}
                        >
                          <span className="uppercase text-[9px] font-semibold mr-1 opacity-75">{l.type.replace('_', ' ')}</span>
                          {l.fromSheetName}!{l.fromRef} → {l.toFileName && l.type === 'external_workbook' ? `[${l.toFileName}]` : ''}
                          {l.toSheetName}!{l.toRef}
                          {l.status !== 'resolved' ? ` (${l.status})` : ''}
                        </span>
                      ))}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
