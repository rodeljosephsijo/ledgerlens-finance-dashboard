import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Link2,
  RefreshCw,
  ShieldAlert,
  Trash2,
  History,
  Bookmark,
} from 'lucide-react';
import { api } from '../api/client.js';
import { useToast } from './Toast.jsx';
import { ROLE_LABELS } from '../utils/format.js';

export function DiagnosticsPage({ workbookId, onChanged }) {
  const { notify } = useToast();
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const [recalcBusy, setRecalcBusy] = useState(false);
  const [subTab, setSubTab] = useState('reconciliation');
  const [issueFilter, setIssueFilter] = useState('all');

  const load = async () => {
    setLoading(true);
    setError('');
    try {
      const res = await api.getDiagnostics(workbookId);
      setData(res);
    } catch (err) {
      const msg = err.message || 'Could not load diagnostics.';
      setError(msg);
      notify(msg, 'error');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    load();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookId]);

  const handleRecalc = async () => {
    setRecalcBusy(true);
    try {
      await api.recalculate(workbookId);
      await load();
      await onChanged?.();
      notify('Recalculated all formulas with HyperFormula.', 'success');
    } catch (err) {
      notify(err.message || 'Recalculation failed.', 'error');
    } finally {
      setRecalcBusy(false);
    }
  };

  const handleDeleteMapping = async (id) => {
    try {
      await api.deleteMapping(workbookId, id);
      await load();
      notify('Deleted saved import mapping.', 'info');
    } catch (err) {
      notify(err.message || 'Delete failed.', 'error');
    }
  };

  if (loading) {
    return <div className="ll-card p-10 text-center text-sm text-[var(--text-secondary)]">Loading formula diagnostics…</div>;
  }

  if (error || !data) {
    return (
      <div className="ll-card p-10 text-center space-y-3">
        <div className="text-sm text-rose-600 dark:text-rose-400 font-medium">
          {error || 'Could not load formula diagnostics.'}
        </div>
        <button
          type="button"
          onClick={load}
          className="ll-btn-primary px-4 py-2 text-sm inline-flex items-center gap-2 cursor-pointer"
        >
          <RefreshCw className="w-4 h-4" /> Retry
        </button>
      </div>
    );
  }

  const cs = data.calcSummary || {};
  const filteredIssues = data.issues.filter((i) => issueFilter === 'all' || i.issueType === issueFilter);

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">Formula Health &amp; Reconciliation</h1>
          <p className="text-sm text-[var(--text-secondary)] mt-1">
            Audit HyperFormula results against original Excel cells, unsupported functions, missing linked files, and saved import mappings.
          </p>
        </div>
        <button
          type="button"
          onClick={handleRecalc}
          disabled={recalcBusy}
          className="ll-btn-primary px-4 py-2 text-sm inline-flex items-center gap-2 cursor-pointer"
        >
          <RefreshCw className={`w-4 h-4 ${recalcBusy ? 'animate-spin' : ''}`} />
          Recalculate All Formulas
        </button>
      </div>

      {/* Summary Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
        {[
          { label: 'Formula Cells', value: `${cs.matchedCells ?? 0}/${cs.totalFormulaCells ?? 0}`, sub: 'Matched Excel cache' },
          { label: 'Totals Checks', value: `${data.totalsSummary.passed} pass`, sub: `${data.totalsSummary.failed} mismatch`, warn: data.totalsSummary.failed > 0 },
          { label: 'Value Mismatches', value: cs.mismatchedCells ?? 0, sub: 'vs cached cell value', warn: (cs.mismatchedCells ?? 0) > 0 },
          { label: 'Unsupported / Errors', value: (cs.unsupportedFormulas ?? 0) + (cs.errorCells ?? 0), sub: `${cs.unsupportedFormulas ?? 0} unsup · ${cs.errorCells ?? 0} err`, warn: ((cs.unsupportedFormulas ?? 0) + (cs.errorCells ?? 0)) > 0 },
          { label: 'Missing Linked Files', value: cs.missingFiles ?? 0, sub: 'External refs', warn: (cs.missingFiles ?? 0) > 0 },
        ].map((card) => (
          <div key={card.label} className={`ll-card p-4 ${card.warn ? 'border-amber-500/35' : ''}`}>
            <div className="text-[11px] font-medium uppercase tracking-wider text-[var(--text-secondary)]">{card.label}</div>
            <div className="text-xl font-semibold tabular-nums mt-1">{card.value}</div>
            <div className="text-[11px] text-[var(--text-secondary)] mt-0.5">{card.sub}</div>
          </div>
        ))}
      </div>

      {/* Sub-tabs */}
      <div className="flex flex-wrap gap-1.5 border-b border-[var(--border-subtle)] pb-2">
        {[
          { id: 'reconciliation', label: `Totals Reconciliation (${data.totalsChecks.length})` },
          { id: 'issues', label: `Issues & Redactions (${data.issues.length})` },
          { id: 'links', label: `Sheet & File Links (${data.links.length})` },
          { id: 'mappings', label: `Saved Mappings (${data.mappings.length})` },
          { id: 'history', label: `Import History (${data.runs.length})` },
        ].map((t) => (
          <button
            key={t.id}
            type="button"
            onClick={() => setSubTab(t.id)}
            className={`px-3 py-1.5 rounded-lg text-xs font-medium transition cursor-pointer ${
              subTab === t.id
                ? 'bg-teal-600/12 dark:bg-teal-400/15 text-teal-800 dark:text-teal-200'
                : 'text-[var(--text-secondary)] hover:bg-[var(--surface-muted)]'
            }`}
          >
            {t.label}
          </button>
        ))}
      </div>

      {/* Totals Reconciliation */}
      {subTab === 'reconciliation' && (
        <section className="ll-card overflow-hidden">
          {data.totalsChecks.length === 0 ? (
            <div className="p-8 text-center text-sm text-[var(--text-secondary)]">
              No detected totals rows or single-range summary SUM formulas yet.
            </div>
          ) : (
            <div className="ll-table-wrap" tabIndex={0} role="region" aria-label="Totals reconciliation report">
              <table className="w-full text-xs">
                <thead>
                  <tr className="text-left text-[var(--text-secondary)]">
                    <th className="px-4 py-2.5 font-medium">Location</th>
                    <th className="px-4 py-2.5 font-medium">Scope</th>
                    <th className="px-4 py-2 font-medium">Column / Range</th>
                    <th className="px-4 py-2.5 font-medium">Formula</th>
                    <th className="px-4 py-2.5 font-medium text-right">Imported Sum</th>
                    <th className="px-4 py-2.5 font-medium text-right">HF Computed</th>
                    <th className="px-4 py-2.5 font-medium text-right">Original Cell</th>
                    <th className="px-4 py-2.5 font-medium text-right">Diff</th>
                    <th className="px-4 py-2.5 font-medium">Status</th>
                  </tr>
                </thead>
                <tbody>
                  {data.totalsChecks.map((tc, i) => (
                    <tr key={i} className="border-t border-[var(--border-subtle)]">
                      <td className="px-4 py-2.5 font-mono-num">{tc.sheetName}!{tc.cellRef}</td>
                      <td className="px-4 py-2.5 capitalize text-[var(--text-secondary)]">{tc.scope.replace('_', ' ')}</td>
                      <td className="px-4 py-2.5">{tc.columnHeader}</td>
                      <td className="px-4 py-2.5 font-mono-num text-[var(--text-secondary)] max-w-[200px] truncate">{tc.formula || '—'}</td>
                      <td className="px-4 py-2.5 text-right tabular-nums">{tc.importedSum}</td>
                      <td className="px-4 py-2.5 text-right tabular-nums">{tc.calculatedTotal ?? '—'}</td>
                      <td className="px-4 py-2.5 text-right tabular-nums">{tc.originalExcelTotal ?? '—'}</td>
                      <td className="px-4 py-2.5 text-right tabular-nums">{tc.diff}</td>
                      <td className="px-4 py-2.5">
                        {tc.status === 'match' ? (
                          <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-emerald-500/15 text-emerald-700 dark:text-emerald-300 text-[11px] font-medium">
                            <CheckCircle2 className="w-3 h-3" /> Match
                          </span>
                        ) : (
                          <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full bg-amber-500/15 text-amber-700 dark:text-amber-300 text-[11px] font-medium">
                            <AlertTriangle className="w-3 h-3" /> Mismatch
                          </span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </section>
      )}

      {/* Issues & Redactions */}
      {subTab === 'issues' && (
        <div className="space-y-3">
          <div className="flex flex-wrap gap-1.5">
            {[
              { id: 'all', label: 'All' },
              { id: 'unsupported_function', label: 'Unsupported Fns' },
              { id: 'missing_external_file', label: 'Missing Files' },
              { id: 'broken_reference', label: 'Broken Refs' },
              { id: 'value_mismatch', label: 'Value Mismatches' },
              { id: 'totals_mismatch', label: 'Totals Mismatches' },
              { id: 'security_redacted', label: 'Security Redactions' },
            ].map((f) => (
              <button
                key={f.id}
                type="button"
                onClick={() => setIssueFilter(f.id)}
                className={`px-2.5 py-1 rounded-full text-xs border cursor-pointer ${
                  issueFilter === f.id
                    ? 'border-[var(--accent)] bg-teal-500/12 text-[var(--accent)] font-medium'
                    : 'border-[var(--border-subtle)] text-[var(--text-secondary)]'
                }`}
              >
                {f.label}
              </button>
            ))}
          </div>

          <section className="ll-card overflow-hidden">
            {filteredIssues.length === 0 ? (
              <div className="p-8 text-center text-sm text-[var(--text-secondary)] flex flex-col items-center gap-2">
                <CheckCircle2 className="w-6 h-6 text-emerald-500" />
                No issues in this category.
              </div>
            ) : (
              <div className="divide-y divide-[var(--border-subtle)]">
                {filteredIssues.map((iss) => {
                  const Icon = iss.issueType === 'security_redacted' ? ShieldAlert : AlertTriangle;
                  return (
                    <div key={iss._id} className="p-4 flex items-start gap-3 text-xs">
                      <Icon
                        className={`w-4 h-4 shrink-0 mt-0.5 ${
                          iss.severity === 'error'
                            ? 'text-rose-500'
                            : iss.severity === 'warning'
                              ? 'text-amber-500'
                              : 'text-sky-500'
                        }`}
                      />
                      <div className="flex-1 min-w-0 space-y-1">
                        <div className="flex flex-wrap items-center gap-2">
                          <span className="font-mono-num font-semibold">
                            {iss.sheetName}{iss.cellRef ? `!${iss.cellRef}` : ''}
                          </span>
                          <span className="px-1.5 py-0.5 rounded ll-muted uppercase text-[10px] font-semibold">
                            {iss.issueType.replace(/_/g, ' ')}
                          </span>
                        </div>
                        <p className="text-[var(--text-secondary)]">{iss.message}</p>
                        {iss.formula && (
                          <div className="font-mono-num text-[11px] bg-[var(--surface-muted)] rounded px-2 py-1 inline-block break-all">
                            {iss.formula}
                          </div>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </section>
        </div>
      )}

      {/* Links */}
      {subTab === 'links' && (
        <section className="ll-card overflow-hidden">
          {data.links.length === 0 ? (
            <div className="p-8 text-center text-sm text-[var(--text-secondary)]">No cross-sheet or cross-file links detected.</div>
          ) : (
            <div className="ll-table-wrap" tabIndex={0} role="region" aria-label="Detected links">
              <table className="w-full text-xs">
                <thead>
                  <tr className="text-left text-[var(--text-secondary)]">
                    <th className="px-4 py-2.5 font-medium">Type</th>
                    <th className="px-4 py-2.5 font-medium">From</th>
                    <th className="px-4 py-2.5 font-medium">To</th>
                    <th className="px-4 py-2.5 font-medium">Status</th>
                  </tr>
                </thead>
                <tbody>
                  {data.links.map((lnk) => (
                    <tr key={lnk._id} className="border-t border-[var(--border-subtle)]">
                      <td className="px-4 py-2.5">
                        <span className="inline-flex items-center gap-1 capitalize">
                          <Link2 className="w-3 h-3 text-[var(--accent)]" />
                          {lnk.type.replace('_', ' ')}
                        </span>
                      </td>
                      <td className="px-4 py-2.5 font-mono-num">{lnk.fromSheetName}!{lnk.fromRef}</td>
                      <td className="px-4 py-2.5 font-mono-num">
                        {lnk.type === 'external_workbook' && lnk.toFileName ? `[${lnk.toFileName}]` : ''}
                        {lnk.toSheetName}!{lnk.toRef}
                      </td>
                      <td className="px-4 py-2.5">
                        <span
                          className={`px-2 py-0.5 rounded-full text-[11px] font-medium ${
                            lnk.status === 'resolved'
                              ? 'bg-emerald-500/15 text-emerald-700 dark:text-emerald-300'
                              : 'bg-amber-500/15 text-amber-700 dark:text-amber-300'
                          }`}
                        >
                          {lnk.status.replace('_', ' ')}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </section>
      )}

      {/* Saved Mappings */}
      {subTab === 'mappings' && (
        <section className="ll-card overflow-hidden">
          {data.mappings.length === 0 ? (
            <div className="p-8 text-center text-sm text-[var(--text-secondary)]">No saved import mappings yet.</div>
          ) : (
            <div className="divide-y divide-[var(--border-subtle)]">
              {data.mappings.map((m) => (
                <div key={m._id} className="p-4 flex items-center justify-between gap-4 text-xs">
                  <div className="min-w-0 space-y-1">
                    <div className="flex items-center gap-2 font-semibold">
                      <Bookmark className="w-3.5 h-3.5 text-[var(--accent)]" />
                      <span>{m.sheetNameHint || 'Unnamed schema'}</span>
                      <span className="px-1.5 py-0.5 rounded ll-muted text-[10px] font-medium">
                        {ROLE_LABELS[m.role] || m.role}
                      </span>
                      <span className="text-[var(--text-secondary)] font-normal tabular-nums">
                        Used {m.useCount}×
                      </span>
                    </div>
                    <div className="text-[var(--text-secondary)] truncate">
                      Columns: {(m.headerLabels || []).join(', ')}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => handleDeleteMapping(m._id)}
                    aria-label={`Delete mapping ${m.sheetNameHint}`}
                    className="p-1.5 rounded hover:bg-rose-500/10 text-[var(--text-secondary)] hover:text-rose-600 cursor-pointer"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>
              ))}
            </div>
          )}
        </section>
      )}

      {/* Import History */}
      {subTab === 'history' && (
        <section className="ll-card overflow-hidden">
          {data.runs.length === 0 ? (
            <div className="p-8 text-center text-sm text-[var(--text-secondary)]">No import runs recorded yet.</div>
          ) : (
            <div className="divide-y divide-[var(--border-subtle)]">
              {data.runs.map((run) => (
                <div key={run._id} className="p-4 flex flex-wrap items-center justify-between gap-3 text-xs">
                  <div className="space-y-0.5">
                    <div className="font-semibold flex items-center gap-2">
                      <History className="w-3.5 h-3.5 text-[var(--accent)]" />
                      {run.fileNames.join(', ')}
                    </div>
                    <div className="text-[var(--text-secondary)]">
                      {new Date(run.createdAt).toLocaleString()} · {run.sheetSummaries?.length || 0} sheet(s)
                    </div>
                  </div>
                  <div className="flex flex-wrap gap-2 tabular-nums">
                    <span className="px-2 py-0.5 rounded ll-muted">+{run.counts.inserted} new</span>
                    <span className="px-2 py-0.5 rounded ll-muted">{run.counts.skipped} skipped</span>
                    {run.counts.redacted > 0 && (
                      <span className="px-2 py-0.5 rounded bg-rose-500/12 text-rose-700 dark:text-rose-300">
                        {run.counts.redacted} redacted
                      </span>
                    )}
                  </div>
                </div>
              ))}
            </div>
          )}
        </section>
      )}
    </div>
  );
}
