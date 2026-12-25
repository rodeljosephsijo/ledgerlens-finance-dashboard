import React, { useEffect, useMemo, useState } from 'react';
import {
  SlidersHorizontal,
  RefreshCw,
  Upload,
  Eye,
  X,
  Check,
  Search,
} from 'lucide-react';
import { api } from '../api/client.js';
import { useTheme } from '../context/ThemeContext.jsx';
import { useToast } from './Toast.jsx';
import { formatMonthLabel } from '../utils/format.js';
import { WidgetFrame } from './widgets/WidgetFrame.jsx';
import { SummaryKpisWidget } from './widgets/SummaryKpisWidget.jsx';
import { MonthlySpendWidget } from './widgets/MonthlySpendWidget.jsx';
import { CashFlowWidget } from './widgets/CashFlowWidget.jsx';
import { CategoryBreakdownWidget } from './widgets/CategoryBreakdownWidget.jsx';
import { CardDuesWidget } from './widgets/CardDuesWidget.jsx';
import { LoanBalancesWidget } from './widgets/LoanBalancesWidget.jsx';
import { UpcomingPaymentsWidget } from './widgets/UpcomingPaymentsWidget.jsx';
import { FormulaHealthWidget } from './widgets/FormulaHealthWidget.jsx';

export function DashboardPage({ workbookId, refreshKey, onNavigate, onDiagnosticsCount }) {
  const { resolvedTheme } = useTheme();
  const { notify } = useToast();

  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(true);
  const [month, setMonth] = useState('');
  const [category, setCategory] = useState('');
  const [q, setQ] = useState('');
  const [editMode, setEditMode] = useState(false);
  const [widgetsDraft, setWidgetsDraft] = useState([]);
  const [dragId, setDragId] = useState(null);
  const [dragOverId, setDragOverId] = useState(null);
  const [recalcBusy, setRecalcBusy] = useState(false);

  const load = async () => {
    setLoading(true);
    try {
      const res = await api.getDashboard(workbookId, {
        month: month || undefined,
        category: category || undefined,
        q: q.trim() || undefined,
      });
      setData(res);
      setWidgetsDraft(res.widgets || []);
      const alertTotal = (res.diagnostics?.counts?.error || 0) + (res.diagnostics?.counts?.warning || 0);
      onDiagnosticsCount?.(alertTotal);
    } catch (err) {
      notify(err.message || 'Could not load dashboard.', 'error');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    const t = setTimeout(load, q ? 200 : 0);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookId, month, category, q, refreshKey]);

  const persistLayout = async (nextWidgets) => {
    setWidgetsDraft(nextWidgets);
    try {
      await api.saveDashboardLayout(
        workbookId,
        nextWidgets.map((w, idx) => ({
          id: w.id,
          visible: w.visible,
          order: idx,
          size: w.size,
          height: w.height,
          config: w.config || {},
        }))
      );
    } catch (err) {
      notify(err.message || 'Could not save layout.', 'error');
    }
  };

  const handleMove = (widgetId, delta) => {
    const visibleIdx = visibleSupported.findIndex((w) => w.id === widgetId);
    const targetIdx = visibleIdx + delta;
    if (visibleIdx < 0 || targetIdx < 0 || targetIdx >= visibleSupported.length) return;
    const swapId = visibleSupported[targetIdx].id;

    const full = [...widgetsDraft];
    const iA = full.findIndex((w) => w.id === widgetId);
    const iB = full.findIndex((w) => w.id === swapId);
    const [moved] = full.splice(iA, 1);
    full.splice(iB, 0, moved);
    persistLayout(full.map((w, idx) => ({ ...w, order: idx })));
  };

  const handleDropOn = (targetId) => {
    if (!dragId || dragId === targetId) {
      setDragId(null);
      setDragOverId(null);
      return;
    }
    const full = [...widgetsDraft];
    const fromIdx = full.findIndex((w) => w.id === dragId);
    const toIdx = full.findIndex((w) => w.id === targetId);
    if (fromIdx >= 0 && toIdx >= 0) {
      const [moved] = full.splice(fromIdx, 1);
      full.splice(toIdx, 0, moved);
      persistLayout(full.map((w, idx) => ({ ...w, order: idx })));
    }
    setDragId(null);
    setDragOverId(null);
  };

  const handleUpdateWidget = (widgetId, patch) => {
    const next = widgetsDraft.map((w) => (w.id === widgetId ? { ...w, ...patch } : w));
    persistLayout(next);
  };

  const handleRecalc = async () => {
    setRecalcBusy(true);
    try {
      await api.recalculate(workbookId);
      await load();
      notify('Workbook recalculated via HyperFormula.', 'success');
    } catch (err) {
      notify(err.message || 'Recalculation failed.', 'error');
    } finally {
      setRecalcBusy(false);
    }
  };

  const visibleSupported = useMemo(
    () => widgetsDraft.filter((w) => w.supported && w.visible),
    [widgetsDraft]
  );
  const hiddenSupported = useMemo(
    () => widgetsDraft.filter((w) => w.supported && !w.visible),
    [widgetsDraft]
  );
  const unsupportedWidgets = useMemo(
    () => widgetsDraft.filter((w) => !w.supported),
    [widgetsDraft]
  );

  if (loading && !data) {
    return <div className="ll-card p-12 text-center text-sm text-[var(--text-secondary)]">Loading dashboard…</div>;
  }

  if (!data || data.kpis.sheetCount === 0) {
    return (
      <div className="ll-card p-12 text-center max-w-xl mx-auto my-8 space-y-4">
        <div className="w-12 h-12 rounded-2xl bg-teal-600/12 dark:bg-teal-400/15 text-teal-700 dark:text-teal-300 flex items-center justify-center mx-auto">
          <Upload className="w-6 h-6" />
        </div>
        <h1 className="text-xl font-semibold tracking-tight">Import your first finance workbook</h1>
        <p className="text-sm text-[var(--text-secondary)] leading-relaxed">
          Upload any <code className="font-mono-num text-xs">.xlsx</code> or <code className="font-mono-num text-xs">.csv</code> file. LedgerLens detects sheets, header rows, totals rows, merged cells, formulas, and linked files — and builds only the widgets your data supports.
        </p>
        <button
          type="button"
          onClick={() => onNavigate('import')}
          className="ll-btn-primary px-5 py-2.5 text-sm inline-flex items-center gap-2 cursor-pointer"
        >
          <Upload className="w-4 h-4" /> Import Excel or CSV
        </button>
      </div>
    );
  }

  const renderWidgetContent = (widget) => {
    switch (widget.id) {
      case 'summary_kpis':
        return <SummaryKpisWidget data={data} />;
      case 'monthly_spend':
        return <MonthlySpendWidget data={data} resolvedTheme={resolvedTheme} height={widget.height} />;
      case 'cash_flow':
        return <CashFlowWidget data={data} resolvedTheme={resolvedTheme} height={widget.height} />;
      case 'category_breakdown':
        return (
          <CategoryBreakdownWidget
            data={data}
            activeCategory={category}
            onSelectCategory={(c) => setCategory(c)}
          />
        );
      case 'card_dues':
        return <CardDuesWidget data={data} />;
      case 'loan_balances':
        return <LoanBalancesWidget data={data} />;
      case 'upcoming_payments':
        return <UpcomingPaymentsWidget data={data} />;
      case 'formula_health':
        return <FormulaHealthWidget data={data} onOpenDiagnostics={() => onNavigate('diagnostics')} />;
      default:
        return null;
    }
  };

  return (
    <div className="space-y-5">
      {/* Header */}
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">{data.workbook.name}</h1>
          <p className="text-xs text-[var(--text-secondary)] mt-1 tabular-nums">
            {data.kpis.sheetCount} sheet(s) · {data.kpis.recordCount} record(s) · {data.kpis.linkCount} link(s)
            {data.workbook.defaultCurrency ? ` · ${data.workbook.defaultCurrency}` : ''}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleRecalc}
            disabled={recalcBusy}
            className="ll-btn-ghost px-3 py-1.5 text-xs font-medium inline-flex items-center gap-1.5 cursor-pointer"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${recalcBusy ? 'animate-spin' : ''}`} />
            Recalculate
          </button>
          <button
            type="button"
            onClick={() => setEditMode((e) => !e)}
            className={`px-3 py-1.5 text-xs font-medium rounded-lg inline-flex items-center gap-1.5 cursor-pointer ${
              editMode ? 'll-btn-primary' : 'll-btn-ghost'
            }`}
          >
            {editMode ? <Check className="w-3.5 h-3.5" /> : <SlidersHorizontal className="w-3.5 h-3.5" />}
            {editMode ? 'Done Customizing' : 'Customize Widgets'}
          </button>
        </div>
      </div>

      {/* Filters */}
      {(data.filters.availableMonths.length > 0 || data.filters.availableCategories.length > 0) && (
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative flex-1 min-w-[180px] max-w-xs">
            <Search className="w-3.5 h-3.5 text-[var(--text-secondary)] absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="search"
              value={q}
              onChange={(e) => setQ(e.target.value)}
              placeholder="Filter spend by memo/note…"
              aria-label="Filter dashboard records"
              className="ll-input w-full pl-8 pr-2.5 py-1.5 text-xs"
            />
          </div>

          {data.filters.availableMonths.length > 0 && (
            <select
              value={month}
              onChange={(e) => setMonth(e.target.value)}
              aria-label="Filter by month"
              className="ll-input px-2.5 py-1.5 text-xs cursor-pointer"
            >
              <option value="">All months</option>
              {data.filters.availableMonths.map((m) => (
                <option key={m} value={m}>
                  {formatMonthLabel(m)}
                </option>
              ))}
            </select>
          )}

          {data.filters.availableCategories.length > 0 && (
            <select
              value={category}
              onChange={(e) => setCategory(e.target.value)}
              aria-label="Filter by category"
              className="ll-input px-2.5 py-1.5 text-xs cursor-pointer"
            >
              <option value="">All categories</option>
              {data.filters.availableCategories.map((c) => (
                <option key={c.id} value={c.name}>
                  {c.name}
                </option>
              ))}
            </select>
          )}

          {(month || category || q) && (
            <button
              type="button"
              onClick={() => { setMonth(''); setCategory(''); setQ(''); }}
              className="text-xs text-[var(--text-secondary)] hover:text-[var(--text-primary)] inline-flex items-center gap-1 px-2 py-1 cursor-pointer"
            >
              <X className="w-3 h-3" /> Clear filters
            </button>
          )}
        </div>
      )}

      {/* Customize Helper Panel */}
      {editMode && (
        <div className="ll-card p-4 space-y-3 border-[var(--accent)]/40 text-xs">
          <p className="text-[var(--text-secondary)]">
            Drag widgets (or use the arrow buttons) to reorder, change width/height, or hide any widget. Changes save automatically.
          </p>
          {hiddenSupported.length > 0 && (
            <div className="flex flex-wrap items-center gap-2">
              <span className="font-medium">Hidden widgets:</span>
              {hiddenSupported.map((w) => (
                <button
                  key={w.id}
                  type="button"
                  onClick={() => handleUpdateWidget(w.id, { visible: true })}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full border border-[var(--border-subtle)] hover:border-[var(--accent)] cursor-pointer"
                >
                  <Eye className="w-3 h-3" /> Show {w.title}
                </button>
              ))}
            </div>
          )}
          {unsupportedWidgets.length > 0 && (
            <div className="text-[var(--text-secondary)]">
              Not shown (no matching data in workbook):{' '}
              <span className="font-medium">{unsupportedWidgets.map((w) => w.title).join(', ')}</span>
            </div>
          )}
        </div>
      )}

      {/* Responsive 12-column Widget Grid */}
      {visibleSupported.length === 0 ? (
        <div className="ll-card p-10 text-center text-sm text-[var(--text-secondary)] space-y-2">
          <p>No widgets are currently visible for this workbook&apos;s data.</p>
          <p className="text-xs">
            Explore your imported rows in <strong>Records</strong> or <strong>Sheets &amp; Formulas</strong>, or map a sheet role to unlock charts.
          </p>
        </div>
      ) : (
        <div className="grid grid-cols-12 gap-4 items-stretch">
          {visibleSupported.map((widget, idx) => (
            <WidgetFrame
              key={widget.id}
              widget={widget}
              editMode={editMode}
              isFirst={idx === 0}
              isLast={idx === visibleSupported.length - 1}
              isDragOver={dragOverId === widget.id}
              onDragStart={() => setDragId(widget.id)}
              onDragOver={(e) => {
                e.preventDefault();
                if (dragOverId !== widget.id) setDragOverId(widget.id);
              }}
              onDrop={() => handleDropOn(widget.id)}
              onDragEnd={() => {
                setDragId(null);
                setDragOverId(null);
              }}
              onMove={(delta) => handleMove(widget.id, delta)}
              onResize={(size) => handleUpdateWidget(widget.id, { size })}
              onHeightChange={(height) => handleUpdateWidget(widget.id, { height })}
              onHide={() => handleUpdateWidget(widget.id, { visible: false })}
              subtitle={
                widget.id === 'category_breakdown' && category
                  ? `Filtered to ${category} — click to clear`
                  : undefined
              }
            >
              {renderWidgetContent(widget)}
            </WidgetFrame>
          ))}
        </div>
      )}
    </div>
  );
}
