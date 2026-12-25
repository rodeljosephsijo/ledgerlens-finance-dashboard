import React, { useEffect, useRef, useState } from 'react';
import {
  LayoutDashboard,
  Upload,
  Table2,
  ListFilter,
  Tags,
  Activity,
  Download,
  LogOut,
  Menu,
  X,
  Plus,
  Sun,
  Moon,
  Monitor,
  FileSpreadsheet,
  ChevronDown,
  Trash2,
} from 'lucide-react';
import { useAuth } from '../context/AuthContext.jsx';
import { useTheme } from '../context/ThemeContext.jsx';
import { Modal } from './Modal.jsx';
import { api } from '../api/client.js';
import { useToast } from './Toast.jsx';

const NAV_ITEMS = [
  { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
  { id: 'import', label: 'Import Files', icon: Upload },
  { id: 'records', label: 'Records', icon: ListFilter },
  { id: 'sheets', label: 'Sheets & Formulas', icon: Table2 },
  { id: 'categories', label: 'Categories & Fields', icon: Tags },
  { id: 'diagnostics', label: 'Formula Health', icon: Activity },
];

export function AppShell({
  activeTab,
  onSelectTab,
  workbooks,
  activeWorkbook,
  onSelectWorkbook,
  onWorkbooksChanged,
  issueCount = 0,
  children,
}) {
  const { user, authDisabled, logout, saveThemePreference } = useAuth();
  const { preference, resolvedTheme } = useTheme();
  const { notify } = useToast();

  const drawerRef = useRef(null);
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [newWbModal, setNewWbModal] = useState(false);
  const [newWbName, setNewWbName] = useState('');
  const [deleteWbModal, setDeleteWbModal] = useState(false);
  const [exporting, setExporting] = useState(false);

  useEffect(() => {
    const el = drawerRef.current;
    if (!el) return;
    if (drawerOpen && !el.open) el.showModal();
    if (!drawerOpen && el.open) el.close();
  }, [drawerOpen]);

  const handleExport = async () => {
    if (!activeWorkbook) return;
    setExporting(true);
    try {
      await api.exportXlsx(activeWorkbook.id, activeWorkbook.name);
      notify(`Exported ${activeWorkbook.name}.xlsx with formulas and updated values.`, 'success');
    } catch (err) {
      notify(err.message || 'Export failed.', 'error');
    } finally {
      setExporting(false);
    }
  };

  const handleCreateWb = async (e) => {
    e.preventDefault();
    if (!newWbName.trim()) return;
    try {
      const res = await api.createWorkbook({ name: newWbName.trim() });
      setNewWbName('');
      setNewWbModal(false);
      await onWorkbooksChanged(res.workbook.id);
      notify(`Created workbook "${res.workbook.name}".`, 'success');
    } catch (err) {
      notify(err.message || 'Could not create workbook.', 'error');
    }
  };

  const handleDeleteWb = async () => {
    if (!activeWorkbook) return;
    try {
      await api.deleteWorkbook(activeWorkbook.id);
      setDeleteWbModal(false);
      await onWorkbooksChanged(null);
      notify(`Deleted workbook "${activeWorkbook.name}".`, 'info');
    } catch (err) {
      notify(err.message || 'Could not delete workbook.', 'error');
    }
  };

  const navContent = (onItemClick, scopeId = 'desktop') => (
    <div className="flex flex-col h-full">
      <div className="px-4 pt-5 pb-4 flex items-center justify-between gap-2">
        <div className="flex items-center gap-2.5 min-w-0">
          <div className="w-8 h-8 rounded-lg bg-teal-600/15 dark:bg-teal-400/15 text-teal-700 dark:text-teal-300 flex items-center justify-center shrink-0">
            <FileSpreadsheet className="w-4 h-4" />
          </div>
          <span className="font-semibold tracking-tight truncate">LedgerLens</span>
        </div>
        {onItemClick && (
          <button
            type="button"
            onClick={() => setDrawerOpen(false)}
            aria-label="Close navigation menu"
            className="p-1.5 rounded-md hover:bg-[var(--surface-muted)] md:hidden cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        )}
      </div>

      {/* Workbook selector */}
      <div className="px-3 pb-3">
        <label htmlFor={`wb-select-${scopeId}`} className="block text-[11px] font-medium uppercase tracking-wider text-[var(--text-secondary)] px-1 mb-1">
          Workbook
        </label>
        <div className="flex gap-1.5">
          <div className="relative flex-1 min-w-0">
            <select
              id={`wb-select-${scopeId}`}
              value={activeWorkbook?.id || ''}
              onChange={(e) => onSelectWorkbook(e.target.value)}
              className="ll-input w-full appearance-none pl-2.5 pr-7 py-1.5 text-xs font-medium truncate cursor-pointer"
            >
              {workbooks.map((wb) => (
                <option key={wb.id} value={wb.id}>
                  {wb.name}
                </option>
              ))}
            </select>
            <ChevronDown className="w-3.5 h-3.5 text-[var(--text-secondary)] pointer-events-none absolute right-2 top-1/2 -translate-y-1/2" />
          </div>
          <button
            type="button"
            onClick={() => setNewWbModal(true)}
            title="New workbook"
            aria-label="Create new workbook"
            className="ll-btn-ghost p-1.5 shrink-0 cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      <nav aria-label="Main navigation" className="flex-1 px-2.5 py-2 space-y-0.5 overflow-y-auto">
        {NAV_ITEMS.map((item) => {
          const Icon = item.icon;
          const active = activeTab === item.id;
          return (
            <button
              key={item.id}
              type="button"
              aria-current={active ? 'page' : undefined}
              onClick={() => {
                onSelectTab(item.id);
                onItemClick?.();
              }}
              className={`w-full flex items-center justify-between gap-2.5 px-3 py-2 rounded-lg text-sm font-medium transition cursor-pointer ${
                active
                  ? 'bg-teal-600/12 dark:bg-teal-400/14 text-teal-800 dark:text-teal-200'
                  : 'text-[var(--text-secondary)] hover:text-[var(--text-primary)] hover:bg-[var(--surface-muted)]'
              }`}
            >
              <span className="flex items-center gap-2.5 min-w-0">
                <Icon className="w-4 h-4 shrink-0" aria-hidden="true" />
                <span className="truncate">{item.label}</span>
              </span>
              {item.id === 'diagnostics' && issueCount > 0 && (
                <span className="text-[11px] font-semibold px-1.5 py-0.5 rounded-full bg-amber-500/15 text-amber-700 dark:text-amber-300 tabular-nums">
                  {issueCount}
                </span>
              )}
            </button>
          );
        })}
      </nav>

      <div className="p-3 border-t border-[var(--border-subtle)] space-y-2.5">
        <button
          type="button"
          onClick={handleExport}
          disabled={!activeWorkbook || exporting}
          className="ll-btn-ghost w-full py-2 px-3 text-xs font-medium flex items-center justify-center gap-2 cursor-pointer"
        >
          <Download className="w-3.5 h-3.5" />
          {exporting ? 'Exporting…' : 'Export Excel (.xlsx)'}
        </button>

        {/* Three-state theme control */}
        <div className="flex items-center justify-between p-1 rounded-lg ll-muted text-[11px] font-medium" role="group" aria-label="Color theme">
          {[
            { id: 'system', label: `Auto`, icon: Monitor, title: `System (currently ${resolvedTheme})` },
            { id: 'light', label: 'Light', icon: Sun, title: 'Light mode' },
            { id: 'dark', label: 'Dark', icon: Moon, title: 'Dark mode' },
          ].map((opt) => {
            const Icon = opt.icon;
            const selected = preference === opt.id;
            return (
              <button
                key={opt.id}
                type="button"
                title={opt.title}
                aria-pressed={selected}
                onClick={() => saveThemePreference(opt.id)}
                className={`flex-1 py-1 rounded-md flex items-center justify-center gap-1 transition cursor-pointer ${
                  selected ? 'bg-[var(--surface-card)] text-[var(--text-primary)] shadow-xs' : 'text-[var(--text-secondary)]'
                }`}
              >
                <Icon className="w-3 h-3" aria-hidden="true" />
                {opt.label}
              </button>
            );
          })}
        </div>

        <div className="flex items-center justify-between gap-2 px-1 pt-0.5">
          <div className="min-w-0">
            <div className="text-xs font-medium truncate">{user?.name}</div>
            <div className="text-[11px] text-[var(--text-secondary)] truncate">
              {authDisabled ? 'Local testing mode' : user?.email}
            </div>
          </div>
          <div className="flex items-center gap-1 shrink-0">
            {workbooks.length > 1 && (
              <button
                type="button"
                onClick={() => setDeleteWbModal(true)}
                title="Delete current workbook"
                aria-label="Delete current workbook"
                className="p-1.5 rounded-md text-[var(--text-secondary)] hover:text-rose-600 hover:bg-rose-500/10 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
              </button>
            )}
            {!authDisabled && (
              <button
                type="button"
                onClick={logout}
                title="Sign out"
                aria-label="Sign out"
                className="p-1.5 rounded-md text-[var(--text-secondary)] hover:text-[var(--text-primary)] hover:bg-[var(--surface-muted)] cursor-pointer"
              >
                <LogOut className="w-3.5 h-3.5" />
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );

  return (
    <div className="min-h-dvh flex flex-col md:flex-row">
      {/* Desktop Sidebar */}
      <aside className="hidden md:flex md:flex-col w-60 lg:w-64 shrink-0 border-r border-[var(--border-subtle)] bg-[var(--surface-card)] md:sticky md:top-0 md:h-dvh">
        {navContent(null, 'desktop')}
      </aside>

      {/* Mobile Header */}
      <header className="md:hidden sticky top-0 z-30 flex items-center justify-between gap-3 px-4 py-3 border-b border-[var(--border-subtle)] bg-[var(--surface-card)]/95 backdrop-blur">
        <div className="flex items-center gap-2.5 min-w-0">
          <button
            type="button"
            onClick={() => setDrawerOpen(true)}
            aria-label="Open navigation menu"
            aria-expanded={drawerOpen}
            className="p-1.5 rounded-md hover:bg-[var(--surface-muted)] cursor-pointer"
          >
            <Menu className="w-5 h-5" />
          </button>
          <span className="font-semibold tracking-tight truncate text-sm">
            {activeWorkbook?.name || 'LedgerLens'}
          </span>
        </div>
        <button
          type="button"
          onClick={handleExport}
          disabled={!activeWorkbook || exporting}
          aria-label="Export Excel"
          className="ll-btn-ghost px-2.5 py-1.5 text-xs flex items-center gap-1.5 shrink-0 cursor-pointer"
        >
          <Download className="w-3.5 h-3.5" />
          Export
        </button>
      </header>

      {/* Mobile Native Drawer */}
      <dialog
        ref={drawerRef}
        className="ll-drawer md:hidden"
        aria-label="Navigation menu"
        onClose={() => setDrawerOpen(false)}
        onClick={(e) => {
          if (e.target === drawerRef.current) setDrawerOpen(false);
        }}
      >
        <div className="h-full bg-[var(--surface-card)] border-r border-[var(--border-subtle)] shadow-2xl">
          {navContent(() => setDrawerOpen(false), 'mobile')}
        </div>
      </dialog>

      {/* Main Content */}
      <main className="flex-1 min-w-0 p-4 sm:p-6 lg:p-8 max-w-[1440px] w-full mx-auto">
        {children}
      </main>

      {/* New Workbook Modal */}
      <Modal
        open={newWbModal}
        onClose={() => setNewWbModal(false)}
        title="Create workbook"
        size="sm"
        footer={
          <>
            <button type="button" onClick={() => setNewWbModal(false)} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
              Cancel
            </button>
            <button type="submit" form="new-wb-form" className="ll-btn-primary px-4 py-1.5 text-sm cursor-pointer">
              Create
            </button>
          </>
        }
      >
        <form id="new-wb-form" onSubmit={handleCreateWb} className="space-y-3">
          <p className="text-xs text-[var(--text-secondary)]">
            Workbooks isolate separate spreadsheets, saved mappings, categories, and dashboards.
          </p>
          <div>
            <label htmlFor="new-wb-name" className="block text-xs font-medium mb-1">
              Workbook name
            </label>
            <input
              id="new-wb-name"
              type="text"
              autoFocus
              required
              value={newWbName}
              onChange={(e) => setNewWbName(e.target.value)}
              placeholder="e.g. 2026 Household Finances"
              className="ll-input w-full px-3 py-2 text-sm"
            />
          </div>
        </form>
      </Modal>

      {/* Delete Workbook Confirm Modal */}
      <Modal
        open={deleteWbModal}
        onClose={() => setDeleteWbModal(false)}
        title="Delete workbook?"
        size="sm"
        footer={
          <>
            <button type="button" autoFocus onClick={() => setDeleteWbModal(false)} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
              Cancel
            </button>
            <button
              type="button"
              onClick={handleDeleteWb}
              className="px-4 py-1.5 text-sm font-medium rounded-lg bg-rose-600 hover:bg-rose-700 text-white cursor-pointer"
            >
              Delete
            </button>
          </>
        }
      >
        <p className="text-sm text-[var(--text-secondary)]">
          This permanently deletes <strong className="text-[var(--text-primary)]">{activeWorkbook?.name}</strong> and all of its imported sheets, formulas, records, and saved mappings.
        </p>
      </Modal>
    </div>
  );
}
