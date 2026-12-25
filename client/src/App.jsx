import React, { useCallback, useEffect, useState } from 'react';
import { useAuth } from './context/AuthContext.jsx';
import { api } from './api/client.js';
import { AuthPage } from './components/AuthPage.jsx';
import { AppShell } from './components/AppShell.jsx';
import { DashboardPage } from './components/DashboardPage.jsx';
import { ImportPage } from './components/ImportPage.jsx';
import { RecordsPage } from './components/RecordsPage.jsx';
import { SheetViewerPage } from './components/SheetViewerPage.jsx';
import { CategoriesPage } from './components/CategoriesPage.jsx';
import { DiagnosticsPage } from './components/DiagnosticsPage.jsx';

export default function App() {
  const { user, loading } = useAuth();
  const [workbooks, setWorkbooks] = useState([]);
  const [activeWorkbookId, setActiveWorkbookId] = useState(null);
  const [activeTab, setActiveTab] = useState('dashboard');
  const [refreshKey, setRefreshKey] = useState(0);
  const [issueCount, setIssueCount] = useState(0);
  const [wbLoaded, setWbLoaded] = useState(false);

  const loadWorkbooks = useCallback(async (preferId = undefined) => {
    try {
      const res = await api.listWorkbooks();
      const list = res.workbooks || [];
      setWorkbooks(list);
      setActiveWorkbookId((prev) => {
        if (preferId && list.some((w) => w.id === preferId)) return preferId;
        if (prev && list.some((w) => w.id === prev)) return prev;
        return list[0]?.id || null;
      });
      setWbLoaded(true);
      // If brand-new account has 0 sheets everywhere, steer user gently to Import tab on first load.
      const first = list.find((w) => w.id === (preferId || list[0]?.id));
      if (first) setIssueCount(first.issueCount || 0);
    } catch {
      setWbLoaded(true);
    }
  }, []);

  useEffect(() => {
    if (user) {
      loadWorkbooks();
    } else {
      setWorkbooks([]);
      setActiveWorkbookId(null);
      setWbLoaded(false);
    }
  }, [user, loadWorkbooks]);

  const handleChanged = useCallback(async () => {
    setRefreshKey((k) => k + 1);
    await loadWorkbooks(activeWorkbookId);
  }, [loadWorkbooks, activeWorkbookId]);

  if (loading) {
    return (
      <div className="min-h-dvh flex items-center justify-center text-sm text-[var(--text-secondary)]">
        Loading LedgerLens…
      </div>
    );
  }

  if (!user) {
    return <AuthPage />;
  }

  const activeWorkbook = workbooks.find((w) => w.id === activeWorkbookId) || null;

  return (
    <AppShell
      activeTab={activeTab}
      onSelectTab={setActiveTab}
      workbooks={workbooks}
      activeWorkbook={activeWorkbook}
      onSelectWorkbook={(id) => {
        setActiveWorkbookId(id);
        setRefreshKey((k) => k + 1);
        const wb = workbooks.find((w) => w.id === id);
        if (wb) setIssueCount(wb.issueCount || 0);
      }}
      onWorkbooksChanged={loadWorkbooks}
      issueCount={issueCount}
    >
      {!wbLoaded || !activeWorkbook ? (
        <div className="ll-card p-10 text-center text-sm text-[var(--text-secondary)]">
          Loading workspace…
        </div>
      ) : activeTab === 'dashboard' ? (
        <DashboardPage
          workbookId={activeWorkbook.id}
          refreshKey={refreshKey}
          onNavigate={setActiveTab}
          onDiagnosticsCount={setIssueCount}
        />
      ) : activeTab === 'import' ? (
        <ImportPage
          workbookId={activeWorkbook.id}
          onImportComplete={handleChanged}
          onNavigate={setActiveTab}
        />
      ) : activeTab === 'records' ? (
        <RecordsPage
          workbookId={activeWorkbook.id}
          defaultCurrency={activeWorkbook.defaultCurrency}
          onChanged={handleChanged}
        />
      ) : activeTab === 'sheets' ? (
        <SheetViewerPage
          workbookId={activeWorkbook.id}
          onChanged={handleChanged}
          onNavigate={setActiveTab}
        />
      ) : activeTab === 'categories' ? (
        <CategoriesPage workbookId={activeWorkbook.id} onChanged={handleChanged} />
      ) : (
        <DiagnosticsPage workbookId={activeWorkbook.id} onChanged={handleChanged} />
      )}
    </AppShell>
  );
}
