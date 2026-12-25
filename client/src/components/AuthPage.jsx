import React, { useState } from 'react';
import { FileSpreadsheet, ShieldCheck, Calculator, Layers, Eye, EyeOff } from 'lucide-react';
import { useAuth } from '../context/AuthContext.jsx';
import { useTheme } from '../context/ThemeContext.jsx';

export function AuthPage() {
  const { login, register } = useAuth();
  const { resolvedTheme, toggleTheme } = useTheme();
  const [mode, setMode] = useState('login');
  const [name, setName] = useState('');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [showPw, setShowPw] = useState(false);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);

  const onSubmit = async (e) => {
    e.preventDefault();
    setError('');
    setBusy(true);
    try {
      if (mode === 'register') {
        await register(name.trim(), email.trim(), password);
      } else {
        await login(email.trim(), password);
      }
    } catch (err) {
      setError(err.message || 'Authentication failed.');
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="min-h-dvh flex flex-col lg:flex-row">
      {/* Left Brand Panel */}
      <aside className="lg:w-[46%] xl:w-[48%] bg-slate-900 dark:bg-[#080d11] text-slate-100 p-8 sm:p-12 lg:p-16 flex flex-col justify-between relative overflow-hidden">
        <div
          className="pointer-events-none absolute inset-0 opacity-20"
          style={{
            backgroundImage:
              'radial-gradient(circle at 20% 20%, #14b8a6 0%, transparent 45%), radial-gradient(circle at 80% 80%, #0284c7 0%, transparent 45%)',
          }}
        />
        <div className="relative z-10 flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-lg bg-teal-500/20 border border-teal-400/30 flex items-center justify-center text-teal-300">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <span className="text-lg font-semibold tracking-tight">LedgerLens</span>
          </div>
          <button
            type="button"
            onClick={toggleTheme}
            className="text-xs px-3 py-1.5 rounded-full border border-slate-700 text-slate-300 hover:bg-slate-800 cursor-pointer"
          >
            {resolvedTheme === 'dark' ? 'Light mode' : 'Dark mode'}
          </button>
        </div>

        <div className="relative z-10 my-12 lg:my-0 max-w-md space-y-6">
          <h1 className="text-3xl sm:text-4xl font-semibold tracking-tight leading-[1.15]">
            Turn any finance spreadsheet into a live dashboard.
          </h1>
          <p className="text-slate-400 text-sm sm:text-base leading-relaxed">
            Import multi-sheet Excel workbooks or CSV exports with zero hardcoded templates. Every formula, cross-sheet link, and unknown column stays intact.
          </p>

          <ul className="space-y-3.5 pt-2 text-sm text-slate-300">
            <li className="flex items-start gap-3">
              <Layers className="w-4 h-4 text-teal-400 mt-0.5 shrink-0" />
              <span>Auto-detects header rows, totals rows, merged cells, and linked files.</span>
            </li>
            <li className="flex items-start gap-3">
              <Calculator className="w-4 h-4 text-teal-400 mt-0.5 shrink-0" />
              <span>Live recalculation powered by SheetJS &amp; HyperFormula with totals verification.</span>
            </li>
            <li className="flex items-start gap-3">
              <ShieldCheck className="w-4 h-4 text-teal-400 mt-0.5 shrink-0" />
              <span>Never stores CVVs, PINs, plaintext passwords, or full card numbers.</span>
            </li>
          </ul>
        </div>

        <div className="relative z-10 text-xs text-slate-500">
          Passwords are salted &amp; hashed with scrypt. Sensitive card data is masked automatically before saving.
        </div>
      </aside>

      {/* Right Form Panel */}
      <main className="flex-1 flex items-center justify-center p-6 sm:p-10">
        <div className="w-full max-w-sm space-y-6">
          <div>
            <h2 className="text-2xl font-semibold tracking-tight">
              {mode === 'login' ? 'Sign in' : 'Create your account'}
            </h2>
            <p className="text-sm text-[var(--text-secondary)] mt-1">
              {mode === 'login'
                ? 'Access your workbooks, formulas, and dashboards.'
                : 'Start organizing any Excel or CSV finance tracker.'}
            </p>
          </div>

          <div className="flex p-1 rounded-lg ll-muted text-sm font-medium">
            <button
              type="button"
              onClick={() => { setMode('login'); setError(''); }}
              className={`flex-1 py-1.5 rounded-md transition cursor-pointer ${
                mode === 'login' ? 'bg-[var(--surface-card)] shadow-xs text-[var(--text-primary)]' : 'text-[var(--text-secondary)]'
              }`}
            >
              Sign in
            </button>
            <button
              type="button"
              onClick={() => { setMode('register'); setError(''); }}
              className={`flex-1 py-1.5 rounded-md transition cursor-pointer ${
                mode === 'register' ? 'bg-[var(--surface-card)] shadow-xs text-[var(--text-primary)]' : 'text-[var(--text-secondary)]'
              }`}
            >
              Create account
            </button>
          </div>

          <form onSubmit={onSubmit} className="space-y-4">
            {mode === 'register' && (
              <div>
                <label htmlFor="auth-name" className="block text-xs font-medium text-[var(--text-secondary)] mb-1.5">
                  Full name
                </label>
                <input
                  id="auth-name"
                  type="text"
                  required
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                  placeholder="Alex Morgan"
                  autoComplete="name"
                  className="ll-input w-full px-3 py-2 text-sm"
                />
              </div>
            )}

            <div>
              <label htmlFor="auth-email" className="block text-xs font-medium text-[var(--text-secondary)] mb-1.5">
                Email address
              </label>
              <input
                id="auth-email"
                type="email"
                required
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="you@example.com"
                autoComplete="email"
                className="ll-input w-full px-3 py-2 text-sm"
              />
            </div>

            <div>
              <label htmlFor="auth-password" className="block text-xs font-medium text-[var(--text-secondary)] mb-1.5">
                Password
              </label>
              <div className="relative">
                <input
                  id="auth-password"
                  type={showPw ? 'text' : 'password'}
                  required
                  minLength={mode === 'register' ? 8 : 1}
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  placeholder={mode === 'register' ? 'At least 8 characters' : 'Your password'}
                  autoComplete={mode === 'register' ? 'new-password' : 'current-password'}
                  className="ll-input w-full px-3 py-2 pr-10 text-sm"
                />
                <button
                  type="button"
                  onClick={() => setShowPw((s) => !s)}
                  aria-label={showPw ? 'Hide password' : 'Show password'}
                  className="absolute right-2.5 top-1/2 -translate-y-1/2 text-[var(--text-secondary)] hover:text-[var(--text-primary)] cursor-pointer"
                >
                  {showPw ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                </button>
              </div>
            </div>

            {error && (
              <div role="alert" className="text-xs px-3 py-2 rounded-lg bg-rose-500/10 border border-rose-500/25 text-rose-600 dark:text-rose-400">
                {error}
              </div>
            )}

            <button type="submit" disabled={busy} className="ll-btn-primary w-full py-2.5 text-sm cursor-pointer">
              {busy ? 'Please wait…' : mode === 'login' ? 'Sign in' : 'Create account'}
            </button>
          </form>
        </div>
      </main>
    </div>
  );
}
