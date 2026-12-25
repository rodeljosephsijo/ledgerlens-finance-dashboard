import React, { createContext, useContext, useEffect, useState } from 'react';

const ThemeContext = createContext(null);

function getSystemScheme() {
  return window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
}

function applyThemeMeta(pref) {
  const meta = document.querySelector('meta[name="color-scheme"]');
  if (meta) {
    meta.content = pref === 'system' ? 'light dark' : pref;
  }
  const resolved = pref === 'system' ? getSystemScheme() : pref;
  document.documentElement.dataset.theme = resolved;
}

export function ThemeProvider({ children }) {
  const [preference, setPreferenceState] = useState(() => {
    try {
      const s = localStorage.getItem('ll_theme');
      if (s === 'light' || s === 'dark') return s;
    } catch {
      // ignore
    }
    return 'system';
  });

  const [systemScheme, setSystemScheme] = useState(() => getSystemScheme());

  useEffect(() => {
    applyThemeMeta(preference);
  }, [preference, systemScheme]);

  useEffect(() => {
    const mq = window.matchMedia('(prefers-color-scheme: dark)');
    const onChange = (e) => setSystemScheme(e.matches ? 'dark' : 'light');
    mq.addEventListener('change', onChange);
    const onStorage = (e) => {
      if (e.key === 'll_theme') {
        setPreferenceState(e.newValue === 'light' || e.newValue === 'dark' ? e.newValue : 'system');
      }
    };
    window.addEventListener('storage', onStorage);
    return () => {
      mq.removeEventListener('change', onChange);
      window.removeEventListener('storage', onStorage);
    };
  }, []);

  const setPreference = (next) => {
    const normalized = next === 'light' || next === 'dark' ? next : 'system';
    setPreferenceState(normalized);
    try {
      if (normalized === 'system') localStorage.removeItem('ll_theme');
      else localStorage.setItem('ll_theme', normalized);
    } catch {
      // ignore
    }
  };

  // Two-state quick toggle following Modern Web Guidance:
  // If target matches current OS preference, remove override so system preference resumes.
  const toggleTheme = () => {
    const rendered = preference === 'system' ? systemScheme : preference;
    const target = rendered === 'dark' ? 'light' : 'dark';
    setPreference(target === systemScheme ? 'system' : target);
  };

  const resolvedTheme = preference === 'system' ? systemScheme : preference;

  return (
    <ThemeContext.Provider value={{ preference, resolvedTheme, systemScheme, setPreference, toggleTheme }}>
      {children}
    </ThemeContext.Provider>
  );
}

export function useTheme() {
  return useContext(ThemeContext);
}
