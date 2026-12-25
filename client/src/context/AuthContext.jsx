import React, { createContext, useCallback, useContext, useEffect, useState } from 'react';
import { api } from '../api/client.js';
import { useTheme } from './ThemeContext.jsx';

const AuthContext = createContext(null);

export function AuthProvider({ children }) {
  const [user, setUser] = useState(null);
  const [authDisabled, setAuthDisabled] = useState(false);
  const [loading, setLoading] = useState(true);
  const { setPreference } = useTheme();

  const refreshMe = useCallback(async () => {
    try {
      const data = await api.me();
      setUser(data.user);
      setAuthDisabled(Boolean(data.authDisabled));
      if (data.user?.themePreference) {
        setPreference(data.user.themePreference);
      }
    } catch {
      setUser(null);
      setAuthDisabled(false);
    } finally {
      setLoading(false);
    }
  }, [setPreference]);

  useEffect(() => {
    refreshMe();
  }, [refreshMe]);

  const login = async (email, password) => {
    const data = await api.login({ email, password });
    setUser(data.user);
    if (data.user?.themePreference) setPreference(data.user.themePreference);
    return data;
  };

  const register = async (name, email, password) => {
    const data = await api.register({ name, email, password });
    setUser(data.user);
    return data;
  };

  const logout = async () => {
    await api.logout();
    setUser(null);
  };

  const saveThemePreference = async (pref) => {
    setPreference(pref);
    if (user) {
      try {
        const res = await api.updatePreferences({ themePreference: pref });
        setUser(res.user);
      } catch {
        // local preference still applies
      }
    }
  };

  return (
    <AuthContext.Provider value={{ user, authDisabled, loading, login, register, logout, refreshMe, saveThemePreference }}>
      {children}
    </AuthContext.Provider>
  );
}

export function useAuth() {
  return useContext(AuthContext);
}
