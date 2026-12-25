import React, { createContext, useCallback, useContext, useState } from 'react';
import { AlertTriangle, CheckCircle2, Info, X } from 'lucide-react';

const ToastContext = createContext(null);

let toastSeq = 1;

export function ToastProvider({ children }) {
  const [toasts, setToasts] = useState([]);
  const [announcement, setAnnouncement] = useState('');

  const dismiss = useCallback((id) => {
    setToasts((prev) => prev.filter((t) => t.id !== id));
  }, []);

  const notify = useCallback(
    (message, variant = 'info', duration = 4500) => {
      const id = toastSeq++;
      setToasts((prev) => [...prev.slice(-3), { id, message, variant }]);
      setAnnouncement(`${variant}: ${message}`);
      if (duration > 0) {
        setTimeout(() => {
          setToasts((prev) => prev.filter((t) => t.id !== id));
        }, duration);
      }
      return id;
    },
    []
  );

  return (
    <ToastContext.Provider value={{ notify, dismiss }}>
      {children}
      <p className="sr-only-live">Status announcements</p>
      <div className="sr-only-live" aria-live="polite" aria-atomic="true">
        {announcement}
      </div>
      <div className="ll-toast-stack" role="region" aria-label="Notifications">
        {toasts.map((t) => {
          const Icon =
            t.variant === 'success' ? CheckCircle2 : t.variant === 'error' || t.variant === 'warning' ? AlertTriangle : Info;
          const color =
            t.variant === 'success'
              ? 'text-emerald-600 dark:text-emerald-400'
              : t.variant === 'error'
                ? 'text-rose-600 dark:text-rose-400'
                : t.variant === 'warning'
                  ? 'text-amber-600 dark:text-amber-400'
                  : 'text-teal-600 dark:text-teal-400';
          return (
            <div key={t.id} className="ll-toast-item px-3.5 py-2.5 flex items-start gap-2.5 text-sm">
              <Icon className={`w-4 h-4 shrink-0 mt-0.5 ${color}`} aria-hidden="true" />
              <span className="flex-1 leading-snug">{t.message}</span>
              <button
                type="button"
                onClick={() => dismiss(t.id)}
                aria-label="Dismiss notification"
                className="p-0.5 rounded hover:bg-[var(--surface-muted)] text-[var(--text-secondary)] cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          );
        })}
      </div>
    </ToastContext.Provider>
  );
}

export function useToast() {
  return useContext(ToastContext);
}
