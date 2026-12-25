import React, { useEffect, useId, useRef } from 'react';
import { X } from 'lucide-react';

/**
 * Accessible native <dialog> modal following Modern Web Guidance.
 * Supports Esc dismissal, light dismiss (with pointer fallback), scroll containment, and safe focus.
 */
export function Modal({ open, onClose, title, size = 'md', lightDismiss = true, children, footer }) {
  const dialogRef = useRef(null);
  const titleId = useId();
  const pressedOutsideRef = useRef(false);

  useEffect(() => {
    const el = dialogRef.current;
    if (!el) return;
    if (lightDismiss) el.setAttribute('closedby', 'any');
    else el.removeAttribute('closedby');
    if (open) {
      if (!el.open) el.showModal();
    } else if (el.open) {
      el.close();
    }
  }, [open, lightDismiss]);

  useEffect(() => {
    const el = dialogRef.current;
    if (!el) return;
    const handleClose = () => {
      el.returnValue = '';
      if (open) onClose?.();
    };
    const outside = (e) => {
      const r = el.getBoundingClientRect();
      return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
    };
    const onPointerDown = (e) => {
      pressedOutsideRef.current = lightDismiss && outside(e);
    };
    const onPointerUp = (e) => {
      if (lightDismiss && pressedOutsideRef.current && outside(e)) {
        el.close();
      }
      pressedOutsideRef.current = false;
    };
    el.addEventListener('close', handleClose);
    el.addEventListener('pointerdown', onPointerDown);
    el.addEventListener('pointerup', onPointerUp);
    return () => {
      el.removeEventListener('close', handleClose);
      el.removeEventListener('pointerdown', onPointerDown);
      el.removeEventListener('pointerup', onPointerUp);
    };
  }, [lightDismiss, onClose, open]);

  const sizeClass = size === 'lg' ? 'll-modal-lg' : size === 'sm' ? 'll-modal-sm' : '';

  return (
    <dialog
      ref={dialogRef}
      className={`ll-modal ${sizeClass}`}
      aria-labelledby={titleId}
    >
      {open && (
        <div className="flex flex-col max-h-[88dvh]">
          <div className="flex items-center justify-between gap-4 px-5 py-4 border-b border-[var(--border-subtle)] shrink-0">
            <h1 id={titleId} className="text-base font-semibold tracking-tight">
              {title}
            </h1>
            <button
              type="button"
              onClick={onClose}
              aria-label="Close dialog"
              className="p-1.5 rounded-md hover:bg-[var(--surface-muted)] text-[var(--text-secondary)] hover:text-[var(--text-primary)] cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
          <div className="px-5 py-4 overflow-y-auto flex-1">{children}</div>
          {footer && (
            <div className="px-5 py-3 border-t border-[var(--border-subtle)] bg-[var(--surface-muted)]/40 flex items-center justify-end gap-2 shrink-0 rounded-b-2xl">
              {footer}
            </div>
          )}
        </div>
      )}
    </dialog>
  );
}
