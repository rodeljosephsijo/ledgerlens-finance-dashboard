import React from 'react';
import { GripVertical, EyeOff, ArrowLeft, ArrowRight } from 'lucide-react';

const COL_SPAN = {
  sm: 'lg:col-span-4',
  md: 'lg:col-span-6',
  lg: 'lg:col-span-8',
  full: 'lg:col-span-12',
};

const HEIGHT_CLASS = {
  compact: 'min-h-[160px]',
  normal: 'min-h-[280px]',
  tall: 'min-h-[390px]',
};

export function WidgetFrame({
  widget,
  editMode,
  isFirst,
  isLast,
  isDragOver,
  onDragStart,
  onDragOver,
  onDrop,
  onDragEnd,
  onMove,
  onResize,
  onHeightChange,
  onHide,
  subtitle,
  action,
  children,
}) {
  return (
    <section
      draggable={editMode}
      onDragStart={editMode ? onDragStart : undefined}
      onDragOver={editMode ? onDragOver : undefined}
      onDrop={editMode ? onDrop : undefined}
      onDragEnd={editMode ? onDragEnd : undefined}
      className={`ll-card p-5 flex flex-col col-span-12 ${COL_SPAN[widget.size] || COL_SPAN.md} ${
        HEIGHT_CLASS[widget.height] || HEIGHT_CLASS.normal
      } transition ${editMode ? 'ring-1 ring-dashed ring-[var(--accent)]/50' : ''} ${
        isDragOver ? 'ring-2 ring-[var(--accent)] bg-teal-500/5' : ''
      }`}
    >
      <div className="flex flex-wrap items-start justify-between gap-2 mb-4">
        <div className="flex items-center gap-2 min-w-0">
          {editMode && (
            <span
              className="p-1 -ml-1 rounded text-[var(--text-secondary)] cursor-grab active:cursor-grabbing"
              aria-hidden="true"
              title="Drag to reorder"
            >
              <GripVertical className="w-4 h-4" />
            </span>
          )}
          <div className="min-w-0">
            <h2 className="text-sm font-semibold tracking-tight truncate">{widget.title}</h2>
            {subtitle && <p className="text-[11px] text-[var(--text-secondary)] mt-0.5 truncate">{subtitle}</p>}
          </div>
        </div>

        {editMode ? (
          <div className="flex flex-wrap items-center gap-1">
            <button
              type="button"
              disabled={isFirst}
              onClick={() => onMove(-1)}
              aria-label={`Move ${widget.title} earlier`}
              className="p-1 rounded border border-[var(--border-subtle)] disabled:opacity-35 hover:bg-[var(--surface-muted)] cursor-pointer"
            >
              <ArrowLeft className="w-3 h-3" />
            </button>
            <button
              type="button"
              disabled={isLast}
              onClick={() => onMove(1)}
              aria-label={`Move ${widget.title} later`}
              className="p-1 rounded border border-[var(--border-subtle)] disabled:opacity-35 hover:bg-[var(--surface-muted)] cursor-pointer"
            >
              <ArrowRight className="w-3 h-3" />
            </button>
            <select
              aria-label={`Width of ${widget.title}`}
              value={widget.size}
              onChange={(e) => onResize(e.target.value)}
              className="ll-input px-1.5 py-0.5 text-[11px] cursor-pointer"
            >
              <option value="sm">S (1/3)</option>
              <option value="md">M (1/2)</option>
              <option value="lg">L (2/3)</option>
              <option value="full">Full</option>
            </select>
            <select
              aria-label={`Height of ${widget.title}`}
              value={widget.height}
              onChange={(e) => onHeightChange(e.target.value)}
              className="ll-input px-1.5 py-0.5 text-[11px] cursor-pointer"
            >
              <option value="compact">Compact</option>
              <option value="normal">Normal</option>
              <option value="tall">Tall</option>
            </select>
            <button
              type="button"
              onClick={onHide}
              title={`Hide ${widget.title}`}
              aria-label={`Hide ${widget.title}`}
              className="p-1 rounded border border-[var(--border-subtle)] hover:bg-rose-500/10 hover:text-rose-600 cursor-pointer"
            >
              <EyeOff className="w-3 h-3" />
            </button>
          </div>
        ) : (
          action || null
        )}
      </div>

      <div className="flex-1 min-h-0 flex flex-col">{children}</div>
    </section>
  );
}
