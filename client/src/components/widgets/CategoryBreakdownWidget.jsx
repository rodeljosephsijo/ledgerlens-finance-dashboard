import React from 'react';
import { ResponsiveContainer, PieChart, Pie, Cell, Tooltip } from 'recharts';
import { formatMoney } from '../../utils/format.js';

const FALLBACK_COLORS = [
  '#0d9488', '#2563eb', '#d97706', '#dc2626', '#7c3aed',
  '#059669', '#db2777', '#0891b2', '#65a30d', '#ea580c',
];

export function CategoryBreakdownWidget({ data, activeCategory, onSelectCategory }) {
  const currency = data.workbook.defaultCurrency;
  const rows = data.categorySeries || [];
  const total = rows.reduce((s, r) => s + r.amount, 0) || 1;

  return (
    <div className="flex flex-col sm:flex-row gap-4 items-center flex-1 min-h-0">
      <div className="w-44 h-44 shrink-0">
        <ResponsiveContainer width="100%" height="100%">
          <PieChart>
            <Pie
              data={rows}
              dataKey="amount"
              nameKey="category"
              innerRadius="58%"
              outerRadius="88%"
              paddingAngle={2}
              onClick={(entry) => onSelectCategory?.(entry.category === activeCategory ? '' : entry.category)}
              className="cursor-pointer outline-none"
            >
              {rows.map((entry, idx) => (
                <Cell
                  key={entry.category}
                  fill={entry.color || FALLBACK_COLORS[idx % FALLBACK_COLORS.length]}
                  opacity={activeCategory && activeCategory !== entry.category ? 0.35 : 1}
                />
              ))}
            </Pie>
            <Tooltip
              contentStyle={{
                backgroundColor: 'var(--surface-card)',
                borderColor: 'var(--border-subtle)',
                color: 'var(--text-primary)',
                borderRadius: '0.5rem',
                fontSize: '12px',
              }}
              itemStyle={{ color: 'var(--text-primary)' }}
              labelStyle={{ color: 'var(--text-secondary)' }}
              formatter={(val) => [formatMoney(val, currency), 'Spend']}
            />
          </PieChart>
        </ResponsiveContainer>
      </div>

      <ul className="flex-1 w-full space-y-2 overflow-y-auto max-h-56 pr-1">
        {rows.map((item, idx) => {
          const pct = Math.round((item.amount / total) * 100);
          const color = item.color || FALLBACK_COLORS[idx % FALLBACK_COLORS.length];
          const selected = activeCategory === item.category;
          return (
            <li key={item.category}>
              <button
                type="button"
                onClick={() => onSelectCategory?.(selected ? '' : item.category)}
                className={`w-full text-left p-1.5 rounded-lg transition cursor-pointer ${
                  selected ? 'bg-teal-500/12 ring-1 ring-[var(--accent)]' : 'hover:bg-[var(--surface-muted)]/60'
                }`}
              >
                <div className="flex items-center justify-between text-xs mb-1">
                  <span className="flex items-center gap-2 font-medium truncate">
                    <span className="w-2.5 h-2.5 rounded-full shrink-0" style={{ backgroundColor: color }} />
                    {item.category}
                  </span>
                  <span className="tabular-nums font-medium shrink-0 ml-2">
                    {formatMoney(item.amount, currency)} <span className="text-[var(--text-secondary)] font-normal">({pct}%)</span>
                  </span>
                </div>
                <div className="h-1.5 rounded-full ll-muted overflow-hidden">
                  <div className="h-full rounded-full" style={{ width: `${pct}%`, backgroundColor: color }} />
                </div>
              </button>
            </li>
          );
        })}
      </ul>
    </div>
  );
}
