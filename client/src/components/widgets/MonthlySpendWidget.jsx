import React from 'react';
import {
  ResponsiveContainer,
  AreaChart,
  Area,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
} from 'recharts';
import { formatMoney, formatMonthLabel } from '../../utils/format.js';

export function MonthlySpendWidget({ data, resolvedTheme, height }) {
  const currency = data.workbook.defaultCurrency;
  const chartData = (data.monthlySeries || []).map((m) => ({
    ...m,
    label: formatMonthLabel(m.month),
  }));
  const stroke = resolvedTheme === 'dark' ? '#2dd4bf' : '#0f766e';
  const grid = resolvedTheme === 'dark' ? '#253441' : '#e2e8ee';
  const text = resolvedTheme === 'dark' ? '#94a3b8' : '#475569';
  const minH = height === 'tall' ? 290 : height === 'compact' ? 140 : 210;

  return (
    <div style={{ width: '100%', height: minH }} className="flex-1">
      <ResponsiveContainer width="100%" height="100%">
        <AreaChart data={chartData} margin={{ top: 8, right: 12, left: 0, bottom: 0 }}>
          <defs>
            <linearGradient id="spendGrad" x1="0" y1="0" x2="0" y2="1">
              <stop offset="5%" stopColor={stroke} stopOpacity={0.28} />
              <stop offset="95%" stopColor={stroke} stopOpacity={0.02} />
            </linearGradient>
          </defs>
          <CartesianGrid strokeDasharray="3 3" stroke={grid} vertical={false} />
          <XAxis dataKey="label" tick={{ fill: text, fontSize: 11 }} axisLine={false} tickLine={false} />
          <YAxis
            tick={{ fill: text, fontSize: 11 }}
            axisLine={false}
            tickLine={false}
            width={62}
            tickFormatter={(v) => formatMoney(v, currency, { compact: true })}
          />
          <Tooltip
            contentStyle={{
              backgroundColor: 'var(--surface-card)',
              borderColor: 'var(--border-subtle)',
              color: 'var(--text-primary)',
              borderRadius: '0.5rem',
              fontSize: '12px',
            }}
            itemStyle={{ color: 'var(--text-primary)' }}
            labelStyle={{ color: 'var(--text-secondary)', marginBottom: '2px' }}
            formatter={(val) => [formatMoney(val, currency), 'Spend']}
          />
          <Area
            type="monotone"
            dataKey="spend"
            stroke={stroke}
            strokeWidth={2.5}
            fill="url(#spendGrad)"
            dot={{ r: 4, strokeWidth: 2, fill: 'var(--surface-card)', stroke }}
            activeDot={{ r: 6 }}
          />
        </AreaChart>
      </ResponsiveContainer>
    </div>
  );
}
