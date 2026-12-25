import React from 'react';
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
} from 'recharts';
import { formatMoney, formatMonthLabel } from '../../utils/format.js';

export function CashFlowWidget({ data, resolvedTheme, height }) {
  const currency = data.workbook.defaultCurrency;
  const chartData =
    data.monthlySeries.length > 0
      ? data.monthlySeries.map((m) => ({ ...m, label: formatMonthLabel(m.month) }))
      : [{ label: 'Total', income: data.kpis.totalIncome, spend: data.kpis.totalSpend }];
  const grid = resolvedTheme === 'dark' ? '#253441' : '#e2e8ee';
  const text = resolvedTheme === 'dark' ? '#94a3b8' : '#475569';
  const minH = height === 'tall' ? 290 : height === 'compact' ? 140 : 210;

  return (
    <div style={{ width: '100%', height: minH }} className="flex-1">
      <ResponsiveContainer width="100%" height="100%">
        <BarChart data={chartData} margin={{ top: 8, right: 12, left: 0, bottom: 0 }}>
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
            formatter={(val, name) => [formatMoney(val, currency), name === 'income' ? 'Income' : 'Spend']}
          />
          <Legend wrapperStyle={{ fontSize: '12px' }} />
          <Bar dataKey="income" name="Income" fill="#10b981" radius={[6, 6, 0, 0]} maxBarSize={42} />
          <Bar dataKey="spend" name="Spend" fill="#f43f5e" radius={[6, 6, 0, 0]} maxBarSize={42} />
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}
