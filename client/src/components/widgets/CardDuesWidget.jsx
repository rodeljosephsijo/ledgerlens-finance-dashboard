import React from 'react';
import { CreditCard } from 'lucide-react';
import { formatDateShort, formatMoney } from '../../utils/format.js';

export function CardDuesWidget({ data }) {
  const currency = data.workbook.defaultCurrency;
  const cards = data.cards || [];

  return (
    <div className="space-y-3 overflow-y-auto flex-1">
      {cards.map((card) => {
        const denom = card.billed > 0 ? card.billed : Math.max(card.outstanding, 1);
        const paidPct = Math.min(100, Math.round((card.paid / denom) * 100));
        return (
          <div key={card.cardId} className="ll-muted rounded-xl p-3.5 space-y-2">
            <div className="flex items-start justify-between gap-2">
              <div className="flex items-center gap-2 min-w-0">
                <CreditCard className="w-4 h-4 text-[var(--accent)] shrink-0" />
                <div className="min-w-0">
                  <div className="text-sm font-semibold truncate">{card.label}</div>
                  <div className="text-[11px] text-[var(--text-secondary)]">
                    {card.network || 'Card'}
                    {card.nextDueDate ? ` · Due ${formatDateShort(card.nextDueDate)}` : ''}
                  </div>
                </div>
              </div>
              <div className="text-right shrink-0">
                <div className={`text-sm font-semibold tabular-nums ${card.outstanding > 0 ? 'text-amber-600 dark:text-amber-400' : 'text-emerald-600 dark:text-emerald-400'}`}>
                  {formatMoney(card.outstanding, currency)}
                </div>
                <div className="text-[10px] text-[var(--text-secondary)] uppercase">Due</div>
              </div>
            </div>

            {card.billed > 0 && (
              <div className="space-y-1">
                <div className="h-1.5 rounded-full bg-[var(--surface-card)] overflow-hidden">
                  <div className="h-full rounded-full bg-teal-600 dark:bg-teal-400" style={{ width: `${paidPct}%` }} />
                </div>
                <div className="flex justify-between text-[11px] text-[var(--text-secondary)] tabular-nums">
                  <span>Paid {formatMoney(card.paid, currency)}</span>
                  <span>Billed {formatMoney(card.billed, currency)}</span>
                </div>
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}
