import React, { useState } from 'react';
import { Plus, Trash2, Sparkles } from 'lucide-react';
import { Modal } from './Modal.jsx';
import { SUBROLE_OPTIONS } from '../utils/format.js';

const STARTER_TEMPLATES = [
  {
    id: 'blank_table',
    label: 'Custom Table',
    role: 'custom',
    subRole: 'other',
    mode: 'tabular',
    fields: [
      { label: 'Name', dataType: 'string' },
      { label: 'Date', dataType: 'date', canonicalField: 'date' },
      { label: 'Amount', dataType: 'currency', canonicalField: 'amount' },
      { label: 'Notes', dataType: 'string', canonicalField: 'description' },
    ],
  },
  {
    id: 'expenses',
    label: 'Expense Tracker',
    role: 'expenses',
    subRole: 'expenses_list',
    mode: 'tabular',
    fields: [
      { label: 'Date', dataType: 'date', canonicalField: 'date' },
      { label: 'Category', dataType: 'string', canonicalField: 'category' },
      { label: 'Description', dataType: 'string', canonicalField: 'description' },
      { label: 'Amount', dataType: 'currency', canonicalField: 'amount' },
      { label: 'Payment Mode', dataType: 'select', options: ['Bank', 'Credit Card', 'Cash', 'UPI'] },
    ],
  },
  {
    id: 'income',
    label: 'Income Tracker',
    role: 'income',
    subRole: 'income_list',
    mode: 'tabular',
    fields: [
      { label: 'Date', dataType: 'date', canonicalField: 'date' },
      { label: 'Source', dataType: 'string', canonicalField: 'description' },
      { label: 'Category', dataType: 'string', canonicalField: 'category' },
      { label: 'Amount', dataType: 'currency', canonicalField: 'amount' },
    ],
  },
  {
    id: 'card_bills',
    label: 'Card Bills',
    role: 'credit_cards',
    subRole: 'card_bill',
    mode: 'tabular',
    fields: [
      { label: 'Card Name', dataType: 'string', canonicalField: 'cardId' },
      { label: 'Statement Month', dataType: 'string', canonicalField: 'statementMonth' },
      { label: 'Due Date', dataType: 'date', canonicalField: 'dueDate' },
      { label: 'Billed', dataType: 'currency', canonicalField: 'billedAmount' },
      { label: 'Paid', dataType: 'currency', canonicalField: 'paidAmount' },
      { label: 'Outstanding', dataType: 'formula', canonicalField: 'outstandingAmount', formulaTemplate: '=D2-E2' },
    ],
  },
  {
    id: 'loans',
    label: 'Loan Tracker',
    role: 'loans',
    subRole: 'loan_account',
    mode: 'tabular',
    fields: [
      { label: 'Lender', dataType: 'string', canonicalField: 'lender' },
      { label: 'Purpose', dataType: 'string', canonicalField: 'description' },
      { label: 'Principal', dataType: 'currency', canonicalField: 'principal' },
      { label: 'EMI', dataType: 'currency', canonicalField: 'emiAmount' },
      { label: 'EMIs Paid', dataType: 'number', canonicalField: 'emisPaid' },
      { label: 'Balance', dataType: 'formula', canonicalField: 'outstandingAmount', formulaTemplate: '=C2-(D2*E2)' },
    ],
  },
  {
    id: 'freeform',
    label: 'Blank KPI / Calc Sheet',
    role: 'custom',
    subRole: 'summary',
    mode: 'summary_kv',
    fields: [],
  },
];

export function NewSheetModal({ open, onClose, onCreate }) {
  const [name, setName] = useState('');
  const [mode, setMode] = useState('tabular');
  const [role, setRole] = useState('custom');
  const [subRole, setSubRole] = useState('other');
  const [initialRows, setInitialRows] = useState(5);
  const [fields, setFields] = useState(STARTER_TEMPLATES[0].fields);
  const [busy, setBusy] = useState(false);

  const applyTemplate = (tpl) => {
    setMode(tpl.mode);
    setRole(tpl.role);
    setSubRole(tpl.subRole);
    setFields(tpl.fields.map((f) => ({ ...f, optionsText: (f.options || []).join(', ') })));
    if (!name.trim()) setName(tpl.label);
  };

  const addField = () => {
    setFields((prev) => [...prev, { label: '', dataType: 'string', optionsText: '', formulaTemplate: '' }]);
  };

  const updateField = (idx, patch) => {
    setFields((prev) => prev.map((f, i) => (i === idx ? { ...f, ...patch } : f)));
  };

  const removeField = (idx) => {
    setFields((prev) => prev.filter((_, i) => i !== idx));
  };

  const handleSubmit = async (e) => {
    e.preventDefault();
    if (!name.trim()) return;
    setBusy(true);
    try {
      await onCreate({
        name: name.trim(),
        mode,
        role,
        subRole,
        initialRows: Number(initialRows) || 5,
        fields:
          mode === 'tabular'
            ? fields
                .filter((f) => f.label.trim())
                .map((f) => ({
                  label: f.label.trim(),
                  dataType: f.dataType || 'string',
                  canonicalField: f.canonicalField || null,
                  options: f.dataType === 'select' ? String(f.optionsText || '').split(',').map((o) => o.trim()).filter(Boolean) : [],
                  formulaTemplate: f.dataType === 'formula' ? f.formulaTemplate || null : null,
                }))
            : [],
      });
      setName('');
      onClose();
    } finally {
      setBusy(false);
    }
  };

  return (
    <Modal
      open={open}
      onClose={onClose}
      title="Create new sheet / table"
      size="lg"
      footer={
        <>
          <button type="button" onClick={onClose} className="ll-btn-ghost px-3.5 py-1.5 text-sm cursor-pointer">
            Cancel
          </button>
          <button type="submit" form="new-sheet-form" disabled={busy || !name.trim()} className="ll-btn-primary px-4 py-1.5 text-sm cursor-pointer">
            {busy ? 'Creating…' : 'Create Sheet'}
          </button>
        </>
      }
    >
      <form id="new-sheet-form" onSubmit={handleSubmit} className="space-y-4">
        <div className="space-y-2">
          <div className="text-xs font-medium text-[var(--text-secondary)] flex items-center gap-1.5">
            <Sparkles className="w-3.5 h-3.5 text-[var(--accent)]" /> Quick starter (editable)
          </div>
          <div className="flex flex-wrap gap-1.5">
            {STARTER_TEMPLATES.map((tpl) => (
              <button
                key={tpl.id}
                type="button"
                onClick={() => applyTemplate(tpl)}
                className="px-2.5 py-1 rounded-full text-xs border border-[var(--border-subtle)] hover:border-[var(--accent)] hover:bg-teal-500/8 cursor-pointer"
              >
                {tpl.label}
              </button>
            ))}
          </div>
        </div>

        <div className="grid sm:grid-cols-4 gap-3 text-xs">
          <div className="sm:col-span-2">
            <label htmlFor="ns-name" className="block font-medium text-[var(--text-secondary)] mb-1">Sheet Name</label>
            <input
              id="ns-name"
              type="text"
              required
              autoFocus
              value={name}
              onChange={(e) => setName(e.target.value)}
              placeholder="e.g. Monthly Budget, Bills, Rental Income"
              className="ll-input w-full px-3 py-2 text-sm"
            />
          </div>
          <div>
            <label htmlFor="ns-role" className="block font-medium text-[var(--text-secondary)] mb-1">Dashboard Role</label>
            <select
              id="ns-role"
              value={role}
              onChange={(e) => {
                setRole(e.target.value);
                setSubRole(SUBROLE_OPTIONS[e.target.value]?.[0]?.value || 'other');
              }}
              className="ll-input w-full px-2.5 py-2 text-sm cursor-pointer"
            >
              <option value="custom">Custom Table</option>
              <option value="expenses">Expenses</option>
              <option value="income">Income</option>
              <option value="credit_cards">Credit Cards</option>
              <option value="loans">Loans</option>
            </select>
          </div>
          <div>
            <label htmlFor="ns-rows" className="block font-medium text-[var(--text-secondary)] mb-1">Starter Rows</label>
            <input
              id="ns-rows"
              type="number"
              min={0}
              max={50}
              value={initialRows}
              onChange={(e) => setInitialRows(e.target.value)}
              className="ll-input w-full px-3 py-2 text-sm"
            />
          </div>
        </div>

        {mode === 'tabular' && (
          <div className="space-y-2.5">
            <div className="flex items-center justify-between">
              <span className="text-xs font-semibold">Columns / Fields</span>
              <button
                type="button"
                onClick={addField}
                className="ll-btn-ghost px-2.5 py-1 text-xs inline-flex items-center gap-1 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" /> Add Field
              </button>
            </div>
            <div className="space-y-2 max-h-60 overflow-y-auto pr-1">
              {fields.map((f, idx) => (
                <div key={idx} className="grid grid-cols-12 gap-2 items-center p-2 rounded-lg ll-muted">
                  <input
                    type="text"
                    placeholder="Field name"
                    value={f.label}
                    onChange={(e) => updateField(idx, { label: e.target.value })}
                    className="ll-input col-span-4 px-2.5 py-1.5 text-xs"
                  />
                  <select
                    value={f.dataType}
                    onChange={(e) => updateField(idx, { dataType: e.target.value })}
                    className="ll-input col-span-3 px-2 py-1.5 text-xs cursor-pointer"
                  >
                    <option value="string">Text</option>
                    <option value="number">Number</option>
                    <option value="currency">Currency</option>
                    <option value="percentage">Percent</option>
                    <option value="date">Date</option>
                    <option value="boolean">Yes / No</option>
                    <option value="select">Dropdown</option>
                    <option value="formula">Formula (fx)</option>
                  </select>
                  <div className="col-span-4">
                    {f.dataType === 'select' ? (
                      <input
                        type="text"
                        placeholder="Option1, Option2, ..."
                        value={f.optionsText || ''}
                        onChange={(e) => updateField(idx, { optionsText: e.target.value })}
                        className="ll-input w-full px-2.5 py-1.5 text-xs"
                      />
                    ) : f.dataType === 'formula' ? (
                      <input
                        type="text"
                        placeholder="e.g. =D2-E2"
                        value={f.formulaTemplate || ''}
                        onChange={(e) => updateField(idx, { formulaTemplate: e.target.value })}
                        className="ll-input w-full px-2.5 py-1.5 text-xs font-mono-num"
                      />
                    ) : (
                      <span className="text-[11px] text-[var(--text-secondary)] px-1">Editable in Table &amp; Form</span>
                    )}
                  </div>
                  <button
                    type="button"
                    onClick={() => removeField(idx)}
                    aria-label="Remove field"
                    className="col-span-1 p-1 rounded hover:bg-rose-500/10 text-[var(--text-secondary)] hover:text-rose-500 flex justify-center cursor-pointer"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ))}
            </div>
          </div>
        )}
      </form>
    </Modal>
  );
}
