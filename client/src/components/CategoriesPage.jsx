import React, { useEffect, useState } from 'react';
import { Plus, Trash2, Columns3, Tag } from 'lucide-react';
import { api } from '../api/client.js';
import { useToast } from './Toast.jsx';
import { ROLE_LABELS } from '../utils/format.js';

const PRESET_COLORS = ['#0d9488', '#2563eb', '#d97706', '#dc2626', '#7c3aed', '#059669', '#db2777', '#0891b2'];

export function CategoriesPage({ workbookId, onChanged }) {
  const { notify } = useToast();
  const [categories, setCategories] = useState([]);
  const [sheets, setSheets] = useState([]);
  const [loading, setLoading] = useState(true);

  const [name, setName] = useState('');
  const [group, setGroup] = useState('Personal');
  const [color, setColor] = useState(PRESET_COLORS[0]);
  const [notes, setNotes] = useState('');

  const [fieldSheetId, setFieldSheetId] = useState('');
  const [fieldLabel, setFieldLabel] = useState('');
  const [fieldType, setFieldType] = useState('string');

  const load = async () => {
    setLoading(true);
    try {
      const [cRes, sRes] = await Promise.all([api.listCategories(workbookId), api.listSheets(workbookId)]);
      setCategories(cRes.categories || []);
      const sList = (sRes.sheets || []).filter((s) => s.mode === 'tabular');
      setSheets(sList);
      if (sList.length > 0 && !fieldSheetId) setFieldSheetId(sList[0]._id);
    } catch (err) {
      notify(err.message || 'Could not load categories.', 'error');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    load();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookId]);

  const handleAddCategory = async (e) => {
    e.preventDefault();
    if (!name.trim()) return;
    try {
      await api.createCategory(workbookId, { name: name.trim(), group: group.trim() || 'General', color, notes: notes.trim() });
      setName('');
      setNotes('');
      await load();
      await onChanged?.();
      notify(`Added category "${name.trim()}".`, 'success');
    } catch (err) {
      notify(err.message || 'Could not add category.', 'error');
    }
  };

  const handleDeleteCategory = async (cat) => {
    try {
      await api.deleteCategory(workbookId, cat._id);
      await load();
      await onChanged?.();
      notify(`Deleted category "${cat.name}".`, 'info');
    } catch (err) {
      notify(err.message || 'Delete failed.', 'error');
    }
  };

  const handleAddField = async (e) => {
    e.preventDefault();
    if (!fieldSheetId || !fieldLabel.trim()) return;
    try {
      await api.addCustomField(workbookId, fieldSheetId, { label: fieldLabel.trim(), dataType: fieldType });
      setFieldLabel('');
      await load();
      await onChanged?.();
      notify(`Added custom field "${fieldLabel.trim()}".`, 'success');
    } catch (err) {
      notify(err.message || 'Could not add custom field.', 'error');
    }
  };

  return (
    <div className="space-y-6">
      <div>
        <h1 className="text-2xl font-semibold tracking-tight">Categories &amp; Custom Fields</h1>
        <p className="text-sm text-[var(--text-secondary)] mt-1">
          Categories discovered from imported workbooks appear automatically. Add your own categories or custom columns to any sheet.
        </p>
      </div>

      <div className="grid lg:grid-cols-2 gap-5">
        {/* Add Category */}
        <section className="ll-card p-5 space-y-4">
          <h2 className="text-sm font-semibold flex items-center gap-2">
            <Tag className="w-4 h-4 text-[var(--accent)]" /> Add Category
          </h2>
          <form onSubmit={handleAddCategory} className="space-y-3">
            <div className="grid sm:grid-cols-2 gap-3">
              <div>
                <label htmlFor="cat-name" className="block text-xs font-medium text-[var(--text-secondary)] mb-1">Name</label>
                <input
                  id="cat-name"
                  type="text"
                  required
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                  placeholder="e.g. Subscriptions"
                  className="ll-input w-full px-3 py-2 text-sm"
                />
              </div>
              <div>
                <label htmlFor="cat-group" className="block text-xs font-medium text-[var(--text-secondary)] mb-1">Group</label>
                <input
                  id="cat-group"
                  type="text"
                  value={group}
                  onChange={(e) => setGroup(e.target.value)}
                  placeholder="e.g. Lifestyle"
                  className="ll-input w-full px-3 py-2 text-sm"
                />
              </div>
            </div>
            <div>
              <label htmlFor="cat-notes" className="block text-xs font-medium text-[var(--text-secondary)] mb-1">Notes (optional)</label>
              <input
                id="cat-notes"
                type="text"
                value={notes}
                onChange={(e) => setNotes(e.target.value)}
                placeholder="What belongs here"
                className="ll-input w-full px-3 py-2 text-sm"
              />
            </div>
            <div className="flex items-center justify-between gap-3 pt-1">
              <div className="flex items-center gap-1.5" role="group" aria-label="Category color">
                {PRESET_COLORS.map((c) => (
                  <button
                    key={c}
                    type="button"
                    aria-label={`Select color ${c}`}
                    onClick={() => setColor(c)}
                    style={{ backgroundColor: c }}
                    className={`w-6 h-6 rounded-full cursor-pointer transition ${color === c ? 'ring-2 ring-offset-2 ring-[var(--text-primary)]' : 'opacity-75 hover:opacity-100'}`}
                  />
                ))}
              </div>
              <button type="submit" className="ll-btn-primary px-4 py-1.5 text-sm inline-flex items-center gap-1.5 cursor-pointer">
                <Plus className="w-4 h-4" /> Add
              </button>
            </div>
          </form>
        </section>

        {/* Add Custom Field */}
        <section className="ll-card p-5 space-y-4">
          <h2 className="text-sm font-semibold flex items-center gap-2">
            <Columns3 className="w-4 h-4 text-[var(--accent)]" /> Add Custom Field to Sheet
          </h2>
          {sheets.length === 0 ? (
            <p className="text-xs text-[var(--text-secondary)]">Import a tabular sheet first to attach custom fields.</p>
          ) : (
            <form onSubmit={handleAddField} className="space-y-3">
              <div>
                <label htmlFor="cf-sheet" className="block text-xs font-medium text-[var(--text-secondary)] mb-1">Sheet</label>
                <select
                  id="cf-sheet"
                  value={fieldSheetId}
                  onChange={(e) => setFieldSheetId(e.target.value)}
                  className="ll-input w-full px-3 py-2 text-sm cursor-pointer"
                >
                  {sheets.map((s) => (
                    <option key={s._id} value={s._id}>
                      {s.name} ({ROLE_LABELS[s.mapping?.role]})
                    </option>
                  ))}
                </select>
              </div>
              <div className="grid sm:grid-cols-2 gap-3">
                <div>
                  <label htmlFor="cf-label" className="block text-xs font-medium text-[var(--text-secondary)] mb-1">Field name</label>
                  <input
                    id="cf-label"
                    type="text"
                    required
                    value={fieldLabel}
                    onChange={(e) => setFieldLabel(e.target.value)}
                    placeholder="e.g. Receipt Link"
                    className="ll-input w-full px-3 py-2 text-sm"
                  />
                </div>
                <div>
                  <label htmlFor="cf-type" className="block text-xs font-medium text-[var(--text-secondary)] mb-1">Type</label>
                  <select
                    id="cf-type"
                    value={fieldType}
                    onChange={(e) => setFieldType(e.target.value)}
                    className="ll-input w-full px-3 py-2 text-sm cursor-pointer"
                  >
                    <option value="string">Text</option>
                    <option value="number">Number</option>
                    <option value="currency">Currency</option>
                    <option value="date">Date</option>
                    <option value="boolean">Yes / No</option>
                  </select>
                </div>
              </div>
              <div className="flex justify-end pt-1">
                <button type="submit" className="ll-btn-primary px-4 py-1.5 text-sm inline-flex items-center gap-1.5 cursor-pointer">
                  <Plus className="w-4 h-4" /> Add Field
                </button>
              </div>
            </form>
          )}
          <div className="text-[11px] text-[var(--text-secondary)] pt-1 border-t border-[var(--border-subtle)]">
            Custom fields are saved as real spreadsheet columns and preserved on Excel export.
          </div>
        </section>
      </div>

      {/* Category List */}
      <section className="ll-card overflow-hidden">
        <div className="px-5 py-3.5 border-b border-[var(--border-subtle)] flex items-center justify-between">
          <h2 className="text-sm font-semibold">All Categories ({categories.length})</h2>
        </div>
        {loading ? (
          <div className="p-8 text-center text-sm text-[var(--text-secondary)]">Loading…</div>
        ) : categories.length === 0 ? (
          <div className="p-8 text-center text-sm text-[var(--text-secondary)]">No categories yet. Import a workbook or add one above.</div>
        ) : (
          <div className="grid sm:grid-cols-2 lg:grid-cols-3 divide-y sm:divide-y-0 gap-px bg-[var(--border-subtle)]">
            {categories.map((cat) => (
              <div key={cat._id} className="bg-[var(--surface-card)] p-4 flex items-start justify-between gap-3">
                <div className="flex items-start gap-2.5 min-w-0">
                  <span className="w-3 h-3 rounded-full mt-1 shrink-0" style={{ backgroundColor: cat.color }} />
                  <div className="min-w-0">
                    <div className="text-sm font-medium truncate">{cat.name}</div>
                    <div className="text-[11px] text-[var(--text-secondary)]">
                      {cat.group} · {cat.source === 'imported' ? 'Imported' : 'Custom'}
                    </div>
                    {cat.notes && <div className="text-[11px] text-[var(--text-secondary)] mt-0.5 truncate">{cat.notes}</div>}
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => handleDeleteCategory(cat)}
                  aria-label={`Delete category ${cat.name}`}
                  className="p-1 rounded hover:bg-rose-500/10 text-[var(--text-secondary)] hover:text-rose-600 cursor-pointer shrink-0"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            ))}
          </div>
        )}
      </section>
    </div>
  );
}
