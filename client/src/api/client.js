const API_BASE = '/api';

async function request(path, options = {}) {
  const isFormData = options.body instanceof FormData;
  const headers = {
    ...(isFormData ? {} : { 'Content-Type': 'application/json' }),
    ...(options.headers || {}),
  };

  const res = await fetch(`${API_BASE}${path}`, {
    ...options,
    headers,
    credentials: 'include',
  });

  if (options.rawResponse) {
    if (!res.ok) {
      let msg = `Request failed (${res.status})`;
      try {
        const j = await res.json();
        msg = j.error || msg;
      } catch {
        // ignore
      }
      const err = new Error(msg);
      err.status = res.status;
      throw err;
    }
    return res;
  }

  let data = null;
  const ct = res.headers.get('content-type') || '';
  if (ct.includes('application/json')) {
    data = await res.json();
  }

  if (!res.ok) {
    const err = new Error(data?.error || `Request failed (${res.status})`);
    err.status = res.status;
    err.details = data?.details;
    throw err;
  }
  return data;
}

export const api = {
  // Auth
  me: () => request('/auth/me'),
  register: (payload) => request('/auth/register', { method: 'POST', body: JSON.stringify(payload) }),
  login: (payload) => request('/auth/login', { method: 'POST', body: JSON.stringify(payload) }),
  logout: () => request('/auth/logout', { method: 'POST' }),
  updatePreferences: (payload) => request('/auth/preferences', { method: 'PATCH', body: JSON.stringify(payload) }),

  // Workbooks
  listWorkbooks: () => request('/workbooks'),
  createWorkbook: (payload) => request('/workbooks', { method: 'POST', body: JSON.stringify(payload) }),
  updateWorkbook: (wid, payload) => request(`/workbooks/${wid}`, { method: 'PATCH', body: JSON.stringify(payload) }),
  deleteWorkbook: (wid) => request(`/workbooks/${wid}`, { method: 'DELETE' }),
  getDiagnostics: (wid) => request(`/workbooks/${wid}/diagnostics`),
  recalculate: (wid) => request(`/workbooks/${wid}/recalculate`, { method: 'POST' }),

  // Imports
  previewImport: (wid, files, overrides = {}) => {
    const fd = new FormData();
    files.forEach((f) => fd.append('files', f));
    fd.append('overrides', JSON.stringify(overrides));
    return request(`/workbooks/${wid}/imports/preview`, { method: 'POST', body: fd });
  },
  commitImport: (wid, files, decisions = {}) => {
    const fd = new FormData();
    files.forEach((f) => fd.append('files', f));
    fd.append('decisions', JSON.stringify(decisions));
    return request(`/workbooks/${wid}/imports/commit`, { method: 'POST', body: fd });
  },
  listMappings: (wid) => request(`/workbooks/${wid}/imports/mappings`),
  deleteMapping: (wid, mid) => request(`/workbooks/${wid}/imports/mappings/${mid}`, { method: 'DELETE' }),

  // Sheets
  listSheets: (wid) => request(`/workbooks/${wid}/sheets`),
  getSheet: (wid, sid) => request(`/workbooks/${wid}/sheets/${sid}`),
  editCell: (wid, sid, payload) =>
    request(`/workbooks/${wid}/sheets/${sid}/cells`, { method: 'PATCH', body: JSON.stringify(payload) }),
  addSheetRow: (wid, sid, values) =>
    request(`/workbooks/${wid}/sheets/${sid}/rows`, { method: 'POST', body: JSON.stringify({ values }) }),
  deleteSheetRow: (wid, sid, rowIndex) =>
    request(`/workbooks/${wid}/sheets/${sid}/rows/${rowIndex}`, { method: 'DELETE' }),
  addCustomField: (wid, sid, payload) =>
    request(`/workbooks/${wid}/sheets/${sid}/fields`, { method: 'POST', body: JSON.stringify(payload) }),
  updateSheetMapping: (wid, sid, payload) =>
    request(`/workbooks/${wid}/sheets/${sid}/mapping`, { method: 'PATCH', body: JSON.stringify(payload) }),

  // Records
  listRecords: (wid, params = {}) => {
    const sp = new URLSearchParams();
    for (const [k, v] of Object.entries(params)) {
      if (v !== null && v !== undefined && v !== '') sp.set(k, String(v));
    }
    return request(`/workbooks/${wid}/records?${sp.toString()}`);
  },
  createRecord: (wid, payload) =>
    request(`/workbooks/${wid}/records`, { method: 'POST', body: JSON.stringify(payload) }),
  updateRecord: (wid, rid, values) =>
    request(`/workbooks/${wid}/records/${rid}`, { method: 'PATCH', body: JSON.stringify({ values }) }),
  deleteRecord: (wid, rid) => request(`/workbooks/${wid}/records/${rid}`, { method: 'DELETE' }),

  // Categories
  listCategories: (wid) => request(`/workbooks/${wid}/categories`),
  createCategory: (wid, payload) =>
    request(`/workbooks/${wid}/categories`, { method: 'POST', body: JSON.stringify(payload) }),
  updateCategory: (wid, cid, payload) =>
    request(`/workbooks/${wid}/categories/${cid}`, { method: 'PATCH', body: JSON.stringify(payload) }),
  deleteCategory: (wid, cid) => request(`/workbooks/${wid}/categories/${cid}`, { method: 'DELETE' }),

  // Dashboard
  getDashboard: (wid, params = {}) => {
    const sp = new URLSearchParams();
    for (const [k, v] of Object.entries(params)) {
      if (v !== null && v !== undefined && v !== '') sp.set(k, String(v));
    }
    return request(`/workbooks/${wid}/dashboard?${sp.toString()}`);
  },
  saveDashboardLayout: (wid, widgets) =>
    request(`/workbooks/${wid}/dashboard/layout`, { method: 'PUT', body: JSON.stringify({ widgets }) }),

  // Export
  exportXlsx: async (wid, fileName = 'finance_export.xlsx') => {
    const res = await request(`/workbooks/${wid}/export/xlsx`, { rawResponse: true });
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName.endsWith('.xlsx') ? fileName : `${fileName}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  },
};
