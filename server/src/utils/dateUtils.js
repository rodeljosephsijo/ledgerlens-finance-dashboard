const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86400000;

export function isDateFormat(fmt) {
  if (!fmt || typeof fmt !== 'string') return false;
  // Strip quoted strings, color/locale brackets, escaped chars.
  const cleaned = fmt
    .replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/\\./g, '')
    .replace(/@/g, '');
  if (!cleaned || /^[#0.,%E+\-\s()]+$/i.test(cleaned)) return false;
  return /[yYdD]|(?:^|[^a-zA-Z])[mM]{2,}|[mM]{1,2}\s*[\/\-]/.test(cleaned);
}

export function excelSerialToIso(serial) {
  if (typeof serial !== 'number' || !Number.isFinite(serial)) return null;
  if (serial < 1 || serial > 2958465) return null;
  const ms = EXCEL_EPOCH_MS + Math.round(serial) * MS_PER_DAY;
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return null;
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, '0');
  const day = String(d.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

export function isoToExcelSerial(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso ?? '').trim());
  if (!m) return null;
  const ms = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return Math.round((ms - EXCEL_EPOCH_MS) / MS_PER_DAY);
}

const MONTH_MAP = {
  jan: 1, january: 1,
  feb: 2, february: 2,
  mar: 3, march: 3,
  apr: 4, april: 4,
  may: 5,
  jun: 6, june: 6,
  jul: 7, july: 7,
  aug: 8, august: 8,
  sep: 9, sept: 9, september: 9,
  oct: 10, october: 10,
  nov: 11, november: 11,
  dec: 12, december: 12,
};

function validYmd(y, m, d) {
  if (y < 1900 || y > 2200 || m < 1 || m > 12 || d < 1 || d > 31) return null;
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
  return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}

export function parseDateCandidate(raw, formatStr = '', dateOrder = 'DMY') {
  if (raw === null || raw === undefined || raw === '') return null;

  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return `${raw.getUTCFullYear()}-${String(raw.getUTCMonth() + 1).padStart(2, '0')}-${String(raw.getUTCDate()).padStart(2, '0')}`;
  }

  if (typeof raw === 'number' && Number.isFinite(raw)) {
    if (isDateFormat(formatStr)) {
      return excelSerialToIso(raw);
    }
    return null;
  }

  const s = String(raw).trim();
  if (!s) return null;

  // ISO YYYY-MM-DD (optionally with time)
  let m = /^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:[T\s].*)?$/.exec(s);
  if (m) return validYmd(Number(m[1]), Number(m[2]), Number(m[3]));

  // YYYY-MM (statement month)
  m = /^(\d{4})-(\d{2})$/.exec(s);
  if (m) return validYmd(Number(m[1]), Number(m[2]), 1)?.slice(0, 7) || null;

  // DD-MMM-YYYY or DD MMM YYYY
  m = /^(\d{1,2})[\s\-\/]([A-Za-z]{3,9})[\s\-\/,]+(\d{2,4})$/.exec(s);
  if (m) {
    const mon = MONTH_MAP[m[2].toLowerCase()];
    if (mon) {
      let y = Number(m[3]);
      if (y < 100) y += y >= 70 ? 1900 : 2000;
      return validYmd(y, mon, Number(m[1]));
    }
  }

  // MMM YYYY / MMM-YY
  m = /^([A-Za-z]{3,9})[\s\-]+(\d{2,4})$/.exec(s);
  if (m) {
    const mon = MONTH_MAP[m[1].toLowerCase()];
    if (mon) {
      let y = Number(m[2]);
      if (y < 100) y += y >= 70 ? 1900 : 2000;
      return `${y}-${String(mon).padStart(2, '0')}`;
    }
  }

  // MMM DD, YYYY
  m = /^([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(\d{4})$/.exec(s);
  if (m) {
    const mon = MONTH_MAP[m[1].toLowerCase()];
    if (mon) return validYmd(Number(m[3]), mon, Number(m[2]));
  }

  // Numeric slash/dash: DD/MM/YYYY or MM/DD/YYYY
  m = /^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})$/.exec(s);
  if (m) {
    const a = Number(m[1]);
    const b = Number(m[2]);
    let y = Number(m[3]);
    if (y < 100) y += y >= 70 ? 1900 : 2000;

    if (a > 12 && b <= 12) return validYmd(y, b, a);
    if (b > 12 && a <= 12) return validYmd(y, a, b);
    if (dateOrder === 'MDY') return validYmd(y, a, b);
    return validYmd(y, b, a);
  }

  return null;
}

export function detectDateOrder(samples) {
  let seenDmyOnly = false;
  let seenMdyOnly = false;
  let seenSlash = 0;

  for (const raw of samples) {
    if (typeof raw !== 'string') continue;
    const m = /^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})$/.exec(raw.trim());
    if (!m) continue;
    seenSlash += 1;
    const a = Number(m[1]);
    const b = Number(m[2]);
    if (a > 12 && b <= 12) seenDmyOnly = true;
    if (b > 12 && a <= 12) seenMdyOnly = true;
  }

  if (seenMdyOnly && !seenDmyOnly) return { order: 'MDY', ambiguous: false };
  if (seenDmyOnly && !seenMdyOnly) return { order: 'DMY', ambiguous: false };
  if (seenSlash > 0 && !seenDmyOnly && !seenMdyOnly) return { order: 'DMY', ambiguous: true };
  return { order: 'DMY', ambiguous: false };
}

export function toMonthKey(dateStr) {
  if (!dateStr) return null;
  const s = String(dateStr).trim();
  const m = /^(\d{4})-(\d{2})/.exec(s);
  return m ? `${m[1]}-${m[2]}` : null;
}
