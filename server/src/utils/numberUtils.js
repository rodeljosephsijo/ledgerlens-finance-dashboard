const CURRENCY_TOKENS = [
  { code: 'INR', re: /(?:₹|\bINR\b|\bRs\.?\b|\bRupees?\b)/i },
  { code: 'USD', re: /(?:\$|\bUSD\b|\bUS\s*Dollars?\b)/i },
  { code: 'EUR', re: /(?:€|\bEUR\b|\bEuros?\b)/i },
  { code: 'GBP', re: /(?:£|\bGBP\b|\bPounds?\b)/i },
  { code: 'JPY', re: /(?:¥|\bJPY\b|\bYen\b)/i },
  { code: 'AED', re: /(?:\bAED\b|\bDirhams?\b)/i },
  { code: 'SGD', re: /(?:\bS\$|\bSGD\b)/i },
  { code: 'AUD', re: /(?:\bA\$|\bAUD\b)/i },
  { code: 'CAD', re: /(?:\bC\$|\bCAD\b)/i },
];

export function detectCurrencyFromText(text) {
  if (!text || typeof text !== 'string') return null;
  // Ignore escaped symbols inside quotes that aren't currency, check standard tokens.
  for (const { code, re } of CURRENCY_TOKENS) {
    if (re.test(text)) return code;
  }
  const isoMatch = /\[\$([^\-\]]+)(?:-[0-9A-Fa-f]+)?\]/.exec(text);
  if (isoMatch) {
    const sym = isoMatch[1].trim();
    for (const { code, re } of CURRENCY_TOKENS) {
      if (re.test(sym)) return code;
    }
  }
  return null;
}

export function detectCurrency(header = '', formats = [], samples = []) {
  const fromHeader = detectCurrencyFromText(header);
  if (fromHeader) return fromHeader;
  for (const fmt of formats) {
    const c = detectCurrencyFromText(fmt);
    if (c) return c;
  }
  for (const v of samples) {
    if (typeof v === 'string') {
      const c = detectCurrencyFromText(v);
      if (c) return c;
    }
  }
  return null;
}

export function parseNumericValue(raw) {
  if (raw === null || raw === undefined || raw === '') return null;
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : null;
  if (typeof raw === 'boolean') return null;

  let s = String(raw).trim();
  if (!s || s === '-' || s === '—' || s === '–') return null;

  let negative = false;
  if (s.startsWith('(') && s.endsWith(')')) {
    negative = true;
    s = s.slice(1, -1).trim();
  }
  if (s.endsWith('-') && !s.startsWith('-')) {
    negative = true;
    s = s.slice(0, -1).trim();
  }

  let isPercent = false;
  if (s.endsWith('%')) {
    isPercent = true;
    s = s.slice(0, -1).trim();
  }

  // Strip currency codes/symbols and grouping commas/spaces.
  s = s.replace(/₹|\$|€|£|¥|\b(?:INR|USD|EUR|GBP|JPY|AED|SGD|AUD|CAD|Rs\.?)\b/gi, '').trim();
  s = s.replace(/,/g, '').replace(/\s+/g, '');

  if (s.startsWith('-')) {
    negative = true;
    s = s.slice(1);
  } else if (s.startsWith('+')) {
    s = s.slice(1);
  }

  if (!/^(?:\d+\.?\d*|\.\d+)$/.test(s)) return null;
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const signed = negative ? -num : num;
  return isPercent ? signed / 100 : signed;
}

export function roundMoney(n) {
  if (typeof n !== 'number' || !Number.isFinite(n)) return 0;
  return Math.round((n + Number.EPSILON) * 100) / 100;
}
