import crypto from 'node:crypto';

const SCRYPT_N = 16384;
const SCRYPT_R = 8;
const SCRYPT_P = 1;
const KEY_LEN = 64;

export async function hashPassword(password) {
  if (typeof password !== 'string' || password.length < 8) {
    throw new Error('Password must be at least 8 characters.');
  }
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = await new Promise((resolve, reject) => {
    crypto.scrypt(
      password,
      salt,
      KEY_LEN,
      { N: SCRYPT_N, r: SCRYPT_R, p: SCRYPT_P },
      (err, key) => (err ? reject(err) : resolve(key))
    );
  });
  return `scrypt$${SCRYPT_N}$${SCRYPT_R}$${SCRYPT_P}$${salt}$${derived.toString('hex')}`;
}

export async function verifyPassword(password, storedHash) {
  if (typeof password !== 'string' || typeof storedHash !== 'string') return false;
  const parts = storedHash.split('$');
  if (parts.length !== 6 || parts[0] !== 'scrypt') return false;
  const [, nStr, rStr, pStr, salt, hexKey] = parts;
  const expected = Buffer.from(hexKey, 'hex');
  const derived = await new Promise((resolve, reject) => {
    crypto.scrypt(
      password,
      salt,
      expected.length,
      { N: Number(nStr), r: Number(rStr), p: Number(pStr) },
      (err, key) => (err ? reject(err) : resolve(key))
    );
  });
  if (derived.length !== expected.length) return false;
  return crypto.timingSafeEqual(derived, expected);
}

const FORBIDDEN_OBJECT_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

export function safeKey(key) {
  const s = String(key ?? '').trim();
  if (!s || FORBIDDEN_OBJECT_KEYS.has(s)) return `field_${crypto.randomBytes(3).toString('hex')}`;
  return s;
}

export function normalizeHeader(h) {
  return String(h ?? '')
    .toLowerCase()
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/[^\w\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

// Secret columns that must NEVER have their values stored anywhere.
const SENSITIVE_SECRET_PATTERNS = [
  /\bcvv\d?\b/i,
  /\bcvc\d?\b/i,
  /\bcsc\b/i,
  /\bsecurity\s*code\b/i,
  /\bcard\s*verification\b/i,
  /\bcard\s*sec(urity)?\b/i,
  /\bpin\b/i,
  /\batm\s*pin\b/i,
  /\bmpin\b/i,
  /\btpin\b/i,
  /\bpin\s*code\b/i, // wait - postal pin code could exist in address columns; exclude "postal"/"zip"/"area" below
  /\bpassword\b/i,
  /\bpasswd\b/i,
  /\bpwd\b/i,
  /\bpasscode\b/i,
  /\bsecret(\s*key|\s*code)?\b/i,
  /\botp\b/i,
  /\bone[\s-]*time[\s-]*pass/i,
  /\bauth\s*code\b/i,
  /\bnetbanking\s*pass/i,
  /\bupi\s*pin\b/i,
];

const POSTAL_EXCLUSION = /\b(postal|zip|area|address|location)\s*pin\b/i;

const FULL_CARD_HEADER_PATTERNS = [
  /\b(credit|debit|cc|dc|full)?\s*card\s*(num|number|no\.?|#)\b/i,
  /\bcard\s*pan\b/i,
  /\bprimary\s*account\s*number\b/i,
];

const LAST4_EXCLUSION = /\b(last\s*4|last\s*four|ending\s*(in|with)?|masked|suffix|digits)\b/i;

export function isSensitiveSecretHeader(header) {
  const norm = normalizeHeader(header);
  if (!norm) return false;
  if (POSTAL_EXCLUSION.test(norm)) return false;
  return SENSITIVE_SECRET_PATTERNS.some((re) => re.test(norm));
}

export function isFullCardNumberHeader(header) {
  const norm = normalizeHeader(header);
  if (!norm) return false;
  if (LAST4_EXCLUSION.test(norm)) return false;
  return FULL_CARD_HEADER_PATTERNS.some((re) => re.test(norm));
}

export function luhnCheck(digits) {
  if (!/^\d{13,19}$/.test(digits)) return false;
  if (/^0+$/.test(digits)) return false;
  let sum = 0;
  let alt = false;
  for (let i = digits.length - 1; i >= 0; i -= 1) {
    let n = digits.charCodeAt(i) - 48;
    if (alt) {
      n *= 2;
      if (n > 9) n -= 9;
    }
    sum += n;
    alt = !alt;
  }
  return sum % 10 === 0;
}

// Match standalone 13-19 digit card numbers with optional spaces or hyphens.
const CARD_CANDIDATE_RE = /(?<![A-Za-z0-9.])(?:\d[ -]?){12,18}\d(?![A-Za-z0-9.])/g;

export function maskCardNumbersInText(text) {
  if (typeof text !== 'string' || text.length < 13) {
    return { text, maskedCount: 0, last4: null };
  }
  let maskedCount = 0;
  let lastFound = null;
  const out = text.replace(CARD_CANDIDATE_RE, (match) => {
    const digits = match.replace(/[ -]/g, '');
    if (digits.length >= 13 && digits.length <= 19 && luhnCheck(digits)) {
      maskedCount += 1;
      lastFound = digits.slice(-4);
      return `•••• ${lastFound}`;
    }
    return match;
  });
  return { text: out, maskedCount, last4: lastFound };
}

/**
 * Redacts CVVs, PINs, passwords, OTPs, and full card numbers before any storage or logging.
 */
export function sanitizeCellInput({ value, formula, header }) {
  if (header && isSensitiveSecretHeader(header)) {
    const hadData = (value !== null && value !== undefined && value !== '') || Boolean(formula);
    return {
      value: null,
      formula: null,
      redacted: hadData,
      columnBlocked: true,
      reason: 'sensitive_secret_column',
      message: `Sensitive column "${header}" was blocked; CVVs, PINs, passwords, and OTPs are never stored.`,
    };
  }

  if (header && isFullCardNumberHeader(header)) {
    if (value === null || value === undefined || value === '') {
      return { value: null, formula: null, redacted: false, columnBlocked: false, reason: null, message: null };
    }
    const rawStr = typeof value === 'number' && Number.isFinite(value)
      ? Math.trunc(value).toString()
      : String(value).trim();
    const digitsOnly = rawStr.replace(/[\s-]/g, '');
    if (digitsOnly.length >= 12 && /^\d+$/.test(digitsOnly)) {
      const last4 = digitsOnly.slice(-4);
      return {
        value: `•••• ${last4}`,
        formula: null,
        redacted: true,
        columnBlocked: false,
        reason: 'full_card_number_masked',
        message: `Full card number in "${header}" was masked to last 4 digits.`,
      };
    }
    // Even non-standard strings inside a full card number column get scanned.
    const masked = maskCardNumbersInText(rawStr);
    if (masked.maskedCount > 0) {
      return {
        value: masked.text,
        formula: null,
        redacted: true,
        columnBlocked: false,
        reason: 'full_card_number_masked',
        message: `Full card number in "${header}" was masked to last 4 digits.`,
      };
    }
    return { value, formula, redacted: false, columnBlocked: false, reason: null, message: null };
  }

  // Scan ALL remaining columns (notes, descriptions, custom fields, numeric cells) for full Luhn-valid card numbers.
  if (typeof value === 'string') {
    const res = maskCardNumbersInText(value);
    if (res.maskedCount > 0) {
      return {
        value: res.text,
        formula: null,
        redacted: true,
        columnBlocked: false,
        reason: 'full_card_number_masked',
        message: `Detected card-like digit sequence and masked to last 4 digits.`,
      };
    }
  } else if (typeof value === 'number' && Number.isInteger(value)) {
    const digits = String(Math.abs(value));
    if (digits.length >= 13 && digits.length <= 19 && luhnCheck(digits)) {
      return {
        value: `•••• ${digits.slice(-4)}`,
        formula: null,
        redacted: true,
        columnBlocked: false,
        reason: 'full_card_number_masked',
        message: `Detected card-like numeric sequence and masked to last 4 digits.`,
      };
    }
  }

  // Guard formula text against accidentally embedding literal secrets or full card numbers.
  if (typeof formula === 'string' && formula.length >= 13) {
    const fRes = maskCardNumbersInText(formula);
    if (fRes.maskedCount > 0) {
      return {
        value: typeof value === 'string' ? maskCardNumbersInText(value).text : value,
        formula: null,
        redacted: true,
        columnBlocked: false,
        reason: 'full_card_number_masked',
        message: `Detected card-like sequence inside formula and cleared it.`,
      };
    }
  }

  return { value, formula, redacted: false, columnBlocked: false, reason: null, message: null };
}

export function sha256(input) {
  return crypto.createHash('sha256').update(input).digest('hex');
}

export function validateRecordFormPayload(obj, fieldLabels = {}) {
  const issues = [];
  const sanitized = {};
  for (const [k, v] of Object.entries(obj || {})) {
    const label = fieldLabels[k] || k;
    const res = sanitizeCellInput({ value: v, formula: null, header: label });
    if (res.columnBlocked && v !== null && v !== undefined && v !== '') {
      issues.push({ field: k, message: res.message, blocked: true });
      continue;
    }
    if (res.redacted) {
      issues.push({ field: k, message: res.message, blocked: false });
    }
    sanitized[k] = res.value;
  }
  return { sanitized, issues };
}
