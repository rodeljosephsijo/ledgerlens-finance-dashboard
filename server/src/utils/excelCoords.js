export function colIndexToLetter(index) {
  let col = index;
  let letter = '';
  while (col >= 0) {
    letter = String.fromCharCode((col % 26) + 65) + letter;
    col = Math.floor(col / 26) - 1;
  }
  return letter;
}

export function colLetterToIndex(letter) {
  const clean = String(letter).replace(/\$/g, '').toUpperCase();
  let result = 0;
  for (let i = 0; i < clean.length; i += 1) {
    result = result * 26 + (clean.charCodeAt(i) - 64);
  }
  return result - 1;
}

export function coordsToCellRef(row, col) {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function cellRefToCoords(ref) {
  const m = /^(\$?)([A-Z]{1,3})(\$?)(\d+)$/i.exec(String(ref).trim());
  if (!m) return null;
  return {
    absCol: m[1] === '$',
    col: colLetterToIndex(m[2]),
    absRow: m[3] === '$',
    row: Number(m[4]) - 1,
  };
}

export function parseRange(rangeStr) {
  if (!rangeStr) return null;
  const parts = String(rangeStr).split(':');
  const s = cellRefToCoords(parts[0]);
  if (!s) return null;
  const e = parts[1] ? cellRefToCoords(parts[1]) : { ...s };
  if (!e) return null;
  return {
    s: { r: Math.min(s.row, e.row), c: Math.min(s.col, e.col) },
    e: { r: Math.max(s.row, e.row), c: Math.max(s.col, e.col) },
  };
}

export function quoteSheetName(name) {
  const str = String(name ?? '');
  if (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(str)) {
    return str;
  }
  return `'${str.replace(/'/g, "''")}'`;
}

export function unquoteSheetName(raw) {
  const s = String(raw ?? '').trim();
  if (s.startsWith("'") && s.endsWith("'")) {
    return s.slice(1, -1).replace(/''/g, "'");
  }
  return s;
}

/**
 * Strip double-quoted string literals from an Excel formula while preserving length/offsets.
 */
function stripStringLiterals(formula) {
  let out = '';
  let inString = false;
  for (let i = 0; i < formula.length; i += 1) {
    const ch = formula[i];
    if (ch === '"') {
      if (inString && formula[i + 1] === '"') {
        out += '  ';
        i += 1;
        continue;
      }
      inString = !inString;
      out += ' ';
    } else {
      out += inString ? ' ' : ch;
    }
  }
  return out;
}

export const EXCEL_ERRORS = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#ERROR!',
  '#CYCLE!',
]);

export function isErrorString(val) {
  if (typeof val !== 'string') return false;
  const trimmed = val.trim();
  return EXCEL_ERRORS.has(trimmed.toUpperCase()) || /^Err:\d+$/i.test(trimmed);
}

/**
 * Parse a formula into function names, external workbook refs, cross-sheet refs, and error tokens.
 */
export function analyzeFormula(rawFormula) {
  const formula = String(rawFormula ?? '').replace(/^=/, '').trim();
  if (!formula) {
    return { functions: [], externalRefs: [], sheetRefs: [], localRefs: [], errorLiterals: [] };
  }

  const scrubbed = stripStringLiterals(formula);
  const functions = new Set();
  const externalRefs = [];
  const sheetRefs = [];
  const localRefs = [];
  const errorLiterals = new Set();

  // Extract Excel error literals inside formula body.
  const errRe = /#[A-Z0-9_\/]+[\!\?]?/gi;
  let m;
  while ((m = errRe.exec(scrubbed)) !== null) {
    if (EXCEL_ERRORS.has(m[0].toUpperCase())) {
      errorLiterals.add(m[0].toUpperCase());
    }
  }

  // Extract function calls (skip _xlfn. prefix for matching, also report base name).
  const fnRe = /(?<![A-Za-z0-9_!])((?:_xlfn\.)?[A-Z][A-Z0-9_.]{0,40})\s*\(/gi;
  while ((m = fnRe.exec(scrubbed)) !== null) {
    const fn = m[1].toUpperCase().replace(/^_XLFN\./, '');
    functions.add(fn);
  }

  // Track consumed spans so external refs aren't double-counted as cross-sheet refs.
  const consumed = [];
  const markConsumed = (start, end) => consumed.push([start, end]);
  const isConsumed = (idx) => consumed.some(([s, e]) => idx >= s && idx < e);

  // 1) Quoted external workbook refs: '[path/Book.xlsx]Sheet Name'!$A$1:$B$5 or '[1]Sheet 1'!A1
  const extQuotedRe = /'((?:[^']|'')*\[([^\]]+)\]((?:[^']|'')*))'!\s*(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)/gi;
  while ((m = extQuotedRe.exec(scrubbed)) !== null) {
    markConsumed(m.index, m.index + m[0].length);
    const fullInside = m[1].replace(/''/g, "'");
    const fileToken = m[2].trim();
    const sheetName = m[3].replace(/''/g, "'").trim();
    externalRefs.push({
      raw: m[0],
      fileToken,
      sheetName,
      target: m[4],
      prefix: fullInside.slice(0, fullInside.indexOf('[')),
    });
  }

  // 2) Unquoted external workbook refs: [Book.xlsx]Sheet1!A1 or [1]Sheet1!$A$1:$B$5
  const extUnquotedRe = /\[([^\]]+)\]([A-Za-z0-9_ .]+)!\s*(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)/gi;
  while ((m = extUnquotedRe.exec(scrubbed)) !== null) {
    if (isConsumed(m.index)) continue;
    markConsumed(m.index, m.index + m[0].length);
    externalRefs.push({
      raw: m[0],
      fileToken: m[1].trim(),
      sheetName: m[2].trim(),
      target: m[3],
      prefix: '',
    });
  }

  // 3) Same-workbook quoted cross-sheet refs: 'Card Bills'!$G$2:$G$5
  const sheetQuotedRe = /'((?:[^']|'')+)'!\s*(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)/gi;
  while ((m = sheetQuotedRe.exec(scrubbed)) !== null) {
    if (isConsumed(m.index)) continue;
    markConsumed(m.index, m.index + m[0].length);
    sheetRefs.push({
      raw: m[0],
      sheetName: m[1].replace(/''/g, "'"),
      target: m[2],
    });
  }

  // 4) Same-workbook unquoted cross-sheet refs: Transactions!$E$2:$E$11
  const sheetUnquotedRe = /(?<![A-Za-z0-9_'])([A-Za-z_][A-Za-z0-9_.]*)!\s*(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)/gi;
  while ((m = sheetUnquotedRe.exec(scrubbed)) !== null) {
    if (isConsumed(m.index)) continue;
    markConsumed(m.index, m.index + m[0].length);
    sheetRefs.push({
      raw: m[0],
      sheetName: m[1],
      target: m[2],
    });
  }

  // 5) Same-sheet refs
  const localRe = /(?<![A-Za-z0-9_!$])(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![A-Za-z0-9_(])/gi;
  while ((m = localRe.exec(scrubbed)) !== null) {
    if (isConsumed(m.index)) continue;
    localRefs.push(m[1]);
  }

  return {
    functions: Array.from(functions),
    externalRefs,
    sheetRefs,
    localRefs,
    errorLiterals: Array.from(errorLiterals),
  };
}

/**
 * Rewrite cross-sheet / external sheet references in a formula using a mapper callback.
 * Preserves string literals untouched.
 */
export function rewriteFormulaReferences(rawFormula, { resolveExternal, resolveSheet }) {
  const hasEq = String(rawFormula).startsWith('=');
  const formula = hasEq ? String(rawFormula).slice(1) : String(rawFormula);

  // Split around string literals so we never mutate quoted text.
  const segments = [];
  let buf = '';
  let inStr = false;
  for (let i = 0; i < formula.length; i += 1) {
    const ch = formula[i];
    if (ch === '"') {
      if (inStr && formula[i + 1] === '"') {
        buf += '""';
        i += 1;
        continue;
      }
      if (!inStr) {
        if (buf) segments.push({ type: 'code', text: buf });
        buf = '"';
        inStr = true;
      } else {
        buf += '"';
        segments.push({ type: 'str', text: buf });
        buf = '';
        inStr = false;
      }
    } else {
      buf += ch;
    }
  }
  if (buf) segments.push({ type: inStr ? 'str' : 'code', text: buf });

  const extQuotedRe = /'((?:[^']|'')*\[([^\]]+)\]((?:[^']|'')*))'!/gi;
  const extUnquotedRe = /\[([^\]]+)\]([A-Za-z0-9_ .]+)!/gi;
  const sheetQuotedRe = /'((?:[^']|'')+)'!/gi;
  const sheetUnquotedRe = /(?<![A-Za-z0-9_'])([A-Za-z_][A-Za-z0-9_.]*)!/gi;

  const rewritten = segments
    .map((seg) => {
      if (seg.type === 'str') return seg.text;
      let text = seg.text;

      // Track replacements via placeholders to prevent double-rewriting.
      const tokens = [];
      const put = (val) => {
        const key = `\u0000${tokens.length}\u0000`;
        tokens.push(val);
        return key;
      };

      if (resolveExternal) {
        text = text.replace(extQuotedRe, (full, _inside, fileToken, sheetNameRaw) => {
          const sheetName = sheetNameRaw.replace(/''/g, "'").trim();
          const next = resolveExternal(fileToken.trim(), sheetName);
          return put(next ? `${quoteSheetName(next)}!` : full);
        });
        text = text.replace(extUnquotedRe, (full, fileToken, sheetName) => {
          const next = resolveExternal(fileToken.trim(), sheetName.trim());
          return put(next ? `${quoteSheetName(next)}!` : full);
        });
      }

      if (resolveSheet) {
        text = text.replace(sheetQuotedRe, (full, sheetNameRaw) => {
          const sheetName = sheetNameRaw.replace(/''/g, "'");
          const next = resolveSheet(sheetName);
          return put(next ? `${quoteSheetName(next)}!` : full);
        });
        text = text.replace(sheetUnquotedRe, (full, sheetName) => {
          const next = resolveSheet(sheetName);
          return put(next ? `${quoteSheetName(next)}!` : full);
        });
      }

      return text.replace(/\u0000(\d+)\u0000/g, (_m, idx) => tokens[Number(idx)]);
    })
    .join('');

  return hasEq ? `=${rewritten}` : rewritten;
}

/**
 * Normalize Excel-compatible formula syntax for HyperFormula evaluation
 * without mutating string literals or the original formula stored for export.
 * - Converts bare `TRUE` / `FALSE` tokens to `TRUE()` / `FALSE()` (HF treats bare tokens as named expressions).
 * - Strips `_xlfn.` prefixes on functions Excel adds for backwards compatibility.
 */
export function normalizeFormulaForHyperFormula(rawFormula) {
  const hasEq = String(rawFormula).startsWith('=');
  const formula = hasEq ? String(rawFormula).slice(1) : String(rawFormula);

  let out = '';
  let inStr = false;
  let buf = '';

  const flushCode = (code) => {
    return code
      .replace(/_xlfn\./gi, '')
      .replace(/(?<![A-Za-z0-9_.'!])(TRUE|FALSE)(?![A-Za-z0-9_.(])/gi, (_m, kw) => `${kw.toUpperCase()}()`);
  };

  for (let i = 0; i < formula.length; i += 1) {
    const ch = formula[i];
    if (ch === '"') {
      if (inStr && formula[i + 1] === '"') {
        buf += '""';
        i += 1;
        continue;
      }
      if (!inStr) {
        if (buf) out += flushCode(buf);
        buf = '"';
        inStr = true;
      } else {
        buf += '"';
        out += buf;
        buf = '';
        inStr = false;
      }
    } else {
      buf += ch;
    }
  }
  if (buf) {
    out += inStr ? buf : flushCode(buf);
  }
  return hasEq ? `=${out}` : out;
}

/**
 * Expand range end rows in formulas targeting a sheet when a new row is appended to its table.
 * Example: SUMIFS(Transactions!$E$2:$E$11, ...) -> SUMIFS(Transactions!$E$2:$E$12, ...)
 */
export function expandRangeEndRowInFormula(rawFormula, { isTargetSheet, isLocalTarget, oldEndRow1, newEndRow1 }) {
  const hasEq = String(rawFormula).startsWith('=');
  const body = hasEq ? String(rawFormula).slice(1) : String(rawFormula);

  const rangeRe = /(?:((?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!))?(\$?[A-Z]{1,3})(\$?)(\d+):(\$?[A-Z]{1,3})(\$?)(\d+)/g;
  let changed = false;

  const updated = body.replace(rangeRe, (full, prefix, c1, abs1, r1Str, c2, abs2, r2Str) => {
    const r2 = Number(r2Str);
    if (r2 !== oldEndRow1) return full;

    if (prefix) {
      const sheetName = unquoteSheetName(prefix.slice(0, -1));
      if (!isTargetSheet || !isTargetSheet(sheetName)) return full;
    } else if (!isLocalTarget) {
      return full;
    }

    changed = true;
    return `${prefix || ''}${c1}${abs1}${r1Str}:${c2}${abs2}${newEndRow1}`;
  });

  return { formula: hasEq ? `=${updated}` : updated, changed };
}
