/**
 * @license
 * Copyright 2025 Google LLC
 * SPDX-License-Identifier: Apache-2.0
 */

export type FormulaScan =
  | { ok: true }
  | {
      ok: false;
      reason: 'blocked_function' | 'unbalanced_quotes' | 'non_ascii';
      function?: string;
    };

export interface UnsafeFormula {
  row: number;
  col: number;
  scan: Extract<FormulaScan, { ok: false }>;
}

// Sheets parses a string starting with one of these as a formula under
// USER_ENTERED.
const FORMULA_PREFIX = /^[=+\-@]/;
// Leading whitespace and invisible format characters are skipped before
// looking for the prefix, so padding cannot hide a formula.
const LEADING_PADDING = /^[\s\p{Cf}]+/u;
// Quote lookalikes: Sheets may read these as string delimiters, so a literal
// that contains one cannot be trusted to end where this scan thinks it does.
const QUOTE_LOOKALIKE =
  /[\p{Pi}\p{Pf}\u201a\u201b\u201e\u201f\u2033\u2036\u02ba\u02ee\uff02\uff07]/u;
const XL_PREFIX = /^(_xlfn\.|_xlws\.)+/i;
const FETCHING = ['IMPORT', 'IMAGE', 'CONNECTEDSHEETS'];

export function scanFormula(text: string): FormulaScan {
  const body = text.replace(LEADING_PADDING, '');
  if (!FORMULA_PREFIX.test(body)) return { ok: true };

  let code = '';
  let inLiteral = false;
  for (const ch of body) {
    if (ch === '"') {
      inLiteral = !inLiteral;
      continue;
    }
    if (inLiteral) {
      if (QUOTE_LOOKALIKE.test(ch)) return { ok: false, reason: 'non_ascii' };
      continue;
    }
    const cp = ch.codePointAt(0) as number;
    const printable = cp >= 0x20 && cp <= 0x7e;
    if (!printable && !/[\t\n\r]/.test(ch)) {
      return { ok: false, reason: 'non_ascii' };
    }
    code += ch;
  }
  if (inLiteral) return { ok: false, reason: 'unbalanced_quotes' };

  // Whitespace is dropped so "IMPORT XML (" reads as "IMPORTXML(".
  const collapsed = code.replace(/\s+/g, '');
  for (const match of collapsed.matchAll(/([A-Za-z0-9_.]*)\(/g)) {
    const name = match[1].toUpperCase().replace(XL_PREFIX, '');
    if (FETCHING.some((blocked) => name.includes(blocked))) {
      return { ok: false, reason: 'blocked_function', function: name };
    }
  }
  return { ok: true };
}

export function findUnsafeFormula(
  values: ReadonlyArray<ReadonlyArray<unknown>>,
): UnsafeFormula | undefined {
  for (let row = 0; row < values.length; row++) {
    for (let col = 0; col < values[row].length; col++) {
      const cell = values[row][col];
      if (typeof cell !== 'string') continue;
      const scan = scanFormula(cell);
      if (!scan.ok) return { row, col, scan: scan as UnsafeFormula['scan'] };
    }
  }
  return undefined;
}

export function describeUnsafeFormula({ row, col, scan }: UnsafeFormula) {
  const where = `values[${row}][${col}] (row ${row + 1}, column ${col + 1})`;
  const why = {
    blocked_function: `calls ${scan.function}, which fetches from a URL or another spreadsheet and so cannot be written as a formula`,
    unbalanced_quotes:
      'has unbalanced double quotes, so it cannot be checked safely',
    non_ascii:
      'has a non-ASCII character outside a quoted string (or a curly or lookalike quote mark), so it cannot be checked safely',
  }[scan.reason];
  return `Nothing was written: the formula in ${where} ${why}. Remove it or rewrite the formula with plain ASCII and balanced double quotes, then retry; resending it unchanged will be refused again.`;
}
