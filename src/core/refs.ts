/**
 * A1-reference handling for Excel formulas: parsing, shifting, row remapping,
 * R1C1 normalization and the extraction of ranges, functions and literals.
 * String literals inside formulas are never touched.
 */

import { t as text } from './language.ts';

export interface CellRef {
  sheet?: string;
  /** 0-based column, or -1 for a whole-row reference. */
  col: number;
  /** 0-based row, or -1 for a whole-column reference. */
  row: number;
  colAbs: boolean;
  rowAbs: boolean;
}

export function colToIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export function indexToCol(index: number): string {
  let s = '';
  let n = index + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export const address = (col: number, row: number) => `${indexToCol(col)}${row + 1}`;

export function parseAddress(a1: string): { col: number; row: number } {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(a1);
  if (!m) throw new Error(text(`Invalid cell address ${a1}`, `Geçersiz hücre adresi: ${a1}`));
  const col = colToIndex(m[1]);
  const row = Number(m[2]) - 1;
  if (!Number.isSafeInteger(row) || row < 0 || row >= 1_048_576 || col >= 16_384)
    throw new Error(
      text(
        `Cell address ${a1} is outside Excel's worksheet bounds`,
        `${a1} hücre adresi Excel sayfasının sınırları dışında`,
      ),
    );
  return { col, row };
}

/** One token of a reference expression: a single cell, a range, or a whole row/column range. */
export interface RefToken {
  start: number;
  end: number;
  sheet?: string;
  a: CellRef;
  b?: CellRef;
}

// Sheet and defined names may use any letter (Özet, Résumé, 概要), so \w is not enough here.
const LETTER = '\\p{L}\\p{M}';
const WORD = `${LETTER}\\p{N}_`;
const SHEET = `(?:'(?:[^']|'')+'|[${LETTER}_][${WORD}.]*)!`;
const CELL = '\\$?[A-Za-z]{1,3}\\$?\\d+';
const COLS = '\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}';
const ROWS = '\\$?\\d+:\\$?\\d+';
const REF = new RegExp(`(${SHEET})?(?:(${CELL})(?::(${CELL}))?|(${COLS})|(${ROWS}))`, 'uy');
const EXTERNAL = new RegExp(`^[${LETTER}_][${WORD}.]*![A-Za-z$0-9:]+`, 'u');
const PLAIN_SHEET = new RegExp(`^[${LETTER}_][${WORD}.]*$`, 'u');
const BEFORE = new RegExp(`[${WORD}.$']$`, 'u');
const AFTER = new RegExp(`^[${WORD}(.]`, 'u');
const SPACE_LEFT = new RegExp(`[${WORD}$)\\]']$`, 'u');
const SPACE_RIGHT = new RegExp(`^[${WORD}$('\\[]`, 'u');
const FUNCTION = new RegExp(`([${LETTER}_][${WORD}.]*)\\s*\\(`, 'gu');
const NUMBER = new RegExp(`(?<![${WORD}.$])(\\d+(?:\\.\\d+)?(?:[eE][+\\-]?\\d+)?)(?![${WORD}.])`, 'gu');

function parseCell(text: string, sheet?: string): CellRef {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(text)!;
  return { sheet, colAbs: m[1] === '$', col: colToIndex(m[2]), rowAbs: m[3] === '$', row: Number(m[4]) - 1 };
}

function unquoteSheet(raw?: string): string | undefined {
  if (!raw) return undefined;
  const name = raw.slice(0, -1);
  return name.startsWith("'") ? name.slice(1, -1).replace(/''/g, "'") : name;
}

/** Find reference tokens, skipping string literals and function or name identifiers. */
export function findRefs(formula: string): RefToken[] {
  const tokens: RefToken[] = [];
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '[') {
      // Structured table column labels can look like A1 addresses. Leave them intact.
      let depth = 1;
      while (++i < formula.length && depth) {
        if (formula[i] === '[') depth++;
        if (formula[i] === ']') depth--;
      }
      const external = EXTERNAL.exec(formula.slice(i));
      if (external) i += external[0].length;
      continue;
    }
    if (ch === '"') {
      i++;
      while (i < formula.length && !(formula[i] === '"' && formula[i + 1] !== '"'))
        i += formula[i] === '"' ? 2 : 1;
      i++;
      continue;
    }
    const prev = i > 0 ? formula[i - 1] : '';
    if (BEFORE.test(prev) && ch !== "'") {
      i++;
      continue;
    }
    REF.lastIndex = i;
    const m = REF.exec(formula);
    if (m && m[0]) {
      const end = i + m[0].length;
      const next = formula[end] ?? '';
      // "LOG10(" is a function, "Revenue2026" a name: both end without a reference boundary.
      if (!AFTER.test(next)) {
        const sheet = unquoteSheet(m[1]);
        if (m[2])
          tokens.push({
            start: i,
            end,
            sheet,
            a: parseCell(m[2], sheet),
            b: m[3] ? parseCell(m[3], sheet) : undefined,
          });
        else if (m[4]) {
          const [x, y] = m[4].split(':');
          tokens.push({
            start: i,
            end,
            sheet,
            a: {
              sheet,
              col: colToIndex(x.replace('$', '')),
              row: -1,
              colAbs: x.startsWith('$'),
              rowAbs: false,
            },
            b: {
              sheet,
              col: colToIndex(y.replace('$', '')),
              row: -1,
              colAbs: y.startsWith('$'),
              rowAbs: false,
            },
          });
        } else if (m[5]) {
          const [x, y] = m[5].split(':');
          tokens.push({
            start: i,
            end,
            sheet,
            a: {
              sheet,
              col: -1,
              row: Number(x.replace('$', '')) - 1,
              colAbs: false,
              rowAbs: x.startsWith('$'),
            },
            b: {
              sheet,
              col: -1,
              row: Number(y.replace('$', '')) - 1,
              colAbs: false,
              rowAbs: y.startsWith('$'),
            },
          });
        }
        i = end;
        continue;
      }
    }
    i++;
  }
  return tokens;
}

function cellText(ref: CellRef): string {
  const col = ref.col >= 0 ? `${ref.colAbs ? '$' : ''}${indexToCol(ref.col)}` : '';
  const row = ref.row >= 0 ? `${ref.rowAbs ? '$' : ''}${ref.row + 1}` : '';
  return col + row;
}

function sheetText(sheet?: string): string {
  if (!sheet) return '';
  return PLAIN_SHEET.test(sheet) ? `${sheet}!` : `'${sheet.replace(/'/g, "''")}'!`;
}

/** Rewrite every reference through `map`. */
export function mapRefs(
  formula: string,
  map: (ref: CellRef, token: RefToken, endpoint: 'a' | 'b') => CellRef,
): string {
  const tokens = findRefs(formula);
  let out = '';
  let pos = 0;
  const mappedText = (ref: CellRef, token: RefToken, endpoint: 'a' | 'b') => {
    const mapped = map(ref, token, endpoint);
    if (
      (ref.row >= 0 && (mapped.row < 0 || mapped.row >= 1_048_576)) ||
      (ref.col >= 0 && (mapped.col < 0 || mapped.col >= 16_384))
    )
      return '#REF!';
    return cellText(mapped);
  };
  for (const t of tokens) {
    out += formula.slice(pos, t.start);
    out += sheetText(t.sheet) + mappedText(t.a, t, 'a');
    if (t.b) out += ':' + mappedText(t.b, t, 'b');
    pos = t.end;
  }
  return out + formula.slice(pos);
}

/** Move relative references by (dRow, dCol), as Excel does when copying a formula. */
export function shiftFormula(formula: string, dRow: number, dCol: number): string {
  return mapRefs(formula, (r) => ({
    ...r,
    row: r.row >= 0 && !r.rowAbs ? r.row + dRow : r.row,
    col: r.col >= 0 && !r.colAbs ? r.col + dCol : r.col,
  }));
}

/** Position-independent form: relative references as offsets from the formula's own cell. */
export function toR1C1(formula: string, row: number, col: number): string {
  const tokens = findRefs(formula);
  let out = '';
  let pos = 0;
  const part = (ref: CellRef) => {
    const r = ref.row < 0 ? '' : ref.rowAbs ? `R${ref.row + 1}` : `R[${ref.row - row}]`;
    const c = ref.col < 0 ? '' : ref.colAbs ? `C${ref.col + 1}` : `C[${ref.col - col}]`;
    return r + c;
  };
  for (const t of tokens) {
    out += formula.slice(pos, t.start) + sheetText(t.sheet) + part(t.a) + (t.b ? ':' + part(t.b) : '');
    pos = t.end;
  }
  return normalize(out + formula.slice(pos));
}

/** Canonical text, preserving quoted sheet names and possible intersection operators. */
export function normalize(formula: string): string {
  let out = '';
  let inString = false;
  let inSheet = false;
  let space = false;
  for (const ch of formula.replace(/^=/, '').trim()) {
    if (!inString && !inSheet && /\s/.test(ch)) {
      space = true;
      continue;
    }
    if (space && SPACE_LEFT.test(out) && SPACE_RIGHT.test(ch)) out += ' ';
    space = false;
    if (ch === '"' && !inSheet) inString = !inString;
    if (ch === "'" && !inString) inSheet = !inSheet;
    out += inString || ch === '"' ? ch : ch.toUpperCase();
  }
  return out;
}

/** Function names used in a formula, upper-case, with repeats. */
export function functions(formula: string): string[] {
  return [...stripStrings(formula).matchAll(FUNCTION)].map((m) => m[1].toUpperCase());
}

/** Numeric literals outside references and strings. */
export function literals(formula: string): number[] {
  const masked = maskRefs(stripStrings(formula));
  return [...masked.matchAll(NUMBER)].map((m) => Number(m[1]));
}

function stripStrings(formula: string): string {
  return formula.replace(/"(?:[^"]|"")*"/g, (s) => ' '.repeat(s.length));
}

function maskRefs(formula: string): string {
  let out = formula;
  for (const t of findRefs(formula).reverse())
    out = out.slice(0, t.start) + ' '.repeat(t.end - t.start) + out.slice(t.end);
  return out;
}

export interface Range {
  sheet?: string;
  r0: number;
  c0: number;
  r1: number;
  c1: number;
}

/** Ranges (and single cells as 1×1 ranges) in the formula, in order of appearance. */
export function ranges(formula: string): Range[] {
  return findRefs(formula).map((t) => {
    const b = t.b ?? t.a;
    return {
      sheet: t.sheet,
      r0: Math.min(t.a.row, b.row),
      c0: Math.min(t.a.col, b.col),
      r1: Math.max(t.a.row, b.row),
      c1: Math.max(t.a.col, b.col),
    };
  });
}

export const rangeText = (r: Range) =>
  `${sheetText(r.sheet)}${r.c0 >= 0 ? indexToCol(r.c0) : ''}${r.r0 >= 0 ? r.r0 + 1 : ''}${
    r.r1 !== r.r0 || r.c1 !== r.c0 ? `:${r.c1 >= 0 ? indexToCol(r.c1) : ''}${r.r1 >= 0 ? r.r1 + 1 : ''}` : ''
  }`;

export const cellsIn = (r: Range) => (r.r1 - r.r0 + 1) * (r.c1 - r.c0 + 1);
