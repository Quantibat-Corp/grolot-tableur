import { decodeTextBytes } from 'ranuts/utils';

/**
 * A CSV file's own conventions, read when it is opened and written back when it is saved.
 *
 * The editor cannot open CSV, so a CSV goes in as an XLSX and comes back out as CSV. Before this, both legs used
 * SheetJS's English defaults: `12,5` in a `;`-separated file was read as one hundred and twenty-five, and the file
 * came back comma-separated, with a BOM it never had and empty columns the editor's range added. The dialect keeps
 * a CSV in meaning the same CSV out: same separator, same decimal mark, same line endings, BOM only if it had one.
 */
export type CsvDialect = {
  delimiter: ',' | ';' | '\t';
  decimal: '.' | ',';
  bom: boolean;
  eol: '\n' | '\r\n';
  finalEol: boolean;
};

/** A cell as the CSV holds it: text, or a number read with the file's decimal mark. */
export type CsvCell = string | number | null;

/** What a CSV written by the editor without a known source looks like (UTF-8 with BOM, comma, dot). */
export const DEFAULT_CSV_DIALECT: CsvDialect = { delimiter: ',', decimal: '.', bom: true, eol: '\n', finalEol: false };

const DELIMITERS = [',', ';', '\t'] as const;

function isUtf8(bytes: Uint8Array): boolean {
  try {
    new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    return true;
  } catch {
    return false;
  }
}

/** RFC 4180 rows: quoted fields may hold the delimiter, quotes (doubled) and line breaks. */
export function parseCsv(text: string, delimiter: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    if (quoted) {
      if (char === '"' && text[i + 1] === '"') {
        field += '"';
        i++;
      } else if (char === '"') quoted = false;
      else field += char;
    } else if (char === '"' && field === '') quoted = true;
    else if (char === delimiter) {
      row.push(field);
      field = '';
    } else if (char === '\n' || char === '\r') {
      if (char === '\r' && text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else field += char;
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

/** The separator used by the first line, counted outside quotes. A tie keeps the comma. */
function detectDelimiter(text: string): CsvDialect['delimiter'] {
  const counts = new Map<string, number>(DELIMITERS.map((d) => [d, 0]));
  let quoted = false;
  for (const char of text) {
    if (char === '"') quoted = !quoted;
    else if (!quoted && (char === '\n' || char === '\r')) break;
    else if (!quoted && counts.has(char)) counts.set(char, counts.get(char)! + 1);
  }
  let best: CsvDialect['delimiter'] = ',';
  for (const delimiter of DELIMITERS) if (counts.get(delimiter)! > counts.get(best)!) best = delimiter;
  return best;
}

const NUMBER = { '.': /^-?\d+(\.\d+)?$/, ',': /^-?\d+(,\d+)?$/ } as const;
// Codes are text: a leading zero (postcode, account) or more digits than a double holds exactly (SIRET is 14, a
// bank account more).
const CODE = /^-?0\d|\d{16,}/;

function asCell(value: string, decimal: CsvDialect['decimal']): CsvCell {
  if (value === '') return null;
  if (!NUMBER[decimal].test(value) || CODE.test(value)) return value;
  return Number(decimal === ',' ? value.replace(',', '.') : value);
}

/** A CSV file read as cells, with the dialect to write it back in. */
export function readCsv(bytes: Uint8Array): { cells: CsvCell[][]; dialect: CsvDialect } {
  const bom = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;
  const text = decodeTextBytes(bytes).replace(/^﻿/, '');
  const delimiter = detectDelimiter(text);
  const rows = parseCsv(text, delimiter);
  // A comma-separated file can only use the dot; otherwise the comma is the decimal mark if any field reads as one.
  const decimal = delimiter !== ',' && rows.some((row) => row.some((v) => /^-?\d+,\d+$/.test(v))) ? ',' : '.';
  const dialect: CsvDialect = {
    delimiter,
    decimal,
    // A legacy code page (GBK, latin1) is written back as UTF-8, marked so spreadsheet programs read it as such.
    bom: bom || !isUtf8(bytes),
    eol: text.includes('\r\n') ? '\r\n' : '\n',
    finalEol: /[\r\n]$/.test(text),
  };
  return { cells: rows.map((row) => row.map((value) => asCell(value, decimal))), dialect };
}

function formatNumber(value: number, decimal: CsvDialect['decimal']): string {
  // Fifteen significant digits, as a spreadsheet shows them: 0.1 + 0.2 is written 0.3.
  const text = String(Number(value.toPrecision(15)));
  return decimal === ',' ? text.replace('.', ',') : text;
}

function formatField(cell: CsvCell, dialect: CsvDialect): string {
  if (cell === null) return '';
  const text = typeof cell === 'number' ? formatNumber(cell, dialect.decimal) : cell;
  return /["\r\n]/.test(text) || text.includes(dialect.delimiter) ? `"${text.replace(/"/g, '""')}"` : text;
}

/** Cells written in `dialect`, cut to the last row and column that hold a value. */
export function writeCsv(cells: CsvCell[][], dialect: CsvDialect): Uint8Array<ArrayBuffer> {
  const filled = (cell: CsvCell) => cell !== null && cell !== '';
  let height = cells.length;
  while (height && !cells[height - 1].some(filled)) height--;
  let width = 0;
  for (const row of cells.slice(0, height)) {
    for (let col = row.length; col > width; col--) {
      if (filled(row[col - 1])) {
        width = col;
        break;
      }
    }
  }
  const lines = cells
    .slice(0, height)
    .map((row) =>
      Array.from({ length: width }, (_, col) => formatField(row[col] ?? null, dialect)).join(dialect.delimiter),
    );
  const text = lines.join(dialect.eol) + (dialect.finalEol && lines.length ? dialect.eol : '');
  const body = new TextEncoder().encode(text);
  const out = new Uint8Array(body.length + (dialect.bom ? 3 : 0));
  if (dialect.bom) out.set([0xef, 0xbb, 0xbf]);
  out.set(body, dialect.bom ? 3 : 0);
  return out;
}
