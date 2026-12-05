import { describe, expect, it } from 'vitest';
import { DEFAULT_CSV_DIALECT, parseCsv, readCsv, writeCsv } from '@ranuts/converter';

/**
 * A CSV goes into the editor as an XLSX and comes back out as CSV. Whatever the editor did in between, the file it
 * returns has to be written the way it came in: same separator, same decimal mark, same line endings, a BOM only if
 * it had one, no columns or rows the editor's range added.
 */
const bytes = (text: string) => new TextEncoder().encode(text);
const text = (data: Uint8Array) => new TextDecoder().decode(data);

describe('readCsv', () => {
  it('reads a French CSV: semicolons, decimal comma, no BOM, CRLF', () => {
    const { cells, dialect } = readCsv(bytes('Désignation;Prix\r\nPeinture;12,5\r\nEnduit;8\r\n'));
    expect(cells).toEqual([
      ['Désignation', 'Prix'],
      ['Peinture', 12.5],
      ['Enduit', 8],
    ]);
    expect(dialect).toEqual({ delimiter: ';', decimal: ',', bom: false, eol: '\r\n', finalEol: true });
  });

  it('keeps the dot for a comma-separated file and reads its numbers', () => {
    const { cells, dialect } = readCsv(bytes('﻿name,value\nx,1.25'));
    expect(cells).toEqual([
      ['name', 'value'],
      ['x', 1.25],
    ]);
    expect(dialect).toMatchObject({ delimiter: ',', decimal: '.', bom: true, finalEol: false });
  });

  it('keeps codes as text: leading zeros, SIRET-length digits, dates', () => {
    const { cells } = readCsv(bytes('cp;siret;date;compte\n01000;12345678901234;05/12/2026;0012345678901234567'));
    expect(cells[1]).toEqual(['01000', 12345678901234, '05/12/2026', '0012345678901234567']);
  });

  it('reads a tab-separated file', () => {
    expect(readCsv(bytes('a\tb\n1,5\t2')).dialect).toMatchObject({ delimiter: '\t', decimal: ',' });
  });

  it('marks a legacy code page to be written back as UTF-8 with a BOM', () => {
    // "café;1" in latin1
    const { cells, dialect } = readCsv(new Uint8Array([0x63, 0x61, 0x66, 0xe9, 0x3b, 0x31]));
    expect(cells).toEqual([['café', 1]]);
    expect(dialect.bom).toBe(true);
  });
});

describe('parseCsv', () => {
  it('honours quotes holding the separator, doubled quotes and line breaks', () => {
    expect(parseCsv('"a;b";"il dit ""oui""";"deux\nlignes"\nc;d;e', ';')).toEqual([
      ['a;b', 'il dit "oui"', 'deux\nlignes'],
      ['c', 'd', 'e'],
    ]);
  });
});

describe('writeCsv', () => {
  it('writes a French CSV back exactly as it was read', () => {
    const source = 'Désignation;Prix\r\nPeinture;12,5\r\nEnduit;8\r\n';
    const { cells, dialect } = readCsv(bytes(source));
    expect(text(writeCsv(cells, dialect))).toBe(source);
  });

  it('drops the empty columns and rows the editor range adds, keeping empty cells inside the data', () => {
    const dialect = { ...DEFAULT_CSV_DIALECT, bom: false };
    const cells = [
      ['a', null, 'c', null, null],
      [null, null, null, null, null],
      ['d', 'e', null, null, null],
      [null, null, null, null, null],
    ];
    expect(text(writeCsv(cells, dialect))).toBe('a,,c\n,,\nd,e,');
  });

  it('writes numbers the way a spreadsheet shows them, with the file\'s decimal mark', () => {
    const dialect = { ...DEFAULT_CSV_DIALECT, delimiter: ';' as const, decimal: ',' as const, bom: false };
    expect(text(writeCsv([['total', 0.1 + 0.2, 1250]], dialect))).toBe('total;0,3;1250');
  });

  it('quotes a field holding the separator, a quote or a line break', () => {
    const dialect = { ...DEFAULT_CSV_DIALECT, delimiter: ';' as const, bom: false };
    expect(text(writeCsv([['a;b', 'il dit "oui"', 'x\ny', 'a,b']], dialect))).toBe('"a;b";"il dit ""oui""";"x\ny";a,b');
  });

  it('starts with a BOM only when the dialect has one', () => {
    expect(Array.from(writeCsv([['a']], DEFAULT_CSV_DIALECT).slice(0, 3))).toEqual([0xef, 0xbb, 0xbf]);
    expect([...writeCsv([['a']], { ...DEFAULT_CSV_DIALECT, bom: false })]).toEqual([0x61]);
  });
});
