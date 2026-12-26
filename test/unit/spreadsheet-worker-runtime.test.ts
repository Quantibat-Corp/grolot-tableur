import { readFileSync } from 'node:fs';
import { createContext, runInContext } from 'node:vm';
import { expect, it } from 'vitest';

function conversion(operation: string, data: string | ArrayBuffer) {
  let response: { ok: boolean; data: ArrayBuffer; error?: string };
  const context = createContext({
    URL,
    ArrayBuffer,
    Uint8Array,
    TextEncoder,
    TextDecoder,
    self: {
      location: { href: 'https://example.com/document/libs/sheetjs/convert.worker.js' },
      postMessage: (result: typeof response) => {
        response = result;
      },
    },
    importScripts: (url: string) => {
      expect(url).toBe('https://example.com/document/libs/sheetjs/xlsx.full.min.js');
      runInContext(readFileSync('public/libs/sheetjs/xlsx.full.min.js', 'utf8'), context);
    },
  });
  runInContext(readFileSync('public/libs/sheetjs/convert.worker.js', 'utf8'), context);
  context.self.onmessage({ data: { operation, data } });
  return response!;
}
it('builds a workbook from cells and reads the same cells back through the real local SheetJS worker', () => {
  const cells = [
    ['name', 'value'],
    ['中文', 12.5],
    [null, '007'],
  ];
  const xlsx = conversion('cells-to-xlsx', JSON.stringify(cells));
  expect(xlsx.ok).toBe(true);
  expect([...new Uint8Array(xlsx.data).slice(0, 2)]).toEqual([0x50, 0x4b]);
  const back = conversion('xlsx-to-cells', xlsx.data);
  expect(back.ok).toBe(true);
  expect(JSON.parse(new TextDecoder().decode(back.data))).toEqual(cells);
});
it('converts an HTML table into a workbook', () => {
  const xlsx = conversion(
    'html-to-xlsx',
    '<table><tr><td rowspan="2">中文</td><td>12</td></tr><tr><td>13</td></tr></table>',
  );
  expect(xlsx.ok).toBe(true);
  const back = JSON.parse(new TextDecoder().decode(conversion('xlsx-to-cells', xlsx.data).data));
  expect(back[0]).toEqual(['中文', 12]);
});
it('returns a bounded error for malformed operations', () => {
  expect(conversion('invalid', 'x')).toMatchObject({ ok: false, error: 'Invalid spreadsheet conversion request' });
});
