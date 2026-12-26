import { buildDocx, buildXlsx, toBase64 } from './lib/ooxml';
import { expect, test } from './lib/l0';

/**
 * The editors Grolot packages for its desktop application (bin/build-grolot.mjs):
 * a Word document, a workbook and a PDF each open from bytes, save back in their
 * own format, and a Word document and a workbook export to PDF. Run it against
 * the package itself with E2E_BASE_URL pointing at a server for dist-grolot.
 */
const DOCX_B64 = toBase64(buildDocx('Pièce Grolot'));
const XLSX_B64 = toBase64(
  buildXlsx({
    rows: [
      ['Désignation', 'Prix'],
      ['Peinture', 12.5],
    ],
  }),
);

test.describe('Grolot package: Word, workbook and PDF', () => {
  test.describe.configure({ timeout: 240_000 });

  test.beforeEach(async ({ page }) => {
    await page.goto('/embed-demo.html');
    await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  });

  test('each format opens, saves in its own format and prints to PDF', async ({ page }) => {
    const result = await page.evaluate(
      async ({ docxB64, xlsxB64 }) => {
        const decode = (b64: string) => {
          const bin = atob(b64);
          const bytes = new Uint8Array(bin.length);
          for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
          return bytes;
        };
        const fileMagicLength = (file: File) => (file.name.endsWith('.pdf') ? 5 : 4);
        const magic = async (file: File) =>
          new TextDecoder('latin1').decode(new Uint8Array(await file.arrayBuffer()).slice(0, fileMagicLength(file)));
        const roundTrip = async (fileName: string, bytes: Uint8Array) => {
          await post('document:open-buffer', { fileName, buffer: bytes.buffer, readonly: false });
          const own = await post('document:save', {});
          const printed = await post('document:save', { targetExt: 'PDF' });
          return {
            own: own.file.name as string,
            ownMagic: await magic(own.file),
            pdf: await magic(printed.file),
            printed,
          };
        };
        const word = await roundTrip('piece.docx', decode(docxB64));
        const workbook = await roundTrip('piece.xlsx', decode(xlsxB64));
        const pdfBytes = new Uint8Array(await word.printed.file.arrayBuffer());
        await post('document:open-buffer', { fileName: 'piece.pdf', buffer: pdfBytes.buffer, readonly: false });
        const pdf = await post('document:save', {});
        return {
          word: { own: word.own, ownMagic: word.ownMagic, pdf: word.pdf },
          workbook: { own: workbook.own, ownMagic: workbook.ownMagic, pdf: workbook.pdf },
          pdf: { own: pdf.file.name as string, ownMagic: await magic(pdf.file) },
        };
      },
      { docxB64: DOCX_B64, xlsxB64: XLSX_B64 },
    );

    expect(result.word).toEqual({ own: 'piece.docx', ownMagic: 'PK\u0003\u0004', pdf: '%PDF-' });
    expect(result.workbook).toEqual({ own: 'piece.xlsx', ownMagic: 'PK\u0003\u0004', pdf: '%PDF-' });
    expect(result.pdf).toEqual({ own: 'piece.pdf', ownMagic: '%PDF-' });
  });
});
