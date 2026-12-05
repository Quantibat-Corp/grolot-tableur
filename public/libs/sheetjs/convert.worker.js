/* Local-only SheetJS conversion. One request per worker; the owner terminates it.
 *
 * cells-to-xlsx: JSON rows of cells (text, number or null) -> XLSX. The CSV itself is read on the page
 *   (packages/converter/src/csv.ts), with its own separator and decimal mark.
 * xlsx-to-cells: XLSX -> JSON rows of the first sheet's cells: numbers as numbers, dates and the rest as shown.
 * html-to-xlsx: an HTML table saved with a spreadsheet extension -> XLSX.
 */
function sheetCells(sheet) {
  if (!sheet || !sheet['!ref']) return [];
  var range = XLSX.utils.decode_range(sheet['!ref']);
  var rows = [];
  for (var r = 0; r <= range.e.r; r++) {
    var row = [];
    for (var c = 0; c <= range.e.c; c++) {
      var cell = sheet[XLSX.utils.encode_cell({ r: r, c: c })];
      if (!cell || cell.v === undefined || cell.v === null || cell.v === '') row.push(null);
      else if (cell.t === 'n' && !(cell.z && XLSX.SSF.is_date(cell.z))) row.push(cell.v);
      else if (cell.t === 's') row.push(String(cell.v));
      else row.push(cell.w !== undefined ? String(cell.w) : String(cell.v));
    }
    rows.push(row);
  }
  return rows;
}

self.onmessage = function (event) {
  try {
    var request = event.data;
    var binary = !!request && request.operation === 'xlsx-to-cells';
    if (
      !request ||
      !['cells-to-xlsx', 'html-to-xlsx', 'xlsx-to-cells'].includes(request.operation) ||
      (binary ? !(request.data instanceof ArrayBuffer) : typeof request.data !== 'string')
    )
      throw new Error('Invalid spreadsheet conversion request');
    importScripts(new URL('./xlsx.full.min.js', self.location.href).href);
    var output;
    if (binary) {
      var workbook = XLSX.read(new Uint8Array(request.data), { type: 'array', cellNF: true });
      if (!workbook.SheetNames || !workbook.SheetNames.length) throw new Error('no table found');
      output = new TextEncoder().encode(JSON.stringify(sheetCells(workbook.Sheets[workbook.SheetNames[0]]))).buffer;
    } else {
      var book;
      if (request.operation === 'cells-to-xlsx') {
        book = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(JSON.parse(request.data)), 'Sheet1');
      } else {
        book = XLSX.read(request.data, { type: 'string', raw: false });
        if (!book.SheetNames || !book.SheetNames.length) throw new Error('no table found');
      }
      output = XLSX.write(book, { type: 'array', bookType: 'xlsx' });
    }
    self.postMessage({ ok: true, data: output }, [output]);
  } catch (error) {
    self.postMessage({ ok: false, error: error instanceof Error ? error.message : 'Spreadsheet conversion failed' });
  }
};
