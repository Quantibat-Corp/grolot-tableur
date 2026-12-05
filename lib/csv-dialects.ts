import type { CsvDialect } from '@ranuts/converter';

/**
 * The dialect of each CSV opened on this page, by file name: read when the CSV is turned into an XLSX for the
 * editor (lib/converter.ts), applied when the editor's XLSX is turned back into that CSV (lib/onlyoffice/save-stream.ts).
 */
const dialects = new Map<string, CsvDialect>();

export function rememberCsvDialect(fileName: string, dialect: CsvDialect): void {
  dialects.set(fileName.toLowerCase(), dialect);
}

export function csvDialectOf(fileName: string | undefined): CsvDialect | undefined {
  return fileName ? dialects.get(fileName.toLowerCase()) : undefined;
}
