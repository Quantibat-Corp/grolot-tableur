import { t } from '@ranuts/shared/i18n';
import {
  X2TConverter,
  canonicalizeOleStreamNames,
  isHtmlDocument,
  preprocessDocx,
  repairLegacyWordFib,
  repairPptSlidePersistIds,
  sanitizeEmbeddedPngs,
} from '@ranuts/converter';
import { createEditorInstance, loadEditorApi } from './onlyoffice-editor';
import { rememberCsvDialect } from './csv-dialects';
import { getDocumentExtension, getDocumentType } from '@ranuts/shared/document-utils';

// Export types
export type {
  ConversionResult,
  BinConversionResult,
  EmscriptenModule,
  DocumentType,
} from '@ranuts/shared/document-types';

// Export constants
export { oAscFileType, c_oAscFileType2 } from './file-types';

// Export utilities
export { getDocumentType, getBasePath, BASE_PATH, DOCUMENT_TYPE_MAP } from '@ranuts/shared/document-utils';

// SheetJS-only converter used for the CSV open path below; the page never
// loads the x2t WASM itself -- all document conversion happens inside the
// editor iframe via its bundled x2t_helper.
const x2tConverter = new X2TConverter();

// Export editor functions
export { createEditorInstance, loadEditorApi };

/**
 * The bytes x2t is given for an .xls/.xlsx file, and the type to read them as.
 * Shared by the open path and the Grolot sheet import, so both read the same
 * files the same way.
 */
export async function prepareSpreadsheetBytes(
  raw: Uint8Array,
  fileName: string,
  fileType: string,
  signal?: AbortSignal,
): Promise<{ data: Uint8Array; fileType: string }> {
  const lowerType = fileType.toLowerCase();
  // Web-system "Excel" exports are often an HTML <table> under a
  // spreadsheet extension. The vendor x2t.wasm aborts on those (its
  // HTML importer is stubbed out), so parse the table with SheetJS
  // and open the resulting real XLSX; saves come back as .xlsx.
  if ((lowerType === 'xls' || lowerType === 'xlsx') && isHtmlDocument(raw)) {
    const xlsxFile = await x2tConverter.convertHtmlTableToXlsx(raw, fileName, signal);
    return { data: new Uint8Array(await xlsxFile.arrayBuffer()), fileType: 'xlsx' };
  }
  // Legacy .xls is an OLE compound file; x2t looks up Workbook/Book
  // by exact case (POI fixtures sometimes store the wrong case).
  if (lowerType === 'xls') return { data: canonicalizeOleStreamNames(raw), fileType: lowerType };
  return { data: raw, fileType: lowerType };
}

// Merged file operation method
export async function handleDocumentOperation(options: {
  isNew: boolean;
  fileName: string;
  file?: File;
  readonly?: boolean;
  isCurrent?: () => boolean;
  signal?: AbortSignal;
}): Promise<void> {
  try {
    options.signal?.throwIfAborted();
    // The DocsAPI loader is no longer a render-blocking <script> in
    // index.html (it cost ~0.5 s of homepage LCP for visitors who never open
    // a document); every open path funnels through here, so load it on
    // demand. Idempotent once window.DocsAPI exists.
    await loadEditorApi();
    if (options.isCurrent && !options.isCurrent()) throw new DOMException('Document open superseded', 'AbortError');
    const { isNew, fileName, file, readonly = false } = options;
    const fileType = fileName.split('.').pop() || getDocumentExtension(file?.type || '');
    const _docType = getDocumentType(fileType);
    // The type the editor is asked to open as; differs from the file's own
    // extension only for the CSV case below.
    let openFileType = fileType;

    // New documents pass no binData: the SDK creates a blank one when
    // document.url is undefined (no empty-template blob needed).
    let binData: ArrayBuffer | undefined;

    if (!isNew) {
      // The editor opens documents through its own internal converter (the
      // page hands it a blob URL, see createPersonalEditorInstance).
      if (!file) throw new Error(t('invalidFileObject'));
      const lowerType = fileType.toLowerCase();
      if (lowerType === 'xls' || lowerType === 'xlsx') {
        const prepared = await prepareSpreadsheetBytes(
          new Uint8Array(await file.arrayBuffer()),
          fileName,
          lowerType,
          options.signal,
        );
        binData = prepared.data.buffer as ArrayBuffer;
        openFileType = prepared.fileType;
      } else if (lowerType === 'doc' || lowerType === 'ppt') {
        // Same OLE directory-name case fold as .xls: WordDocument / 1Table /
        // PowerPoint Document must match exactly or x2t returns -82. Word 95
        // East-Asian fixtures may need FibBase.wIdent repaired; some PPT
        // fixtures store absurd SlidePersistAtom persistIdRef values; strip
        // broken PNG cHRM/iCCP so Chromium libpng stays quiet (L0).
        let raw = canonicalizeOleStreamNames(new Uint8Array(await file.arrayBuffer()));
        if (lowerType === 'doc') raw = repairLegacyWordFib(raw);
        if (lowerType === 'ppt') raw = repairPptSlidePersistIds(raw);
        binData = sanitizeEmbeddedPngs(raw).buffer as ArrayBuffer;
      } else if (lowerType === 'docx') {
        // Phonetic guides (<w:ruby>) are dropped whole by the vendor importer,
        // base word included; unwrap them to their base text first. Pathological
        // nested tables (POI deep-table-cell) are capped so Chromium layout
        // does not take down the tab (see packages/converter docx-zip.ts).
        binData = (await preprocessDocx(new Uint8Array(await file.arrayBuffer()))).buffer as ArrayBuffer;
      } else if (lowerType === 'csv') {
        // The vendor editor's internal x2t cannot ingest raw CSV (its import
        // needs delimiter/encoding parameters the bundled helper never
        // passes; opening one fails with a generic error dialog). Convert to
        // XLSX with SheetJS and open that instead; saves are converted back
        // to CSV in handleFileStreamMessage so the user still gets a .csv
        // out (GitHub #13/#33).
        // Its separator, decimal mark and encoding are kept to write it back the same way.
        const csvData = new Uint8Array(await file.arrayBuffer());
        const { file: xlsxFile, dialect } = await x2tConverter.openCsvAsXlsx(csvData, fileName, options.signal);
        rememberCsvDialect(fileName, dialect);
        binData = await xlsxFile.arrayBuffer();
        openFileType = 'xlsx';
      } else {
        binData = await file.arrayBuffer();
      }
    }

    if (options.isCurrent && !options.isCurrent()) throw new DOMException('Document open superseded', 'AbortError');

    // Create editor instance (returns a Promise, uses queue internally)
    await createEditorInstance({
      fileName,
      fileType: openFileType,
      binData,
      readonly,
      isCurrent: options.isCurrent,
    });
  } catch (error: any) {
    if (error?.name === 'AbortError') throw error;
    console.error(`${t('documentOperationFailed')}`, error);
    alert(`${t('documentOperationFailed')}${error.message}`);
    throw error;
  }
}
