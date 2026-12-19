import { makeStoredZip } from './ooxml';

/**
 * Fichiers du poste pour l'import de feuilles, construits ici (aucun fichier binaire dans le dépôt) :
 * un xlsx de deux feuilles (titre fusionné et en gras, ligne haute, colonne large, formules dont une vers l'autre
 * feuille) et un ods d'une feuille (titre fusionné, colonne large, formule).
 */

const TETE = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const texte = (ref: string, v: string, s = 0) =>
  `<c r="${ref}" t="inlineStr"${s ? ` s="${s}"` : ''}><is><t>${v.replace(/&/g, '&amp;')}</t></is></c>`;
const nombre = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`;
const formule = (ref: string, f: string, v: number) =>
  `<c r="${ref}"><f>${f.replace(/&/g, '&amp;')}</f><v>${v}</v></c>`;

export const NOMS_XLSX = ['Métré', 'Récap'];

export function xlsxImport(): Uint8Array {
  const metre =
    TETE +
    `<worksheet xmlns="${MAIN}" xmlns:r="${REL}">` +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    '<cols><col min="1" max="1" width="30" customWidth="1"/></cols>' +
    '<sheetData>' +
    `<row r="1" ht="30" customHeight="1">${texte('A1', 'Métré des peintures', 1)}</row>` +
    `<row r="2">${texte('A2', 'Désignation')}${texte('B2', 'Quantité')}${texte('C2', 'PU')}${texte('D2', 'Total')}${formule('E2', 'Récap!A2', 5)}</row>` +
    `<row r="3">${texte('A3', 'Murs')}${nombre('B3', 12.5)}${nombre('C3', 8)}${formule('D3', 'B3*C3', 100)}</row>` +
    `<row r="4">${texte('A4', 'Plafonds')}${nombre('B4', 20)}${nombre('C4', 10)}${formule('D4', 'B4*C4', 200)}</row>` +
    `<row r="5">${texte('A5', 'Total')}${formule('D5', 'SUM(D3:D4)', 300)}</row>` +
    '</sheetData>' +
    '<mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells>' +
    '</worksheet>';
  const recap =
    TETE +
    `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>` +
    `<row r="1">${texte('A1', 'Total du métré')}${formule('B1', "'Métré'!D5", 300)}</row>` +
    `<row r="2">${nombre('A2', 5)}${formule('B2', '"Métré!D5"&\'Métré\'!A3', 0)}</row>` +
    '</sheetData></worksheet>';
  const styles =
    TETE +
    `<styleSheet xmlns="${MAIN}">` +
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
    '</styleSheet>';
  const type = (chemin: string, contenu: string) => `<Override PartName="${chemin}" ContentType="${contenu}"/>`;
  const FEUILLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
  return makeStoredZip([
    {
      name: '[Content_Types].xml',
      data:
        TETE +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        type('/xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml') +
        type('/xl/styles.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml') +
        type('/xl/worksheets/sheet1.xml', FEUILLE) +
        type('/xl/worksheets/sheet2.xml', FEUILLE) +
        '</Types>',
    },
    {
      name: '_rels/.rels',
      data:
        TETE +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    },
    {
      name: 'xl/workbook.xml',
      data:
        TETE +
        `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>` +
        `<sheet name="${NOMS_XLSX[0]}" sheetId="1" r:id="rId1"/><sheet name="${NOMS_XLSX[1]}" sheetId="2" r:id="rId2"/>` +
        '</sheets></workbook>',
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      data:
        TETE +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>` +
        `<Relationship Id="rId2" Type="${REL}/worksheet" Target="worksheets/sheet2.xml"/>` +
        `<Relationship Id="rId3" Type="${REL}/styles" Target="styles.xml"/>` +
        '</Relationships>',
    },
    { name: 'xl/styles.xml', data: styles },
    { name: 'xl/worksheets/sheet1.xml', data: metre },
    { name: 'xl/worksheets/sheet2.xml', data: recap },
  ]);
}

export const NOM_ODS = 'Relevé ODS';

export function odsImport(): Uint8Array {
  const NS =
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ' +
    'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
    'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" ' +
    'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ' +
    'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"';
  const cellule = (v: number) =>
    `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
  const contenu =
    '<?xml version="1.0" encoding="UTF-8"?>' +
    `<office:document-content ${NS} office:version="1.2">` +
    '<office:automatic-styles>' +
    '<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="6cm"/></style:style>' +
    '<style:style style:name="co2" style:family="table-column"><style:table-column-properties style:column-width="2.258cm"/></style:style>' +
    '</office:automatic-styles>' +
    `<office:body><office:spreadsheet><table:table table:name="${NOM_ODS}">` +
    '<table:table-column table:style-name="co1"/><table:table-column table:style-name="co2" table:number-columns-repeated="2"/>' +
    '<table:table-row>' +
    '<table:table-cell office:value-type="string" table:number-columns-spanned="2"><text:p>Relevé des sols</text:p></table:table-cell>' +
    '<table:covered-table-cell/><table:table-cell/>' +
    '</table:table-row>' +
    `<table:table-row>${cellule(3)}${cellule(4)}` +
    '<table:table-cell table:formula="of:=[.A2]*[.B2]" office:value-type="float" office:value="12"><text:p>12</text:p></table:table-cell>' +
    '</table:table-row>' +
    '</table:table></office:spreadsheet></office:body></office:document-content>';
  return makeStoredZip([
    { name: 'mimetype', data: 'application/vnd.oasis.opendocument.spreadsheet' },
    {
      name: 'META-INF/manifest.xml',
      data:
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">' +
        '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>' +
        '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>' +
        '</manifest:manifest>',
    },
    { name: 'content.xml', data: contenu },
  ]);
}
