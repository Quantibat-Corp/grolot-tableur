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
  return empaqueter(
    [
      { nom: NOMS_XLSX[0], xml: metre },
      { nom: NOMS_XLSX[1], xml: recap },
    ],
    { styles },
  );
}

type FeuilleXlsx = { nom: string; xml: string; tableau?: string };

/** Fichier xlsx de ces feuilles ; `noms` : ses noms définis, `styles` : sa feuille de styles. */
function empaqueter(feuilles: FeuilleXlsx[], { styles, noms = '' }: { styles?: string; noms?: string }): Uint8Array {
  const type = (chemin: string, contenu: string) =>
    `<Override PartName="${chemin}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${contenu}+xml"/>`;
  const relations = (liens: string[]) =>
    `${TETE}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${liens.join('')}</Relationships>`;
  const lien = (id: number, genre: string, cible: string) =>
    `<Relationship Id="rId${id}" Type="${REL}/${genre}" Target="${cible}"/>`;
  const tableaux = feuilles.flatMap(({ tableau }, rang) => (tableau ? [{ tableau, rang: rang + 1 }] : []));
  return makeStoredZip([
    {
      name: '[Content_Types].xml',
      data:
        TETE +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        type('/xl/workbook.xml', 'sheet.main') +
        (styles ? type('/xl/styles.xml', 'styles') : '') +
        feuilles.map((_, rang) => type(`/xl/worksheets/sheet${rang + 1}.xml`, 'worksheet')).join('') +
        tableaux.map(({ rang }) => type(`/xl/tables/table${rang}.xml`, 'table')).join('') +
        '</Types>',
    },
    { name: '_rels/.rels', data: relations([lien(1, 'officeDocument', 'xl/workbook.xml')]) },
    {
      name: 'xl/workbook.xml',
      data:
        TETE +
        `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>` +
        feuilles.map(({ nom }, rang) => `<sheet name="${nom}" sheetId="${rang + 1}" r:id="rId${rang + 1}"/>`).join('') +
        `</sheets>${noms && `<definedNames>${noms}</definedNames>`}</workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      data: relations([
        ...feuilles.map((_, rang) => lien(rang + 1, 'worksheet', `worksheets/sheet${rang + 1}.xml`)),
        ...(styles ? [lien(feuilles.length + 1, 'styles', 'styles.xml')] : []),
      ]),
    },
    ...(styles ? [{ name: 'xl/styles.xml', data: styles }] : []),
    ...feuilles.map(({ xml }, rang) => ({ name: `xl/worksheets/sheet${rang + 1}.xml`, data: xml })),
    ...tableaux.flatMap(({ tableau, rang }) => [
      {
        name: `xl/worksheets/_rels/sheet${rang}.xml.rels`,
        data: relations([lien(1, 'table', `../tables/table${rang}.xml`)]),
      },
      { name: `xl/tables/table${rang}.xml`, data: tableau },
    ]),
  ]);
}

export const NOMS_MINUTES = ['Relevé', 'Ouvrages'];

/**
 * Minutes tenues dans Excel : une liste filtrée (lignes 3 et 5 cachées), une zone et des titres d'impression, des plages
 * nommées, un taux nommé, un nom dont les cases ont disparu, et un tableau Excel avec sa colonne calculée et son total.
 */
export function xlsxMinutes(): Uint8Array {
  const ligne = (rang: number, cases: string, cachee = false) =>
    `<row r="${rang}"${cachee ? ' hidden="1"' : ''}>${cases}</row>`;
  const piece = (rang: number, niveau: string, surface: number) =>
    ligne(
      rang,
      texte(`A${rang}`, `Pièce ${rang}`) + texte(`B${rang}`, niveau) + nombre(`C${rang}`, surface),
      niveau !== 'RDC',
    );
  const releve =
    `${TETE}<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>` +
    ligne(
      1,
      texte('A1', 'Local') +
        texte('B1', 'Niveau') +
        texte('C1', 'Surface') +
        formule('E1', 'SUM(Surfaces)', 100) +
        formule('F1', 'E1*(1+Taux)', 120) +
        formule('G1', 'SUM(Jusquici)', 100) +
        formule('H1', 'SUM(Perdue)+7', 7) +
        '<c r="I1"><f t="array" ref="I1">SUM(Surfaces*2)</f><v>200</v></c>',
    ) +
    piece(2, 'RDC', 10) +
    piece(3, 'R+1', 20) +
    piece(4, 'RDC', 30) +
    piece(5, 'R+1', 40) +
    '</sheetData><autoFilter ref="A1:C5"><filterColumn colId="1"><filters><filter val="RDC"/></filters></filterColumn></autoFilter></worksheet>';
  const nom = (cle: string, cible: string, attributs = '') =>
    `<definedName name="${cle}"${attributs}>${cible}</definedName>`;
  const ici = ' localSheetId="0"';
  const ouvrage = (rang: number, local: string, surface: number, prix: number) =>
    ligne(
      rang,
      texte(`A${rang}`, local) +
        nombre(`B${rang}`, surface) +
        nombre(`C${rang}`, prix) +
        formule(`D${rang}`, 'Ouvrages[[#This Row],[Surface]]*Ouvrages[[#This Row],[Prix]]', surface * prix),
    );
  const entetes = ['Local', 'Surface', 'Prix', 'Total'];
  const ouvrages =
    `${TETE}<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>` +
    ligne(
      1,
      entetes.map((entete, rang) => texte(`${'ABCD'[rang]}1`, entete)).join('') +
        formule('F1', 'SUM(Ouvrages[Total])', 200),
    ) +
    ouvrage(2, 'Séjour', 10, 12) +
    ouvrage(3, 'Bain', 5, 16) +
    '</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>';
  const tableau =
    `${TETE}<table xmlns="${MAIN}" id="1" name="Ouvrages" displayName="Ouvrages" ref="A1:D3" totalsRowShown="0">` +
    '<autoFilter ref="A1:D3"/><tableColumns count="4">' +
    entetes.map((entete, rang) => `<tableColumn id="${rang + 1}" name="${entete}"/>`).join('') +
    '</tableColumns></table>';
  return empaqueter(
    [
      { nom: NOMS_MINUTES[0], xml: releve },
      { nom: NOMS_MINUTES[1], xml: ouvrages, tableau },
    ],
    {
      noms:
        nom('_xlnm._FilterDatabase', 'Relevé!$A$1:$C$5', `${ici} hidden="1"`) +
        nom('_xlnm.Print_Area', 'Relevé!$A$1:$C$5', ici) +
        nom('_xlnm.Print_Titles', 'Relevé!$1:$1', ici) +
        nom('Jusquici', 'OFFSET(Relevé!$C$2,0,0,4,1)') +
        nom('Perdue', '#REF!') +
        nom('Surfaces', 'Relevé!$C$2:$C$5') +
        nom('Taux', '0.2'),
    },
  );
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
