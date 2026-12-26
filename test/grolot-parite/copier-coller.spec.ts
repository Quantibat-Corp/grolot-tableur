// Copier, couper, coller, y compris depuis Excel et Google Sheets (docs/grolot/parite-tableur.md, famille CC).
//
// Le presse-papiers est celui du système, rempli par Electron dans les formats qu'Excel et Google Sheets y
// déposent (HTML de tableau et texte séparé par des tabulations), puis collé par Cmd+V comme un utilisateur.
import { expect, test } from './banc';

const base = [
  {
    nom: 'Feuil1',
    lignes: [
      ['Désignation', 'Quantité', 'Prix', 'Total'],
      ['Enduit', 4, { v: 10.5, fmt: '#,##0.00' }, { f: 'B2*C2' }],
      ['Peinture', 6, { v: 20, fmt: '#,##0.00' }, { f: 'B3*C3' }],
    ],
  },
];

/** Contenu du presse-papiers tel qu'Excel le dépose pour une plage copiée (HTML Office et texte tabulé). */
const htmlExcel = (lignes: string[][]) =>
  '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" ' +
  'xmlns="http://www.w3.org/TR/REC-html40"><head><meta name=ProgId content=Excel.Sheet>' +
  '<meta name=Generator content="Microsoft Excel 15"><style>td{mso-number-format:General;}</style></head><body>' +
  '<table border=0 cellpadding=0 cellspacing=0>' +
  lignes.map((l) => `<tr>${l.map((c) => `<td>${c}</td>`).join('')}</tr>`).join('') +
  '</table></body></html>';

/** HTML de Google Sheets : table marquée google-sheets-html-origin. */
const htmlSheets = (lignes: string[][]) =>
  '<meta charset="utf-8"><google-sheets-html-origin><style type="text/css"><!--td {border: 1px solid #cccccc;}--></style>' +
  '<table xmlns="http://www.w3.org/1999/xhtml" cellspacing="0" cellpadding="0" dir="ltr" border="1" data-sheets-root="1">' +
  '<tbody>' +
  lignes.map((l) => `<tr>${l.map((c) => `<td>${c}</td>`).join('')}</tr>`).join('') +
  '</tbody></table>';

/** Presse-papiers du système rempli par Electron, HTML et texte ensemble, comme le fait Excel ou Sheets. */
const ecrirePressePapiers = (bureau: any, html: string, text: string) =>
  bureau.app.evaluate(
    async ({ clipboard, ClipboardItem }: any, contenu: { html: string; text: string }) =>
      clipboard.write([new ClipboardItem({ 'text/html': contenu.html, 'text/plain': contenu.text })]),
    { html, text },
  );

const tsv = (lignes: string[][]) => lignes.map((l) => l.join('\t')).join('\r\n') + '\r\n';

test.describe('Copier-coller', () => {
  test('CC-01 Cmd+C puis Cmd+V copie valeurs et formats dans la feuille', async ({ banc }) => {
    const e = await banc.ouvrir('CopierColler', base);
    const t0 = Date.now();
    await e.selectionner('A2:C2');
    await e.touche('ControlOrMeta+c');
    await e.cliquer('A5');
    await e.touche('ControlOrMeta+v');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('A5')?.valeur).toBe('Enduit');
    expect(f.cellules.get('C5')?.valeur).toBe(10.5);
    expect(f.cellules.get('C5')?.format).toBe('#,##0.00');
  });

  test('CC-02 Une formule collée ailleurs garde ses références relatives', async ({ banc }) => {
    const e = await banc.ouvrir('CollerFormule', base);
    const t0 = Date.now();
    await e.cliquer('D2');
    await e.touche('ControlOrMeta+c');
    await e.cliquer('D3');
    await e.touche('ControlOrMeta+v');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('D3')?.formule).toBe('B3*C3');
    expect(f.cellules.get('D3')?.valeur).toBe(120);
  });

  test('CC-03 Cmd+X puis Cmd+V déplace et les formules suivent', async ({ banc }) => {
    const e = await banc.ouvrir('CouperColler', base);
    const t0 = Date.now();
    await e.cliquer('C2');
    await e.touche('ControlOrMeta+x');
    await e.cliquer('F2');
    await e.touche('ControlOrMeta+v');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('C2')?.valeur ?? null).toBeNull();
    expect(f.cellules.get('F2')?.valeur).toBe(10.5);
    expect(f.cellules.get('D2')?.formule).toBe('B2*F2');
  });

  test('CC-04 Coller une plage copiée depuis Excel : nombres français reconnus', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('CollerExcel', base);
    const lignes = [
      ['Ponçage', '3', '12,5'],
      ['Sous-couche', '2', '1 250,75'],
    ];
    await ecrirePressePapiers(bureau, htmlExcel(lignes), tsv(lignes));
    const t0 = Date.now();
    await e.cliquer('A5');
    await e.touche('ControlOrMeta+v');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('A5')?.valeur).toBe('Ponçage');
    expect(f.cellules.get('B5')?.valeur).toBe(3);
    expect(f.cellules.get('C5')?.valeur).toBe(12.5);
    expect(f.cellules.get('C6')?.valeur).toBe(1250.75);
  });

  test('CC-05 Coller une plage copiée depuis Google Sheets', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('CollerSheets', base);
    const lignes = [
      ['Ponçage', '3', '12,5'],
      ['Sous-couche', '2', '7'],
    ];
    await ecrirePressePapiers(bureau, htmlSheets(lignes), tsv(lignes));
    const t0 = Date.now();
    await e.cliquer('A5');
    await e.touche('ControlOrMeta+v');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('A6')?.valeur).toBe('Sous-couche');
    expect(f.cellules.get('C5')?.valeur).toBe(12.5);
    expect(f.cellules.get('B6')?.valeur).toBe(2);
  });

  test('CC-06 Coller du texte tabulé (bloc-notes, mail) répartit les colonnes', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('CollerTexte', base);
    await bureau.app.evaluate(({ clipboard }, t) => clipboard.writeText(t), 'Lasure\t5\t8,25\nVernis\t1\t30\n');
    const t0 = Date.now();
    await e.cliquer('A5');
    await e.touche('ControlOrMeta+v');
    const f = (await banc.relire(e, t0)).feuille();
    expect([f.cellules.get('A5')?.valeur, f.cellules.get('B5')?.valeur, f.cellules.get('C5')?.valeur]).toEqual([
      'Lasure',
      5,
      8.25,
    ]);
    expect(f.cellules.get('A6')?.valeur).toBe('Vernis');
  });

  test('CC-07 Copier depuis Grolot dépose un texte tabulé lisible par Excel et Sheets', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('CopierVersExcel', base);
    await e.selectionner('A2:C3');
    await e.touche('ControlOrMeta+c');
    const texte = (await bureau.app.evaluate(({ clipboard }) => clipboard.readText())) as string;
    expect(
      texte
        .replace(/\r/g, '')
        .trim()
        .split('\n')
        .map((l) => l.split('\t')),
    ).toEqual([
      ['Enduit', '4', '10,50'],
      ['Peinture', '6', '20,00'],
    ]);
  });

  test('CC-08 Coller une plage sur une sélection plus grande la répète comme Excel', async ({ banc }) => {
    const e = await banc.ouvrir('CollerRepete', base);
    const t0 = Date.now();
    await e.cliquer('B2');
    await e.touche('ControlOrMeta+c');
    await e.selectionner('F2:F5');
    await e.touche('ControlOrMeta+v');
    const f = (await banc.relire(e, t0)).feuille();
    expect(['F2', 'F3', 'F4', 'F5'].map((r) => f.cellules.get(r)?.valeur)).toEqual([4, 4, 4, 4]);
  });

  test('CC-09 Cmd+Maj+V colle les valeurs seules, comme Google Sheets', async ({ banc }) => {
    const e = await banc.ouvrir('CollerValeurs', base);
    const t0 = Date.now();
    await e.cliquer('D2');
    await e.touche('ControlOrMeta+c');
    await e.cliquer('F2');
    await e.touche('ControlOrMeta+Shift+v');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('F2')?.valeur).toBe(42);
    expect(f.cellules.get('F2')?.formule ?? null).toBeNull();
  });
});
