import type { Frame, Page } from '@playwright/test';
import {
  appliquer,
  envoyees,
  feuilleNeuve,
  FICHIER_VIDE,
  lierA,
  lire,
  ouvrir,
  viderRecus,
  type Feuille,
} from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/**
 * Formules que l'éditeur récrit de lui-même (ligne insérée, feuille renommée) : elles partent comme telles, jamais comme
 * une formule retapée, qui effacerait ce qu'un autre a mis dans la case. Et une feuille se cite sous n'importe quel nom.
 */

const SOURCES = ['Un', "L'été", 'Lot 1', 'TVA20'];
const FORMULES = [
  '=Un!B4*2',
  '=Un!$B$4*2',
  '=SUM(Un!B2:B6)',
  '=SUM(Un!$B2:B$6)',
  '=SUM(Un!B:B)',
  '=SUM(Un!4:4)',
  '=SUM(Un!B2:B1048576)',
  '=SUM(Un!B4:Un!B6)',
  '=SUM(Un:TVA20!B4)',
  "='L''été'!B4+Un!B4",
  '=SUM((Un!B2:B3,Un!B5))',
  '=OFFSET(Un!B4,1,0)',
  '=Un!B4&" Un!B4 "',
  '=SUMIF(Un!B2:B6,">2",Un!D2:D6)',
  '=IFERROR(Un!B4/0,Un!$D$4)',
];

const nombre = (v: number) => ({ t: 'n', v: String(v) });

function classeur(): Feuille[] {
  const valeurs = Object.fromEntries(
    Array.from({ length: 12 }, (_, l) => [2, 4].map((c) => [`${l + 1}:${c}`, nombre(l + 1)] as const)).flat(),
  );
  const cases = Object.fromEntries(FORMULES.map((f, l) => [`${l + 1}:1`, { ...nombre(1), f }] as const));
  return [
    ...SOURCES.map((nom, i) => feuilleNeuve(nom, `s${i}`, i, valeurs, { lignes: 12, colonnes: 6 })),
    feuilleNeuve('Ici', 'ici', SOURCES.length, cases, { lignes: FORMULES.length }),
  ];
}

const structure = (geste: string) => `AscCommon.History.Create_NewPoint(); feuille('Un').${geste};`;
const GESTES: [string, string][] = [
  ['ligne insérée', structure('insertRowsBefore(3, 1)')],
  ['ligne lue retirée', structure('removeRows(3, 3)')],
  ['colonne insérée', structure('insertColsBefore(1, 1)')],
  ['cases décalées vers le bas', structure('getRange3(1, 1, 1, 1).addCellsShiftBottom()')],
  ['feuille renommée', 'api.asc_showWorksheet(feuille("Un").getIndex()); api.asc_renameWorksheet("L\'an neuf");'],
  ['feuille retirée', 'api.asc_deleteWorksheet([feuille("Un").getIndex()]);'],
];

const jouer = (frame: Frame, corps: string) =>
  frame.evaluate((texte) => {
    const { Asc, AscCommon } = window as any;
    const feuille = (nom: string) => Asc.editor.wbModel.getWorksheetByName(nom);
    new Function('AscCommon', 'api', 'feuille', texte)(AscCommon, Asc.editor, feuille);
  }, corps);

/** Part de chaque formule de « Ici » écrite par l'écran : « contenu » pour une récriture, rien pour une saisie. */
async function parts(page: Page): Promise<(string | undefined)[]> {
  await page.waitForTimeout(700);
  const operations = await envoyees(page);
  await viderRecus(page);
  return operations
    .filter(({ op, feuille }) => op === 'cellules.ecrire' && feuille === 'ici')
    .flatMap(({ cellules }) => cellules.map(({ r }: any) => r));
}

test.describe('Grolot : formules récrites et feuilles citées', () => {
  test.describe.configure({ timeout: 240_000 });

  test('RCT-01 : récrites par un geste, par Ctrl+Z puis par « Rétablir », jamais dites retapées', async ({ page }) => {
    const frame = await ouvrir(page, FICHIER_VIDE);
    for (const [titre, geste] of GESTES) {
      expect((await lierA(page, classeur())).type).toBe('sheet:bound');
      await parts(page);
      for (const corps of [geste, 'api.asc_Undo();', 'api.asc_Redo();']) {
        await jouer(frame, corps);
        const recues = await parts(page);
        expect(recues.length, `${titre}, ${corps}`).toBeGreaterThan(0);
        expect(new Set(recues), `${titre}, ${corps}`).toEqual(new Set(['contenu']));
      }
    }
  });

  test('RCT-02 : une formule vraiment retapée se dit retapée, même après une ligne insérée', async ({ page }) => {
    const frame = await ouvrir(page, FICHIER_VIDE);
    await lierA(page, classeur());
    await parts(page);
    const retaper = `AscCommon.History.Create_NewPoint(); feuille('Ici').getCell3(0, 0).setValue('=Un!B9*2');`;
    await jouer(frame, structure('insertRowsBefore(3, 1)') + retaper);
    expect((await parts(page)).filter((part) => part !== 'contenu')).toEqual([undefined]);
  });

  const NOMS = [
    "L'été",
    "d'œuvre",
    'Lot🏠',
    '1er étage',
    'R1C1',
    'RC',
    'VRAI',
    'A1',
    'Lot-1',
    '100%',
    'a!b',
    '½',
    'm²',
  ];

  test('RCT-03 : une feuille citée sous un nom à apostrophe, à emoji ou qui ressemble à une adresse', async ({
    page,
  }) => {
    const frame = await ouvrir(page, FICHIER_VIDE);
    const citer = (nom: string) => `='${nom.replaceAll("'", "''")}'!A2*2`;
    const cases = Object.fromEntries(NOMS.map((nom, l) => [`${l + 1}:1`, { ...nombre(0), f: citer(nom) }] as const));
    const feuilles = [
      feuilleNeuve('Ici', 'ici', 0, cases, { lignes: NOMS.length }),
      ...NOMS.map((nom, i) => feuilleNeuve(nom, `s${i}`, i + 1, { '2:1': nombre(i + 1) })),
    ];
    expect((await lierA(page, feuilles)).type).toBe('sheet:bound');
    const plage = `A1:A${NOMS.length}`;
    const attendues = NOMS.map((_, i) => [String((i + 1) * 2)]);
    expect(await lire(frame, plage, 'Ici')).toEqual(attendues);
    // Reçues ensuite, et suivies par une ligne insérée dans chaque feuille.
    const cellules = NOMS.map((nom, i) => ({ l: `icil${i + 1}`, c: 'icic2', ...nombre(0), f: citer(nom) }));
    const lot = [{ op: 'cellules.ecrire', feuille: 'ici', cellules }];
    expect(await appliquer(page, lot)).toBe('sheet:applied');
    const lignes = NOMS.map((_, i) => ({ op: 'lignes.inserer', feuille: `s${i}`, position: 0, ids: [`n${i}`] }));
    expect(await appliquer(page, lignes)).toBe('sheet:applied');
    for (const colonne of ['A', 'B'])
      expect(await lire(frame, `${colonne}1:${colonne}${NOMS.length}`, 'Ici')).toEqual(attendues);
  });
});
