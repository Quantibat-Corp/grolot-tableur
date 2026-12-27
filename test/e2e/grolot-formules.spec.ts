import type { Page } from '@playwright/test';
import {
  appliquer,
  enregistrer,
  envoyees,
  envoyer,
  FICHIER_VIDE,
  lierA,
  lire,
  ouvrir,
  ouvrirLie,
  point,
  saisir,
  viderRecus,
  type Feuille,
} from './lib/grolot-hote';
import { expect, test } from './lib/l0';
import { buildXlsx, toBase64, type XlsxCell } from './lib/ooxml';

/**
 * Formules du classeur : ce que l'éditeur en recalcule n'est pas une perte, et elles donnent à la réouverture ce
 * qu'elles donnaient à l'écran, depuis le fichier de l'acheteur comme depuis un classeur vide.
 */

const NOMBRES: XlsxCell[][] = [['Quantité'], [1], [2], [3]];

const ecrire = ({ id, lignes, colonnes }: Feuille, ...cellules: [number, number, Record<string, unknown>][]) => [
  {
    op: 'cellules.ecrire',
    feuille: id,
    cellules: cellules.map(([l, c, contenu]) => ({ l: lignes[l].id, c: colonnes[c].id, ...contenu })),
  },
];

/** Feuille élargie de colonnes et de lignes vides, comme un classeur où l'on a encore de la place. */
const elargir = (feuille: Feuille, lignes: number, colonnes: number) => [
  {
    op: 'lignes.inserer',
    feuille: feuille.id,
    position: feuille.lignes.length,
    ids: ajouter(feuille.lignes, lignes, 'l'),
  },
  {
    op: 'colonnes.inserer',
    feuille: feuille.id,
    position: feuille.colonnes.length,
    ids: ajouter(feuille.colonnes, colonnes, 'c'),
  },
];
function ajouter(liste: { id: string }[], total: number, prefixe: string): string[] {
  const ids = Array.from({ length: total - liste.length }, (_, i) => `${prefixe}-ajout-${i}`);
  liste.push(...ids.map((id) => ({ id })));
  return ids;
}

/** Rouvre le classeur enregistré, depuis le même fichier puis depuis un classeur vide, et lit `plage` dans les deux. */
async function rouvrir(page: Page, fichier: Uint8Array, plage: string) {
  const enregistrees = await enregistrer(page);
  const neuves = await enregistrer(page, true);
  const lus = [];
  for (const [source, feuilles] of [
    [{ fileName: 'Classeur.xlsx', b64: toBase64(fichier) }, enregistrees],
    [FICHIER_VIDE, neuves],
  ] as const) {
    const frame = await ouvrir(page, source);
    await viderRecus(page);
    expect((await lierA(page, feuilles)).type).toBe('sheet:bound');
    expect(await envoyees(page)).toEqual([]);
    lus.push(await lire(frame, plage, feuilles[0].nom));
  }
  return lus;
}

test.describe('Grolot : formules', () => {
  test.describe.configure({ timeout: 240_000 });

  test('FOR-01 : un LIEN_HYPERTEXTE, du fichier ou de Grolot, n’empêche ni d’ouvrir ni d’écrire', async ({ page }) => {
    const lien = { f: 'HYPERLINK("#Frozen!A1","Retour")', v: 'Retour' };
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: [...NOMBRES, [lien], ['Fin']] }));
    const demande = ecrire(feuille, [1, 0, { t: 's', v: 'Aller', f: '=HYPERLINK("#Frozen!A2","Aller")' }]);
    expect(await appliquer(page, demande)).toBe('sheet:applied');
    expect(await appliquer(page, ecrire(feuille, [5, 0, { t: 's', v: 'Suite' }]))).toBe('sheet:applied');
    expect((await lire(frame, 'A2:A6')).flat()).toEqual(['Aller', '2', '3', 'Retour', 'Suite']);
    expect(await envoyees(page)).toEqual([]);
  });

  test('FOR-02 : une formule remplit plus ou moins de cases selon les valeurs que Grolot écrit', async ({ page }) => {
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: [['Quantité'], [3], [2], [3]] }));
    const demande = [
      ...elargir(feuille, 8, 4),
      ...ecrire(
        feuille,
        [1, 1, { t: 'n', v: '', f: '=_xlfn.SEQUENCE(A2)' }],
        [1, 2, { t: 'n', v: '', f: '=_xlfn._xlws.FILTER(A2:A4,A2:A4>1)' }],
        [7, 3, { t: 'n', v: '', f: '=SUM(B2:B7)' }],
      ),
    ];
    expect(await appliquer(page, demande)).toBe('sheet:applied');
    expect(await lire(frame, 'B2:C5')).toEqual([
      ['1', '3'],
      ['2', '2'],
      ['3', '3'],
      ['', ''],
    ]);
    expect(await appliquer(page, ecrire(feuille, [1, 0, { t: 'n', v: '4' }]))).toBe('sheet:applied');
    expect(await lire(frame, 'B2:C5')).toEqual([
      ['1', '4'],
      ['2', '2'],
      ['3', '3'],
      ['4', ''],
    ]);
    expect((await lire(frame, 'D8:D8'))[0][0]).toBe('10');
    expect(await appliquer(page, ecrire(feuille, [1, 0, { t: 'n', v: '2' }]))).toBe('sheet:applied');
    expect(await lire(frame, 'B2:B5')).toEqual([['1'], ['2'], [''], ['']]);
    expect(await appliquer(page, ecrire(feuille, [1, 1, { t: 's', v: 'Fixe' }]))).toBe('sheet:applied');
    expect(await lire(frame, 'B2:B5')).toEqual([['Fixe'], [''], [''], ['']]);
  });

  test('FOR-03 : les formules sur plusieurs cases saisies à la main se retrouvent à la réouverture', async ({
    page,
  }) => {
    const fichier = buildXlsx({ rows: NOMBRES });
    const { frame } = await ouvrirLie(page, fichier);
    await saisir(page, frame, [1, 1], '=A2:A4*2');
    await saisir(page, frame, [1, 2], '=MAX(A2:A4*3)', true);
    // Une formule qui en lit une autre, elle aussi sur plusieurs cases.
    await saisir(page, frame, [1, 3], '=B2:B4+1');
    const attendu = [
      ['2', '9', '3'],
      ['4', '', '5'],
      ['6', '', '7'],
    ];
    expect(await lire(frame, 'B2:D4')).toEqual(attendu);
    const etendues = (await envoyees(page))
      .filter((op) => op.op === 'cellules.ecrire')
      .flatMap((op) => op.cellules)
      .filter((cellule) => cellule.s?.mat)
      .map((cellule) => [cellule.f, cellule.s.mat]);
    expect(etendues).toEqual([
      ['=A2:A4*2', '3x1d'],
      ['=MAX(A2:A4*3)', '1x1'],
      ['=B2:B4+1', '3x1d'],
    ]);
    expect(await rouvrir(page, fichier, 'B2:D4')).toEqual([attendu, attendu]);
  });

  test('FOR-04 : la formule matricielle d’un fichier reste juste, sur ses cases, après un changement', async ({
    page,
  }) => {
    const produit = (v: number) => ({ f: 'A2:A4*2', v, array: 'B2:B4' });
    const rows = [
      ['Quantité', 'Double', 'Plus grand'],
      [1, produit(2), { f: 'MAX(A2:A4*3)', v: 9, array: 'C2' }],
      [2, 4],
      [3, 6],
    ];
    const fichier = buildXlsx({ rows: rows as XlsxCell[][] });
    const { frame, feuille } = await ouvrirLie(page, fichier, (lue) => ({
      ...lue,
      // Classeur enregistré avant que Grolot ne garde l'étendue de ces formules.
      cellules: lue.cellules.map(({ s: _s, ...cellule }) => cellule),
    }));
    expect(await appliquer(page, ecrire(feuille, [3, 0, { t: 'n', v: '10' }]))).toBe('sheet:applied');
    const attendu = [
      ['2', '30'],
      ['4', ''],
      ['20', ''],
    ];
    expect(await lire(frame, 'B2:C4')).toEqual(attendu);
    expect(await rouvrir(page, fichier, 'B2:C4')).toEqual([attendu, attendu]);
  });

  test('FOR-05 : une formule suit les lignes d’une autre feuille, une seule fois', async ({ page }) => {
    const recap = { name: 'Récap', rows: [['Total'], [{ f: 'Frozen!A4', v: 3 }], [{ f: 'SUM(Frozen!A2:A4)', v: 6 }]] };
    const fichier = buildXlsx({ rows: NOMBRES, sheets: [recap] });
    const frame = await ouvrir(page, { fileName: 'Classeur.xlsx', b64: toBase64(fichier) });
    const [nombres, total] = await enregistrer(page);
    const [titre, , deux, trois] = nombres.lignes;
    const colonne = nombres.colonnes[0].id;
    // Grolot a retiré la ligne du 1 et ajouté deux lignes sous le titre ; ses formules ont suivi.
    const lignes = [titre, { id: 'n1', ps: null }, { id: 'n2', ps: null }, deux, trois].map((l, p) => ({ ...l, p }));
    const cellules = [
      ...nombres.cellules.filter(({ l }) => lignes.some(({ id }) => id === l)),
      { l: 'n1', c: colonne, t: 'n', v: '10' },
      { l: 'n2', c: colonne, t: 'n', v: '20' },
    ];
    const suivies: Record<string, string> = { '=Frozen!A4': '=Frozen!A5', '=SUM(Frozen!A2:A4)': '=SUM(Frozen!A2:A5)' };
    const feuilles = [
      { ...nombres, lignes, cellules },
      { ...total, cellules: total.cellules.map((c) => (c.f ? { ...c, f: suivies[c.f] } : c)) },
    ];
    for (const ordre of [feuilles, [...feuilles].reverse()]) {
      const vue =
        ordre === feuilles ? frame : await ouvrir(page, { fileName: 'Classeur.xlsx', b64: toBase64(fichier) });
      expect(
        (
          await lierA(
            page,
            ordre.map((f, position) => ({ ...f, position })),
          )
        ).type,
      ).toBe('sheet:bound');
      expect((await lire(vue, 'A2:A3', 'Récap', true)).flat()).toEqual(['Frozen!A5', 'SUM(Frozen!A2:A5)']);
      expect((await lire(vue, 'A2:A3', 'Récap')).flat()).toEqual(['3', '35']);
      await envoyer(page, 'sheet:flush');
    }
  });

  test('FOR-18 : une formule retapée après une ligne lue retirée part comme une saisie, une formule récrite non', async ({
    page,
  }) => {
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: [...NOMBRES, [4], [5]] }));
    expect(await appliquer(page, elargir(feuille, 8, 5))).toBe('sheet:applied');
    await saisir(page, frame, [0, 2], '=A4*2');
    await saisir(page, frame, [0, 3], '=A6*2');
    await envoyees(page);
    await viderRecus(page);
    await frame.evaluate(() => {
      const { Asc } = window as any;
      Asc.editor.wb.getWorksheet().setSelection(new Asc.Range(0, 3, 0, 3));
      Asc.editor.asc_deleteCells(Asc.c_oAscDeleteOptions.DeleteRows);
    });
    await page.waitForTimeout(900);
    await saisir(page, frame, [0, 2], '=A2*2');
    const [ligne] = feuille.lignes;
    const [, , retapee, recrite] = feuille.colonnes;
    const parts = (await envoyees(page))
      .filter(({ op }) => op === 'cellules.ecrire')
      .flatMap(({ cellules }) => cellules as any[])
      .filter(({ l }) => l === ligne.id)
      .map(({ c, f, r }) => [c, f, r]);
    expect(parts).toContainEqual([recrite.id, '=A5*2', 'contenu']);
    expect(parts.filter(([c]) => c === retapee.id).at(-1)).toEqual([retapee.id, '=A2*2', undefined]);
  });

  test('FOR-06 : un texte de formule changé de casse s’écrit', async ({ page }) => {
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: NOMBRES }));
    const formule = (texte: string) => ecrire(feuille, [1, 0, { t: 's', v: texte, f: `=IF(A3>1,"${texte}",0)` }]);
    for (const texte of ['oui', 'Oui', 'OUI']) {
      expect(await appliquer(page, formule(texte))).toBe('sheet:applied');
      expect((await lire(frame, 'A2:A2'))[0][0]).toBe(texte);
    }
    expect(await envoyees(page)).toEqual([]);
  });

  test('FOR-07 : une liste dont les choix sont calculés s’ouvre, se met à jour et reste liée à ses cases', async ({
    page,
  }) => {
    const choix = (texte: string, r: number) => ({ f: `"${texte} "&A${r}`, v: `${texte} ${r - 1}` });
    const rows: XlsxCell[][] = [
      ['Quantité', 'Choix'],
      [1, choix('Lot', 2)],
      [2, choix('Lot', 3)],
      [3, choix('Lot', 4)],
    ];
    const fichier = buildXlsx({ rows, list: { ref: 'D2:D4', source: '$B$2:$B$4' } });
    const { frame, feuille } = await ouvrirLie(page, fichier);
    const source = () =>
      frame.evaluate(() => (window as any).Asc.editor.wbModel.getActiveWs().dataValidations.elems[0].formula1.text);
    expect(await appliquer(page, ecrire(feuille, [1, 0, { t: 'n', v: '7' }]))).toBe('sheet:applied');
    expect((await lire(frame, 'B2:B4')).flat()).toEqual(['Lot 7', 'Lot 2', 'Lot 3']);
    expect(await source()).toBe('$B$2:$B$4');
  });

  test('FOR-08 : une somme suit une formule qui s’étend ou se réduit, saisie, annulée ou refaite', async ({ page }) => {
    const { frame } = await ouvrirLie(page, buildXlsx({ rows: NOMBRES }));
    await saisir(page, frame, [1, 1], '=SEQUENCE(A2)');
    await saisir(page, frame, [7, 3], '=SUM(B2:B7)');
    await saisir(page, frame, [1, 4], '=D8*2');
    const total = async () => [(await lire(frame, 'D8:D8'))[0][0], (await lire(frame, 'E2:E2'))[0][0]];
    expect(await total()).toEqual(['1', '2']);
    for (const [valeur, attendu] of [
      ['4', '10'],
      ['2', '3'],
      ['5', '15'],
    ]) {
      await saisir(page, frame, [1, 0], valeur);
      expect(await total()).toEqual([attendu, String(Number(attendu) * 2)]);
    }
    const geste = (nom: string) => frame.evaluate((n) => (window as any).Asc.editor[n](), nom);
    for (const [nom, attendu] of [
      ['asc_Undo', '3'],
      ['asc_Undo', '10'],
      ['asc_Redo', '3'],
      ['asc_Redo', '15'],
    ]) {
      await geste(nom);
      expect((await total())[0]).toBe(attendu);
    }
  });

  test('FOR-09 : une formule gênée par une case occupée se retrouve juste, annulée ou refaite', async ({ page }) => {
    const { frame } = await ouvrirLie(page, buildXlsx({ rows: NOMBRES }));
    await saisir(page, frame, [1, 0], '3');
    await saisir(page, frame, [1, 1], '=SEQUENCE(A2)');
    await saisir(page, frame, [7, 3], '=SUM(B2:B7)');
    const etat = async () => [...(await lire(frame, 'B2:B5')).flat(), (await lire(frame, 'D8:D8'))[0][0]];
    const attendus = [
      ['1', '2', '3', '', '6'],
      ['#SPILL!', '', 'pris', '', '#SPILL!'],
      ['1', '2', 'pris', '', '3'],
      ['#SPILL!', '', 'pris', '', '#SPILL!'],
    ];
    expect(await etat()).toEqual(attendus[0]);
    await saisir(page, frame, [3, 1], 'pris');
    expect(await etat()).toEqual(attendus[1]);
    await saisir(page, frame, [1, 0], '2');
    expect(await etat()).toEqual(attendus[2]);
    await saisir(page, frame, [1, 0], '4');
    expect(await etat()).toEqual(attendus[3]);
    for (const [nom, rang] of [
      ['asc_Undo', 2],
      ['asc_Undo', 1],
      ['asc_Undo', 0],
      ['asc_Redo', 1],
      ['asc_Redo', 2],
    ] as const) {
      await frame.evaluate((n) => (window as any).Asc.editor[n](), nom);
      expect(await etat()).toEqual(attendus[rang]);
    }
    await saisir(page, frame, [1, 0], '4');
    expect(await etat()).toEqual(attendus[3]);
  });

  test('FOR-10 : l’ordre où Grolot rend les cases d’une formule ne change rien', async ({ page }) => {
    const { frame } = await ouvrirLie(page, buildXlsx({ rows: NOMBRES }));
    await saisir(page, frame, [1, 0], '3');
    await saisir(page, frame, [1, 1], '=SEQUENCE(A2)');
    await saisir(page, frame, [7, 3], '=SUM(B2:B7)');
    const neuves = await enregistrer(page, true);
    const vide = await ouvrir(page, FICHIER_VIDE);
    const inverse = neuves.map((feuille) => ({ ...feuille, cellules: [...feuille.cellules].reverse() }));
    expect((await lierA(page, inverse)).type).toBe('sheet:bound');
    expect((await lire(vide, 'B2:B5')).flat()).toEqual(['1', '2', '3', '']);
    expect((await lire(vide, 'D8:D8'))[0][0]).toBe('6');
    expect(await envoyees(page)).toEqual([]);
  });

  test('FOR-17 : une formule sur plusieurs cases reçue après une ligne insérée dans ses cases ne s’y répète pas', async ({
    page,
  }) => {
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: NOMBRES }));
    expect(await appliquer(page, elargir(feuille, 9, 6))).toBe('sheet:applied');
    const f = '=_xlfn.SEQUENCE(3,2)';
    const inseree = feuille.lignes.splice(1, 0, { id: 'inseree' });
    expect(inseree).toEqual([]);
    expect(await appliquer(page, [{ op: 'lignes.inserer', feuille: feuille.id, position: 1, ids: ['inseree'] }])).toBe(
      'sheet:applied',
    );
    // Cases que remplissait la formule avant la ligne insérée : C1:D1, puis C3:D4.
    const cases: [number, number, Record<string, unknown>][] = [
      [0, 2, { t: 'n', v: '1', f, s: { mat: '3x2d' } }],
      [0, 3, { t: 'n', v: '2', f }],
      [2, 2, { t: 'n', v: '3', f }],
      [2, 3, { t: 'n', v: '4', f }],
      [3, 2, { t: 'n', v: '5', f }],
      [3, 3, { t: 'n', v: '6', f }],
    ];
    expect(await appliquer(page, ecrire(feuille, ...cases))).toBe('sheet:applied');
    // Grolot rend ensuite l'étendue qui suit cette ligne, avec toutes les cases de la formule, sa première en dernier.
    const [[r, c, premiere], ...autres] = cases;
    await viderRecus(page);
    const suivie: typeof cases = [...autres, [r, c, { ...premiere, s: { mat: '4x2d' } }]];
    expect(await appliquer(page, ecrire(feuille, ...suivie))).toBe('sheet:applied');
    expect(await lire(frame, 'C1:D6')).toEqual([
      ['1', '2'],
      ['3', '4'],
      ['5', '6'],
      ['', ''],
      ['', ''],
      ['', ''],
    ]);
  });

  test('FOR-11 : une formule gênée s’étend dans sa feuille, jamais dans celle où une valeur vient de changer', async ({
    page,
  }) => {
    const prix: XlsxCell[][] = [['Quantité', 'Prix'], ...[100, 200, 300, 400].map((p) => [4, p])];
    const rows: XlsxCell[][] = [
      ['a', 'b'],
      [1, ''],
      [2, ''],
      [3, ''],
      [4, 'pris'],
    ];
    const { frame, feuilles } = await ouvrirLie(page, buildXlsx({ rows, sheets: [{ name: 'Chiffrage', rows: prix }] }));
    await saisir(page, frame, [1, 1], '=SEQUENCE(Chiffrage!A2)');
    const etat = async () => [await lire(frame, 'B2:B5', 'Frozen'), await lire(frame, 'B2:B5', 'Chiffrage')].flat(2);
    const gardes = ['100', '200', '300', '400'];
    expect(await etat()).toEqual(['#SPILL!', '', '', 'pris', ...gardes]);
    // Grolot change la quantité, puis l'utilisateur, depuis l'autre feuille.
    expect(await appliquer(page, ecrire(feuilles[1], [1, 0, { t: 'n', v: '2' }]))).toBe('sheet:applied');
    expect(await etat()).toEqual(['1', '2', '', 'pris', ...gardes]);
    await envoyer(page, 'sheet:activate', { feuille: feuilles[1].id });
    await saisir(page, frame, [1, 0], '5');
    expect(await etat()).toEqual(['#SPILL!', '', '', 'pris', ...gardes]);
    await saisir(page, frame, [1, 0], '3');
    expect(await etat()).toEqual(['1', '2', '3', 'pris', ...gardes]);
    const prixEnvoyes = (await envoyees(page))
      .filter((op) => op.feuille === feuilles[1].id)
      .flatMap((op) => op.cellules);
    expect(prixEnvoyes.every(({ c }) => c === feuilles[1].colonnes[0].id)).toBe(true);
  });

  test('FOR-12 : une formule dynamique le reste, saisie à une case ou après une annulation', async ({ page }) => {
    const fichier = buildXlsx({ rows: NOMBRES });
    const { frame } = await ouvrirLie(page, fichier);
    await saisir(page, frame, [1, 1], '=SEQUENCE(A2)');
    // Aucune ligne trouvée à la saisie, puis deux.
    await saisir(page, frame, [1, 2], '=IFERROR(FILTER(A2:A4,A2:A4>2),"")');
    await saisir(page, frame, [3, 0], '1');
    expect(await lire(frame, 'B2:C4')).toEqual([
      ['1', ''],
      ['', ''],
      ['', ''],
    ]);
    await saisir(page, frame, [1, 0], '3');
    await saisir(page, frame, [2, 0], '4');
    const attendu = [
      ['1', '3'],
      ['2', '4'],
      ['3', ''],
    ];
    expect(await lire(frame, 'B2:C4')).toEqual(attendu);
    await saisir(page, frame, [1, 0], '1');
    await frame.evaluate(() => (window as any).Asc.editor.asc_Undo());
    expect(await lire(frame, 'B2:C4')).toEqual(attendu);
    await envoyees(page);
    expect(await rouvrir(page, fichier, 'B2:C4')).toEqual([attendu, attendu]);
  });

  test('FOR-13 : le total d’un tableau Excel reste juste, une ligne insérée, annulée ou refaite', async ({ page }) => {
    const total = { f: 'SUM(Table1[Total])', v: 600 };
    const rows: XlsxCell[][] = [
      ['Désignation', 'Total'],
      ['Murs', 100],
      ['Plafonds', 200],
      ['Boiseries', 300],
    ];
    const recap = { name: 'Récapitulatif', rows: [[total]] };
    const { frame } = await ouvrirLie(page, buildXlsx({ rows, table: true, sheets: [recap] }));
    const somme = async () => (await lire(frame, 'A1:A1', 'Récapitulatif'))[0][0];
    const geste = async (action: () => void) => {
      await frame.evaluate(action);
      await page.waitForTimeout(500);
    };
    await geste(() => {
      const { Asc, AscCommon } = window as any;
      Asc.editor.wb.getWorksheet().setSelection(new Asc.Range(0, 2, AscCommon.gc_nMaxCol0, 2));
      Asc.editor.asc_insertCells(Asc.c_oAscInsertOptions.InsertRows);
    });
    expect(await somme()).toBe('600');
    await geste(() => (window as any).Asc.editor.asc_Undo());
    expect(await somme()).toBe('600');
    await geste(() => (window as any).Asc.editor.asc_Redo());
    expect(await somme()).toBe('600');
  });

  test('FOR-14 : sans le fichier qui définit un nom, la valeur enregistrée reste', async ({ page }) => {
    const rows: XlsxCell[][] = [...NOMBRES, [{ f: 'COUNTA(Unites)', v: 3 }], [{ f: 'SUM(Unites)*2', v: 12 }], [6]];
    const fichier = buildXlsx({ rows, names: { Unites: 'Frozen!$A$2:$A$4' } });
    const { frame, feuille } = await ouvrirLie(page, fichier);
    expect(await appliquer(page, ecrire(feuille, [1, 0, { t: 'n', v: '5' }]))).toBe('sheet:applied');
    const attendu = [['3'], ['20'], ['6']];
    expect(await lire(frame, 'A5:A7')).toEqual(attendu);
    expect(await rouvrir(page, fichier, 'A5:A7')).toEqual([attendu, attendu]);
  });

  test('FOR-15 : un texte qui commence par « = » reste du texte, même retouché', async ({ page }) => {
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: NOMBRES }));
    expect(await appliquer(page, ecrire(feuille, [1, 0, { t: 's', v: '=1+1' }]))).toBe('sheet:applied');
    expect((await lire(frame, 'A2:A2'))[0][0]).toBe('=1+1');
    const p = await point(page, frame, 1, 0);
    await page.mouse.click(p.x, p.y);
    await page.keyboard.press('F2');
    await page.keyboard.type('+1');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(500);
    expect((await lire(frame, 'A2:A2'))[0][0]).toBe('=1+1+1');
    expect((await envoyees(page)).flatMap((op) => op.cellules)).toMatchObject([{ t: 's', v: '=1+1+1' }]);
  });
});
