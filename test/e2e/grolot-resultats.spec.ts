import type { Page } from '@playwright/test';
import {
  appliquer,
  enregistrer,
  envoyees,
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
import { buildXlsx, type XlsxCell } from './lib/ooxml';

/**
 * Résultats que l'éditeur recalcule sans saisie : Grolot reçoit ceux de l'écran, une fois, sans qu'ils passent pour des
 * saisies.
 */

type Cellule = { l: string; c: string; t: string; v: string; f?: string; m?: string };

/** Opérations envoyées, chaque cellule à sa place (« B2 ») dans la première feuille qui la connaît. */
async function envois(page: Page, feuilles: Feuille[]) {
  const place = ({ l, c }: Cellule) => {
    const feuille = feuilles.find(({ lignes }) => lignes.some(({ id }) => id === l))!;
    const [ligne, colonne] = [
      feuille.lignes.findIndex(({ id }) => id === l),
      feuille.colonnes.findIndex(({ id }) => id === c),
    ];
    return `${feuilles.length > 1 ? `${feuille.nom}!` : ''}${String.fromCharCode(65 + colonne)}${ligne + 1}`;
  };
  return (await envoyees(page))
    .filter(({ op }) => op.startsWith('cellules.'))
    .flatMap(({ op, cellules }) =>
      cellules.map((cellule: Cellule) => {
        const { t, v, f, m } = cellule;
        const suite = [f === undefined ? '' : ` ${f || 'vide'}`, m ? ` ${m}` : ''].join('');
        return `${op === 'cellules.resultats' ? '' : 'saisie '}${place(cellule)} ${t}:${v}${suite}`;
      }),
    );
}

const ecrire = (
  { id, lignes, colonnes }: Feuille,
  ligne: number,
  colonne: number,
  contenu: Record<string, unknown>,
) => ({
  op: 'cellules.ecrire',
  feuille: id,
  cellules: [{ l: lignes[ligne].id, c: colonnes[colonne].id, ...contenu }],
});

const QUANTITES: XlsxCell[][] = [
  ['Lot', 'Quantité', 'Prix'],
  ['A', 2, ''],
  ['B', 3, ''],
  ['A', 4, ''],
];

test.describe('Grolot : résultats recalculés', () => {
  test.describe.configure({ timeout: 240_000 });

  test('RES-01 : une erreur réparée, puis revenue, part sans passer pour une saisie', async ({ page }) => {
    const { frame, feuilles } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    await saisir(page, frame, [3, 2], '=B2/B9');
    expect(await envois(page, feuilles)).toEqual(['saisie C4 e:#DIV/0! =B2/B9']);
    await viderRecus(page);
    await saisir(page, frame, [3, 2], '=B2/C2');
    await saisir(page, frame, [1, 2], '4');
    await viderRecus(page);
    await saisir(page, frame, [1, 2], '0');
    expect(await envois(page, feuilles)).toEqual(['saisie C2 n:0', 'C4 e:#DIV/0!']);
    await viderRecus(page);
    await saisir(page, frame, [1, 2], '4');
    expect(await envois(page, feuilles)).toEqual(['saisie C2 n:4', 'C4 n:0.5']);
  });

  test('RES-02 : une feuille où personne n’écrit rend ses résultats, pour toute fonction', async ({ page }) => {
    const synthese = [['=SUMIF(DPGF!A2:A4,"A",DPGF!B2:B4)'], ['=VLOOKUP("B",DPGF!A2:B4,2,0)'], ['=SUM(DPGF!B2:B4*2)']];
    const { frame, feuilles } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    const vide = { ...feuilles[0], id: 'synthese', nom: 'Synthèse', cellules: [], position: 1 };
    const lie = [
      feuilles[0],
      {
        ...vide,
        lignes: [0, 1, 2].map((p) => ({ id: `s${p}`, p, ps: null })),
        colonnes: [{ id: 'k0', p: 0, ps: null }],
      },
    ];
    const nom = feuilles[0].nom;
    lie[1].cellules = synthese.map(([f], r) => ({
      l: `s${r}`,
      c: 'k0',
      t: 'n',
      v: '',
      f: f.replaceAll('DPGF!', `${nom}!`),
    }));
    expect((await lierA(page, lie)).type).toBe('sheet:bound');
    expect((await envois(page, lie)).sort()).toEqual(['Synthèse!A1 n:6', 'Synthèse!A2 n:3', 'Synthèse!A3 n:18']);
    await viderRecus(page);
    await saisir(page, frame, [1, 1], '12');
    expect(await envois(page, lie)).toEqual([`saisie ${nom}!B2 n:12`, 'Synthèse!A1 n:16', 'Synthèse!A3 n:38']);
    await viderRecus(page);
    expect(await envois(page, lie)).toEqual([]);
  });

  test('RES-03 : ce que Grolot écrit ou rouvre rend les résultats qu’il ne connaît pas, une seule fois', async ({
    page,
  }) => {
    const { feuille, feuilles } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    const attendre = async (attendu: string[]) => {
      expect(await envois(page, feuilles)).toEqual(attendu);
      await viderRecus(page);
      expect(await envoyees(page)).toEqual([]);
    };
    expect(await appliquer(page, [ecrire(feuille, 3, 2, { t: 'n', v: '', f: '=SUM(B2:B4)' })])).toBe('sheet:applied');
    await attendre(['C4 n:9']);
    expect(await appliquer(page, [ecrire(feuille, 1, 1, { t: 'n', v: '10' })])).toBe('sheet:applied');
    await attendre(['C4 n:17']);
    expect(await appliquer(page, [ecrire(feuille, 3, 2, { t: 'n', v: '17', f: '=SUM(B2:B4)' })])).toBe('sheet:applied');
    await attendre([]);
    for (const [v, attendu] of [
      ['17', []],
      ['3', ['C4 n:17']],
    ] as const) {
      const [enregistree] = await enregistrer(page, true);
      const connue = { ...enregistree, cellules: enregistree.cellules.map((c) => (c.f ? { ...c, v } : c)) };
      await ouvrir(page, FICHIER_VIDE);
      await viderRecus(page);
      expect((await lierA(page, [connue])).type).toBe('sheet:bound');
      expect(await envois(page, [connue])).toEqual(attendu);
    }
  });

  test('RES-04 : une formule qui change de taille rend ses cases, celles de lignes neuves avec la saisie suivante', async ({
    page,
  }) => {
    const { frame, feuille, feuilles } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    await saisir(page, frame, [1, 2], '=SEQUENCE(B2)');
    await viderRecus(page);
    expect(await appliquer(page, [ecrire(feuille, 1, 1, { t: 'n', v: '3' })])).toBe('sheet:applied');
    expect(await envois(page, feuilles)).toEqual(['C2 n:1 =_xlfn.SEQUENCE(B2) 3x1d', 'C4 n:3 =_xlfn.SEQUENCE(B2)']);
    await viderRecus(page);
    expect(await appliquer(page, [ecrire(feuille, 1, 1, { t: 'n', v: '5' })])).toBe('sheet:applied');
    expect(await envoyees(page)).toMatchObject([{ op: 'cellules.resultats' }]);
    await viderRecus(page);
    await saisir(page, frame, [5, 0], 'Dépose');
    const [lignes, ecrites, remplies] = await envoyees(page);
    expect(lignes).toMatchObject({ op: 'lignes.inserer', position: 4 });
    expect(lignes.ids).toHaveLength(2);
    const places = ({ op, cellules }: any) =>
      cellules.map(({ l, v }: Cellule) => [op, lignes.ids.indexOf(l), v]).sort();
    expect(places(ecrites)).toEqual([['cellules.ecrire', 1, 'Dépose']]);
    expect(places(remplies)).toEqual([
      ['cellules.resultats', 0, '4'],
      ['cellules.resultats', 1, '5'],
    ]);
    await viderRecus(page);
    expect(await appliquer(page, [ecrire(feuille, 1, 1, { t: 'n', v: '1' })])).toBe('sheet:applied');
    const [{ op, cellules }] = await envoyees(page);
    expect([op, cellules.filter(({ v }: Cellule) => v === '').length]).toEqual(['cellules.resultats', 4]);
  });

  test('RES-05 : une formule sur plusieurs cases reçue avec l’insertion qui la suit est décalée comme les autres', async ({
    page,
  }) => {
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    const demande = [
      ecrire(feuille, 1, 2, { t: 'n', v: '4', f: '=B2:B4*2', s: { mat: '3x1' } }),
      { op: 'lignes.inserer', feuille: feuille.id, position: 1, ids: ['neuve'] },
    ];
    expect(await appliquer(page, demande)).toBe('sheet:applied');
    expect((await lire(frame, 'C2:C5')).flat()).toEqual(['', '4', '6', '8']);
    expect((await lire(frame, 'C3', undefined, true)).flat()).toEqual(['B3:B5*2']);
  });

  test('RES-06 : une fonction qui change à chaque calcul ne tourne pas en boucle', async ({ page }) => {
    const { frame } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    await saisir(page, frame, [3, 2], '=RAND()');
    await envoyees(page);
    await viderRecus(page);
    await page.waitForTimeout(1500);
    expect(await envoyees(page)).toEqual([]);
  });

  test('RES-07 : la formule qui change de taille pendant une saisie n’en est pas une', async ({ page }) => {
    const { frame, feuilles } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    await saisir(page, frame, [1, 2], '=SEQUENCE(B2)');
    await viderRecus(page);
    await saisir(page, frame, [1, 1], '3');
    const f = '=_xlfn.SEQUENCE(B2)';
    expect(await envois(page, feuilles)).toEqual(['saisie B2 n:3', `C2 n:1 ${f} 3x1d`, `C4 n:3 ${f}`]);
    await viderRecus(page);
    await saisir(page, frame, [1, 1], '1');
    expect(await envois(page, feuilles)).toEqual(['saisie B2 n:1', `C2 n:1 ${f} 1x1d`, 'C3 s: vide', 'C4 s: vide']);
    await viderRecus(page);
    expect(await envois(page, feuilles)).toEqual([]);
  });

  test('RES-08 : une formule sur plusieurs cases que Grolot remplace laisse ses autres cases vides', async ({
    page,
  }) => {
    const { frame, feuille, feuilles } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    for (const mat of ['3x1', '3x1d']) {
      const posee = ecrire(feuille, 1, 2, { t: 'n', v: '4', f: '=B2:B4*2', s: { mat } });
      expect(await appliquer(page, [posee])).toBe('sheet:applied');
      expect((await lire(frame, 'C2:C4')).flat()).toEqual(['4', '6', '8']);
      await envoyees(page);
      await viderRecus(page);
      expect(await appliquer(page, [ecrire(feuille, 1, 2, { t: 'n', v: '7', s: {} })])).toBe('sheet:applied');
      expect((await lire(frame, 'C2:C4')).flat()).toEqual(['7', '', '']);
      expect(await envois(page, feuilles)).toEqual(['C3 s: vide', 'C4 s: vide']);
      await viderRecus(page);
      expect(await envoyees(page)).toEqual([]);
    }
  });

  test('RES-09 : sans le fichier d’origine, ce qu’il est seul à contenir garde le résultat de Grolot', async ({
    page,
  }) => {
    const { feuille } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    const [l, c] = [feuille.lignes.map(({ id }) => id), feuille.colonnes.map(({ id }) => id)];
    const formules: [number, string, string][] = [
      [1, '12', '=GETPIVOTDATA("Montant",$A$1)'],
      [2, '34', '=IFERROR(GETPIVOTDATA("Montant",$A$1),0)'],
      [3, '56', '=INDIRECT("Menu_du_fichier")'],
    ];
    const connue = {
      ...feuille,
      cellules: [
        ...feuille.cellules.filter((cellule) => cellule.c !== c[2]),
        ...formules.map(([r, v, f]) => ({ l: l[r], c: c[2], t: 'n', v, f })),
      ],
    };
    const frame = await ouvrir(page, FICHIER_VIDE);
    await viderRecus(page);
    expect((await lierA(page, [connue])).type).toBe('sheet:bound');
    expect((await lire(frame, 'C2:C3')).flat()).toEqual(['12', '34']);
    expect(await envois(page, [connue])).toEqual([]);
    await saisir(page, frame, [1, 1], '9');
    expect(await envois(page, [connue])).toEqual(['saisie B2 n:9']);
  });

  test('RES-12 : sans le fichier d’origine, une formule qui a perdu ses cases rend son erreur, et celles qui la lisent', async ({
    page,
  }) => {
    const { feuille } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    const [l, c] = [feuille.lignes.map(({ id }) => id), feuille.colonnes.map(({ id }) => id)];
    const formules: [number, string, string][] = [
      [1, '12', '=#REF!*4'],
      [2, '13', '=C2+1'],
      [3, '34', '=GETPIVOTDATA("Montant",$A$1)'],
    ];
    const connue = {
      ...feuille,
      cellules: [
        ...feuille.cellules.filter((cellule) => cellule.c !== c[2]),
        ...formules.map(([r, v, f]) => ({ l: l[r], c: c[2], t: 'n', v, f })),
      ],
    };
    const frame = await ouvrir(page, FICHIER_VIDE);
    await viderRecus(page);
    expect((await lierA(page, [connue])).type).toBe('sheet:bound');
    expect((await lire(frame, 'C2:C4')).flat()).toEqual(['#REF!', '#REF!', '34']);
    expect(await envois(page, [connue])).toEqual(['C2 e:#REF!', 'C3 e:#REF!']);
  });

  test('RES-10 : un lien vers une autre feuille, écrit avec ou sans apostrophes, ne repart pas', async ({ page }) => {
    const { frame, feuilles } = await ouvrirLie(page, buildXlsx({ rows: QUANTITES }));
    const [cadre] = feuilles;
    const suivi = {
      ...cadre,
      id: 'metre',
      nom: 'Métré',
      position: 1,
      lignes: [{ id: 'm0', p: 0, ps: null }],
      colonnes: [{ id: 'k0', p: 0, ps: null }],
      cellules: [{ l: 'm0', c: 'k0', t: 'n', v: '2', f: `='${cadre.nom}'!B2` }],
    };
    expect((await lierA(page, [cadre, suivi])).type).toBe('sheet:bound');
    expect(await envoyees(page)).toEqual([]);
    await viderRecus(page);
    await saisir(page, frame, [1, 1], '5');
    expect(await envois(page, [cadre, suivi])).toEqual([`saisie ${cadre.nom}!B2 n:5`, 'Métré!A1 n:5']);
    // Un résultat nul d'une formule que Grolot n'avait pas calculée lui parvient.
    suivi.cellules = [{ l: 'm0', c: 'k0', t: 'n', v: '', f: `='${cadre.nom}'!B2*0` }];
    await viderRecus(page);
    expect((await lierA(page, [cadre, suivi])).type).toBe('sheet:bound');
    expect(await envois(page, [cadre, suivi])).toEqual(['Métré!A1 n:0']);
  });
});

test('FOR-16 : une fonction qui en imbrique une autre se saisit et s’ouvre sans arrêter le tableur', async ({
  page,
}) => {
  const f = '=(ROUND(IF(A1>0,A1,(A1+2)),A1))';
  const fichier = buildXlsx({ rows: [[2, 'x']] });
  const { frame, feuille } = await ouvrirLie(page, fichier);
  await saisir(page, frame, [0, 1], f);
  expect(await envois(page, [feuille])).toEqual([`saisie B1 n:2 ${f}`]);

  const { frame: rouvert } = await ouvrirLie(page, fichier, (neuve) => ({
    ...neuve,
    cellules: [neuve.cellules[0], { ...neuve.cellules[1], t: 'n', v: '2', f }],
  }));
  expect(await lire(rouvert, 'A1:B1', undefined, true)).toEqual([['', f.slice(1)]]);
  expect(await lire(rouvert, 'B1')).toEqual([['2']]);
  expect(await envoyees(page)).toEqual([]);
});

test('RES-11 : une mise en gras ou une ligne insérée garde le résultat d’une formule inconnue de ce poste', async ({
  page,
}) => {
  const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: [[2, 3]] }), (neuve) => ({
    ...neuve,
    cellules: [neuve.cellules[0], { ...neuve.cellules[1], v: '12.5', f: '=INCONNUE(A1)' }],
  }));
  expect(await lire(frame, 'B1')).toEqual([['#NAME?']]);
  const p = await point(page, frame, 0, 1);
  await page.mouse.click(p.x, p.y);
  await page.keyboard.press('Control+b');
  expect(await envois(page, [feuille])).toEqual(['saisie B1 n:12.5 =INCONNUE(A1)']);
  await viderRecus(page);
  await frame.evaluate(() => {
    const { Asc } = window as any;
    Asc.editor.asc_insertCells(Asc.c_oAscInsertOptions.InsertRows);
  });
  await page.waitForTimeout(900);
  expect(await lire(frame, 'B2', undefined, true)).toEqual([['INCONNUE(A2)']]);
  const [, { cellules }] = await envoyees(page);
  // Récrite par l'éditeur : l'utilisateur n'y a pas touché, et le gras déjà enregistré n'est pas redit.
  const [ligne, colonne] = [feuille.lignes[0].id, feuille.colonnes[1].id];
  expect(cellules).toEqual([{ l: ligne, c: colonne, t: 'n', v: '12.5', f: '=INCONNUE(A2)', r: 'contenu' }]);
});
