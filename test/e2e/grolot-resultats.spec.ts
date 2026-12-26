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
    const [lignes, ecrites] = await envoyees(page);
    expect(lignes).toMatchObject({ op: 'lignes.inserer', position: 4 });
    expect(lignes.ids).toHaveLength(2);
    expect(ecrites.cellules.map(({ l, v }: Cellule) => [lignes.ids.indexOf(l), v]).sort()).toEqual([
      [0, '4'],
      [1, '5'],
      [1, 'Dépose'],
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
});
