import type { Frame, Page } from '@playwright/test';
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
  recus,
  saisies,
  viderRecus,
  type Feuille,
} from './lib/grolot-hote';
import { expect, test } from './lib/l0';
import { buildXlsx, type XlsxCell } from './lib/ooxml';

/**
 * Lignes et colonnes insérées ou retirées par Grolot : tout ce qui tient à une case la suit, comme lors du même geste
 * dans le tableur, et rien n'en repart vers Grolot.
 */

const LIGNES = [
  ['Désignation', 'Unité', 'Prix'],
  ['Préparation des murs', 'm²', ''],
  ['Peinture des murs', 'm²', ''],
  ['Peinture des plafonds', 'm²', ''],
];
const LISTE = { ref: 'B4', source: '"m²,ml,U"' };
/** Image d'un pixel. */
const IMAGE =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

const inserer = (feuille: Feuille, axe: 'lignes' | 'colonnes', position: number, ...ids: string[]) => ({
  op: `${axe}.inserer`,
  feuille: feuille.id,
  position,
  ids,
});
const retirer = (feuille: Feuille, axe: 'lignes' | 'colonnes', ...positions: number[]) => ({
  op: `${axe}.supprimer`,
  feuille: feuille.id,
  ids: positions.map((p) => feuille[axe][p].id),
});

/** Case (ligne, colonne) de la note, de la liste et du coin de l'image. */
const places = (frame: Frame) =>
  frame.evaluate(() => {
    const ws = (window as any).Asc.editor.wbModel.getActiveWs();
    const listes = (ws.dataValidations?.elems ?? []).flatMap((e: any) => e.ranges.map((r: any) => [r.r1, r.c1]));
    return {
      notes: ws.aComments.map((c: any) => [c.nRow, c.nCol]),
      listes,
      images: (ws.Drawings ?? []).map((d: any) => [d.from.row, d.from.col]),
    };
  });

/** Classeur lié, une note sur « Peinture des plafonds », une liste sur son unité, une image à son prix. */
async function classeur(page: Page) {
  const ouvert = await ouvrirLie(page, buildXlsx({ rows: LIGNES, list: LISTE }));
  const { frame, feuille } = ouvert;
  const [l, c] = [feuille.lignes[3].id, feuille.colonnes[0].id];
  const note = { l, c, t: 's', v: LIGNES[3][0], n: 'Hauteur à vérifier' };
  expect(await appliquer(page, [{ op: 'cellules.ecrire', feuille: feuille.id, cellules: [note] }])).toBe(
    'sheet:applied',
  );
  await frame.evaluate(
    (src) =>
      new Promise<void>((fin) => {
        const api = (window as any).Asc.editor;
        const builder = (window as any).AscBuilder.Cell.Api;
        api._beforeEvalCommand();
        builder.GetActiveSheet().AddImage(src, 36000 * 5, 36000 * 5, 2, 0, 3, 0);
        api._afterEvalCommand(() => api.onEndBuilderScript(() => fin()));
      }),
    IMAGE,
  );
  await envoyer(page, 'sheet:flush');
  await viderRecus(page);
  expect(await places(frame)).toEqual({ notes: [[3, 0]], listes: [[3, 1]], images: [[3, 2]] });
  return ouvert;
}

test.describe('Grolot : lignes et colonnes insérées ou retirées', () => {
  test.describe.configure({ timeout: 240_000 });

  test('MOU-01 : note, liste et image suivent leur case', async ({ page }) => {
    const { frame, feuille } = await classeur(page);
    expect(await appliquer(page, [inserer(feuille, 'lignes', 1, 'n1', 'n2')])).toBe('sheet:applied');
    expect(await places(frame)).toEqual({ notes: [[5, 0]], listes: [[5, 1]], images: [[5, 2]] });
    expect(await appliquer(page, [inserer(feuille, 'colonnes', 0, 'k1')])).toBe('sheet:applied');
    expect(await places(frame)).toEqual({ notes: [[5, 1]], listes: [[5, 2]], images: [[5, 3]] });
    expect(await appliquer(page, [retirer(feuille, 'lignes', 1, 2), retirer(feuille, 'colonnes', 0)])).toBe(
      'sheet:applied',
    );
    // La colonne de la désignation part avec sa note ; l'unité et le prix avancent.
    expect(await places(frame)).toEqual({ notes: [], listes: [[3, 1]], images: [[3, 2]] });
    expect((await envoyees(page)).filter((op) => op.op !== 'cellules.ecrire')).toEqual([]);
  });

  test('MOU-02 : à l’ouverture, elles suivent les lignes que Grolot a ajoutées ou retirées', async ({ page }) => {
    const { frame } = await ouvrirLie(page, buildXlsx({ rows: LIGNES, list: LISTE }), (lue) => ({
      ...lue,
      lignes: [lue.lignes[0], { id: 'n1', ps: null }, { id: 'n2', ps: null }, ...lue.lignes.slice(2)].map((l, p) => ({
        ...l,
        p,
      })),
      cellules: lue.cellules.filter(({ l }) => l !== lue.lignes[1].id),
    }));
    expect((await lire(frame, 'A1:A5')).flat()).toEqual([LIGNES[0][0], '', '', LIGNES[2][0], LIGNES[3][0]]);
    expect((await places(frame)).listes).toEqual([[4, 1]]);
  });

  test('MOU-03 : un fil de commentaires reste sur sa ligne sans se renvoyer', async ({ page }) => {
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: LIGNES }));
    const fil = {
      id: 'fil',
      feuille: feuille.id,
      ligne: feuille.lignes[2].id,
      colonne: feuille.colonnes[0].id,
      auteur: 'Camille Martin',
      date: '2026-12-18T09:30:00Z',
      texte: 'Vérifier la hauteur',
      resolu: false,
      reponses: [],
    };
    await page.evaluate(
      (fils) => {
        const cadre = document.getElementById('editorFrame') as HTMLIFrameElement;
        cadre.contentWindow!.postMessage({ type: 'host:comments', payload: { fils } }, location.origin);
      },
      [fil],
    );
    await expect.poll(async () => (await places(frame)).notes).toEqual([[2, 0]]);
    await viderRecus(page);
    expect(await appliquer(page, [inserer(feuille, 'lignes', 1, 'n1', 'n2')])).toBe('sheet:applied');
    await page.waitForTimeout(800);
    expect((await places(frame)).notes).toEqual([[4, 0]]);
    expect(await appliquer(page, [{ op: 'lignes.supprimer', feuille: feuille.id, ids: ['n1'] }])).toBe('sheet:applied');
    await page.waitForTimeout(800);
    expect((await places(frame)).notes).toEqual([[3, 0]]);
    expect(await envoyees(page)).toEqual([]);
    const types = await page.evaluate(() => (window as any).__recus.map((m: any) => m.type));
    expect(types.filter((type: string) => type.startsWith('sheet:comment'))).toEqual([]);
    expect(await recus(page, 'sheet:changes')).toEqual([]);
  });

  /** `=A2:A4*2` (ou `=SEQUENCE(A7)`) en B2:B4, un prix en B5 et une formule qui le lit en B6. */
  async function traversee(page: Page, dynamique: boolean) {
    const double = { f: 'A2:A4*2', v: 20, array: 'B2:B4' };
    const rows: XlsxCell[][] = [
      ['Quantité', 'Double'],
      [10, dynamique ? '' : double],
      [20, dynamique ? '' : 40],
      [30, dynamique ? '' : 60],
      ['Prix', 999],
      ['Suite', { f: 'B5+1', v: 1000 }],
      [3, ''],
    ];
    const ouvert = await ouvrirLie(page, buildXlsx({ rows }));
    if (dynamique) {
      const [l, c] = [ouvert.feuille.lignes[1].id, ouvert.feuille.colonnes[1].id];
      const cellules = [{ l, c, t: 'n', v: '', f: '=_xlfn.SEQUENCE(A7)' }];
      expect(await appliquer(page, [{ op: 'cellules.ecrire', feuille: ouvert.feuille.id, cellules }])).toBe(
        'sheet:applied',
      );
    }
    return ouvert;
  }

  for (const [nom, dynamique, demande, attendu] of [
    [
      'une ligne ajoutée au milieu',
      false,
      (f) => inserer(f, 'lignes', 3, 'n1'),
      ['20', '40', '0', '60', '999', '1000'],
    ],
    ['la première ligne retirée', false, (f) => retirer(f, 'lignes', 1), ['40', '60', '999', '1000', '', '']],
    ['une ligne du milieu retirée', false, (f) => retirer(f, 'lignes', 2), ['20', '60', '999', '1000', '', '']],
    ['la dernière ligne retirée', false, (f) => retirer(f, 'lignes', 3), ['20', '40', '999', '1000', '', '']],
    ['toutes ses lignes retirées', false, (f) => retirer(f, 'lignes', 1, 2, 3), ['999', '1000', '', '', '', '']],
    ['dynamique, une ligne ajoutée', true, (f) => inserer(f, 'lignes', 3, 'n1'), ['1', '2', '3', '', '999', '1000']],
    ['dynamique, une ligne retirée', true, (f) => retirer(f, 'lignes', 2), ['#SPILL!', '', '999', '1000', '', '']],
    ['dynamique, la première retirée', true, (f) => retirer(f, 'lignes', 1), ['', '', '999', '1000', '', '']],
  ] as [string, boolean, (feuille: Feuille) => object, string[]][])
    test(`MOU-04 : une formule sur plusieurs cases garde les siennes, ${nom}`, async ({ page }) => {
      const { frame, feuille } = await traversee(page, dynamique);
      expect(await appliquer(page, [demande(feuille)])).toBe('sheet:applied');
      expect((await lire(frame, 'B2:B7')).flat()).toEqual(attendu);
      expect(await saisies(page)).toEqual([]);
      const neuves = await enregistrer(page, true);
      const vide = await ouvrir(page, FICHIER_VIDE);
      expect((await lierA(page, neuves)).type).toBe('sheet:bound');
      expect((await lire(vide, 'B2:B7')).flat()).toEqual(attendu);
    });

  test('MOU-05 : les lignes et colonnes figées restent les mêmes', async ({ page }) => {
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: LIGNES, freeze: { rows: 2, cols: 1 } }));
    const figees = () =>
      frame.evaluate(() => {
        const coin = (window as any).Asc.editor.wbModel.getActiveWs().sheetViews[0].pane?.topLeftFrozenCell;
        return coin ? [coin.getRow0(), coin.getCol0()] : [0, 0];
      });
    for (const [demande, attendu] of [
      [inserer(feuille, 'lignes', 1, 'n1', 'n2'), [4, 1]],
      [inserer(feuille, 'colonnes', 0, 'k1'), [4, 2]],
      [inserer(feuille, 'lignes', 4, 'n3'), [4, 2]],
      [{ op: 'lignes.supprimer', feuille: feuille.id, ids: ['n1', 'n2', feuille.lignes[1].id, 'n3'] }, [1, 2]],
    ] as const) {
      expect(await appliquer(page, [demande])).toBe('sheet:applied');
      expect(await figees()).toEqual(attendu);
    }
    expect(await envoyees(page)).toEqual([]);
  });
});
