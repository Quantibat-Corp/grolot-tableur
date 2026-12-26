import type { Frame, Page } from '@playwright/test';
import { appliquer, envoyees, envoyer, lire, ouvrirLie, recus, viderRecus, type Feuille } from './lib/grolot-hote';
import { expect, test } from './lib/l0';
import { buildXlsx } from './lib/ooxml';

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
});
