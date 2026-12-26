import type { Frame, Page } from '@playwright/test';
import { envoyer, ouvrir, recus, viderRecus } from './lib/grolot-hote';
import { expect, test } from './lib/l0';
import { buildXlsx, toBase64 } from './lib/ooxml';

/** Ouverture du fichier d'un acheteur, aligné sur le classeur enregistré dans Grolot. */

const LIGNES = [
  ['Désignation', 'Unité', 'Prix'],
  ['Préparation des murs', 'm²', ''],
  ['Peinture des murs', 'm²', ''],
];

type Feuille = { id: string; lignes: any[]; colonnes: any[]; cellules: any[] } & Record<string, unknown>;

const reponse = async (page: Page, type: string, payload: unknown = {}) =>
  (await envoyer(page, type, payload as never)) as { type: string; payload: any };

/** Ouvre le fichier et le lie à ses feuilles telles que Grolot les a lues, puis `enregistrees`. */
async function ouvrirLie(
  page: Page,
  fichier: Uint8Array,
  enregistrees: (feuille: Feuille) => Feuille = (feuille) => feuille,
) {
  const frame = await ouvrir(page, { fileName: 'Classeur.xlsx', b64: toBase64(fichier) });
  const lues = (await reponse(page, 'sheet:snapshot')).payload.feuilles as Feuille[];
  const places = (liste: any[]) => liste.map((item, p) => ({ ...item, p, ps: p }));
  const feuilles = lues.map((lue, position) =>
    enregistrees({ ...lue, position, lignes: places(lue.lignes), colonnes: places(lue.colonnes) }),
  );
  const { type } = await reponse(page, 'sheet:bind', { instantane: { id: 'classeur', version: 1, feuilles } });
  expect(type).toBe('sheet:bound');
  await envoyer(page, 'sheet:flush');
  await viderRecus(page);
  return { frame, feuille: feuilles[0] };
}

const cases = (frame: Frame) =>
  frame.evaluate(() => {
    const ws = (window as any).Asc.editor.wbModel.getActiveWs();
    return [0, 1, 2, 3].map((r) => [0, 1, 2].map((c) => ws.getCell3(r, c).getValueWithoutFormat()));
  });

/** Une ligne de Grolot s'insère et reçoit sa valeur. */
async function inserer(page: Page, feuille: Feuille) {
  const operations = [
    { op: 'lignes.inserer', feuille: feuille.id, position: 1, ids: ['neuve'] },
    {
      op: 'cellules.ecrire',
      feuille: feuille.id,
      cellules: [{ l: 'neuve', c: feuille.colonnes[0].id, t: 's', v: 'Lessivage' }],
    },
  ];
  return (await reponse(page, 'sheet:apply', { operations })).type;
}

test.describe('Grolot : ouverture du fichier de l’acheteur', () => {
  test.describe.configure({ timeout: 90_000 });

  test('OUV-01 : annuler juste après l’ouverture ne rend pas le fichier d’origine', async ({ page }) => {
    const { frame } = await ouvrirLie(page, buildXlsx({ rows: LIGNES }), (feuille) => {
      const [entete, retiree, gardee] = feuille.lignes;
      const prix = { l: gardee.id, c: feuille.colonnes[2].id, t: 'n', v: '12.5' };
      return {
        ...feuille,
        lignes: [entete, { ...gardee, p: 1 }],
        cellules: [...feuille.cellules.filter(({ l }) => l !== retiree.id), prix],
      };
    });
    const enregistre = [LIGNES[0], ['Peinture des murs', 'm²', '12.5'], ['', '', ''], ['', '', '']];
    expect(await cases(frame)).toEqual(enregistre);
    for (let i = 0; i < 4; i++) await frame.evaluate(() => (window as any).Asc.editor.asc_Undo());
    await envoyer(page, 'sheet:flush');
    expect(await cases(frame)).toEqual(enregistre);
    expect(await recus(page, 'sheet:changes')).toEqual([]);
  });

  test('OUV-02 : un fichier qui descend à la dernière ligne possible s’ouvre et se met à jour', async ({ page }) => {
    const fichier = buildXlsx({ rows: LIGNES, blanks: { rows: [1_048_575, 1_048_576], cols: 3 } });
    // Classeur enregistré sur son contenu : les lignes vides du fichier se retirent à l'ouverture.
    const { frame, feuille } = await ouvrirLie(page, fichier, (lue) => ({
      ...lue,
      lignes: lue.lignes.slice(0, 3),
      cellules: lue.cellules.filter(({ l }) => lue.lignes.slice(0, 3).some(({ id }) => id === l)),
    }));
    expect(await inserer(page, feuille)).toBe('sheet:applied');
    expect(await cases(frame)).toEqual([LIGNES[0], ['Lessivage', '', ''], LIGNES[1], LIGNES[2]]);
  });

  test('OUV-03 : un fichier coloré sur toutes ses colonnes s’ouvre et se met à jour', async ({ page }) => {
    const rows = Array.from({ length: 14 }, (_, i) => i + 1);
    const fichier = buildXlsx({ rows: LIGNES, blanks: { rows, cols: 16_384 } });
    const { frame, feuille } = await ouvrirLie(page, fichier);
    expect(feuille.colonnes).toHaveLength(3);
    expect(feuille.lignes).toHaveLength(14);
    expect(await inserer(page, feuille)).toBe('sheet:applied');
    expect(await cases(frame)).toEqual([LIGNES[0], ['Lessivage', '', ''], LIGNES[1], LIGNES[2]]);
  });
});
