import type { Frame, Page } from '@playwright/test';
import { appliquer, envoyees, lire, ouvrirLie, viderRecus, type Feuille } from './lib/grolot-hote';
import { expect, test } from './lib/l0';
import { buildXlsx } from './lib/ooxml';

/** Ouverture du fichier d'un acheteur, aligné sur le classeur enregistré dans Grolot. */

const LIGNES = [
  ['Désignation', 'Unité', 'Prix'],
  ['Préparation des murs', 'm²', ''],
  ['Peinture des murs', 'm²', ''],
];

const cases = (frame: Frame) => lire(frame, 'A1:C4');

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
  return appliquer(page, operations);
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
    expect(await envoyees(page)).toEqual([]);
    expect(await cases(frame)).toEqual(enregistre);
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

  test('OUV-04 : une feuille mise en forme au-delà de ce que Grolot garde ne perd rien de ce qu’il a', async ({
    page,
  }) => {
    const { frame, feuille } = await ouvrirLie(page, buildXlsx({ rows: LIGNES }));
    const colorer = (plage: string, couleur: number) =>
      frame.evaluate(
        ([adresse, teinte]) => {
          const w = window as any;
          const fond = new w.AscCommonExcel.RgbColor(teinte);
          w.Asc.editor.wbModel.getActiveWs().getRange2(adresse).setFillColor(fond);
        },
        [plage, couleur] as const,
      );
    await colorer('A1:C3', 0xfff2cc);
    const premier = (await envoyees(page)).flatMap((op) => op.cellules ?? []);
    expect(premier.filter(({ s }) => s?.fill)).toHaveLength(9);
    await viderRecus(page);
    await colorer('A1:QH450', 0xfff2cc);
    const suite = (await envoyees(page)).flatMap((op) => op.cellules ?? []);
    const connues = new Set(feuille.lignes.map(({ id }) => id));
    expect(suite.length).toBeGreaterThan(200_000);
    expect(suite.filter(({ l, s }) => connues.has(l) && !s?.fill)).toEqual([]);
  });
});
