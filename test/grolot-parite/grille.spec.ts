// Grille bornée et défilement, ajout Grolot comme Google Sheets (docs/grolot/parite-tableur.md, famille GRI).
// Régressions couvertes : rebond de défilement après la colonne Z, ligne fantôme au bout de la grille.
import { expect, test } from './banc';

const base = [
  {
    nom: 'Feuil1',
    lignes: [
      ['Désignation', 'Quantité'],
      ['Enduit', 4],
    ],
  },
];

const vue = (e: any) =>
  e.frame.evaluate(() => {
    const ws = (window as any).Asc.editor.wb.getWorksheet();
    return { r1: ws.visibleRange.r1, r2: ws.visibleRange.r2, c1: ws.visibleRange.c1, c2: ws.visibleRange.c2 };
  });

test.describe('Grille bornée et défilement', () => {
  test('GRI-01 Une feuille courte montre 100 lignes et 26 colonnes', async ({ banc }) => {
    const e = await banc.ouvrir('Grille', base);
    expect(await e.grille()).toEqual({ lignes: 100, colonnes: 26 });
  });

  test('GRI-02 Défiler à droite s’arrête sur Z, sans rebond', async ({ banc }) => {
    const e = await banc.ouvrir('DefilementDroite', base);
    const p = await e.point('C5');
    await e.page.mouse.move(p.x, p.y);
    for (let i = 0; i < 30; i++) await e.page.mouse.wheel(400, 0);
    await e.page.waitForTimeout(800);
    const fin = await vue(e);
    expect(fin.c2).toBeLessThanOrEqual(26);
    // Plus aucun mouvement une fois la molette arrêtée.
    await e.page.waitForTimeout(1200);
    expect(await vue(e)).toEqual(fin);
    expect(await e.grille()).toEqual({ lignes: 100, colonnes: 26 });
  });

  test('GRI-03 Défiler vers le bas s’arrête au bout, « Ajouter 10 lignes » agrandit la grille', async ({ banc }) => {
    const e = await banc.ouvrir('DefilementBas', base);
    const p = await e.point('C5');
    await e.page.mouse.move(p.x, p.y);
    for (let i = 0; i < 40; i++) await e.page.mouse.wheel(0, 600);
    await e.page.waitForTimeout(800);
    const fin = await vue(e);
    expect(fin.r2).toBeLessThanOrEqual(104);
    await e.page.waitForTimeout(1200);
    expect(await vue(e)).toEqual(fin);
    await e.frame.locator('#grolot-ajout').click();
    await e.page.waitForTimeout(500);
    expect((await e.grille()).lignes).toBe(110);
  });

  test('GRI-04 Cmd+↓ dans une colonne vide va à la dernière ligne de la grille', async ({ banc }) => {
    const e = await banc.ouvrir('BoutGrille', base);
    await e.cliquer('D1');
    await e.touche('ControlOrMeta+ArrowDown');
    expect(await e.celluleActive()).toBe('D100');
    expect(await e.grille()).toEqual({ lignes: 100, colonnes: 26 });
  });

  test('GRI-05 La borne de la grille n’est pas écrite dans le fichier', async ({ banc }) => {
    const e = await banc.ouvrir('GrilleFichier', base);
    const t0 = Date.now();
    await e.cliquer('B3');
    await e.taper('6');
    await e.touche('Enter');
    const f = (await banc.relire(e, t0)).feuille();
    expect(Math.max(...f.lignes.keys())).toBeLessThanOrEqual(3);
    expect([...f.cellules.keys()].every((ref) => /^[A-B][1-3]$/.test(ref))).toBe(true);
  });

  test('GRI-06 Une feuille qui dépasse la borne montre toutes ses données', async ({ banc }) => {
    const lignes = Array.from({ length: 130 }, (_, i) => [`Ligne ${i + 1}`]);
    const e = await banc.ouvrir('GrilleLongue', [{ nom: 'Feuil1', lignes }]);
    expect((await e.grille()).lignes).toBeGreaterThanOrEqual(130);
  });

  test('GRI-07 Insérer une colonne agrandit la grille : la colonne Z n’est pas perdue', async ({ banc }) => {
    const e = await banc.ouvrir('GrilleInsertion', base);
    await e.menu({ entete: 'B' }, 'Insérer 1 colonne à droite');
    expect((await e.grille()).colonnes).toBe(27);
  });
});
