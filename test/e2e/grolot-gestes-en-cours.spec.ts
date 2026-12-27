import type { Frame, Page } from '@playwright/test';
import {
  appliquer,
  envoyees,
  envoyer,
  feuilleNeuve,
  FICHIER_VIDE,
  lierA,
  lire,
  ouvrir,
  point,
  recus,
  viderRecus,
} from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/** Un geste commencé avant un changement fait ailleurs s'achève sur les cases, la colonne ou la feuille visées. */

const inserer = (axe: 'lignes' | 'colonnes', position: number) => ({
  op: `${axe}.inserer`,
  feuille: 'u',
  position,
  ids: ['neuve'],
});
const retirer = (...ids: string[]) => ({ op: 'lignes.supprimer', feuille: 'u', ids });

test.describe('Grolot : gestes en cours', () => {
  test.describe.configure({ timeout: 120_000 });
  let frame: Frame;

  test.beforeEach(async ({ page, context, l0 }) => {
    l0.allowConsole(/Blocked script execution/);
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    frame = await ouvrir(page, FICHIER_VIDE);
    const textes = Object.fromEntries([1, 2, 3, 4, 5, 6].map((l) => [`${l}:1`, { v: `texte ${l}` }]));
    expect((await lierA(page, [feuilleNeuve('Un', 'u', 0, textes)])).type).toBe('sheet:bound');
    await page.waitForTimeout(600);
    await viderRecus(page);
  });

  const choisir = async (page: Page, l1: number, l2: number, colonne = 0) => {
    const [debut, fin] = [await point(page, frame, l1, colonne), await point(page, frame, l2, colonne)];
    await page.mouse.move(debut.x, debut.y);
    await page.mouse.down();
    await page.mouse.move(fin.x, fin.y, { steps: 4 });
    await page.mouse.up();
  };

  /** Ce que les deux lignes coupées (« texte 3 », « texte 4 ») deviennent en colonne C. */
  for (const [titre, operations, colles, restes] of [
    ['rien d’autre', [], ['texte 3', 'texte 4'], ['texte 1', 'texte 2', 'texte 5', 'texte 6']],
    [
      'une ligne insérée en tête',
      [inserer('lignes', 0)],
      ['texte 3', 'texte 4'],
      ['texte 1', 'texte 2', 'texte 5', 'texte 6'],
    ],
    [
      'une colonne insérée en tête',
      [inserer('colonnes', 0)],
      ['texte 3', 'texte 4'],
      ['texte 1', 'texte 2', 'texte 5', 'texte 6'],
    ],
    ['une ligne au-dessus retirée', [retirer('ul1')], ['texte 3', 'texte 4'], ['texte 2', 'texte 5', 'texte 6']],
    ['une ligne coupée retirée', [retirer('ul3')], ['texte 4'], ['texte 1', 'texte 2', 'texte 5', 'texte 6']],
  ] as const)
    test(`GES-01 : couper, ${titre} ailleurs, coller`, async ({ page }) => {
      await choisir(page, 2, 3);
      await page.keyboard.press('ControlOrMeta+x');
      await page.waitForTimeout(500);
      const cible = await point(page, frame, 7, 2);
      await page.mouse.click(cible.x, cible.y);
      await page.waitForTimeout(300);
      if (operations.length) expect(await appliquer(page, [...operations], 'ailleurs')).toBe('sheet:applied');
      await page.keyboard.press('ControlOrMeta+v');
      await page.waitForTimeout(1200);
      const ecran = await lire(frame, 'A1:E11');
      const colonne = (rang: number) => ecran.map((l) => l[rang]).filter(Boolean);
      const decale = operations.some(({ op }) => op === 'colonnes.inserer') ? 1 : 0;
      expect(colonne(decale)).toEqual([...restes]);
      expect(ecran.flat().filter((v) => (colles as readonly string[]).includes(v))).toEqual([...colles]);
    });

  test('GES-02 : le bord d’une colonne tenu à la souris change la largeur de cette colonne', async ({ page }) => {
    const [b, c, dessous] = [
      await point(page, frame, 0, 1),
      await point(page, frame, 0, 2),
      await point(page, frame, 1, 1),
    ];
    const [bord, entetes] = [(b.x + c.x) / 2, 2 * b.y - dessous.y];
    await page.mouse.move(bord - 20, entetes);
    await page.mouse.move(bord, entetes);
    await page.waitForTimeout(200);
    await page.mouse.down();
    await page.mouse.move(bord + 30, entetes, { steps: 3 });
    const attente = envoyer(page, 'sheet:apply', { operations: [inserer('colonnes', 0)], origine: 'ailleurs' });
    await page.waitForTimeout(1200);
    expect(await recus(page, 'sheet:applied')).toEqual([]);
    await page.mouse.move(bord + 60, entetes, { steps: 3 });
    await page.mouse.up();
    await attente;
    const envois = (await envoyees(page)).filter(({ op }) => op === 'colonne.modifier');
    expect(envois.map(({ colonne }) => colonne)).toEqual(['uc2']);
  });

  test('GES-03 : une plage tenue à la souris suit la ligne insérée ailleurs', async ({ page }) => {
    const [debut, fin] = [await point(page, frame, 1, 0), await point(page, frame, 4, 0)];
    await page.mouse.move(debut.x, debut.y);
    await page.mouse.down();
    await page.mouse.move(fin.x, fin.y, { steps: 3 });
    const attente = envoyer(page, 'sheet:apply', { operations: [inserer('lignes', 0)], origine: 'ailleurs' });
    await page.waitForTimeout(800);
    await page.mouse.up();
    await attente;
    const plages = await frame.evaluate(() => {
      const { selectionRange } = (window as any).Asc.editor.wbModel.getActiveWs();
      return selectionRange.ranges.map((plage: any) => [plage.r1, plage.r2]);
    });
    expect(plages).toEqual([[2, 5]]);
  });

  test('GES-04 : les options d’un collage se ferment quand ses cases changent de place, pas pour une valeur reçue', async ({
    page,
  }) => {
    await choisir(page, 2, 3);
    await page.keyboard.press('ControlOrMeta+c');
    await page.waitForTimeout(400);
    const cible = await point(page, frame, 7, 2);
    await page.mouse.click(cible.x, cible.y);
    await page.keyboard.press('ControlOrMeta+v');
    await page.waitForTimeout(1200);
    const ouvertes = () =>
      frame.evaluate(() => Boolean((window as any).AscCommon.g_specialPasteHelper.showSpecialPasteButton));
    expect(await ouvertes()).toBe(true);
    expect(await appliquer(page, [inserer('lignes', 0)], 'ailleurs')).toBe('sheet:applied');
    expect(await ouvertes()).toBe(false);
    expect((await lire(frame, 'C9:C10')).flat()).toEqual(['texte 3', 'texte 4']);
  });
});
