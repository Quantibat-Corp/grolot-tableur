import type { Frame, Page } from '@playwright/test';
import {
  appliquer,
  clicDroit,
  envoyees,
  FICHIER_VIDE,
  lier,
  lierA,
  ouvrir,
  saisir,
  viderRecus,
  type Feuille,
} from './lib/grolot-hote';
import { expect, test } from './lib/l0';

/** Onglets rangés ici ou par un autre poste, et menu ouvert sur ce qu'un autre poste retire. */

const feuille = (nom: string, position: number): Feuille => ({
  id: nom.toLowerCase(),
  nom,
  position,
  masquee: false,
  role: 'libre',
  lignes: [{ id: `l${nom}`, p: 0, ps: null, h: null, m: false }],
  colonnes: [{ id: `c${nom}`, p: 0, ps: null, w: null, m: false }],
  cellules: [{ l: `l${nom}`, c: `c${nom}`, t: 's', v: nom }],
});

const onglets = (frame: Frame): Promise<string> =>
  frame.evaluate(() => (window as any).Asc.editor.wbModel.aWorksheets.map((ws: any) => ws.getName()).join(''));

const actif = (frame: Frame): Promise<string> =>
  frame.evaluate(() => (window as any).Asc.editor.wbModel.getActiveWs().getName());

/** Feuilles de l’écran, masquées suivies de `*`. */
const montrees = (frame: Frame): Promise<string> =>
  frame.evaluate(() =>
    (window as any).Asc.editor.wbModel.aWorksheets
      .map((ws: any) => ws.getName() + (ws.getHidden() ? '*' : ''))
      .join(' '),
  );

const onglet = (frame: Frame, nom: string) =>
  frame.locator('#statusbar_bottom li', { hasText: new RegExp(`^${nom}$`) }).first();

const menuOuvert = (frame: Frame) =>
  frame.locator('.dropdown-menu a:visible', { hasText: /^\s*(Supprimer|Delete)\s*$/ });

const glisser = (frame: Frame, depuis: number, vers: number) =>
  frame.evaluate(([de, a]) => (window as any).Asc.editor.asc_moveWorksheet(a, [de]), [depuis, vers]);

async function ouvrirFeuilles(page: Page, noms: string) {
  const frame = await ouvrir(page, FICHIER_VIDE);
  expect((await lierA(page, [...noms].map(feuille))).type).toBe('sheet:bound');
  await envoyees(page);
  await viderRecus(page);
  return frame;
}

test.describe('Grolot : ordre des feuilles', () => {
  test.describe.configure({ timeout: 240_000 });

  test('ORD-01 : une feuille ajoutée ou déplacée par Grolot prend sa place, sans repartir', async ({ page }) => {
    const frame = await ouvrirFeuilles(page, 'ABC');
    const affichee = await actif(frame);
    for (const [operation, attendu] of [
      [{ op: 'feuille.creer', id: 'd', nom: 'D', position: 1, masquee: false, role: 'libre' }, 'ADBC'],
      [{ op: 'feuille.modifier', feuille: 'a', position: 3 }, 'DBCA'],
      [{ op: 'feuille.modifier', feuille: 'c', position: 0 }, 'CDBA'],
      [{ op: 'feuille.modifier', feuille: 'b', position: 2 }, 'CDBA'],
      [{ op: 'feuille.creer', id: 'e', nom: 'E', position: 0, masquee: false, role: 'libre' }, 'ECDBA'],
      [{ op: 'feuille.supprimer', feuille: 'd' }, 'ECBA'],
    ] as const) {
      expect(await appliquer(page, [operation])).toBe('sheet:applied');
      expect(await onglets(frame)).toBe(attendu);
      expect(await actif(frame)).toBe(affichee);
    }
    expect(await envoyees(page)).toEqual([]);
  });

  test('ORD-02 : une feuille glissée part seule, avec celle qui la précède', async ({ page }) => {
    const frame = await ouvrirFeuilles(page, 'ABCD');
    for (const [depuis, vers, attendu, envoi] of [
      [0, 4, 'BCDA', { feuille: 'a', position: 3, apres_feuille: 'd' }],
      [2, 0, 'DBCA', { feuille: 'd', position: 0, apres_feuille: '' }],
    ] as const) {
      await glisser(frame, depuis, vers);
      await page.waitForTimeout(900);
      expect(await onglets(frame)).toBe(attendu);
      expect(await envoyees(page)).toEqual([{ op: 'feuille.modifier', ...envoi }]);
      await viderRecus(page);
    }
    // Ajoutée après l’onglet affiché.
    const affichee = await actif(frame);
    await frame.evaluate(() => (window as any).Asc.editor.asc_addWorksheet('Feuille'));
    const nom = page.frames().map((cadre) => cadre.locator('#grolot-nom-feuille input'));
    await expect.poll(async () => (await Promise.all(nom.map((champ) => champ.count()))).some(Boolean)).toBe(true);
    for (const champ of nom) if (await champ.count()) await champ.fill('N').then(() => champ.press('Enter'));
    await expect.poll(() => onglets(frame)).toBe('DBCA'.replace(affichee, `${affichee}N`));
    await page.waitForTimeout(900);
    const ordre = await onglets(frame);
    const rang = ordre.indexOf('N');
    const [creation] = await envoyees(page);
    expect(creation).toMatchObject({
      op: 'feuille.creer',
      nom: 'N',
      position: rang,
      apres_feuille: rang ? ordre[rang - 1].toLowerCase() : '',
    });
  });

  test('ORD-03 : le menu ouvert sur une ligne qu’un autre retire se ferme ; ailleurs il reste', async ({ page }) => {
    const frame = await ouvrir(page);
    await lier(page, frame);
    const menu = () =>
      frame.evaluate(() => {
        const vue = (window as any).SSE.getController('DocumentHolder').getView('DocumentHolder');
        return Boolean(vue.ssMenu?.isVisible?.());
      });
    await clicDroit(page, frame, 2, 1);
    await expect.poll(menu).toBe(true);
    expect(await appliquer(page, [{ op: 'lignes.supprimer', feuille: 'metre', ids: ['l4'] }])).toBe('sheet:applied');
    await page.waitForTimeout(500);
    expect(await menu()).toBe(true);
    expect(await appliquer(page, [{ op: 'lignes.supprimer', feuille: 'metre', ids: ['l3'] }])).toBe('sheet:applied');
    await expect.poll(menu).toBe(false);
  });

  for (const [titre, operation, attendu] of [
    ['supprimée', { op: 'feuille.supprimer', feuille: 'a' }, 'B D'],
    ['rangée', { op: 'feuille.modifier', feuille: 'd', position: 0 }, 'D A B'],
    ['créée', { op: 'feuille.creer', id: 'e', nom: 'E', position: 0, masquee: false, role: 'libre' }, 'E A B D'],
  ] as const)
    test(`ORD-04 : « Supprimer la feuille ? » retire la feuille demandée, une autre ${titre} ailleurs`, async ({
      page,
    }) => {
      const frame = await ouvrirFeuilles(page, 'ABCD');
      await onglet(frame, 'C').click();
      await onglet(frame, 'C').click({ button: 'right' });
      await menuOuvert(frame).first().click();
      const ok = frame.locator('.asc-window:visible button', { hasText: /^\s*OK\s*$/ }).first();
      await expect(ok).toBeVisible();
      const reponse = appliquer(page, [operation]);
      await page.waitForTimeout(1200);
      expect(await montrees(frame)).toBe('A B C D');
      await ok.click();
      expect(await reponse).toBe('sheet:applied');
      expect(await montrees(frame)).toBe(attendu);
      expect(await envoyees(page)).toEqual([{ op: 'feuille.supprimer', feuille: 'c' }]);
    });

  test('ORD-05 : une feuille masquée se range, ou se crée, sans se montrer ni changer d’onglet', async ({ page }) => {
    const frame = await ouvrir(page, FICHIER_VIDE);
    const feuilles = [...'ABCD'].map(feuille);
    feuilles[1].masquee = true;
    feuilles[3].nom = "L'été";
    expect((await lierA(page, feuilles)).type).toBe('sheet:bound');
    await envoyees(page);
    await viderRecus(page);
    const affichee = await actif(frame);
    for (const [operation, attendu] of [
      [{ op: 'feuille.modifier', feuille: 'b', position: 3 }, "A C L'été B*"],
      [{ op: 'feuille.modifier', feuille: 'b', position: 0 }, "B* A C L'été"],
      [{ op: 'feuille.modifier', feuille: 'd', position: 1 }, "B* L'été A C"],
      [{ op: 'feuille.creer', id: 'e', nom: 'E', position: 1, masquee: true, role: 'libre' }, "B* E* L'été A C"],
      [{ op: 'feuille.modifier', feuille: 'e', masquee: false, position: 0 }, "E B* L'été A C"],
    ] as const) {
      expect(await appliquer(page, [operation])).toBe('sheet:applied');
      expect(await montrees(frame)).toBe(attendu);
      expect(await actif(frame)).toBe(affichee);
    }
    expect(await envoyees(page)).toEqual([]);
    // La vue suit encore : la saisie part sur la feuille ouverte.
    await onglet(frame, 'C').click();
    await saisir(page, frame, [0, 0], 'Z');
    expect(await envoyees(page)).toMatchObject([{ op: 'cellules.ecrire', feuille: 'c', cellules: [{ v: 'Z' }] }]);
  });

  test('ORD-06 : le menu d’un onglet se ferme quand un autre poste change l’ordre des feuilles', async ({ page }) => {
    const frame = await ouvrirFeuilles(page, 'ABCD');
    for (const [operation, ferme] of [
      [{ op: 'cellules.ecrire', feuille: 'c', cellules: [{ l: 'lC', c: 'cC', t: 's', v: 'Z' }] }, false],
      [{ op: 'feuille.modifier', feuille: 'd', position: 0 }, true],
    ] as const) {
      await onglet(frame, 'C').click({ button: 'right' });
      await expect(menuOuvert(frame).first()).toBeVisible();
      expect(await appliquer(page, [operation])).toBe('sheet:applied');
      await page.waitForTimeout(500);
      expect((await menuOuvert(frame).count()) === 0).toBe(ferme);
      await page.keyboard.press('Escape');
    }
  });
});
