// Synchronisation du classeur Métré et Chiffrage avec l'API (docs/grolot/parite-tableur.md, famille CLA).
// Régression couverte : boucle infinie à l'ouverture du classeur (tableur 1.0.13).
import { expect, test } from './banc';
import { classeurEnregistre, ecrireParGrolot } from './lib/api';

/** Texte de toutes les cellules enregistrées d'une feuille du classeur. */
// Les saisies libres se font sur la feuille Sheet1 : Métré et Chiffrage sont tenues par Grolot, qui réécrit
// toute cellule hors de leurs colonnes.
const LIBRE = 'Sheet1';

const valeurs = (classeur: any, feuille: string): string[] =>
  (classeur?.feuilles ?? [])
    .filter((f: any) => f.nom === feuille)
    .flatMap((f: any) => (f.cellules ?? []).map((c: any) => String(c.v ?? '')));

test.describe.serial('Classeur Métré et Chiffrage', () => {
  // Les scénarios suivants n'ont de sens que si le classeur s'ouvre (CLA-01).
  let ouvert = false;
  // oxlint-disable-next-line no-empty-pattern -- Playwright exige la déstructuration des fixtures.
  test.beforeEach(({}, info) => {
    if (info.title.startsWith('CLA-01') || ouvert) return;
    info.annotations.push({ type: 'dépend de CLA-01', description: 'le classeur ne s’ouvre pas' });
    test.skip(true, 'le classeur ne s’ouvre pas (CLA-01)');
  });

  test('CLA-01 Le classeur s’ouvre sur le Métré après « Commencer », sans boucle ni erreur', async ({
    bureau,
    banc,
  }) => {
    const debut = Date.now();
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    expect(Date.now() - debut).toBeLessThan(60_000);
    await expect(bureau.page.getByText('Le classeur n’a pas pu s’ouvrir')).toHaveCount(0);
    const nom = await e.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.getName());
    expect(nom).toBe('Métré');
    await e.attendreCalme();
    ouvert = true;
  });

  test('CLA-02 Une saisie dans le classeur est enregistrée dans Grolot', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const nom = LIBRE;
    const marque = `Parité ${Date.now().toString(36)}`;
    const t0 = Date.now();
    await e.cliquer('H3');
    await e.taper(marque);
    await e.touche('Enter');
    await e.attendreEnregistrement(t0);
    expect(valeurs(await classeurEnregistre(banc.etude), nom)).toContain(marque);
  });

  test('CLA-03 Le classeur reste ouvert du Métré au Chiffrage', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await bureau.page.getByText('Chiffrage', { exact: true }).filter({ visible: true }).first().click();
    await bureau.page.waitForURL(/\/chiffrage/);
    await expect
      .poll(() => e.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.getName()), {
        timeout: 15_000,
      })
      .toBe('Chiffrage');
    expect(e.frame.isDetached()).toBe(false);
  });

  test('CLA-04 Une ligne insérée dans le classeur est enregistrée et la saisie suit', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const nom = LIBRE;
    const avant = (await classeurEnregistre(banc.etude)).feuilles.find((f: any) => f.nom === nom).lignes.length;
    const t0 = Date.now();
    await e.menu({ cellule: 'H3' }, 'Insérer 1 ligne au-dessus');
    await e.attendreEnregistrement(t0);
    const apres = (await classeurEnregistre(banc.etude)).feuilles.find((f: any) => f.nom === nom).lignes.length;
    expect(apres).toBe(avant + 1);
  });

  test('CLA-05 Rouvert, le classeur montre la saisie enregistrée', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const textes = await e.frame.evaluate(() => {
      const m = (window as any).Asc.editor.wb.getWorksheet().model;
      const out: string[] = [];
      for (let r = 0; r < 10; r++) out.push(m.getCell3(r, 7).getValueWithFormat());
      return out;
    });
    expect(textes.some((t: string) => t.startsWith('Parité '))).toBe(true);
  });

  const feuilleActive = (e: any) =>
    e.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.getName());

  test('CLA-06 Ajouter une feuille demande son nom ; sans nom valable, rien n’est créé', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    const hote = e.frame.parentFrame()!;
    const nombre = () => e.frame.evaluate(() => (window as any).Asc.editor.asc_getWorksheetsCount());
    const avant = await nombre();
    const dialogue = hote.locator('#grolot-nom-feuille');
    await e.frame.locator('#status-btn-addtab').click();
    await expect(dialogue).toBeVisible();
    await expect(dialogue.getByRole('button', { name: 'Ajouter' })).toBeDisabled();
    await dialogue.getByRole('button', { name: 'Annuler' }).click();
    await expect(dialogue).toHaveCount(0);
    expect(await nombre()).toBe(avant);

    await e.frame.locator('#status-btn-addtab').click();
    await dialogue.locator('input').fill('MÉTRÉ');
    await expect(dialogue.getByText('Une feuille porte déjà ce nom.')).toBeVisible();
    await expect(dialogue.getByRole('button', { name: 'Ajouter' })).toBeDisabled();
    const t0 = Date.now();
    await dialogue.locator('input').fill('Menuiseries');
    await dialogue.locator('input').press('Enter');
    await expect(dialogue).toHaveCount(0);
    await expect.poll(() => feuilleActive(e), { timeout: 10_000 }).toBe('Menuiseries');
    await e.attendreEnregistrement(t0);
    const enregistree = (await classeurEnregistre(banc.etude)).feuilles.find((f: any) => f.nom === 'Menuiseries');
    expect([enregistree?.role, enregistree?.onglet]).toEqual(['libre', 'metre']);
  });

  test('CLA-07 Les noms des feuilles de l’autre onglet sont grisés', async ({ bureau, banc }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    const couleur = (nom: string) =>
      e.frame.locator(`#statusbar_bottom li[data-label="${nom}"] > span`).evaluate((n) => getComputedStyle(n).color);
    await expect.poll(() => couleur('Chiffrage'), { timeout: 10_000 }).toBe('rgb(138, 138, 138)');
    expect(await couleur('Menuiseries')).not.toBe('rgb(138, 138, 138)');
  });

  test('CLA-08 Ouvrir une feuille du Chiffrage fait suivre l’onglet, et le Métré rouvre sa dernière feuille', async ({
    bureau,
    banc,
  }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille('Menuiseries');
    await e.allerFeuille('Chiffrage');
    await bureau.page.waitForURL(/\/chiffrage/);
    await bureau.page.getByText('Métré', { exact: true }).filter({ visible: true }).first().click();
    await bureau.page.waitForURL(/\/metre/);
    await expect.poll(() => feuilleActive(e), { timeout: 15_000 }).toBe('Menuiseries');
  });

  test('CLA-09 Une colonne élargie à la saisie est enregistrée ; Métré naît avec une désignation de 48', async ({
    bureau,
    banc,
  }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.allerFeuille(LIBRE);
    const t0 = Date.now();
    await e.cliquer('K5');
    await e.taper('m2');
    await e.touche('Enter');
    await e.cliquer('J5');
    await e.taper('Fourniture et pose de plaques de plâtre hydrofuges');
    await e.touche('Enter');
    await e.attendreEnregistrement(t0);
    const classeur = await classeurEnregistre(banc.etude);
    const feuille = (nom: string) => (classeur?.feuilles ?? []).find((f: any) => f.nom === nom);
    const colonneJ = (feuille(LIBRE)?.colonnes ?? []).find((c: any) => c.p === 9);
    expect(colonneJ?.w ?? 0).toBeGreaterThan(30);
    expect(colonneJ?.w ?? 0).toBeLessThan(50);
    const designation = (feuille('Métré')?.colonnes ?? []).find((c: any) => c.role === 'designation');
    expect(designation?.w).toBe(48);
  });

  test('CLA-10 Une formule anglaise posée par Grolot (décimal, virgules) est lue dans l’éditeur français', async ({
    bureau,
    banc,
  }) => {
    const e = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await e.attendreCalme();
    await bureau.quitter(banc.etude);
    // A1 de la feuille libre : Grolot (un agent) y pose une formule enregistrée en anglais.
    await ecrireParGrolot(banc.etude, LIBRE, 0, 0, { t: 'n', v: '', f: '=ROUND(SUM(7.02,19.28),2)*1.5' });
    const rouvert = await bureau.ouvrirClasseur(banc.etude, 'metre');
    await rouvert.allerFeuille(LIBRE);
    const lue = await rouvert.cellule('A1');
    expect(lue.formule).toBe('=ROUND(SUM(7.02,19.28),2)*1.5');
    expect(Number(lue.valeur)).toBeCloseTo(39.45, 10);
    // Les réglages de langue de l'utilisateur sont rendus : une saisie française se lit toujours en français.
    const t0 = Date.now();
    await rouvert.cliquer('B1');
    await rouvert.taper('=A1*0,5');
    await rouvert.touche('Enter');
    await rouvert.attendreEnregistrement(t0);
    expect(Number((await rouvert.cellule('B1')).valeur)).toBeCloseTo(19.725, 10);
  });
});
