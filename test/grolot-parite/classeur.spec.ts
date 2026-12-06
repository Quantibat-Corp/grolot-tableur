// Synchronisation du classeur Métré et Chiffrage avec l'API (docs/grolot/parite-tableur.md, famille CLA).
// Régression couverte : boucle infinie à l'ouverture du classeur (tableur 1.0.13).
import { expect, test } from './banc';
import { classeurEnregistre } from './lib/api';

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

  test('CLA-01 Le classeur s’ouvre sur le Métré après « Commencer », sans boucle ni erreur', async ({ bureau, banc }) => {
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
      .poll(() => e.frame.evaluate(() => (window as any).Asc.editor.wb.getWorksheet().model.getName()), { timeout: 15_000 })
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
});
