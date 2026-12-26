// Formats français de nombre et de date (docs/grolot/parite-tableur.md, famille FMT).
import { expect, serie, test, texte } from './banc';

const vide = [{ nom: 'Feuil1', lignes: [['Valeur']] }];

async function saisir(banc: any, titre: string, valeur: string) {
  const e = await banc.ouvrir(titre, vide);
  const t0 = Date.now();
  await e.cliquer('A2');
  await e.taper(valeur);
  await e.touche('Enter');
  const affiche = texte(await e.affiche('A2'));
  const cellule = (await banc.relire(e, t0)).feuille().cellules.get('A2');
  return { affiche, cellule };
}

test.describe('Formats français', () => {
  test('FMT-01 12,5 saisi est le nombre 12,5', async ({ banc }) => {
    const { affiche, cellule } = await saisir(banc, 'Virgule', '12,5');
    expect(affiche).toBe('12,5');
    expect(cellule?.valeur).toBe(12.5);
  });

  test('FMT-02 1 234,56 saisi avec un espace de milliers est un nombre', async ({ banc }) => {
    const { cellule } = await saisir(banc, 'Milliers', '1 234,56');
    expect(cellule?.valeur).toBe(1234.56);
  });

  test('FMT-03 05/12/2026 saisi est une date jour/mois/année', async ({ banc }) => {
    const { affiche, cellule } = await saisir(banc, 'Date', '05/12/2026');
    expect(affiche).toBe('05/12/2026');
    expect(cellule?.valeur).toBe(serie(2026, 12, 5));
    expect(cellule?.format).toMatch(/d.*m.*y/i);
  });

  test('FMT-04 5/12 saisi est le 5 décembre de l’année en cours', async ({ banc }) => {
    const { cellule } = await saisir(banc, 'DateCourte', '5/12');
    expect(cellule?.valeur).toBe(serie(new Date().getFullYear(), 12, 5));
  });

  test('FMT-05 12,50 € saisi est un montant en euros', async ({ banc }) => {
    const { affiche, cellule } = await saisir(banc, 'Euros', '12,50 €');
    expect(cellule?.valeur).toBe(12.5);
    expect(cellule?.format).toContain('€');
    expect(affiche).toMatch(/^12,50 ?€$/);
  });

  test('FMT-06 15 % saisi est le pourcentage 0,15', async ({ banc }) => {
    const { affiche, cellule } = await saisir(banc, 'Pourcentage', '15%');
    expect(cellule?.valeur).toBe(0.15);
    expect(cellule?.format).toContain('%');
    expect(affiche).toMatch(/^15 ?%$/);
  });

  test('FMT-07 -3,5 saisi est un nombre négatif', async ({ banc }) => {
    const { cellule } = await saisir(banc, 'Negatif', '-3,5');
    expect(cellule?.valeur).toBe(-3.5);
  });

  test('FMT-08 Un format # ##0,00 s’affiche avec l’espace de milliers et la virgule', async ({ banc }) => {
    const e = await banc.ouvrir('AffichageMilliers', [
      { nom: 'Feuil1', lignes: [['Prix'], [{ v: 1234.5, fmt: '#,##0.00' }]] },
    ]);
    expect(texte(await e.affiche('A2'))).toBe('1 234,50');
  });

  test('FMT-09 Une date jj/mm/aaaa d’un fichier s’affiche à la française et se garde', async ({ banc }) => {
    const e = await banc.ouvrir('AffichageDate', [
      { nom: 'Feuil1', lignes: [['Date'], [{ v: serie(2026, 3, 1), fmt: 'dd/mm/yyyy' }], ['x']] },
    ]);
    expect(await e.affiche('A2')).toBe('01/03/2026');
    const t0 = Date.now();
    await e.cliquer('A3');
    await e.taper('y');
    await e.touche('Enter');
    const c = (await banc.relire(e, t0)).feuille().cellules.get('A2');
    expect(c?.valeur).toBe(serie(2026, 3, 1));
    expect(c?.format).toBe('dd/mm/yyyy');
  });

  test('FMT-10 Le bouton pourcentage applique le format sur la sélection', async ({ banc }) => {
    const e = await banc.ouvrir('BoutonPourcent', [{ nom: 'Feuil1', lignes: [['Taux'], [0.2]] }]);
    const t0 = Date.now();
    await e.cliquer('A2');
    await e.outil('id-toolbar-btn-percent-style');
    expect(texte(await e.affiche('A2'))).toMatch(/^20 ?%$/);
    expect((await banc.relire(e, t0)).feuille().cellules.get('A2')?.format).toContain('%');
  });

  test('FMT-11 Un texte qui ressemble à un code (0123) garde son zéro avec l’apostrophe', async ({ banc }) => {
    const { affiche, cellule } = await saisir(banc, 'Apostrophe', "'0123");
    expect(affiche).toBe('0123');
    expect(cellule?.valeur).toBe('0123');
  });
});
