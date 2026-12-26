// Saisie et navigation au clavier (docs/grolot/parite-tableur.md, famille SAI).
import { expect, test } from './banc';

const base = [
  {
    nom: 'Feuil1',
    lignes: [
      ['Désignation', 'Quantité', 'Prix'],
      ['Enduit', 4, 10],
      ['Peinture', 6, 20],
      ['Toile', 2, 30],
    ],
  },
];

test.describe('Saisie et clavier', () => {
  test('SAI-01 Entrée valide et descend, Tab valide et va à droite, retour à la colonne de départ', async ({
    banc,
  }) => {
    const e = await banc.ouvrir('Saisie', base);
    const t0 = Date.now();
    await e.cliquer('A5');
    await e.taper('Ponçage');
    await e.touche('Tab');
    expect(await e.celluleActive()).toBe('B5');
    await e.taper('3');
    await e.touche('Tab');
    await e.taper('15');
    await e.touche('Enter');
    expect(await e.celluleActive()).toBe('A6');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('A5')?.valeur).toBe('Ponçage');
    expect(f.cellules.get('B5')?.valeur).toBe(3);
    expect(f.cellules.get('C5')?.valeur).toBe(15);
  });

  test('SAI-02 Flèches déplacent la cellule active, Maj+flèche étend la sélection', async ({ banc }) => {
    const e = await banc.ouvrir('Fleches', base);
    await e.cliquer('A2');
    await e.touche('ArrowRight');
    await e.touche('ArrowDown');
    expect(await e.celluleActive()).toBe('B3');
    await e.touche('Shift+ArrowRight');
    await e.touche('Shift+ArrowDown');
    expect(await e.selection()).toBe('B3:C4');
  });

  test('SAI-03 Échap abandonne la saisie et garde la valeur', async ({ banc }) => {
    const e = await banc.ouvrir('Echap', base);
    await e.cliquer('A2');
    await e.taper('Faux');
    await e.touche('Escape');
    expect(await e.affiche('A2')).toBe('Enduit');
    expect(await e.editionEnCours()).toBe(false);
  });

  test('SAI-04 Taper sur une cellule remplie remplace son contenu', async ({ banc }) => {
    const e = await banc.ouvrir('Remplace', base);
    const t0 = Date.now();
    await e.cliquer('B2');
    await e.taper('9');
    await e.touche('Enter');
    expect((await banc.relire(e, t0)).feuille().cellules.get('B2')?.valeur).toBe(9);
  });

  test('SAI-05 F2 édite la cellule sans effacer, le texte s’ajoute à la fin', async ({ banc }) => {
    const e = await banc.ouvrir('F2', base);
    const t0 = Date.now();
    await e.cliquer('A2');
    await e.touche('F2');
    await e.taper(' fin');
    await e.touche('Enter');
    expect((await banc.relire(e, t0)).feuille().cellules.get('A2')?.valeur).toBe('Enduit fin');
  });

  test('SAI-06 Double-clic entre en édition dans la cellule', async ({ banc }) => {
    const e = await banc.ouvrir('DoubleClic', base);
    await e.cliquer('A3', { double: true });
    expect(await e.editionEnCours()).toBe(true);
    await e.touche('Escape');
  });

  test('SAI-07 Suppr efface le contenu de toute la sélection', async ({ banc }) => {
    const e = await banc.ouvrir('Suppr', base);
    const t0 = Date.now();
    await e.selectionner('B2:C3');
    await e.touche('Delete');
    const f = (await banc.relire(e, t0)).feuille();
    for (const ref of ['B2', 'C2', 'B3', 'C3']) expect(f.cellules.get(ref)?.valeur ?? null).toBeNull();
    expect(f.cellules.get('B4')?.valeur).toBe(2);
  });

  test('SAI-08 Retour arrière vide la cellule et ouvre la saisie', async ({ banc }) => {
    const e = await banc.ouvrir('RetourArriere', base);
    const t0 = Date.now();
    await e.cliquer('A4');
    await e.touche('Backspace');
    await e.taper('Papier');
    await e.touche('Enter');
    expect((await banc.relire(e, t0)).feuille().cellules.get('A4')?.valeur).toBe('Papier');
  });

  test('SAI-09 Cmd+flèche va au bout des données, Cmd+Maj+flèche sélectionne jusqu’au bout', async ({ banc }) => {
    const e = await banc.ouvrir('Bout', base);
    await e.cliquer('A1');
    await e.touche('ControlOrMeta+ArrowDown');
    expect(await e.celluleActive()).toBe('A4');
    await e.touche('ControlOrMeta+Shift+ArrowRight');
    expect(await e.selection()).toBe('A4:C4');
  });

  test('SAI-10 Cmd+Entrée remplit toute la sélection avec la saisie', async ({ banc }) => {
    const e = await banc.ouvrir('RemplirSelection', base);
    const t0 = Date.now();
    await e.selectionner('B2:B4');
    await e.taper('7');
    await e.touche('ControlOrMeta+Enter');
    const f = (await banc.relire(e, t0)).feuille();
    expect([f.cellules.get('B2')?.valeur, f.cellules.get('B3')?.valeur, f.cellules.get('B4')?.valeur]).toEqual([
      7, 7, 7,
    ]);
  });

  test('SAI-11 Option+Entrée insère un saut de ligne dans la cellule', async ({ banc }) => {
    const e = await banc.ouvrir('SautDeLigne', base);
    const t0 = Date.now();
    await e.cliquer('A5');
    await e.taper('Ligne 1');
    await e.touche('Alt+Enter');
    await e.taper('Ligne 2');
    await e.touche('Enter');
    expect((await banc.relire(e, t0)).feuille().cellules.get('A5')?.valeur).toBe('Ligne 1\nLigne 2');
  });

  test('SAI-12 Maj+Entrée et Maj+Tab valident vers le haut et vers la gauche', async ({ banc }) => {
    const e = await banc.ouvrir('Inverse', base);
    await e.cliquer('B3');
    await e.taper('5');
    await e.touche('Shift+Enter');
    expect(await e.celluleActive()).toBe('B2');
    await e.taper('8');
    await e.touche('Shift+Tab');
    expect(await e.celluleActive()).toBe('A2');
    await e.touche('Escape');
  });

  test('SAI-13 Cmd+A sélectionne la plage de données', async ({ banc }) => {
    const e = await banc.ouvrir('ToutSelectionner', base);
    await e.cliquer('B2');
    await e.touche('ControlOrMeta+a');
    expect(await e.selection()).toBe('A1:C4');
  });

  test('SAI-14 La saisie semi-automatique propose la valeur de la colonne, Entrée l’accepte', async ({ banc }) => {
    const e = await banc.ouvrir('SemiAuto', [{ nom: 'Feuil1', lignes: [['Unité'], ['m²'], ['m²'], ['u']] }]);
    await e.cliquer('A5');
    await e.taper('m');
    await e.page.waitForTimeout(500);
    await e.touche('Enter');
    expect(await e.affiche('A5')).toBe('m²');
  });

  test('SAI-15 Une frappe qui diverge de la proposition l’emporte : « ml » reste « ml »', async ({ banc }) => {
    const e = await banc.ouvrir('SemiAutoDiverge', [{ nom: 'Feuil1', lignes: [['Unité'], ['m²'], ['m²'], ['m²']] }]);
    const t0 = Date.now();
    await e.cliquer('A3');
    await e.taper('ml', 15);
    await e.touche('Enter');
    expect((await banc.relire(e, t0)).feuille().cellules.get('A3')?.valeur).toBe('ml');
  });
});
