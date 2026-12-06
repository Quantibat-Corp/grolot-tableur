// Annuler et rétablir (docs/grolot/parite-tableur.md, famille ANN).
import { ecart, expect, test } from './banc';

const base = [
  {
    nom: 'Feuil1',
    lignes: [
      ['Désignation', 'Quantité'],
      ['Enduit', 4],
      ['Peinture', 6],
    ],
  },
];

test.describe('Annuler et rétablir', () => {
  test('ANN-01 Cmd+Z annule la dernière saisie, et le fichier enregistré aussi', async ({ banc }) => {
    const e = await banc.ouvrir('Annuler', base);
    await e.cliquer('B2');
    await e.taper('99');
    await e.touche('Enter');
    const t0 = Date.now();
    await e.touche('Meta+z');
    expect(await e.affiche('B2')).toBe('4');
    expect((await banc.relire(e, t0)).feuille().cellules.get('B2')?.valeur).toBe(4);
  });

  test('ANN-02 Cmd+Maj+Z rétablit ce qui a été annulé', async ({ banc }) => {
    ecart('ANN-02', 'P2', 'Cmd+Maj+Z reçu par le tableur ne rétablit pas : OnlyOffice ne connaît que Cmd+Y, et Rétablir du menu de l’app ne fait rien (APP-02).');
    const e = await banc.ouvrir('Retablir', base);
    await e.cliquer('B2');
    await e.taper('99');
    await e.touche('Enter');
    await e.touche('Meta+z');
    const t0 = Date.now();
    await e.touche('Meta+Shift+z');
    expect(await e.affiche('B2')).toBe('99');
    expect((await banc.relire(e, t0)).feuille().cellules.get('B2')?.valeur).toBe(99);
  });

  test('ANN-03 Cmd+Y rétablit aussi, comme Excel', async ({ banc }) => {
    const e = await banc.ouvrir('RetablirY', base);
    await e.cliquer('B2');
    await e.taper('99');
    await e.touche('Enter');
    await e.touche('Meta+z');
    await e.touche('Meta+y');
    expect(await e.affiche('B2')).toBe('99');
  });

  test('ANN-04 Plusieurs Cmd+Z remontent les saisies dans l’ordre', async ({ banc }) => {
    const e = await banc.ouvrir('AnnulerPlusieurs', base);
    await e.saisir('C2', [['a'], ['b'], ['c']]);
    const t0 = Date.now();
    await e.touche('Meta+z', 2);
    expect(await e.affichees('C2:C4')).toEqual([['a'], [''], ['']]);
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('C2')?.valeur).toBe('a');
    expect(f.cellules.get('C3')?.valeur ?? null).toBeNull();
  });

  test('ANN-05 Cmd+Z annule une insertion de ligne', async ({ banc }) => {
    const e = await banc.ouvrir('AnnulerInsertion', base);
    await e.menu({ cellule: 'A2' }, 'Insérer 1 ligne au-dessus');
    const t0 = Date.now();
    await e.touche('Meta+z');
    expect(await e.affiche('A2')).toBe('Enduit');
    expect((await banc.relire(e, t0)).feuille().cellules.get('A2')?.valeur).toBe('Enduit');
  });

  test('ANN-06 Cmd+Z annule une suppression de colonne', async ({ banc }) => {
    const e = await banc.ouvrir('AnnulerSuppression', base);
    await e.menu({ entete: 'A' }, 'Supprimer');
    const t0 = Date.now();
    await e.touche('Meta+z');
    expect(await e.affiche('A3')).toBe('Peinture');
    expect((await banc.relire(e, t0)).feuille().cellules.get('B3')?.valeur).toBe(6);
  });

  test('ANN-07 Cmd+Z annule un collage', async ({ banc }) => {
    const e = await banc.ouvrir('AnnulerCollage', base);
    await e.selectionner('A2:B2');
    await e.touche('Meta+c');
    await e.cliquer('A3');
    await e.touche('Meta+v');
    expect(await e.affiche('A3')).toBe('Enduit');
    const t0 = Date.now();
    await e.touche('Meta+z');
    expect(await e.affiche('A3')).toBe('Peinture');
    expect((await banc.relire(e, t0)).feuille().cellules.get('B3')?.valeur).toBe(6);
  });

  test('ANN-08 Pendant une saisie, Cmd+Z annule la frappe dans la cellule', async ({ banc }) => {
    const e = await banc.ouvrir('AnnulerFrappe', base);
    await e.cliquer('A2');
    await e.touche('F2');
    await e.taper('xyz');
    await e.touche('Meta+z');
    await e.touche('Enter');
    expect(await e.affiche('A2')).not.toBe('Enduitxyz');
  });
});
