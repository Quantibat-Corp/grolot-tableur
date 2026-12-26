// Raccourcis tenus par le menu Édition de l'app de bureau (docs/grolot/parite-tableur.md, famille APP).
// Sur macOS, Cmd+Z, Cmd+Maj+Z, Cmd+X, Cmd+C, Cmd+V et Cmd+A sont des raccourcis du menu de l'app : c'est ce
// chemin, et non la touche reçue par la page, que l'utilisateur emprunte.
import { expect, test } from './banc';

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

test.describe('Raccourcis du menu de l’app', () => {
  // Sous Windows, l'app n'a pas de menu Édition : les raccourcis vont directement au tableur (familles ANN, CC).
  test.skip(process.platform !== 'darwin', 'Menu Édition propre à macOS');

  test('APP-01 Cmd+Z du menu annule la dernière saisie', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('MenuAnnuler', base);
    await e.cliquer('B2');
    await e.taper('99');
    await e.touche('Enter');
    const t0 = Date.now();
    await bureau.raccourciMenu('undo');
    expect(await e.affiche('B2')).toBe('4');
    expect((await banc.relire(e, t0)).feuille().cellules.get('B2')?.valeur).toBe(4);
  });

  test('APP-02 Rétablir du menu (Cmd+Maj+Z) rétablit une saisie annulée au clavier', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('MenuRetablir', base);
    await e.cliquer('B2');
    await e.taper('99');
    await e.touche('Enter');
    await e.touche('ControlOrMeta+z');
    expect(await e.affiche('B2')).toBe('4');
    await bureau.raccourciMenu('redo');
    expect(await e.affiche('B2')).toBe('99');
  });

  test('APP-03 Cmd+C puis Cmd+V du menu copient une plage', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('MenuCopier', base);
    const t0 = Date.now();
    await e.selectionner('A2:B2');
    await bureau.raccourciMenu('copy');
    await e.cliquer('A4');
    await bureau.raccourciMenu('paste');
    const f = (await banc.relire(e, t0)).feuille();
    expect([f.cellules.get('A4')?.valeur, f.cellules.get('B4')?.valeur]).toEqual(['Enduit', 4]);
  });

  test('APP-04 Cmd+X puis Cmd+V du menu déplacent une cellule', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('MenuCouper', base);
    const t0 = Date.now();
    await e.cliquer('A3');
    await bureau.raccourciMenu('cut');
    await e.cliquer('D3');
    await bureau.raccourciMenu('paste');
    const f = (await banc.relire(e, t0)).feuille();
    expect(f.cellules.get('A3')?.valeur ?? null).toBeNull();
    expect(f.cellules.get('D3')?.valeur).toBe('Peinture');
  });

  test('APP-05 Cmd+A du menu sélectionne les données', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('MenuTout', base);
    await e.cliquer('A2');
    await bureau.raccourciMenu('selectall');
    expect(await e.selection()).toBe('A1:B3');
  });

  test('APP-06 Cmd+Z du menu pendant une saisie annule la frappe, pas la feuille', async ({ banc, bureau }) => {
    const e = await banc.ouvrir('MenuAnnulerFrappe', base);
    await e.cliquer('A2');
    await e.touche('F2');
    await e.taper('xyz');
    await bureau.raccourciMenu('undo');
    await e.touche('Enter');
    // Comme au clavier (ANN-08) : la frappe recule, la feuille reste.
    expect(await e.affiche('A2')).toMatch(/^Enduit/);
    expect(await e.affiche('A2')).not.toBe('Enduitxyz');
  });
});
