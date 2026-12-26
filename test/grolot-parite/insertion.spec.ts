// Insertion et suppression de lignes et de colonnes (docs/grolot/parite-tableur.md, famille INS).
import { expect, test } from './banc';
import type { Feuille } from './lib/xlsx';

const base = [
  {
    nom: 'Feuil1',
    lignes: [
      ['Désignation', 'Quantité', 'Prix', 'Total'],
      ['Enduit', 4, 10, { f: 'B2*C2' }],
      ['Peinture', 6, 20, { f: 'B3*C3' }],
      ['Toile', 2, 30, { f: 'B4*C4' }],
      ['Total', null, null, { f: 'SUM(D2:D4)' }],
    ],
  },
];

const colonneA = (f: Feuille, n = 6) =>
  Array.from({ length: n }, (_, i) => f.cellules.get(`A${i + 1}`)?.valeur ?? null);
const ligne1 = (f: Feuille) => ['A', 'B', 'C', 'D', 'E', 'F'].map((c) => f.cellules.get(`${c}1`)?.valeur ?? null);

test.describe('Insertion et suppression', () => {
  test('INS-01 Insérer 1 ligne au-dessus depuis une cellule', async ({ banc }) => {
    const e = await banc.ouvrir('LigneDessus', base);
    const t0 = Date.now();
    await e.menu({ cellule: 'A3' }, 'Insérer 1 ligne au-dessus');
    expect(await e.selection()).toBe('A3');
    const f = (await banc.relire(e, t0)).feuille();
    expect(colonneA(f)).toEqual(['Désignation', 'Enduit', null, 'Peinture', 'Toile', 'Total']);
    expect(f.cellules.get('D6')?.formule).toBe('SUM(D2:D5)');
  });

  test('INS-02 Insérer 1 ligne en dessous depuis une cellule', async ({ banc }) => {
    const e = await banc.ouvrir('LigneDessous', base);
    const t0 = Date.now();
    await e.menu({ cellule: 'A3' }, 'Insérer 1 ligne en dessous');
    expect(await e.selection()).toBe('A4');
    const f = (await banc.relire(e, t0)).feuille();
    expect(colonneA(f)).toEqual(['Désignation', 'Enduit', 'Peinture', null, 'Toile', 'Total']);
    expect(f.cellules.get('D6')?.formule).toBe('SUM(D2:D5)');
  });

  test('INS-03 Insérer 1 colonne à gauche depuis une cellule', async ({ banc }) => {
    const e = await banc.ouvrir('ColonneGauche', base);
    const t0 = Date.now();
    await e.menu({ cellule: 'B2' }, 'Insérer 1 colonne à gauche');
    const f = (await banc.relire(e, t0)).feuille();
    expect(ligne1(f)).toEqual(['Désignation', null, 'Quantité', 'Prix', 'Total', null]);
    expect(f.cellules.get('E2')?.formule).toBe('C2*D2');
  });

  test('INS-04 Insérer 1 colonne à droite depuis une cellule', async ({ banc }) => {
    const e = await banc.ouvrir('ColonneDroite', base);
    const t0 = Date.now();
    await e.menu({ cellule: 'B2' }, 'Insérer 1 colonne à droite');
    expect(await e.selection()).toBe('C2');
    const f = (await banc.relire(e, t0)).feuille();
    expect(ligne1(f)).toEqual(['Désignation', 'Quantité', null, 'Prix', 'Total', null]);
    expect(f.cellules.get('E2')?.formule).toBe('B2*D2');
  });

  test('INS-05 Depuis l’en-tête de ligne, insérer 1 ligne en dessous', async ({ banc }) => {
    const e = await banc.ouvrir('EnteteLigne', base);
    const t0 = Date.now();
    await e.menu({ entete: '2' }, 'Insérer 1 ligne en dessous');
    expect(await e.selection()).toBe('A3:XFD3');
    const f = (await banc.relire(e, t0)).feuille();
    expect(colonneA(f)).toEqual(['Désignation', 'Enduit', null, 'Peinture', 'Toile', 'Total']);
  });

  test('INS-06 Depuis l’en-tête de colonne, insérer 1 colonne à droite', async ({ banc }) => {
    const e = await banc.ouvrir('EnteteColonne', base);
    const t0 = Date.now();
    await e.menu({ entete: 'A' }, 'Insérer 1 colonne à droite');
    const f = (await banc.relire(e, t0)).feuille();
    expect(ligne1(f)).toEqual(['Désignation', null, 'Quantité', 'Prix', 'Total', null]);
  });

  test('INS-07 Deux lignes sélectionnées : insérer 2 lignes en dessous', async ({ banc }) => {
    const e = await banc.ouvrir('DeuxLignes', base);
    const t0 = Date.now();
    await e.selectionner('A2:B3');
    await e.menu({ cellule: 'B3' }, 'Insérer 2 lignes en dessous');
    const f = (await banc.relire(e, t0)).feuille();
    expect(colonneA(f, 7)).toEqual(['Désignation', 'Enduit', 'Peinture', null, null, 'Toile', 'Total']);
    expect(f.cellules.get('D7')?.formule).toBe('SUM(D2:D6)');
  });

  test('INS-08 Supprimer une ligne depuis son en-tête : les formules se resserrent', async ({ banc }) => {
    const e = await banc.ouvrir('SupprimerLigne', base);
    const t0 = Date.now();
    await e.menu({ entete: '3' }, 'Supprimer');
    const f = (await banc.relire(e, t0)).feuille();
    expect(colonneA(f, 5)).toEqual(['Désignation', 'Enduit', 'Toile', 'Total', null]);
    expect(f.cellules.get('D4')?.formule).toBe('SUM(D2:D3)');
    expect(f.cellules.get('D4')?.valeur).toBe(100);
  });

  test('INS-09 Supprimer une colonne depuis son en-tête', async ({ banc }) => {
    const e = await banc.ouvrir('SupprimerColonne', base);
    const t0 = Date.now();
    await e.menu({ entete: 'A' }, 'Supprimer');
    const f = (await banc.relire(e, t0)).feuille();
    expect(ligne1(f)).toEqual(['Quantité', 'Prix', 'Total', null, null, null]);
    expect(f.cellules.get('C2')?.formule).toBe('A2*B2');
  });

  test('INS-10 Supprimer une ligne depuis une cellule : Supprimer > Ligne entière', async ({ banc }) => {
    const e = await banc.ouvrir('SupprimerLigneCellule', base);
    const t0 = Date.now();
    await e.menuChemin({ cellule: 'B3' }, ['Supprimer', 'Ligne entière']);
    const f = (await banc.relire(e, t0)).feuille();
    expect(colonneA(f, 5)).toEqual(['Désignation', 'Enduit', 'Toile', 'Total', null]);
  });

  test('INS-11 Une formule qui pointe une ligne supprimée affiche #REF!', async ({ banc }) => {
    const e = await banc.ouvrir('SupprimerReference', base);
    const t0 = Date.now();
    await e.menu({ entete: 'B' }, 'Supprimer');
    expect(await e.affiche('C2')).toBe('#REF!');
    await banc.relire(e, t0);
  });
});
