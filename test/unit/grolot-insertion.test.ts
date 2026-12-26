import { describe, expect, it } from 'vitest';
import { adresse } from '../../lib/grolot/adresses';
import { entrees, possible, selectionApres } from '../../lib/grolot/insertion';

const MAX = { lignes: 1048576, colonnes: 16384 };

describe('entrees', () => {
  it('propose au-dessus et en dessous pour un en-tête de ligne, autant de lignes que sélectionnées', () => {
    expect(entrees({ r1: 4, r2: 6, c1: 0, c2: MAX.colonnes - 1 }, 'lignes')).toEqual([
      { axe: 'lignes', sens: 'avant', position: 4, nombre: 3, libelle: 'Insérer 3 lignes au-dessus' },
      { axe: 'lignes', sens: 'apres', position: 7, nombre: 3, libelle: 'Insérer 3 lignes en dessous' },
    ]);
  });

  it('propose à gauche et à droite pour un en-tête de colonne', () => {
    expect(
      entrees({ r1: 0, r2: MAX.lignes - 1, c1: 2, c2: 2 }, 'colonnes').map((e) => [e.libelle, e.position]),
    ).toEqual([
      ['Insérer 1 colonne à gauche', 2],
      ['Insérer 1 colonne à droite', 3],
    ]);
  });

  it('propose les quatre sens pour des cellules', () => {
    expect(entrees({ r1: 4, r2: 4, c1: 1, c2: 2 }, 'cellules').map((e) => e.libelle)).toEqual([
      'Insérer 1 ligne au-dessus',
      'Insérer 1 ligne en dessous',
      'Insérer 2 colonnes à gauche',
      'Insérer 2 colonnes à droite',
    ]);
  });
});

describe('possible', () => {
  it('refuse une insertion qui dépasserait les limites du format', () => {
    expect(possible({ axe: 'lignes', position: 5, nombre: 2 }, MAX, 100)).toBe(true);
    expect(possible({ axe: 'lignes', position: 5, nombre: 2 }, MAX, MAX.lignes - 1)).toBe(false);
    expect(possible({ axe: 'colonnes', position: MAX.colonnes, nombre: 1 }, MAX, 3)).toBe(false);
  });
});

describe('selectionApres', () => {
  it('sélectionne les lignes créées, entières depuis un en-tête', () => {
    expect(
      selectionApres({ axe: 'lignes', position: 7, nombre: 3 }, { r1: 4, r2: 6, c1: 0, c2: 0 }, 'lignes', MAX),
    ).toEqual({
      r1: 7,
      r2: 9,
      c1: 0,
      c2: MAX.colonnes - 1,
    });
  });

  it('garde les colonnes sélectionnées depuis des cellules', () => {
    expect(
      selectionApres({ axe: 'lignes', position: 4, nombre: 1 }, { r1: 4, r2: 4, c1: 1, c2: 2 }, 'cellules', MAX),
    ).toEqual({
      r1: 4,
      r2: 4,
      c1: 1,
      c2: 2,
    });
    expect(
      selectionApres({ axe: 'colonnes', position: 3, nombre: 2 }, { r1: 4, r2: 5, c1: 1, c2: 2 }, 'cellules', MAX),
    ).toEqual({
      r1: 4,
      r2: 5,
      c1: 3,
      c2: 4,
    });
  });
});

describe('adresse', () => {
  it('écrit des lignes entières, des colonnes entières ou des cellules', () => {
    expect(adresse({ r1: 7, r2: 9, c1: 0, c2: MAX.colonnes - 1 }, MAX)).toBe('8:10');
    expect(adresse({ r1: 0, r2: MAX.lignes - 1, c1: 26, c2: 27 }, MAX)).toBe('AA:AB');
    expect(adresse({ r1: 4, r2: 5, c1: 1, c2: 2 }, MAX)).toBe('B5:C6');
  });
});
