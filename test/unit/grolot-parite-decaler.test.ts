import { describe, expect, it } from 'vitest';
import { decaler } from '../grolot-parite/lib/xlsx';

describe('decaler (formules partagées du lecteur xlsx du banc de parité)', () => {
  it('décale les références relatives et garde les absolues', () => {
    expect(decaler('TEXT(C2, B2)', 1, 0)).toBe('TEXT(C3, B3)');
    expect(decaler('SUM($A1:B$2)', 2, 1)).toBe('SUM($A3:C$2)');
  });
  it('décale une référence vers une autre feuille, pas un nom de fonction ni une chaîne', () => {
    expect(decaler('Feuil1!A1+LOG10(A1)&"A1"', 1, 0)).toBe('Feuil1!A2+LOG10(A2)&"A1"');
  });
});
