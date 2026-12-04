import { describe, expect, it } from 'vitest';
import { ecrireCellule, separateurDecimal } from '../../lib/grolot/editeur';

function feuille() {
  const ecrits: unknown[] = [];
  const range = { Clear() {}, SetValue: (valeur: unknown) => ecrits.push(valeur) };
  return { ecrits, sheet: { GetRangeByNumber: () => range } };
}

describe('ecrireCellule', () => {
  it('writes a number as the editor reads an entry in its language', () => {
    const { ecrits, sheet } = feuille();
    ecrireCellule({}, sheet, 0, 0, { t: 'n', v: '17.5' }, ',');
    ecrireCellule({}, sheet, 0, 0, { t: 'n', v: '12' }, ',');
    expect(ecrits).toEqual(['17,5', '12']);
  });

  it('leaves text and formulas untouched', () => {
    const { ecrits, sheet } = feuille();
    ecrireCellule({}, sheet, 0, 0, { t: 's', v: '02.01' }, ',');
    ecrireCellule({}, sheet, 0, 0, { t: 'n', v: '', f: '=SUM(E3)-SUM(F3)' }, ',');
    expect(ecrits).toEqual(['02.01', '=SUM(E3)-SUM(F3)']);
  });

  it('reads the decimal separator of the editor culture', () => {
    expect(separateurDecimal({ AscCommon: { g_oDefaultCultureInfo: { NumberDecimalSeparator: ',' } } })).toBe(',');
    expect(separateurDecimal(null)).toBe('.');
  });
});
