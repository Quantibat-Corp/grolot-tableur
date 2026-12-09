import { describe, expect, it } from 'vitest';
import { ecrireCellule, enAnglais, separateurDecimal } from '../../lib/grolot/editeur';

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

/** Éditeur en français : virgule décimale, point-virgule entre arguments, noms de fonctions traduits. */
function editeurFrancais() {
  return {
    AscCommon: {
      g_oDefaultCultureInfo: { NumberDecimalSeparator: ',', NumberGroupSeparator: '\u00a0' },
      g_aCultureInfos: { 1033: { NumberDecimalSeparator: '.', NumberGroupSeparator: ',' } },
    },
    AscCommonExcel: { oFormulaLocaleInfo: { Parse: true, DigitSep: true } },
  };
}

/** Lecture d'une saisie comme l'éditeur la fait, selon ses réglages au moment de l'appel. */
function lireFormule(win: ReturnType<typeof editeurFrancais>, formule: string): number | null {
  const culture = win.AscCommon.g_oDefaultCultureInfo;
  const { Parse, DigitSep } = win.AscCommonExcel.oFormulaLocaleInfo;
  const anglais = !Parse && !DigitSep && culture.NumberDecimalSeparator === '.';
  const somme = /^=SUM\(([\d.]+),([\d.]+)\)\+([\d.]+)$/.exec(formule);
  return anglais && somme ? somme.slice(1).reduce((total, n) => total + Number(n), 0) : null;
}

describe('formule anglaise posée dans un éditeur français', () => {
  it('is read as English and gives the right value', () => {
    const win = editeurFrancais();
    const lues: (number | null)[] = [];
    const range = { Clear() {}, SetValue: (f: string) => lues.push(lireFormule(win, f)) };
    ecrireCellule({}, { GetRangeByNumber: () => range }, 0, 0, { t: 'n', v: '', f: '=SUM(7.02,0)+19.28' }, ',', win);
    expect(lues).toHaveLength(1);
    expect(lues[0]).toBeCloseTo(26.3, 10);
  });

  it('gives the user culture back after the call', () => {
    const win = editeurFrancais();
    const avant = JSON.stringify(win);
    enAnglais(win, () => {
      expect(win.AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator).toBe('.');
      expect(win.AscCommonExcel.oFormulaLocaleInfo).toEqual({ Parse: false, DigitSep: false });
    });
    expect(JSON.stringify(win)).toBe(avant);
  });

  it('gives the user culture back when the editor throws', () => {
    const win = editeurFrancais();
    const avant = JSON.stringify(win);
    expect(() =>
      enAnglais(win, () => {
        throw new Error('formule refusée');
      }),
    ).toThrow('formule refusée');
    expect(JSON.stringify(win)).toBe(avant);
  });

  it('runs the action unchanged when the editor exposes no culture', () => {
    expect(enAnglais(null, () => 4)).toBe(4);
  });
});
