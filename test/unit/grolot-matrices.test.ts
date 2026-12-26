import { describe, expect, it } from 'vitest';
import { casesRemplies, lireEtendue, matricielles, plageDe } from '../../lib/grolot/matrices';

const win = {
  Asc: { c_oAscError: { ID: { FrmlWrongFunctionName: 1, FrmlParenthesesCorrectCount: 2 } } },
  AscCommonExcel: {
    ParseResult: class {
      error: unknown = null;
    },
    parserFormula: class {
      constructor(private formule: string) {}
      parse() {
        return !this.formule.includes('FOO');
      }
    },
  },
};
const ecriture = (f?: string, m?: string, ligne = 0, colonne = 0) => ({
  ligne,
  colonne,
  cellule: { t: 'n' as const, v: '', f, m },
});

describe('formules matricielles', () => {
  it('lit l’étendue sur la première case seulement, et si elle suit le résultat', () => {
    const cell = (nRow: number, cm: number | null) => ({
      nRow,
      nCol: 5,
      getFormulaParsed: () => ({ getArrayFormulaRef: () => ({ r1: 2, c1: 5, r2: 4, c2: 6 }), getCm: () => cm }),
    });
    expect(lireEtendue(cell(2, 1))).toBe('3x2d');
    expect(lireEtendue(cell(2, 0))).toBe('3x2d');
    expect(lireEtendue(cell(2, null))).toBe('3x2');
    expect(lireEtendue(cell(3, 1))).toBeUndefined();
    expect(lireEtendue({ nRow: 2, nCol: 5, getFormulaParsed: () => ({ getArrayFormulaRef: () => null }) })).toBe(
      undefined,
    );
  });

  it('couvre les cases de son étendue ; illisible, la sienne', () => {
    expect(plageDe('3x2d', 2, 5)).toEqual({ r1: 2, c1: 5, r2: 4, c2: 6 });
    expect(plageDe('x', 2, 5)).toEqual({ r1: 2, c1: 5, r2: 2, c2: 5 });
    const remplie = casesRemplies([ecriture('=A1:A3', '3x1d', 2, 5), ecriture('=MAX(A1:A3*2)', '1x1', 9, 9)]);
    expect([remplie(2, 5), remplie(3, 5), remplie(4, 5), remplie(5, 5), remplie(9, 9)]).toEqual([
      false,
      true,
      true,
      false,
      false,
    ]);
  });

  it('reconnaît celles que Grolot a gardées et les fonctions qui s’étendent d’office, si l’éditeur les lit', () => {
    const choisies = [
      ecriture('=MAX(A1:A3*2)', '1x1'),
      ecriture('=_xlfn._xlws.FILTER(A1:A3,A1:A3>1)'),
      ecriture('=IFERROR(_xlfn.UNIQUE(A1:A3),0)'),
    ];
    const autres = [
      ecriture(),
      ecriture('=SUM(A1:A3)'),
      ecriture('=IF(A1="FILTER(x)",1,0)'),
      ecriture('=MYSORT(A1)'),
      ecriture('=FOO(', '2x1'),
    ];
    expect(matricielles(win, null, [...autres, ...choisies])).toEqual(choisies);
  });
});
