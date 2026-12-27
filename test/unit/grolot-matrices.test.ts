import { describe, expect, it } from 'vitest';
import { casesQuittees, casesRemplies, lireEtendue, matricielles, plageDe } from '../../lib/grolot/matrices';

const win = {
  Asc: { c_oAscError: { ID: { FrmlWrongFunctionName: 1, FrmlParenthesesCorrectCount: 2 } } },
  AscCommonExcel: {
    ParseResult: class {
      error: unknown = null;
    },
    parserFormula: class {
      constructor(private formule: string) {}
      outStack = [];
      parse() {
        return !this.formule.includes('FOO');
      }
    },
    cElementType: { name: 10, name3D: 15 },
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

  /** Feuille dont les cases, par « ligne:colonne », contiennent une valeur ou une formule. */
  const feuille = (cases: Record<string, string> = {}) => ({
    _getCellNoEmpty: (ligne: number, colonne: number, suite: (cell: unknown) => void) => {
      const contenu = cases[`${ligne}:${colonne}`];
      const formule = contenu?.startsWith('=');
      suite(
        contenu === undefined
          ? null
          : { isFormula: () => formule, getFormula: () => contenu.slice(1), getValueWithoutFormat: () => contenu },
      );
    },
  });

  it('retrouve la première case quel que soit l’ordre d’arrivée, dans l’ordre de la feuille', () => {
    const f = '=_xlfn.SEQUENCE(A2)';
    const tete = ecriture(f, '3x1d', 1, 1);
    const suites = [ecriture(f, undefined, 2, 1), ecriture(f, undefined, 3, 1)];
    const autre = ecriture('=_xlfn.UNIQUE(A1:A3)', undefined, 0, 4);
    expect(matricielles(win, feuille(), [...suites, tete, autre])).toEqual([autre, tete]);
  });

  it('une étendue fixe s’arrête au contenu d’une autre case, écrite ou déjà là', () => {
    const f = '=A1:A4*2';
    const etendue = (ecritures: ReturnType<typeof ecriture>[], cases = {}) =>
      matricielles(win, feuille(cases), ecritures).map(({ cellule }) => cellule.m);
    const prix = { ligne: 3, colonne: 1, cellule: { t: 'n' as const, v: '120', f: undefined, m: undefined } };
    expect(etendue([ecriture(f, '4x1', 0, 1)])).toEqual(['4x1']);
    expect(etendue([prix, ecriture(f, '4x1', 0, 1)])).toEqual(['3x1']);
    expect(etendue([ecriture(f, '4x1', 0, 1)], { '1:1': f, '2:1': '999' })).toEqual(['2x1']);
    expect(etendue([ecriture(f, '2x3', 0, 1)], { '0:3': '=B1' })).toEqual(['2x2']);
    expect(etendue([ecriture(f, '4x1d', 0, 1)], { '1:1': '999' })).toEqual(['4x1d']);
  });

  it('reconnaît les cases que la formule a quittées, pas la même formule écrite ailleurs', () => {
    const f = '=_xlfn.SEQUENCE(3,2)';
    const place = (ligne: number, colonne: number, m?: string, formule = f) => ecriture(formule, m, ligne, colonne);
    const tete = place(1, 2, '3x2d');
    // Une ligne insérée entre les deux premières : la dernière n'est plus dans l'étendue.
    const inseree = [tete, place(1, 3), place(3, 2), place(3, 3), place(4, 2), place(4, 3)];
    expect(inseree.filter(casesQuittees(inseree)).map(({ ligne, colonne }) => [ligne, colonne])).toEqual([
      [4, 2],
      [4, 3],
    ]);
    const entiere = [tete, place(1, 3), place(2, 2), place(2, 3), place(3, 2), place(3, 3)];
    expect(entiere.filter(casesQuittees(entiere))).toEqual([]);
    const ailleurs = [...entiere, place(9, 9)];
    expect(ailleurs.filter(casesQuittees(ailleurs))).toEqual([]);
    const autres = [tete, place(7, 2, undefined, '=_xlfn.SEQUENCE(2)'), place(8, 2, '1x1d'), ecriture()];
    expect(autres.filter(casesQuittees(autres))).toEqual([]);
    const sansTete = [place(1, 2), place(2, 2)];
    expect(sansTete.filter(casesQuittees(sansTete))).toEqual([]);
  });
});
