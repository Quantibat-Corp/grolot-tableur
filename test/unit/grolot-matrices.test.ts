import { describe, expect, it } from 'vitest';
import {
  casesDejaRemplies,
  casesRemplies,
  cederLaPlace,
  deloger,
  lireEtendue,
  matricielles,
  plageDe,
  poserMatricielle,
  poserMatricielles,
  rempliesParLeurFormule,
  viderLaFormule,
} from '../../lib/grolot/matrices';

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

/** Plage du moteur. */
class Plage {
  constructor(
    public c1: number,
    public r1: number,
    public c2: number,
    public r2: number,
  ) {}
}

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

  it('dit quelles cases la même formule remplit depuis une autre, écrite dans le même envoi', () => {
    const tete = ecriture('=_xlfn.SEQUENCE(A2)', '3x1d', 1, 1);
    const suite = ecriture('=SEQUENCE(A2)', undefined, 2, 1);
    const autre = ecriture('=A9', undefined, 3, 1);
    const voisine = ecriture('=SEQUENCE(A2)', undefined, 2, 2);
    const remplie = rempliesParLeurFormule([suite, tete, autre, voisine]);
    expect([tete, suite, autre, voisine, ecriture(undefined, undefined, 2, 1)].map(remplie)).toEqual([
      false,
      true,
      false,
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

  it('retrouve la première case quel que soit l’ordre d’arrivée', () => {
    const f = '=_xlfn.SEQUENCE(A2)';
    const tete = ecriture(f, '3x1d', 1, 1);
    const suites = [ecriture(f, undefined, 2, 1), ecriture(f, undefined, 3, 1)];
    const autre = ecriture('=_xlfn.UNIQUE(A1:A3)', undefined, 0, 4);
    expect(matricielles(win, feuille(), [...suites, tete, autre])).toEqual([tete, autre]);
  });

  it('garde à part une autre formule tapée dans son étendue : elle la gêne, comme une valeur', () => {
    const tete = ecriture('=_xlfn.SEQUENCE(A2)', '3x1d', 1, 1);
    const dedans = ecriture('=_xlfn.UNIQUE(A1:A3)', undefined, 3, 1);
    expect(matricielles(win, feuille(), [ecriture('=_xlfn.SEQUENCE(A2)', undefined, 2, 1), dedans, tete])).toEqual([
      tete,
      dedans,
    ]);
  });

  it('pose d’abord, feuille par feuille, celles qui ont leur place : une formule gênée la prendrait', () => {
    const posees: string[] = [];
    const editeur = {
      Asc: {
        ...win.Asc,
        Range: Plage,
        c_oAscCalculateType: {},
        editor: { wbModel: { dependencyFormulas: {}, calculate: () => posees.push('calcul') } },
      },
      AscCommonExcel: { ...win.AscCommonExcel, CCellWithFormula: class {} },
    };
    const ws = (nom: string) => ({
      workbook: {},
      dynamicArrayManager: { getDynamicRangeByFormula: () => null },
      getRange3: (r1: number, c1: number) => ({
        setValue: (f: string) => posees.push(`${nom} ${r1}:${c1} ${f}`),
      }),
    });
    const [une, autre] = [ws('une'), ws('autre')];
    const f = '=SEQUENCE(2)';
    poserMatricielles(
      editeur,
      [
        [autre, ecriture(f, '2x1d', 0, 0)] as const,
        [une, ecriture(f, '1x1d', 1, 1)] as const,
        [une, ecriture(f, undefined, 0, 3)] as const,
        [une, ecriture(f, '1x3d', 5, 0)] as const,
        [une, ecriture(f, '2x1d', 4, 2)] as const,
      ].map(([feuille, choisie]) => ({ ws: feuille, ...choisie })),
    );
    expect(posees).toEqual([
      'calcul',
      `autre 0:0 ${f}`,
      `une 4:2 ${f}`,
      `une 5:0 ${f}`,
      `une 0:3 ${f}`,
      `une 1:1 ${f}`,
    ]);
  });

  it.each([
    ['tapée sans étendue, une seule valeur : une formule simple', undefined, null, true, [undefined, undefined]],
    ['une seule valeur pour l’instant : elle s’étendra', '1x1d', null, true, ['1x1', undefined]],
    ['la place est libre', '1x1d', '3x1', true, ['3x1', undefined]],
    ['la place est prise', '3x1d', '3x1', false, ['1x1', '3x1']],
    ['étendue fixe', '2x1', '3x1', true, [undefined, undefined]],
  ] as const)('%s', (_cas, etendue, resultat, libre, [posee, voulue]) => {
    const taille = (p?: Plage | null) => p && `${p.r2 - p.r1 + 1}x${p.c2 - p.c1 + 1}`;
    const plage = resultat && new Plage(4, 1, 4, Number(resultat[0]));
    let options: { range?: Plage; beforeSpillRange?: Plage } | undefined;
    const editeur = {
      Asc: { ...win.Asc, Range: Plage },
      AscCommonExcel: { ...win.AscCommonExcel, CCellWithFormula: class {} },
    };
    const ws = {
      workbook: {},
      dynamicArrayManager: { getDynamicRangeByFormula: () => plage, isAutoExpandBBox: () => libre },
      getRange3: () => ({ setValue: (...args: any[]) => (options = args[5]) }),
      _getCellNoEmpty: (_r: number, _c: number, lire: (cell: null) => void) => lire(null),
    };
    poserMatricielle(editeur, ws, 1, 4, '=IF(A1>5,A1:A3,0)', etendue);
    expect([taille(options?.range), taille(options?.beforeSpillRange)]).toEqual([posee, voulue]);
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

  describe('une étendue perd une case au profit d’une autre formule', () => {
    const f = '=_xlfn.SEQUENCE(3)';
    /** Feuille où une formule remplit B1:B3 ; `videes` garde les plages vidées. */
    const ecran = (cm: number | null = 1) => {
      const videes: string[] = [];
      const ref = { r1: 0, c1: 1, r2: 2, c2: 1 };
      const formule = { getFormula: () => f.slice(1), getArrayFormulaRef: () => ref, getCm: () => cm };
      const ws = {
        getRange3: (r1: number, c1: number, r2: number, c2: number) => ({
          cleanText: () => videes.push(`${r1}:${c1} ${r2}:${c2}`),
          _foreachNoEmpty: (voir: (cellule: any) => void) => {
            for (let nRow = Math.max(r1, 0); nRow <= Math.min(r2, 2); nRow += 1)
              if (c1 <= 1 && 1 <= c2) voir({ nRow, nCol: 1, getFormulaParsed: () => formule });
          },
        }),
      };
      return { ws, videes };
    };

    it('à l’écran : vidée, puis à reposer sur sa seule case', () => {
      const { ws, videes } = ecran();
      const prises = [ecriture('=A1:A3', undefined, 1, 1), ecriture('=A1:A3', undefined, 2, 1)];
      expect(deloger(ws, prises)).toEqual([{ ligne: 0, colonne: 1, cellule: { f, m: '1x1d' } }]);
      expect(new Set(videes)).toEqual(new Set(['0:1 2:1']));
    });

    it.each([
      ['récrite dans sa première case', 1, ecriture('=A1:A3', undefined, 0, 1)],
      ['la même formule', 1, ecriture('=SEQUENCE(3)', undefined, 1, 1)],
      ['une étendue fixe', null, ecriture('=A1:A3', undefined, 1, 1)],
      ['une case hors de l’étendue', 1, ecriture('=A1:A3', undefined, 3, 1)],
    ])('%s : rien à reposer', (_titre, cm, prise) => {
      const { ws, videes } = ecran(cm);
      expect([deloger(ws, [prise]), videes]).toEqual([[], []]);
    });

    it('la même formule posée depuis une autre première case : c’est l’autre qui prend la place', () => {
      const [tete, prise] = [ecriture('=SEQUENCE(3)', '3x1d', 1, 1), ecriture('=SEQUENCE(3)', undefined, 2, 1)];
      const { ws } = ecran();
      expect(deloger(ws, [prise], [tete])).toEqual([{ ligne: 0, colonne: 1, cellule: { f, m: '1x1d' } }]);
      expect(deloger(ws, [prise], [ecriture('=SEQUENCE(3)', '3x1d', 0, 1)])).toEqual([]);
      expect(deloger(ws, [prise], [ecriture('=SEQUENCE(3)', '3x1d', 5, 5)])).toEqual([]);
    });

    it('dans la même demande : dite sur sa seule case, l’autre passe avant elle', () => {
      const tete = ecriture(f, '3x1d', 0, 1);
      const etendue = (...autres: ReturnType<typeof ecriture>[]) => cederLaPlace([tete], autres)[0].cellule.m;
      const valeur = { ligne: 2, colonne: 1, cellule: { t: 'n' as const, v: '7', f: undefined, m: undefined } };
      const loin = Array.from({ length: 9 }, (_, rang) => ecriture('=A1', undefined, rang, 5));
      for (const reste of [[], loin]) {
        expect(etendue(ecriture('=A1:A3', undefined, 1, 1), ...reste)).toBe('1x1d');
        expect(etendue(valeur, ...reste)).toBe('1x1d');
        expect(etendue(ecriture('=SEQUENCE(3)', undefined, 1, 1), ...reste)).toBe('3x1d');
        expect(etendue(ecriture(undefined, undefined, 1, 1), ...reste)).toBe('3x1d');
        expect(etendue(ecriture('=A1', undefined, 3, 1), ...reste)).toBe('3x1d');
      }
      const fixe = ecriture(f, '3x1', 0, 1);
      expect(cederLaPlace([fixe], [valeur])).toEqual([fixe]);
    });
  });

  describe('une formule vidée n’emporte pas ce qu’un autre vient d’écrire dans son étendue', () => {
    /** Feuille où une formule tient B1:B3 ; `autres` : ce que ses cases portent maintenant d'autre. */
    const ecran = (autres: Record<number, string>) => {
      const cases = new Map([0, 1, 2].map((ligne) => [ligne, autres[ligne] ?? null]));
      const formule = { getArrayFormulaRef: () => ({ r1: 0, c1: 1, r2: 2, c2: 1 }) };
      const plage = (r1: number, _c1: number, r2: number) => ({
        cleanText: () => {
          for (let ligne = r1; ligne <= r2; ligne += 1) cases.set(ligne, '');
        },
        _foreachNoEmpty: (voir: (cellule: any) => void) => {
          for (const [nRow, v] of cases)
            if (r1 <= nRow && nRow <= r2)
              voir({
                nRow,
                nCol: 1,
                getFormulaParsed: () => (v === null ? formule : null),
                isFormula: () => v === null,
                getValueWithoutFormat: () => v ?? '1',
              });
        },
      });
      return { ws: { getRange3: plage }, cases };
    };

    it.each([
      ['seule dans son étendue', {}, ['', '', '']],
      ['une valeur au milieu', { 1: '5' }, ['', '5', '']],
      ['une valeur au bout', { 2: '5' }, ['', '', '5']],
      ['une case déjà vidée', { 1: '' }, ['', '', '']],
    ])('%s', (_titre, autres, attendues) => {
      const { ws, cases } = ecran(autres);
      viderLaFormule(ws, { r1: 0, c1: 1, r2: 2, c2: 1 });
      expect([...cases.values()]).toEqual(attendues);
    });
  });

  describe('cases déjà remplies par leur formule', () => {
    const f = '=_xlfn.SEQUENCE(3)';
    /** Feuille où une formule de trois lignes tient en B1, étendue ou gênée par une case occupée. */
    const ecran = ({ genee = false, quittee = false } = {}) => {
      const ref = { r1: 0, c1: 1, r2: genee ? 0 : 2, c2: 1 };
      const formule: any = {
        parent: { nRow: 0, nCol: 1 },
        getFormula: () => '_xlfn.SEQUENCE(3)',
        getArrayFormulaRef: () => ref,
        getCm: () => 1,
      };
      const ws: any = {
        workbook: { dependencyFormulas: { getVolatileArrays: () => (genee ? { g: formule } : {}) } },
        dynamicArrayManager: { getDynamicRangeByFormula: () => ({ r1: 0, c1: 1, r2: 2, c2: 1 }) },
        getRange3: (nRow: number, nCol: number) => ({
          getFormula: () => '_xlfn.SEQUENCE(3)',
          _foreachNoEmpty: (voir: (cellule: any) => void) => {
            if (nCol === 1 && nRow <= ref.r2 && !quittee) voir({ nRow, nCol, getFormulaParsed: () => formule });
          },
        }),
      };
      formule.ws = ws;
      return ws;
    };
    const moteur = { ...win, AscCommonExcel: { ...win.AscCommonExcel, CCellWithFormula: class {} } };
    const deja = (ws: unknown, ecritures: ReturnType<typeof ecriture>[], enAttente: typeof ecritures = []) => [
      ...casesDejaRemplies(moteur, ws, ecritures, enAttente),
    ];
    const suite = ecriture(f, undefined, 1, 1);

    it('à l’écran, sauf si cette demande récrit la première', () => {
      expect(deja(ecran(), [suite, ecriture(f, undefined, 0, 1)])).toEqual([]);
      expect(deja(ecran(), [suite])).toEqual(['1:1']);
      expect(deja(ecran(), [ecriture('=A1', undefined, 1, 1), ecriture(f, '3x1d', 2, 1)])).toEqual([]);
    });

    it('par une formule encore à poser', () => {
      expect(deja(ecran({ quittee: true }), [suite], [ecriture(f, '3x1d', 0, 1)])).toEqual(['1:1']);
      expect(deja(ecran({ quittee: true }), [suite])).toEqual([]);
    });

    it('par une formule gênée, qui s’étendra dès qu’elle le pourra', () => {
      expect(deja(ecran({ genee: true }), [suite, ecriture(f, undefined, 3, 1)])).toEqual(['1:1']);
      expect(deja(ecran({ genee: true, quittee: true }), [suite])).toEqual([]);
      expect(deja(ecran({ genee: true }), [suite, ecriture(undefined, undefined, 0, 1)])).toEqual([]);
    });
  });
});
