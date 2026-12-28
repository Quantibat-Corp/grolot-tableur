import { describe, expect, it } from 'vitest';
import { ecarterCasesVides, ecrireCellule, lireFeuille } from '../../lib/grolot/editeur';
import { enAnglais, enReposant, formuleLisible, memeFormule } from '../../lib/grolot/formules';
import { installerRecopieMatrices } from '../../lib/grolot/recopie-matrices';

/** Contenu posé dans le modèle, tel que l'éditeur le reçoit : saisi, ou donné avec son type. */
class CCellValue {
  constructor(valeur: object) {
    Object.assign(this, valeur);
  }
}
class UndoRedoData_CellValueData {
  constructor(
    public formula: unknown,
    public value: unknown,
  ) {}
}
/** Lecture d'une formule : `FOO(` est illisible, `INCONNUE` une fonction inconnue, `Taux` et `Absent` des noms définis. */
class ParseResult {
  error: unknown = null;
}
class parserFormula {
  constructor(private formule: string) {}
  parse(_locale: boolean, _separateur: boolean, resultat: ParseResult) {
    if (this.formule.startsWith('FOO(')) resultat.error = 'operande';
    if (this.formule.startsWith('INCONNUE')) resultat.error = 'fonction';
    return resultat.error === null;
  }
  get outStack() {
    const noms = this.formule.match(/Taux|Absent/g) ?? [];
    return [null, 1, ...noms.map((nom) => ({ type: 10, getDefName: () => (nom === 'Taux' ? { ref: 'A1' } : null) }))];
  }
}
const cElementType = { name: 10, name3D: 15 };
const MODELE = { CCellValue, UndoRedoData_CellValueData, ParseResult, parserFormula, cElementType };
const ERREURS = {
  c_oAscError: { ID: { FrmlWrongFunctionName: 'fonction', FrmlParenthesesCorrectCount: 'parenthese' } },
};

/** Case du modèle, sa formule de départ sans le signe égal. */
function casier(ecrits: unknown[], formule = '') {
  let presente = formule;
  return {
    worksheet: { getId: () => 'f', workbook: { handlers: { trigger: (nom: string) => ecrits.push(nom) } } },
    getFormula: () => presente,
    cleanText: () => {
      presente = '';
      ecrits.push(null);
    },
    setValue: (v: string) => {
      if (v.startsWith('=')) presente = v.slice(1);
      ecrits.push(v);
    },
    setValueData: ({ value }: any) => {
      presente = '';
      ecrits.push({ ...value });
    },
    _foreach: (fn: (cell: any) => void) => fn({ setQuotePrefix: () => ecrits.push('apostrophe') }),
  };
}

describe('ecrireCellule', () => {
  function ecrire(cellule: Parameters<typeof ecrireCellule>[4], formule = '') {
    const ecrits: unknown[] = [];
    const range = { range: casier(ecrits, formule) };
    ecrireCellule({ Asc: ERREURS, AscCommonExcel: MODELE }, { GetRangeByNumber: () => range }, 0, 0, cellule);
    expect(ecrits.pop()).toBe('cleanCellCache');
    return ecrits;
  }

  it('pose un nombre et un texte selon leur type, jamais comme une saisie', () => {
    expect(ecrire({ t: 'n', v: '17.5' })).toEqual([{ type: 0, number: 17.5 }]);
    for (const v of ['01', '1-2', '02.01', "'Métré"]) expect(ecrire({ t: 's', v })).toEqual([{ type: 1, text: v }]);
  });

  it('garde du texte un texte qui se lirait comme une formule', () => {
    expect(ecrire({ t: 's', v: '=abc' })).toEqual([{ type: 1, text: '=abc' }, 'apostrophe']);
  });

  it('écrit une valeur logique et une erreur sans passer par la langue de l’éditeur', () => {
    for (const v of ['VRAI', 'TRUE', 'true', '1']) expect(ecrire({ t: 'b', v })).toEqual([{ type: 2, number: 1 }]);
    for (const v of ['FAUX', 'FALSE', '0']) expect(ecrire({ t: 'b', v })).toEqual([{ type: 2, number: 0 }]);
    expect(ecrire({ t: 'e', v: '#N/A' })).toEqual([{ type: 3, text: '#N/A' }]);
  });

  it('laisse l’éditeur lire un nombre qui n’en est pas un', () => {
    expect(ecrire({ t: 'n', v: '12 m²' })).toEqual(['12 m²']);
  });

  it('pose une formule, une fonction inconnue comprise, et garde celle qui y est déjà', () => {
    expect(ecrire({ t: 'n', v: '3', f: '=SUM(E3)-SUM(F3)' })).toEqual(['=SUM(E3)-SUM(F3)']);
    expect(ecrire({ t: 'e', v: '#NAME?', f: '=INCONNUE(1)' })).toEqual(['=INCONNUE(1)']);
    expect(ecrire({ t: 'n', v: '3', f: '=[1]Menu!C7' }, '[1]MENU!C7')).toEqual([]);
  });

  it('une formule illisible laisse la valeur de Grolot, jamais la formule précédente', () => {
    expect(ecrire({ t: 'n', v: '3', f: '=FOO(' }, 'A1')).toEqual([{ type: 0, number: 3 }]);
    expect(ecrire({ t: 'n', v: '', f: '=FOO(' }, 'A1')).toEqual([null]);
  });
});

describe('nom défini que le classeur n’a pas', () => {
  const lisible = (f: string, v?: string) => formuleLisible({ Asc: ERREURS, AscCommonExcel: MODELE }, null, { f, v });

  it('garde la valeur enregistrée, sauf si c’était déjà cette erreur', () => {
    expect(lisible('=A1*Taux', '12')).toBe(true);
    expect(lisible('=COUNTA(Absent)', '3')).toBe(false);
    expect(lisible('=A1*Taux*Absent', '3')).toBe(false);
    expect(lisible('=Absent', '#NAME?')).toBe(true);
  });
});

describe('memeFormule', () => {
  it.each([
    ["=somme(a1;'Métré'!b2)", "=SOMME(A1;'MÉTRÉ'!B2)", true],
    ['=IF(A1="Oui",1,0)', '=if(a1="Oui",1,0)', true],
    ['=IF(A1="Oui",1,0)', '=IF(A1="OUI",1,0)', false],
    [`="l'été"&'Lot 1'!A1`, `="l'Été"&'Lot 1'!A1`, false],
    [`="l'été"&'Lot 1'!A1`, `="l'été"&'lot 1'!a1`, true],
    ['="a""b"&A1', '="a""B"&A1', false],
    ["='Métré'!D4", '=métré!D4', true],
    ["='L''étage'!D4", "='L''ÉTAGE'!D4", true],
    ["='Métré'!D4", "='Métré 2'!D4", false],
    [`="'a'"`, '="a"', false],
  ])('%s et %s : %s', (a, b, attendu) => {
    expect(memeFormule(a, b)).toBe(attendu);
  });
});

/** Éditeur en français : virgule décimale, point-virgule entre arguments, noms de fonctions traduits. */
function editeurFrancais() {
  return {
    Asc: ERREURS,
    AscCommon: {
      g_oDefaultCultureInfo: { NumberDecimalSeparator: ',', NumberGroupSeparator: '\u00a0' },
      g_aCultureInfos: { 1033: { NumberDecimalSeparator: '.', NumberGroupSeparator: ',' } },
    },
    AscCommonExcel: { ...MODELE, oFormulaLocaleInfo: { Parse: true, DigitSep: true } },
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
    const setValue = (f: string) => lues.push(lireFormule(win, f));
    const range = { range: { ...casier([]), setValue } };
    ecrireCellule(win, { GetRangeByNumber: () => range }, 0, 0, { t: 'n', v: '', f: '=SUM(7.02,0)+19.28' });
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

  /** Moteur qui recopie une formule comme une saisie : `lues` garde ce qu'il lit, et si c'est comme un collage. */
  function moteur() {
    const lues: unknown[][] = [];
    class Cell {
      setValue(texte: string, _suite?: unknown, colle?: unknown) {
        const formule = texte.startsWith('=');
        lues.push([
          formule ? lireFormule(win, texte) : win.AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator,
          colle,
        ]);
        if (texte === '=PANNE') throw new Error('formule refusée');
      }
      duplicate() {}
    }
    class Range {
      setValue() {}
      promote(texte: string) {
        new Cell().setValue(texte, null, null);
        return 'recopiée';
      }
    }
    const francais = editeurFrancais();
    const win = { ...francais, AscCommonExcel: { ...francais.AscCommonExcel, Cell, Range } };
    return { win, lues, Cell, Range };
  }

  it('une formule que le moteur repose lui-même est lue en anglais ; le reste, dans la langue de l’éditeur', () => {
    const { win, lues, Cell } = moteur();
    const { setValue } = Cell.prototype;
    enReposant(win, () => {
      new Cell().setValue('=SUM(1.5,2)+1', null, null);
      new Cell().setValue('12,5', null, null);
    });
    expect(lues).toEqual([
      [4.5, true],
      [',', null],
    ]);
    expect(() => enReposant(win, () => new Cell().setValue('=PANNE'))).toThrow('formule refusée');
    expect(Cell.prototype.setValue).toBe(setValue);
  });

  it('la recopie du moteur aussi, une fois corrigée ; sans elle, rien ne change', () => {
    const { win, lues, Range } = moteur();
    new Range().promote('=SUM(1.5,2)+1');
    expect(installerRecopieMatrices(win) && installerRecopieMatrices(win)).toBe(true);
    expect(new Range().promote('=SUM(1.5,2)+1')).toBe('recopiée');
    expect(lues).toEqual([
      [null, null],
      [4.5, true],
    ]);
    expect(installerRecopieMatrices({})).toBe(false);
  });
});

/** Feuille du modèle et éditeur réduits à ce que lecture et écriture appellent. */
function classeurFactice() {
  const appels: string[] = [];
  const notes: any[] = [];
  const liens: any[] = [];
  const ws: any = {
    aComments: notes,
    hyperlinkManager: { getAll: () => liens },
    mergeManager: {
      getAll: () => [{ bbox: { r1: 0, c1: 0, r2: 0, c2: 2 } }, { bbox: { r1: 4, c1: 4, r2: 4, c2: 4 } }],
    },
    sheetViews: [{ pane: { topLeftFrozenCell: { getRow0: () => 2, getCol0: () => 1 } } }],
    workbook: {
      getDefaultFont: () => 'Calibri',
      getDefaultSize: () => 11,
      handlers: { trigger() {} },
      maxDigitWidth: 7,
      paddingPlusBorder: 5,
    },
    getIndex: () => 0,
    getId: () => 7,
    getName: () => 'DPGF',
    getHidden: () => false,
    getRowsCount: () => 6,
    getColsCount: () => 3,
    getDefaultHeight: () => null,
    getRowHidden: () => false,
    getColWidth: (c: number) => (c === 1 ? 30.7109375 : -1),
    getColHidden: () => false,
    // Ligne 3 à une hauteur choisie, ligne 4 haute de son seul contenu.
    _getRowNoEmpty: (r: number, fn: (row: any) => void) => {
      const ligne = (haute: boolean, h: number, niveau: number) =>
        fn({ getOutlineLevel: () => niveau, getCustomHeight: () => haute, getHeight: () => h });
      if (r === 2) ligne(true, 40, 0);
      else if (r === 3) ligne(false, 28.5, 2);
      else fn(null);
    },
    _getColNoEmpty: (c: number) => (c === 1 ? { getOutlineLevel: () => 1 } : null),
    getRange3: (r1: number, c1: number) => ({
      _foreachNoEmpty: (fn: (cell: any) => void) =>
        fn({ nRow: 1, nCol: 0, getFormula: () => '', getValueWithoutFormat: () => '12', getType: () => 0, xfs: null }),
      cleanHyperlinks: () => {
        appels.push(`cleanHyperlinks ${r1}:${c1}`);
        const restants = liens.filter((l) => l.bbox.r1 !== r1 || l.bbox.c1 !== c1);
        liens.splice(0, liens.length, ...restants);
      },
      setHyperlink: (lien: any) => liens.push({ bbox: { r1, c1, r2: r1, c2: c1 }, data: lien }),
    }),
  };
  const range = {
    range: {
      worksheet: ws,
      bbox: { r1: 1, c1: 0 },
      cleanText: () => appels.push('cleanText'),
      setValueData: ({ value }: any) => appels.push(`contenu ${value.number ?? value.text}`),
    },
  };
  const commentateur = {
    deleteCommentsRange: () => {
      appels.push('deleteComments');
      notes.splice(0);
    },
    addComment: (note: any) => notes.push(note),
  };
  class Commentaire {
    sText = '';
    nRow = 0;
    nCol = 0;
    asc_putText(t: string) {
      this.sText = t;
    }
    asc_getText() {
      return this.sText;
    }
    asc_putUserName() {}
    asc_putCol(c: number) {
      this.nCol = c;
    }
    asc_putRow(r: number) {
      this.nRow = r;
    }
    asc_putDocumentFlag() {}
  }
  class Hyperlink {
    Ref: unknown = null;
    Hyperlink: string | null = null;
    Location: string | null = null;
    setLocation(l: string) {
      this.Location = l;
    }
    getLocation() {
      return this.Location;
    }
  }
  const win = {
    Asc: {
      editor: { wb: { getWorksheet: () => ({ cellCommentator: commentateur }) } },
      Range: class {},
      asc_CCommentData: Commentaire,
    },
    AscCommonExcel: { ...MODELE, Hyperlink },
  };
  return { appels, ws, win, sheet: { GetRangeByNumber: () => range }, notes, liens };
}

describe('ecrireCellule sans effacer la mise en forme', () => {
  it('vide le contenu sans toucher au format quand la cellule voulue est vide', () => {
    const { appels, sheet, win } = classeurFactice();
    ecrireCellule(win, sheet, 1, 0, null);
    ecrireCellule(win, sheet, 1, 0, { t: 's', v: '' });
    expect(appels).toEqual(['cleanText', 'cleanText']);
  });

  it('réécrit le contenu seul quand Grolot ne décrit pas de style', () => {
    const { appels, sheet, win } = classeurFactice();
    ecrireCellule(win, sheet, 1, 0, { t: 'n', v: '3' });
    expect(appels).toEqual(['contenu 3']);
  });

  it('pose et retire une note et un lien', () => {
    const { sheet, win, ws } = classeurFactice();
    ecrireCellule(win, sheet, 1, 0, { t: 's', v: 'x', n: 'À métrer', h: 'https://exemple.fr' });
    let lue = lireFeuille(ws).cellules.get('1:0');
    expect(lue?.n).toBe('À métrer');
    expect(lue?.h).toBe('https://exemple.fr');
    ecrireCellule(win, sheet, 1, 0, { t: 's', v: 'x', n: '', h: '#Métré!A1' });
    lue = lireFeuille(ws).cellules.get('1:0');
    expect(lue?.n).toBeUndefined();
    expect(lue?.h).toBe('#Métré!A1');
  });
});

describe('lireFeuille', () => {
  it('lit fusions, volets, plan, notes et liens ; une note garde sa cellule vide', () => {
    const { ws, notes, liens } = classeurFactice();
    notes.push({ nRow: 2, nCol: 2, asc_getText: () => 'Voir CCTP' }, { nRow: 0, nCol: 0, bDocument: true, sText: 'x' });
    liens.push({ bbox: { r1: 5, c1: 0, r2: 5, c2: 1 }, data: { Hyperlink: 'https://exemple.fr' } });
    const lue = lireFeuille(ws);
    expect(lue.fusions).toEqual([{ r1: 0, c1: 0, r2: 0, c2: 2 }]);
    expect(lue.volets).toEqual({ l: 2, c: 1 });
    expect([...lue.niveauxLignes]).toEqual([[3, 2]]);
    expect([...lue.hauteurs]).toEqual([[2, 40]]);
    // En caractères, comme Grolot, et non dans l'unité du fichier.
    expect([...lue.largeurs]).toEqual([[1, 30]]);
    expect([...lue.niveauxColonnes]).toEqual([[1, 1]]);
    expect(lue.cellules.get('2:2')).toEqual({ t: 's', v: '', n: 'Voir CCTP' });
    expect(lue.cellules.get('5:1')).toEqual({ t: 's', v: '', h: 'https://exemple.fr' });
    expect([lue.lignes, lue.colonnes]).toEqual([6, 3]);
  });
});

describe('ecarterCasesVides', () => {
  type Case = { r: number; c: number; vide: boolean };
  /** Feuille de `lignes` x `colonnes` dont seules les cases données existent. */
  function feuille(lignes: number, colonnes: number, cases: Case[]) {
    const memoire = () => ({ deleteRange: (_debut: number, _nombre: number) => {} });
    const ws = {
      cellsByCol: Array.from({ length: colonnes }, memoire),
      rowsData: memoire(),
      cellsByColRowsCount: lignes,
      retires: [] as number[][],
      getRowsCount: () => lignes,
      getColsCount: () => colonnes,
      setRowsCount: (n: number) => (lignes = n),
      setColsCount: (n: number) => (colonnes = n),
      getRange3: () => ({
        _foreachNoEmpty: (fn: (cell: any) => void) => {
          for (const { r, c, vide } of cases)
            fn({ nRow: r, nCol: c, isEmptyTextString: () => vide, isFormula: () => false });
        },
      }),
    };
    ws.rowsData.deleteRange = (debut, nombre) => void ws.retires.push([debut, nombre]);
    return ws;
  }
  const colorees = (lignes: number, colonnes: number) =>
    Array.from({ length: lignes * colonnes }, (_, i) => ({ r: Math.floor(i / colonnes), c: i % colonnes, vide: true }));
  const contenu = (r: number, c: number) => ({ r, c, vide: false });
  const ecarter = (ws: ReturnType<typeof feuille>) => {
    ecarterCasesVides({ Asc: { editor: { wbModel: { aWorksheets: [ws] } } } });
    return [ws.getRowsCount(), ws.getColsCount(), ws.cellsByCol.length];
  };

  it('ne touche pas une feuille de taille courante, même mise en forme au-delà de son contenu', () => {
    expect(ecarter(feuille(300, 40, [...colorees(300, 40), contenu(2, 2)]))).toEqual([300, 40, 40]);
  });

  it('colorée sur toutes ses colonnes, garde ses lignes ; sur toutes ses lignes, garde ses colonnes', () => {
    expect(ecarter(feuille(14, 16_384, [...colorees(14, 16_384), contenu(2, 2)]))).toEqual([14, 3, 3]);
    const longue = feuille(50_000, 6, [...colorees(50_000, 6), contenu(9, 2)]);
    expect(ecarter(longue)).toEqual([10, 6, 6]);
    expect(longue.retires).toEqual([[10, 49_990]]);
    expect(longue.cellsByColRowsCount).toBe(10);
  });

  it('colorée partout, s’arrête à son contenu', () => {
    expect(ecarter(feuille(800, 800, [...colorees(800, 800), contenu(399, 299)]))).toEqual([400, 300, 300]);
  });

  it('laisse de côté quelques cases vides tout en bas, pas celles qui suivent le contenu', () => {
    const cases = [contenu(5, 1), { r: 9, c: 1, vide: true }, { r: 1_048_575, c: 1, vide: true }];
    expect(ecarter(feuille(1_048_576, 3, cases))).toEqual([10, 3, 3]);
  });
});
