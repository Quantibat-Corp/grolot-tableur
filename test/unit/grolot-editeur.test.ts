import { describe, expect, it } from 'vitest';
import { ecrireCellule, enAnglais, lireFeuille, separateurDecimal } from '../../lib/grolot/editeur';

function feuille() {
  const ecrits: unknown[] = [];
  const range = { range: { cleanText() {} }, SetValue: (valeur: unknown) => ecrits.push(valeur) };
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
    const range = { range: { cleanText() {} }, SetValue: (f: string) => lues.push(lireFormule(win, f)) };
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
    workbook: { getDefaultFont: () => 'Calibri', getDefaultSize: () => 11 },
    getIndex: () => 0,
    getId: () => 7,
    getName: () => 'DPGF',
    getHidden: () => false,
    getRowsCount: () => 6,
    getColsCount: () => 3,
    getDefaultHeight: () => 15,
    getRowHeight: () => 15,
    getRowHidden: () => false,
    getColWidth: () => 0,
    getColHidden: () => false,
    _getRowNoEmpty: (r: number, fn: (row: any) => void) => fn(r === 3 ? { getOutlineLevel: () => 2 } : null),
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
    },
    SetValue: (v: string) => appels.push(`SetValue ${v}`),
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
    AscCommonExcel: { Hyperlink },
  };
  return { appels, ws, win, sheet: { GetRangeByNumber: () => range }, notes, liens };
}

describe('ecrireCellule sans effacer la mise en forme', () => {
  it('vide le contenu sans toucher au format quand la cellule voulue est vide', () => {
    const { appels, sheet, win } = classeurFactice();
    ecrireCellule({}, sheet, 1, 0, null, '.', win);
    ecrireCellule({}, sheet, 1, 0, { t: 's', v: '' }, '.', win);
    expect(appels).toEqual(['cleanText', 'cleanText']);
  });

  it('réécrit le contenu seul quand Grolot ne décrit pas de style', () => {
    const { appels, sheet, win } = classeurFactice();
    ecrireCellule({}, sheet, 1, 0, { t: 'n', v: '3' }, '.', win);
    expect(appels).toEqual(['SetValue 3']);
  });

  it('pose et retire une note et un lien', () => {
    const { sheet, win, ws } = classeurFactice();
    ecrireCellule({}, sheet, 1, 0, { t: 's', v: 'x', n: 'À métrer', h: 'https://exemple.fr' }, '.', win);
    let lue = lireFeuille(ws).cellules.get('1:0');
    expect(lue?.n).toBe('À métrer');
    expect(lue?.h).toBe('https://exemple.fr');
    ecrireCellule({}, sheet, 1, 0, { t: 's', v: 'x', n: '', h: '#Métré!A1' }, '.', win);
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
    expect([...lue.niveauxColonnes]).toEqual([[1, 1]]);
    expect(lue.cellules.get('2:2')).toEqual({ t: 's', v: '', n: 'Voir CCTP' });
    expect(lue.cellules.get('5:1')).toEqual({ t: 's', v: '', h: 'https://exemple.fr' });
    expect([lue.lignes, lue.colonnes]).toEqual([6, 3]);
  });
});
