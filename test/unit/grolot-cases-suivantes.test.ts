import { describe, expect, it } from 'vitest';
import { installerCasesSuivantes } from '../../lib/grolot/cases-suivantes';

/** Moteur réduit : une formule, son écoute, et des cases qui se calculent quand on les lit. */
function moteur() {
  const calculees: string[] = [];
  const changees: string[] = [];
  class Formule {
    ecoute = true;
    constructor(private ref: { r1: number; c1: number; r2: number; c2: number } | null) {}
    getArrayFormulaRef() {
      return this.ref;
    }
    checkFirstCellArray() {
      return true;
    }
    removeDependencies() {
      this.ecoute = false;
    }
  }
  class Cell {
    formulaParsed: Formule | null = null;
    aCalculer = false;
    enCalcul = false;
    ws = feuille;
    constructor(
      public nRow: number,
      public nCol: number,
    ) {}
    getIsDirty() {
      return this.aCalculer;
    }
    getIsCalc() {
      return this.enCalcul;
    }
    _checkDirty() {
      if (this.aCalculer) calculees.push(`${this.nRow}:${this.nCol}`);
      this.aCalculer = false;
    }
    setFormulaInternal(nouvelle: Formule | null) {
      this.formulaParsed?.removeDependencies();
      this.formulaParsed = nouvelle;
      return 'posée';
    }
  }
  const cases = new Map<string, Cell>();
  const feuille = {
    workbook: {
      dependencyFormulas: { addToChangedCell: ({ nRow, nCol }: Cell) => changees.push(`${nRow}:${nCol}`) },
    },
    _getCellNoEmpty: (r: number, c: number, lire: (cell?: Cell) => void) => lire(cases.get(`${r}:${c}`)),
  };
  const poser = (formule: Formule, ...places: [number, number][]) =>
    places.map(([r, c]) => {
      const cell = new Cell(r, c);
      cell.formulaParsed = formule;
      cases.set(`${r}:${c}`, cell);
      return cell;
    });
  return { win: { AscCommonExcel: { Cell } }, Formule, poser, calculees, changees };
}

const ETENDUE = { r1: 0, c1: 4, r2: 1, c2: 4 };

describe('Cases qu’une formule étendue remplit', () => {
  it('lue avant la première, une case suivante la fait d’abord calculer', () => {
    const { win, Formule, poser, calculees } = moteur();
    installerCasesSuivantes(win);
    const [premiere, suivante] = poser(new Formule(ETENDUE), [0, 4], [1, 4]);
    premiere.aCalculer = suivante.aCalculer = true;
    suivante._checkDirty();
    expect(calculees).toEqual(['0:4', '1:4']);
    suivante._checkDirty();
    expect(calculees).toHaveLength(2);
  });

  it('ne relance pas une première case en cours de calcul, ni celle d’une autre formule', () => {
    const { win, Formule, poser, calculees } = moteur();
    installerCasesSuivantes(win);
    const [premiere, suivante] = poser(new Formule(ETENDUE), [0, 4], [1, 4]);
    premiere.aCalculer = suivante.aCalculer = true;
    premiere.enCalcul = true;
    suivante._checkDirty();
    expect(calculees).toEqual(['1:4']);
    premiere.enCalcul = false;
    premiere.formulaParsed = new Formule(ETENDUE);
    suivante.aCalculer = true;
    suivante._checkDirty();
    expect(calculees).toEqual(['1:4', '1:4']);
  });

  it('vidée seule, une case suivante laisse à la formule ses lectures ; la première les emporte', () => {
    const { win, Formule, poser } = moteur();
    installerCasesSuivantes(win);
    const formule = new Formule(ETENDUE);
    const [premiere, suivante] = poser(formule, [0, 4], [1, 4]);
    expect(suivante.setFormulaInternal(null)).toBe('posée');
    expect([formule.ecoute, suivante.formulaParsed]).toEqual([true, null]);
    premiere.setFormulaInternal(null);
    expect(formule.ecoute).toBe(false);
  });

  it('vidée ou remplacée, une case suivante fait recalculer ce qui la lit ; reposée telle quelle, non', () => {
    const { win, Formule, poser, changees } = moteur();
    installerCasesSuivantes(win);
    const formule = new Formule(ETENDUE);
    const [premiere, suivante, seule] = [...poser(formule, [0, 4], [1, 4]), ...poser(new Formule(null), [5, 4])];
    suivante.setFormulaInternal(formule);
    premiere.setFormulaInternal(null);
    seule.setFormulaInternal(null);
    expect(changees).toEqual([]);
    suivante.setFormulaInternal(null);
    suivante.setFormulaInternal(formule);
    suivante.setFormulaInternal(new Formule(null));
    expect(changees).toEqual(['1:4', '1:4']);
  });

  it('la même formule reposée dans sa case garde ses lectures', () => {
    const { win, Formule, poser } = moteur();
    installerCasesSuivantes(win);
    const formule = new Formule(ETENDUE);
    const [premiere] = poser(formule, [0, 4]);
    premiere.setFormulaInternal(formule);
    expect(formule.ecoute).toBe(true);
    premiere.setFormulaInternal(new Formule(null));
    expect(formule.ecoute).toBe(false);
  });

  it('une copie de la formule, rendue par une annulation, part avec sa case', () => {
    const { win, Formule, poser } = moteur();
    installerCasesSuivantes(win);
    const copie = new Formule(ETENDUE);
    copie.checkFirstCellArray = () => false;
    const [suivante] = poser(copie, [1, 4]);
    suivante.setFormulaInternal(null);
    expect(copie.ecoute).toBe(false);
  });

  it('s’installe une fois, et pas sur un moteur inconnu', () => {
    const { win } = moteur();
    expect([installerCasesSuivantes(win), installerCasesSuivantes({}), installerCasesSuivantes(null)]).toEqual([
      true,
      false,
      false,
    ]);
    const { _checkDirty } = win.AscCommonExcel.Cell.prototype;
    expect(installerCasesSuivantes(win)).toBe(true);
    expect(win.AscCommonExcel.Cell.prototype._checkDirty).toBe(_checkDirty);
  });
});
