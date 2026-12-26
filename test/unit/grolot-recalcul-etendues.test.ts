import { describe, expect, it } from 'vitest';
import { installerRecalculEtendues } from '../../lib/grolot/recalcul-etendues';

class Range {
  constructor(
    public c1: number,
    public r1: number,
    public c2: number,
    public r2: number,
  ) {}
}

/**
 * Moteur réduit : `resultats` donne la hauteur demandée par la formule à chaque passage du calcul ; `journal` garde les
 * plages signalées aux formules qui les lisent, « calcul » à chaque passage ; `videes`, les cases vidées avec l'étendue
 * que la formule portait alors, celle que garde l'historique ; `oubliees`, les formules retirées de la liste des gênées ;
 * `reposees`, les feuilles où le moteur les repose, avec les siennes.
 */
function moteur(resultats: number[], { libre = true } = {}) {
  const journal: string[] = [];
  const videes: string[] = [];
  const oubliees: string[] = [];
  const reposees: string[] = [];
  let gestion: { ws: any; auPassage?: () => void };
  class Gestion {
    auPassage?: () => void;
    constructor(public ws: any) {}
    isAutoExpandBBox() {
      return libre;
    }
    getDynamicRangeByFormula(saisie: any) {
      return saisie.resultat ?? null;
    }
    recalculateVolatileArrays() {
      const siennes = Object.keys(this.ws.workbook.dependencyFormulas.getVolatileArrays());
      reposees.push(`${this.ws.getId()} : ${siennes}`);
      this.auPassage?.();
    }
  }
  const cellule: any = { getFormulaParsed: () => cellule.formule, setIsDirty: () => journal.push('à recalculer') };
  const ws: any = {
    getId: () => 'f',
    _getCellNoEmpty: (_r: number, _c: number, suite: (c: any) => void) => suite(cellule),
    _getCell: (r: number, _c: number, suite: (c: any) => void) =>
      suite({ setValue: () => videes.push(`${r} sous ${cellule.formule.ref.r1}:${cellule.formule.ref.r2}`) }),
  };
  gestion = new Gestion(ws);
  ws.dynamicArrayManager = gestion;
  class parserFormula {
    ws = ws;
    parent = { nCol: 1, nRow: 1 };
    ref = new Range(1, 1, 1, 1);
    value: any = null;
    _resizeDynamicArray(nouvelle: Range, _ancienne: Range) {
      this.ref = nouvelle;
    }
    vm: number | null = null;
    aca = false;
    ca = false;
    setVm(marque: number | null) {
      this.vm = marque;
    }
    getListenerId() {
      return 'g';
    }
    getDynamicRef() {
      return this.ref;
    }
    /** Comme le moteur : rien si la formule tient dans une case. */
    _checkAndHandleDynamicArraySizeChange(etendue: Range) {
      if (etendue.r1 === etendue.r2) return;
      const voulue = new Range(1, 1, 1, this.value.getDimensions().row);
      if (voulue.r2 !== etendue.r2) this._resizeDynamicArray(voulue, etendue);
    }
  }
  const formule = new parserFormula();
  cellule.formule = formule;
  class DependencyGraph {
    verrou = false;
    wb = { bUndoChanges: false, bRedoChanges: false };
    genees: Record<string, any> = {};
    getVolatileArrays() {
      return this.genees;
    }
    addToVolatileArrays(formule: any) {
      this.genees[formule.getListenerId()] = formule;
    }
    isLockRecal() {
      return this.verrou;
    }
    endListeningVolatileArray(id: string) {
      delete this.genees[id];
      oubliees.push(id);
    }
    addToChangedRange(feuille: string, p: Range) {
      journal.push(`${feuille} ${p.r1}:${p.r2}`);
    }
    calcTree(fin?: () => void) {
      if (this.verrou) return;
      journal.push('calcul');
      const row = resultats.shift();
      if (row !== undefined) {
        formule.value = { type: 'array', getDimensions: () => ({ row, col: 1 }) };
        formule._checkAndHandleDynamicArraySizeChange(formule.ref);
      }
      fin?.();
    }
  }
  class Workbook {
    checkRemoveMetadataByCmIndex(): unknown {
      return 'retirée';
    }
  }
  const graphe = new DependencyGraph();
  ws.workbook = { dependencyFormulas: graphe, getWorksheetById: (id: string) => (id === 'f' ? ws : null) };
  const win = {
    Asc: { Range, editor: { wbModel: { aWorksheets: [ws] } } },
    AscCommon: { gc_nMaxRow0: 99, gc_nMaxCol0: 9 },
    AscCommonExcel: { parserFormula, DependencyGraph, Workbook, cElementType: { array: 'array' } },
  };
  return { win, graphe, formule, cellule, ws, gestion, journal, videes, oubliees, reposees };
}

describe('installerRecalculEtendues', () => {
  it('reprend le calcul quand une étendue change, une seule fois si elle ne bouge plus', () => {
    const { win, graphe, formule, journal } = moteur([3, 3, 3]);
    expect(installerRecalculEtendues(win)).toBe(true);
    let fins = 0;
    graphe.calcTree(() => (fins += 1));
    expect(formule.ref).toMatchObject({ r1: 1, r2: 3 });
    expect(journal).toEqual(['calcul', 'f 1:3', 'f 1:1', 'calcul']);
    expect(fins).toBe(1);
    journal.length = 0;
    graphe.calcTree();
    expect(journal).toEqual(['calcul']);
  });

  it('laisse à une case une formule gênée par une autre', () => {
    const { win, graphe, formule, journal } = moteur([3], { libre: false });
    installerRecalculEtendues(win);
    graphe.calcTree();
    expect(formule.ref).toMatchObject({ r1: 1, r2: 1 });
    expect(journal).toEqual(['calcul']);
  });

  it('vide les anciennes cases sous leur étendue, que l’annulation rendra', () => {
    const { win, graphe, formule, videes } = moteur([1]);
    installerRecalculEtendues(win);
    formule.ref = new Range(1, 1, 1, 3);
    graphe.calcTree();
    expect(formule.ref).toMatchObject({ r1: 1, r2: 1 });
    expect(videes).toEqual(['1 sous 1:3', '2 sous 1:3', '3 sous 1:3']);
  });

  it('retire la marque d’une formule que plus rien ne gêne, et la fait recalculer', () => {
    const { win, graphe, formule, journal, oubliees } = moteur([]);
    installerRecalculEtendues(win);
    formule.setVm(1);
    Object.assign(formule, { aca: true, ca: true });
    graphe.calcTree();
    expect([formule.vm, oubliees]).toEqual([1, []]);
    Object.assign(formule, { aca: false, ca: false });
    journal.length = 0;
    graphe.calcTree();
    expect([formule.vm, oubliees]).toEqual([null, ['g']]);
    expect(journal).toEqual(['calcul', 'à recalculer', 'f 1:1', 'calcul']);
  });

  it('oublie une formule gênée que l’annulation a remplacée', () => {
    const { win, graphe, formule, cellule, oubliees } = moteur([]);
    installerRecalculEtendues(win);
    formule.setVm(1);
    Object.assign(formule, { aca: true, ca: true });
    cellule.formule = {};
    graphe.calcTree();
    expect([formule.vm, oubliees]).toEqual([1, ['g']]);
  });

  it('repose chaque formule gênée dans sa feuille, jamais dans celle de la saisie', () => {
    const { win, graphe, formule, ws, gestion, reposees, oubliees } = moteur([]);
    installerRecalculEtendues(win);
    const autre = { getId: () => 'autre', workbook: ws.workbook };
    const saisie = Object.assign(Object.create(Object.getPrototypeOf(gestion)), { ws: autre });
    graphe.addToVolatileArrays(formule);
    const retiree = Object.assign(Object.create(formule), { ws: autre, getListenerId: () => 'r' });
    graphe.addToVolatileArrays(retiree);
    saisie.recalculateVolatileArrays();
    expect([reposees, oubliees]).toEqual([['f : g'], ['r']]);
    expect(Object.keys(graphe.getVolatileArrays())).toEqual(['g']);
  });

  it('étend une formule gênée dès que son résultat tient, pas pendant une annulation', () => {
    const { win, graphe, formule, gestion, journal, reposees } = moteur([]);
    installerRecalculEtendues(win);
    formule.setVm(1);
    Object.assign(formule, { aca: true, ca: true });
    gestion.auPassage = () => Object.assign(formule, { aca: false, ca: false, ref: new Range(1, 1, 1, 2) });
    journal.length = 0;
    graphe.wb.bUndoChanges = true;
    graphe.calcTree();
    expect(reposees).toEqual([]);
    graphe.wb.bUndoChanges = false;
    graphe.calcTree();
    expect(reposees).toEqual(['f : g']);
    expect(journal.slice(-2)).toEqual(['f 1:2', 'calcul']);
  });

  it('garde dynamique une formule saisie quand son résultat tient dans sa case', () => {
    const { win, gestion } = moteur([]);
    installerRecalculEtendues(win);
    const saisie = (noms: (string | null)[], extra = {}) =>
      (gestion as any).getDynamicRangeByFormula({
        parent: { nCol: 4, nRow: 2 },
        isParsed: true,
        outStack: noms.map((name) => name && { name }),
        ...extra,
      });
    expect(saisie(['FILTER', null, 'IFERROR'])).toEqual(new Range(4, 2, 4, 2));
    expect(saisie(['FILTER'], { resultat: 'la sienne' })).toBe('la sienne');
    expect([saisie(['SUM']), saisie([null]), saisie(['FILTER'], { isParsed: false })]).toEqual([null, null, null]);
  });

  it('garde la description partagée des formules dynamiques', () => {
    const { win } = moteur([]);
    installerRecalculEtendues(win);
    expect(new win.AscCommonExcel.Workbook().checkRemoveMetadataByCmIndex()).toBeNull();
  });

  it('s’arrête même si deux formules se répondent sans fin', () => {
    const { win, graphe, journal } = moteur(Array.from({ length: 500 }, (_, i) => 2 + (i % 2)));
    installerRecalculEtendues(win);
    graphe.calcTree();
    expect(journal.filter((ligne) => ligne === 'calcul').length).toBeLessThan(50);
  });

  it('respecte le verrou du moteur, ne s’installe qu’une fois, et pas sur un moteur inconnu', () => {
    const { win, graphe, journal } = moteur([3]);
    expect([installerRecalculEtendues(win), installerRecalculEtendues(win)]).toEqual([true, true]);
    graphe.verrou = true;
    graphe.calcTree();
    expect(journal).toEqual([]);
    expect(installerRecalculEtendues({ AscCommonExcel: {} })).toBe(false);
    expect(installerRecalculEtendues(null)).toBe(false);
  });
});
