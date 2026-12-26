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
 * que la formule portait alors, celle que garde l'historique ; `oubliees`, les formules retirées de la liste des gênées.
 */
function moteur(resultats: number[], { libre = true } = {}) {
  const journal: string[] = [];
  const videes: string[] = [];
  const oubliees: string[] = [];
  const cellule: any = { getFormulaParsed: () => cellule.formule, setIsDirty: () => journal.push('à recalculer') };
  const ws: any = {
    getId: () => 'f',
    dynamicArrayManager: { isAutoExpandBBox: () => libre },
    _getCellNoEmpty: (_r: number, _c: number, suite: (c: any) => void) => suite(cellule),
    _getCell: (r: number, _c: number, suite: (c: any) => void) =>
      suite({ setValue: () => videes.push(`${r} sous ${cellule.formule.ref.r1}:${cellule.formule.ref.r2}`) }),
  };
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
    isLockRecal() {
      return this.verrou;
    }
    endListeningVolatileArray(id: string) {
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
  const win = {
    Asc: { Range },
    AscCommon: { gc_nMaxRow0: 99, gc_nMaxCol0: 9 },
    AscCommonExcel: { parserFormula, DependencyGraph, cElementType: { array: 'array' } },
  };
  return { win, graphe: new DependencyGraph(), formule, cellule, journal, videes, oubliees };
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
