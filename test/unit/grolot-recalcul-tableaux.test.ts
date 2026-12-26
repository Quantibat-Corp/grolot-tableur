import { describe, expect, it } from 'vitest';
import { installerRecalculTableaux } from '../../lib/grolot/recalcul-tableaux';

/** Moteur réduit : une formule sur un tableau, une autre sans ; `marquees`, celles remises à recalculer. */
function moteur(tableaux: unknown[] = [{}]) {
  const marquees: string[] = [];
  const citee = { type: 'tableau', area: 'A1:F11' };
  const formules = [
    { nom: 'total', outStack: [null, citee, 3] },
    { nom: 'autre', outStack: [{ type: 'case', area: 'B2' }] },
  ];
  class DependencyGraph {
    verrou = false;
    wb = {
      bUndoChanges: false,
      bRedoChanges: false,
      aWorksheets: [{ TableParts: tableaux, getAllFormulas: (liste: unknown[]) => liste.push(...formules) }],
    };
    isLockRecal() {
      return this.verrou;
    }
    notifyChanged(liste: { nom: string }[]) {
      marquees.push(...liste.map(({ nom }) => nom));
    }
    calcTree() {
      return 'calcul';
    }
  }
  const win = { AscCommonExcel: { DependencyGraph, cElementType: { table: 'tableau' } } };
  return { win, graphe: new DependencyGraph(), citee, marquees };
}

describe('installerRecalculTableaux', () => {
  it.each(['bUndoChanges', 'bRedoChanges'] as const)('relit le tableau une fois tout rejoué (%s)', (sens) => {
    const { win, graphe, citee, marquees } = moteur();
    expect([installerRecalculTableaux(win), installerRecalculTableaux(win)]).toEqual([true, true]);
    graphe.wb[sens] = true;
    graphe.verrou = true;
    graphe.calcTree();
    expect([marquees, citee.area]).toEqual([[], 'A1:F11']);
    graphe.verrou = false;
    expect(graphe.calcTree()).toBe('calcul');
    expect([marquees, citee.area]).toEqual([['total'], null]);
  });

  it('ne fait rien hors annulation, sans tableau ou sur un moteur inconnu', () => {
    const { win, graphe, citee, marquees } = moteur();
    installerRecalculTableaux(win);
    graphe.calcTree();
    const sans = moteur([]);
    installerRecalculTableaux(sans.win);
    sans.graphe.wb.bUndoChanges = true;
    sans.graphe.calcTree();
    expect([marquees, sans.marquees, citee.area]).toEqual([[], [], 'A1:F11']);
    expect([installerRecalculTableaux(null), installerRecalculTableaux({ AscCommonExcel: {} })]).toEqual([
      false,
      false,
    ]);
  });
});
