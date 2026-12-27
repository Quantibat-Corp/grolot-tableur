import { describe, expect, it, vi } from 'vitest';
import { Annulation } from '../../lib/grolot/annulation';

describe('ce que Ctrl+Z défait après une écriture de Grolot', () => {
  /** Pile du moteur : un geste neuf efface ceux à refaire. */
  const pile = (Points: string[], Index: number) => ({
    Points,
    Index,
    ForceSave: false,
    _sendCanUndoRedo: vi.fn(),
    Clear() {
      this.Points.length = 0;
      this.Index = -1;
      this.ForceSave = false;
    },
    ecrire(point: string) {
      this.Points[(this.Index += 1)] = point;
      this.Points.length = this.Index + 1;
    },
  });

  it('les gestes d’avant, et ceux à refaire, sans l’écriture', () => {
    const historique = pile(['un', 'deux', 'refaire'], 1);
    const annulation = new Annulation(historique);
    historique.ecrire('Grolot');
    annulation.terminer(false);
    expect([historique.Points, historique.Index]).toEqual([['un', 'deux', 'refaire'], 1]);
    expect(historique._sendCanUndoRedo).toHaveBeenCalledOnce();
    expect(historique.ForceSave).toBe(true);
  });

  it('plus rien quand des lignes ou des feuilles ont changé de place', () => {
    const historique = pile(['un', 'deux'], 1);
    const annulation = new Annulation(historique);
    historique.ecrire('Grolot');
    annulation.terminer(true);
    expect([historique.Points, historique.Index, historique.ForceSave]).toEqual([[], -1, true]);
  });
});
