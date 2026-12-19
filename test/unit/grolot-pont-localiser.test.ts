import { describe, expect, it, vi } from 'vitest';
import { PontGrolot } from '../../lib/grolot/pont';

/** Pont lié dont la copie connaît une feuille de trois lignes et deux colonnes. */
function pont(structures: unknown[] = []) {
  const p = new PontGrolot(vi.fn()) as any;
  p.lie = true;
  p.structures = structures;
  p.vider = vi.fn();
  p.ombre.feuilles.push({ id: 'metre', wsId: 'ws1', lignes: ['l1', 'l2', 'l3'], colonnes: ['c1', 'c2'] });
  return p as PontGrolot & { vider: ReturnType<typeof vi.fn> };
}

describe('PontGrolot.localiser', () => {
  it('donne la case de l’éditeur des identifiants de Grolot', () => {
    expect(pont().localiser('metre', 'l3', 'c2')).toEqual({ wsId: 'ws1', ligne: 2, colonne: 1 });
  });

  it('null pour une case, une feuille inconnue ou un classeur non lié', () => {
    const p = pont();
    expect(p.localiser('metre', 'l9', 'c2')).toBeNull();
    expect(p.localiser('autre', 'l1', 'c1')).toBeNull();
    (p as any).lie = false;
    expect(p.localiser('metre', 'l1', 'c1')).toBeNull();
  });

  it('undefined tant que des insertions ou suppressions attendent d’être lues', () => {
    const p = pont([{ type: 'lignes+', ws: 'ws1', position: 0, nombre: 1 }]);
    expect(p.localiser('metre', 'l1', 'c1')).toBeUndefined();
    expect(p.vider).toHaveBeenCalled();
  });
});
