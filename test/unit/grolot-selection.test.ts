import { describe, expect, it } from 'vitest';
import { bornesSuivies, suivreLaSelection } from '../../lib/grolot/selection';

const MAX = 99;
const suivre = (debut: number, fin: number, position: number, nombre: number) => {
  const suivies = bornesSuivies({ debut, fin }, { wsId: 'ws', axe: 'lignes', position, nombre }, MAX);
  return [suivies.debut, suivies.fin];
};

describe('sélection suivie', () => {
  it.each([
    ['insertion avant', [3, 5, 1, 2], [5, 7]],
    ['insertion à sa place', [3, 3, 3, 1], [4, 4]],
    ['insertion dans la plage', [3, 5, 4, 1], [3, 6]],
    ['insertion après', [3, 5, 6, 1], [3, 5]],
    ['retrait avant', [3, 5, 1, -1], [2, 4]],
    ['retrait de sa première ligne', [3, 5, 3, -1], [3, 4]],
    ['retrait de sa dernière ligne', [3, 5, 5, -1], [3, 4]],
    ['retrait de la seule ligne', [3, 3, 3, -1], [3, 3]],
    ['retrait après', [3, 5, 6, -1], [3, 5]],
    ['colonne entière', [0, MAX, 2, 1], [0, MAX]],
  ])('%s', (_cas, entree, attendue) => {
    expect(suivre(...(entree as [number, number, number, number]))).toEqual(attendue);
  });

  it('déplace chaque plage selon sa place, et la case active reste dans la sienne', () => {
    const plage = (r1: number, r2: number) => ({ r1, r2, c1: 1, c2: 1 });
    const selection = { ranges: [plage(1, 1), plage(3, 5)], activeCellId: 1, activeCell: { row: 5, col: 1 } };
    const ws = { getId: () => 'ws', selectionRange: selection };
    const vue = { cleanSelection() {}, _drawSelection() {} };
    const win = {
      Asc: { editor: { wbModel: { getActiveWs: () => ws }, wb: { getWorksheet: () => vue } } },
      AscCommon: { gc_nMaxRow0: MAX, gc_nMaxCol0: MAX },
    };
    suivreLaSelection(win, [
      { wsId: 'ws', axe: 'lignes', position: 2, nombre: 1 },
      { wsId: 'ailleurs', axe: 'lignes', position: 0, nombre: 9 },
      { wsId: 'ws', axe: 'lignes', position: 6, nombre: -1 },
    ]);
    expect(selection.ranges).toEqual([plage(1, 1), plage(4, 5)]);
    expect(selection.activeCell).toEqual({ row: 5, col: 1 });
  });
});
