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
    ['bloc retiré avant', [6, 8, 1, -3], [3, 5]],
    ['bloc retiré à cheval sur le début', [3, 8, 1, -4], [1, 4]],
    ['bloc retiré à cheval sur la fin', [3, 6, 5, -4], [3, 4]],
    ['bloc qui la contient', [3, 5, 1, -9], [1, 1]],
    ['colonne entière', [0, MAX, 2, 1], [0, MAX]],
  ])('%s', (_cas, entree, attendue) => {
    expect(suivre(...(entree as [number, number, number, number]))).toEqual(attendue);
  });

  it('suit un bloc retiré comme ses lignes retirées une à une', () => {
    for (let debut = 0; debut < 8; debut++)
      for (let fin = debut; fin < 8; fin++)
        for (let position = 0; position < 8; position++)
          for (let nombre = 1; nombre < 5; nombre++) {
            let une = [debut, fin];
            for (let p = position + nombre - 1; p >= position; p--) une = suivre(une[0], une[1], p, -1);
            expect(suivre(debut, fin, position, -nombre)).toEqual(une);
          }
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
    const suivre = (position: number, nombre: number, wsId = 'ws') =>
      suivreLaSelection(win, [{ wsId, axe: 'lignes', position, nombre }]);
    // Rend vrai quand une ligne choisie est retirée : un menu ouvert sur elle viserait sa remplaçante.
    expect([suivre(2, 1), suivre(0, 9, 'ailleurs'), suivre(0, -9, 'ailleurs'), suivre(6, -1)]).toEqual([
      false,
      false,
      false,
      true,
    ]);
    expect(selection.ranges).toEqual([plage(1, 1), plage(4, 5)]);
    expect(selection.activeCell).toEqual({ row: 5, col: 1 });
    expect([suivre(6, -1), suivre(3, -1), suivre(2, -1), suivre(1, -1)]).toEqual([false, false, false, true]);
  });
});
