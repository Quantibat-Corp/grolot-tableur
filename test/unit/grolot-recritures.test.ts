import { describe, expect, it, vi } from 'vitest';
import { ecouterRecritures, Recritures } from '../../lib/grolot/recritures';

describe('formules récrites par l’éditeur', () => {
  const relever = (...suites: [avant?: string, apres?: string][]) => {
    const recritures = new Recritures();
    for (const [avant, apres] of suites) recritures.noter('f', avant, apres);
    return recritures;
  };

  it('suit une formule récrite plusieurs fois, dans sa feuille seulement', () => {
    const recritures = relever(['Un!B4*2', 'Un!B5*2'], ['Un!B5*2', 'Neuf!B5*2'], ['Un!B9', 'Un!B10']);
    expect(recritures.menent('f', '=Un!B4*2', '=Neuf!B5*2')).toBe(true);
    expect(recritures.menent('f', '=Un!B4*2', '=Un!B10')).toBe(false);
    expect(recritures.menent('f', '=Neuf!B5*2', '=Un!B4*2')).toBe(false);
    expect(recritures.menent('g', '=Un!B4*2', '=Un!B5*2')).toBe(false);
  });

  it('va et revient avec Ctrl+Z sans tourner en rond, et relit après chaque relevé', () => {
    const recritures = relever(['A1', 'A2'], ['A2', 'A1']);
    expect(recritures.menent('f', '=A1', '=A1')).toBe(true);
    expect(recritures.menent('f', '=A1', '=A3')).toBe(false);
    recritures.noter('f', 'A2', 'A3');
    expect(recritures.menent('f', '=A1', '=A3')).toBe(true);
  });

  it('compare les formules, pas leur écriture ; une formule perdue ou inchangée ne compte pas', () => {
    expect(relever(['SEQUENCE(A1)', '_xlfn.SEQUENCE(A2)']).menent('f', '=_xlfn.SEQUENCE(A1)', '=SEQUENCE(A2)')).toBe(
      true,
    );
    expect(relever([undefined, 'A1'], ['A1', undefined], ['A1', 'A1']).vides).toBe(true);
  });

  it('écoute l’historique du moteur, à l’aller, à l’annulation et au rétablissement, une seule fois', () => {
    const [cellule, ajouter, rejouer, noter] = [{}, vi.fn(() => 'ajouté'), vi.fn(() => 'rejoué'), vi.fn()];
    class UndoRedoCell {
      UndoRedo(...args: unknown[]) {
        return rejouer(...(args as []));
      }
    }
    const win = {
      AscCommon: { History: { Add: ajouter } as any },
      AscCommonExcel: { g_oUndoRedoCell: cellule, UndoRedoCell },
      AscCH: { historyitem_Cell_ChangeValueUndo: 7 },
    };
    ecouterRecritures(win, noter);
    ecouterRecritures(win, noter);
    const donnees = { oOldVal: { formula: 'A1' }, oNewVal: { formula: 'A2' } };
    expect(win.AscCommon.History.Add(cellule, 7, 'f', null, donnees)).toBe('ajouté');
    win.AscCommon.History.Add(cellule, 3, 'f', null, donnees);
    win.AscCommon.History.Add({}, 7, 'f', null, donnees);
    const cellules = new UndoRedoCell();
    expect(cellules.UndoRedo(7, donnees, 'f', true)).toBe('rejoué');
    cellules.UndoRedo(7, donnees, 'f', false);
    cellules.UndoRedo(3, donnees, 'f', true);
    expect(noter.mock.calls).toEqual([
      ['f', 'A1', 'A2'],
      ['f', 'A2', 'A1'],
      ['f', 'A1', 'A2'],
    ]);
    expect([ajouter, rejouer].map(({ mock }) => mock.calls.length)).toEqual([3, 3]);
  });
});
