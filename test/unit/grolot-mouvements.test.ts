import { describe, expect, it } from 'vitest';
import { voletsApres } from '../../lib/grolot/disposition';
import { inserer, sansHistorique, supprimer } from '../../lib/grolot/mouvements';

/** Éditeur réduit au journal de ce qu'un déplacement lui demande, dans l'ordre. */
function editeur(annexes: { notes?: number; images?: number; volets?: number } = {}, refuse = false) {
  const journal: string[] = [];
  class Range {
    constructor(
      public c1: number,
      public r1: number,
      public c2: number,
      public r2: number,
    ) {}
  }
  const dire = (quoi: string) => (ajout: boolean, option: string, p: Range) =>
    void journal.push(`${quoi} ${ajout} ${option} ${p.r1}:${p.c1}:${p.r2}:${p.c2}`);
  const vue = {
    cellCommentator: { updateCommentsDependencies: dire('notes') },
    shiftCellWatches: dire('surveillées'),
    objectRender: { updateDrawingObject: dire('images') },
    _updateFreezePane: (c: number, l: number) => void journal.push(`volets ${l}:${c}`),
  };
  const deplacer = (nom: string) => (avant?: () => void) => {
    if (refuse) return false;
    avant?.();
    journal.push(nom);
    return true;
  };
  const ws = {
    aComments: Array(annexes.notes ?? 0).fill({}),
    aCellWatches: [],
    Drawings: Array(annexes.images ?? 0).fill({}),
    getIndex: () => 0,
    sheetViews: [{ pane: { topLeftFrozenCell: { getRow0: () => annexes.volets ?? 0, getCol0: () => 0 } } }],
    shiftDataValidation: dire('listes'),
    getRange3: () => ({
      _foreachNoEmpty: () => {},
      addCellsShiftBottom: deplacer('insère lignes'),
      addCellsShiftRight: deplacer('insère colonnes'),
      deleteCellsShiftUp: deplacer('retire lignes'),
      deleteCellsShiftLeft: deplacer('retire colonnes'),
    }),
  };
  const win = {
    Asc: {
      Range,
      c_oAscInsertOptions: { InsertRows: '+l', InsertColumns: '+c' },
      c_oAscDeleteOptions: { DeleteRows: '-l', DeleteColumns: '-c' },
      editor: {
        wb: {
          getWorksheet: () => {
            journal.push('vue');
            return vue;
          },
        },
      },
    },
    AscCommon: { gc_nMaxRow0: 99, gc_nMaxCol0: 9 },
  };
  return { win, ws, journal };
}

describe('mouvements de lignes et de colonnes', () => {
  it('à l’insertion, notes, listes et images suivent, après les cases', () => {
    const { win, ws, journal } = editeur({ notes: 1 });
    inserer(win, ws, 'lignes', 3, 2);
    const plage = 'true +l 3:0:4:9';
    expect(journal).toEqual([
      'insère lignes',
      'vue',
      `notes ${plage}`,
      `surveillées ${plage}`,
      `listes ${plage}`,
      `images ${plage}`,
    ]);
  });

  it('au retrait, notes et listes partent avant les cases, dont leur place dépend', () => {
    const { win, ws, journal } = editeur({ images: 1 });
    supprimer(win, ws, 'colonnes', 1, 2);
    const plage = 'false -c 0:1:99:2';
    expect(journal).toEqual([
      'vue',
      `notes ${plage}`,
      `surveillées ${plage}`,
      `listes ${plage}`,
      'retire colonnes',
      `images ${plage}`,
    ]);
  });

  it('sans rien d’autre que des listes, la vue, coûteuse, n’est pas créée', () => {
    const { win, ws, journal } = editeur();
    inserer(win, ws, 'colonnes', 0, 1);
    supprimer(win, ws, 'lignes', 0, 1);
    expect(journal).toEqual(['insère colonnes', 'listes true +c 0:0:99:0', 'listes false -l 0:0:0:9', 'retire lignes']);
  });

  it('les volets suivent, en dernier, les lignes figées', () => {
    const { win, ws, journal } = editeur({ volets: 3 });
    inserer(win, ws, 'lignes', 1, 2);
    expect(journal.at(-1)).toBe('volets 5:0');
    supprimer(win, ws, 'lignes', 2, 4);
    expect(journal.at(-1)).toBe('volets 2:0');
    journal.length = 0;
    inserer(win, ws, 'lignes', 3, 1);
    inserer(win, ws, 'colonnes', 0, 1);
    expect(journal.filter((ligne) => ligne.startsWith('volets'))).toEqual([]);
  });

  it.each([
    ['au-dessus', 0, 1, true, 4],
    ['juste sous les volets', 3, 2, true, undefined],
    ['une ligne figée retirée', 0, 1, false, 2],
    ['à cheval sur la limite', 2, 5, false, 2],
    ['toutes les lignes figées', 0, 3, false, 0],
    ['sous les volets', 3, 1, false, undefined],
  ] as const)('volets à trois lignes, %s', (_, position, nombre, ajout, attendu) => {
    expect(voletsApres({ l: 3, c: 1 }, 'lignes', position, nombre, ajout)).toEqual({ l: attendu ?? 3, c: 1 });
  });

  it('refusé par l’éditeur, rien ne suit', () => {
    const { win, ws, journal } = editeur({ notes: 1, volets: 9 }, true);
    inserer(win, ws, 'lignes', 3, 1);
    expect(journal).toEqual([]);
  });

  it('un échec sans historique se dit, l’historique remis en marche', () => {
    let coupe = false;
    const win = {
      AscFormat: {
        ExecuteNoHistory: (fn: () => void) => {
          coupe = true;
          fn();
          coupe = false;
        },
      },
    };
    expect(() =>
      sansHistorique(win, () => {
        throw new Error('retrait refusé');
      }),
    ).toThrow('retrait refusé');
    expect(coupe).toBe(false);
  });
});
