import { describe, expect, it, vi } from 'vitest';
import { oublierLesOptions, suivreLaCoupe } from '../../lib/grolot/places-retenues';

class Range {
  constructor(
    public c1: number,
    public r1: number,
    public c2: number,
    public r2: number,
  ) {}
}

/** Éditeur dont la feuille « f » a ces plages coupées, chacune « première ligne, première colonne, dernières ». */
function editeur(...plages: [number, number, number, number][]) {
  const nouvelle = (id: string) => {
    let coupees: Range[] | null = id === 'f' ? plages.map(([r1, c1, r2, c2]) => new Range(c1, r1, c2, r2)) : null;
    return {
      model: { getId: () => id },
      getCutRange: () => coupees,
      setCutRange: (suivantes: Range[] | null) => void (coupees = suivantes),
    };
  };
  const vues = { 0: nouvelle('f'), 1: nouvelle('g') };
  const wb = { wsViews: vues, cutIdSheet: 'f', cleanCutData: vi.fn(), toggleAutoCorrectOptions: vi.fn() };
  const win = {
    AscCommon: {
      gc_nMaxRow0: 1048575,
      gc_nMaxCol0: 16383,
      g_specialPasteHelper: { SpecialPasteButton_Hide: vi.fn() },
    },
    Asc: { editor: { wb }, Range },
  };
  return { win, wb, coupees: () => vues[0].getCutRange()?.map(({ r1, c1, r2, c2 }) => [r1, c1, r2, c2]) ?? null };
}
const lignes = (position: number, nombre: number, wsId = 'f') => ({ wsId, axe: 'lignes' as const, position, nombre });

describe('cases coupées, lignes ou colonnes déplacées ailleurs', () => {
  it.each([
    ['ligne insérée au-dessus', [lignes(0, 1)], [[3, 0, 4, 1]]],
    ['ligne insérée au-dessous', [lignes(5, 1)], [[2, 0, 3, 1]]],
    ['ligne insérée au milieu', [lignes(3, 2)], [[2, 0, 5, 1]]],
    ['une ligne coupée retirée', [lignes(2, -1)], [[2, 0, 2, 1]]],
    ['insérée puis retirée', [lignes(0, 2), lignes(1, -1)], [[3, 0, 4, 1]]],
    ['colonne insérée', [{ wsId: 'f', axe: 'colonnes' as const, position: 0, nombre: 1 }], [[2, 1, 3, 2]]],
    ['ligne d’une autre feuille', [lignes(0, 1, 'g')], [[2, 0, 3, 1]]],
    ['toutes retirées', [lignes(1, -4)], null],
  ])('%s', (_titre, deplacements, attendues) => {
    const { win, wb, coupees } = editeur([2, 0, 3, 1]);
    suivreLaCoupe(win, deplacements);
    expect(coupees()).toEqual(attendues);
    // Plus rien à coller : le presse-papiers de l'éditeur ne garde pas des cases qui n'existent plus.
    expect(wb.cleanCutData).toHaveBeenCalledTimes(attendues ? 0 : 1);
  });

  it('ne touche pas à la sélection dont les plages viennent', () => {
    const { win, wb, coupees } = editeur([2, 0, 3, 1]);
    const [selection] = wb.wsViews[0].getCutRange()!;
    suivreLaCoupe(win, [lignes(0, 1)]);
    expect([selection.r1, selection.r2]).toEqual([2, 3]);
    expect(coupees()).toEqual([[3, 0, 4, 1]]);
  });

  it('sans case coupée ni moteur complet, rien', () => {
    const { win } = editeur();
    suivreLaCoupe(win, [lignes(0, 1)]);
    expect(() => suivreLaCoupe({ ...win, Asc: { editor: {} } }, [lignes(0, 1)])).not.toThrow();
  });

  it('ferme les options d’un collage et d’une correction', () => {
    const { win, wb } = editeur();
    oublierLesOptions(win);
    expect(win.AscCommon.g_specialPasteHelper.SpecialPasteButton_Hide).toHaveBeenCalledWith(true);
    expect(wb.toggleAutoCorrectOptions).toHaveBeenCalledWith(false);
    expect(() => oublierLesOptions({ AscCommon: {}, Asc: { editor: {} } })).not.toThrow();
  });
});
