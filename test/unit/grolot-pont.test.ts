import { describe, expect, it, vi } from 'vitest';
import { AUCUNE_LIGNE, PontGrolot } from '../../lib/grolot/pont';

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

/** Éditeur factice pour la sélection : feuille active, sélection posée sur la vue, plages relues. */
function editeurSelection() {
  const metre = { getIndex: () => 0 };
  const autre = { getIndex: () => 1 };
  let active: unknown = autre;
  const vue = { setSelection: vi.fn() };
  const win = {
    AscCommon: { gc_nMaxCol0: 16383 },
    Asc: {
      Range: class {
        constructor(
          public c1: number,
          public r1: number,
          public c2: number,
          public r2: number,
        ) {}
      },
      editor: {
        wbModel: { getWorksheetById: (id: string) => (id === 'ws1' ? metre : null), getActiveWs: () => active },
        asc_showWorksheet: vi.fn((index: number) => (active = index === 0 ? metre : autre)),
        wb: { getWorksheet: () => vue },
      },
    },
    AscCommonExcel: {
      Range: { prototype: { createFromBBox: (_ws: unknown, bbox: any) => [bbox.r1, bbox.r2, bbox.c1, bbox.c2] } },
    },
  };
  const p = pont();
  (p as any).win = () => win;
  (p as any).ombre.feuilles[0].lignes = ['l1', 'l2', 'l3', 'l4', 'l5'];
  return { p, win, vue, ouverte: () => active === metre };
}

describe('PontGrolot.selectionner', () => {
  it('ouvre la feuille, une plage de lignes entières par suite, la première en dernier pour être active', async () => {
    const { p, vue, ouverte } = editeurSelection();
    expect(await p.selectionner('metre', ['l5', 'x', 'l1', 'l2', 'l5'])).toEqual({
      lignes: ['l5', 'l1', 'l2'],
      colonne: null,
    });
    expect(ouverte()).toBe(true);
    expect(vue.setSelection).toHaveBeenCalledWith([
      [4, 4, 0, 16383],
      [0, 1, 0, 16383],
    ]);
  });

  it('colonne connue : la case de cette colonne sur chaque suite de lignes, la première en dernier', async () => {
    const { p, vue, ouverte } = editeurSelection();
    expect(await p.selectionner('metre', ['l5', 'l1', 'l2'], 'c2')).toEqual({
      lignes: ['l5', 'l1', 'l2'],
      colonne: 'c2',
    });
    expect(ouverte()).toBe(true);
    expect(vue.setSelection).toHaveBeenCalledWith([
      [4, 4, 1, 1],
      [0, 1, 1, 1],
    ]);
  });

  it('colonne inconnue ou mal formée : lignes entières', async () => {
    const { p, vue } = editeurSelection();
    for (const colonne of ['c9', 3, null]) {
      vue.setSelection.mockClear();
      expect(await p.selectionner('metre', ['l3'], colonne)).toEqual({ lignes: ['l3'], colonne: null });
      expect(vue.setSelection).toHaveBeenCalledWith([[2, 2, 0, 16383]]);
    }
  });

  it('aucune ligne connue, feuille inconnue ou classeur non lié : erreur, rien ne bouge', async () => {
    const { p, win, vue } = editeurSelection();
    await expect(p.selectionner('metre', ['x'])).rejects.toThrow(AUCUNE_LIGNE);
    await expect(p.selectionner('metre', [])).rejects.toThrow(AUCUNE_LIGNE);
    await expect(p.selectionner('autre', ['l1'])).rejects.toThrow(AUCUNE_LIGNE);
    (p as any).lie = false;
    await expect(p.selectionner('metre', ['l1'])).rejects.toThrow(AUCUNE_LIGNE);
    expect(win.Asc.editor.asc_showWorksheet).not.toHaveBeenCalled();
    expect(vue.setSelection).not.toHaveBeenCalled();
  });

  it('répond sheet:selected ou sheet:select:error à la demande de l’hôte', async () => {
    const envoyer = vi.fn();
    const { p } = editeurSelection();
    (p as any).envoyer = envoyer;
    vi.spyOn(await import('../../lib/onlyoffice/open-state'), 'waitForDocumentContentReady').mockResolvedValue(
      undefined as never,
    );
    vi.spyOn(await import('../../lib/grolot/editeur'), 'cadre').mockReturnValue({} as never);
    await p.recevoir('sheet:select', { feuille: 'metre', lignes: ['l3'] }, 'd1');
    await p.recevoir('sheet:select', { feuille: 'metre', lignes: 'l3' }, 'd2');
    await p.recevoir('sheet:select', { feuille: 'metre', lignes: ['l3'], colonne: 'c1' }, 'd3');
    await p.recevoir('sheet:select', { feuille: 'metre', lignes: ['l3'], colonne: 'c9' }, 'd4');
    expect(envoyer.mock.calls).toEqual([
      ['sheet:selected', { lignes: ['l3'], colonne: null }, 'd1'],
      ['sheet:select:error', { message: AUCUNE_LIGNE }, 'd2'],
      ['sheet:selected', { lignes: ['l3'], colonne: 'c1' }, 'd3'],
      ['sheet:selected', { lignes: ['l3'], colonne: null }, 'd4'],
    ]);
  });
});
