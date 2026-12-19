import { afterEach, describe, expect, it, vi } from 'vitest';
import { afficherRefus, deplaceLignes, GardeLignes, motifRefus } from '../../lib/grolot/garde-lignes';
import type { Role } from '../../lib/grolot/ombre';

describe('motifRefus', () => {
  it('refuse tri et déplacement de lignes dans les feuilles tenues', () => {
    expect(motifRefus('tri', 'metre')).toBe('Tri impossible : feuille tenue par Grolot.');
    expect(motifRefus('tri', 'acheteur')).toBe("Tri impossible : cadre de l'acheteur.");
    expect(motifRefus('deplacement', 'chiffrage')).toBe('Déplacement de lignes impossible : feuille tenue par Grolot.');
  });

  it('laisse tous les gestes aux feuilles ajoutées et hors classeur', () => {
    for (const geste of ['tri', 'deplacement', 'suppressionFeuille', 'suppressionLigne'] as const) {
      expect(motifRefus(geste, 'libre')).toBeNull();
      expect(motifRefus(geste, null)).toBeNull();
    }
  });

  it('reprend les motifs de Grolot pour les suppressions', () => {
    expect(motifRefus('suppressionFeuille', 'metre')).toBe('Feuille tenue par Grolot.');
    expect(motifRefus('suppressionFeuille', 'acheteur')).toBe("Cadre de l'acheteur.");
    expect(motifRefus('suppressionLigne', 'chiffrage')).toBe('Ligne tenue par le métré.');
    expect(motifRefus('suppressionLigne', 'metre')).toBeNull();
  });

  it('un glisser sur les mêmes lignes ne déplace pas de ligne', () => {
    expect(deplaceLignes({ r1: 2, r2: 3, c1: 0, c2: 0 }, { r1: 2, r2: 3, c1: 4, c2: 4 })).toBe(false);
    expect(deplaceLignes({ r1: 2, r2: 3, c1: 0, c2: 0 }, { r1: 5, r2: 6, c1: 0, c2: 0 })).toBe(true);
  });
});

const ROW = 2;
const CELLS = 1;

/** Éditeur réduit aux méthodes que la garde enveloppe ; chacune note son passage. */
function editeur(roles: Record<string, Role>, liees: Record<string, number[]> = {}) {
  const passes: string[] = [];
  class WorksheetView {
    model: any;
    activeMoveRange: any = null;
    constructor(id: string, selection: any[] = [{ r1: 0, r2: 0, c1: 0, c2: 0, getType: () => CELLS }]) {
      this.model = { getId: () => id, selectionRange: { ranges: selection, getLast: () => selection[0] } };
    }
    sortRange() {
      passes.push('sortRange');
    }
    setSortProps() {
      passes.push('setSortProps');
    }
    setSelectionInfo(prop: string) {
      passes.push(`setSelectionInfo ${prop}`);
    }
    applyMoveRangeHandle(_copie?: boolean) {
      passes.push('applyMoveRangeHandle');
    }
    changeWorksheet(prop: string, _option?: number) {
      passes.push(`changeWorksheet ${prop}`);
    }
    setCutRange(_plages?: unknown) {
      passes.push('setCutRange');
    }
    _cleanSelectionMoveRange() {
      passes.push('annule');
    }
  }
  class WorkbookView {
    selectionCut() {
      passes.push('selectionCut');
    }
  }
  const api: any = {
    evalCommand: false,
    wbModel: { getActive: () => 0, getWorksheet: (i: number) => ({ getId: () => ['m', 'l'][i] }) },
    asc_deleteWorksheet: () => passes.push('asc_deleteWorksheet'),
  };
  const win = {
    Asc: {
      editor: api,
      c_oAscSelectionType: { RangeCells: CELLS, RangeRow: ROW, RangeMax: 4 },
      c_oAscInsertOptions: { InsertCellsAndShiftDown: 1, InsertRows: 3 },
      c_oAscDeleteOptions: { DeleteCellsAndShiftTop: 1, DeleteRows: 3 },
    },
    AscCommonExcel: { WorksheetView, WorkbookView },
  };
  const motifs: string[] = [];
  const garde = new GardeLignes(
    { role: (id) => roles[id] ?? null, ligneLiee: (id, r) => (liees[id] ?? []).includes(r) },
    document,
    (_doc, motif) => motifs.push(motif),
  );
  expect(garde.installer(win)).toBe(true);
  return { passes, motifs, api, WorksheetView, WorkbookView };
}

describe('GardeLignes', () => {
  it('refuse le tri des feuilles tenues, par tous les chemins', () => {
    const { passes, motifs, WorksheetView } = editeur({ m: 'metre', a: 'acheteur', l: 'libre' });
    const metre = new WorksheetView('m');
    metre.sortRange();
    metre.setSortProps();
    metre.setSelectionInfo('sort');
    metre.setSelectionInfo('customSort');
    metre.setSelectionInfo('merge');
    new WorksheetView('a').sortRange();
    new WorksheetView('l').sortRange();
    expect(passes).toEqual(['setSelectionInfo merge', 'sortRange']);
    expect(motifs).toHaveLength(5);
    expect(motifs[4]).toBe("Tri impossible : cadre de l'acheteur.");
  });

  it('laisse passer les écritures de Grolot', () => {
    const { passes, motifs, api, WorksheetView } = editeur({ m: 'metre' });
    api.evalCommand = true;
    new WorksheetView('m').sortRange();
    expect(passes).toEqual(['sortRange']);
    expect(motifs).toEqual([]);
  });

  it('refuse de glisser des cellules vers d’autres lignes, pas sur les mêmes ni une copie', () => {
    const { passes, motifs, WorksheetView } = editeur({ c: 'chiffrage' });
    const vue = new WorksheetView('c', [{ r1: 2, r2: 2, c1: 0, c2: 3, getType: () => CELLS }]);
    vue.activeMoveRange = { r1: 5, r2: 5, c1: 0, c2: 3 };
    vue.applyMoveRangeHandle(false);
    vue.applyMoveRangeHandle(true);
    vue.activeMoveRange = { r1: 2, r2: 2, c1: 4, c2: 7 };
    vue.applyMoveRangeHandle(false);
    expect(passes).toEqual(['annule', 'applyMoveRangeHandle', 'applyMoveRangeHandle']);
    expect(motifs).toEqual(['Déplacement de lignes impossible : feuille tenue par Grolot.']);
  });

  it('refuse le décalage de cellules vers le haut ou le bas et la coupe de lignes entières', () => {
    const { passes, motifs, WorksheetView, WorkbookView } = editeur({ a: 'acheteur' });
    const lignes = [{ r1: 2, r2: 3, c1: 0, c2: 16383, getType: () => ROW }];
    const vue = new WorksheetView('a', lignes);
    vue.changeWorksheet('insCell', 1);
    vue.changeWorksheet('delCell', 1);
    vue.changeWorksheet('insCell', 3);
    vue.setCutRange(lignes);
    vue.setCutRange(null);
    const classeur = new WorkbookView() as any;
    classeur.getWorksheet = () => vue;
    classeur.selectionCut();
    expect(passes).toEqual(['changeWorksheet insCell', 'setCutRange']);
    expect(motifs).toHaveLength(4);
  });

  it('refuse la suppression d’une ligne liée du Chiffrage', () => {
    const { passes, motifs, WorksheetView } = editeur({ c: 'chiffrage', m: 'metre' }, { c: [4] });
    new WorksheetView('c', [{ r1: 3, r2: 5, c1: 0, c2: 0, getType: () => ROW }]).changeWorksheet('delCell', 3);
    new WorksheetView('c', [{ r1: 6, r2: 6, c1: 0, c2: 0, getType: () => ROW }]).changeWorksheet('delCell', 3);
    new WorksheetView('m', [{ r1: 4, r2: 4, c1: 0, c2: 0, getType: () => ROW }]).changeWorksheet('delCell', 3);
    expect(passes).toEqual(['changeWorksheet delCell', 'changeWorksheet delCell']);
    expect(motifs).toEqual(['Ligne tenue par le métré.']);
  });

  it('refuse la suppression d’une feuille tenue', () => {
    const { passes, motifs, api } = editeur({ m: 'metre', l: 'libre' });
    api.asc_deleteWorksheet([0]);
    api.asc_deleteWorksheet([1]);
    expect(passes).toEqual(['asc_deleteWorksheet']);
    expect(motifs).toEqual(['Feuille tenue par Grolot.']);
  });
});

describe('afficherRefus', () => {
  afterEach(() => {
    vi.useRealTimers();
    document.body.innerHTML = '';
  });

  it('montre le motif, se ferme à la croix ou seul', () => {
    vi.useFakeTimers();
    afficherRefus(document, 'Tri impossible : feuille tenue par Grolot.');
    const boite = document.getElementById('grolot-refus')!;
    expect(boite.getAttribute('role')).toBe('alert');
    expect(boite.textContent).toContain('Tri impossible : feuille tenue par Grolot.');
    (boite.querySelector('button[aria-label="Fermer"]') as HTMLButtonElement).click();
    expect(document.getElementById('grolot-refus')).toBeNull();
    afficherRefus(document, 'Feuille tenue par Grolot.');
    afficherRefus(document, 'Feuille tenue par Grolot.');
    expect(document.querySelectorAll('#grolot-refus')).toHaveLength(1);
    vi.advanceTimersByTime(6_000);
    expect(document.getElementById('grolot-refus')).toBeNull();
  });
});
