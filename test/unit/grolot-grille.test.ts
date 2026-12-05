import { describe, expect, it, vi } from 'vitest';
import {
  AJOUT,
  COLONNES,
  GrilleBornee,
  LIGNES,
  bornesDe,
  positionAjout,
  tientAvecBouton,
  resteVersLeBas,
  resteVersLaDroite,
} from '../../lib/grolot/grille';

const MAX_LIGNES = 1048576;
const MAX_COLONNES = 16384;

function moteur(donnees = { lignes: 0, colonnes: 0 }) {
  class Worksheet {
    lignes = donnees.lignes;
    colonnes = donnees.colonnes;
    selectionRange: any = { getLast: () => ({ r2: 0, c2: 0 }) };
    getRowsCount() {
      return this.lignes;
    }
    getColsCount() {
      return this.colonnes;
    }
    _insertRowsBefore(_a: number, _b: number) {}
    _removeRows(_a: number, _b: number) {}
    _insertColsBefore(_a: number, _b: number) {}
    _removeCols(_a: number, _b: number) {}
  }
  class WorksheetView {
    nRowsCount = 0;
    nColsCount = 0;
    visibleRange = { r1: 0, r2: 0 };
    constructor(public model: Worksheet) {}
    setColsCount(n: number) {
      this.nColsCount = n;
    }
    defiler() {
      // Comme le moteur : chaque défilement réclame plus de lignes, jusqu'à la limite du format.
      this.nRowsCount = Math.min(this.nRowsCount + 40, MAX_LIGNES);
      this.setColsCount(Math.min(this.nColsCount + 10, MAX_COLONNES));
    }
    draw() {}
  }
  const ws = new Worksheet();
  const vue = new WorksheetView(ws);
  vue.nRowsCount = 60;
  vue.setColsCount(30);
  const win: any = {
    AscCommonExcel: { WorksheetView, Worksheet, recalcType: {}, c_oAscScrollType: {} },
    Asc: { editor: { canEdit: () => true, wb: { wsViews: [vue], wsActive: 0, getWorksheet: () => vue } } },
    document,
    requestAnimationFrame: (f: () => void) => setTimeout(f, 0),
    addEventListener: vi.fn(),
  };
  return { win, ws, vue };
}

describe('GrilleBornee', () => {
  it('borne une feuille vide à 100 lignes et 26 colonnes, même en défilant', () => {
    const { win, vue } = moteur();
    expect(new GrilleBornee().installer(win)).toBe(true);
    for (let i = 0; i < 100; i++) vue.defiler();
    expect(vue.nRowsCount).toBe(LIGNES);
    expect(vue.nColsCount).toBe(COLONNES);
  });

  it('montre toutes les données quand elles dépassent la borne', () => {
    const { win, vue } = moteur({ lignes: 4200, colonnes: 40 });
    new GrilleBornee().installer(win);
    for (let i = 0; i < 200; i++) vue.defiler();
    expect(vue.nRowsCount).toBe(4200);
    expect(vue.nColsCount).toBe(40);
  });

  it('une insertion agrandit la borne, une suppression la réduit', () => {
    const { win, ws } = moteur();
    new GrilleBornee().installer(win);
    ws._insertRowsBefore(10, 5);
    ws._insertColsBefore(3, 2);
    expect(bornesDe(ws)).toEqual({ lignes: LIGNES + 5, colonnes: COLONNES + 2 });
    ws._removeRows(0, 9);
    ws._removeCols(0, 0);
    expect(bornesDe(ws)).toEqual({ lignes: LIGNES - 5, colonnes: COLONNES + 1 });
  });

  it('ne s’installe pas hors d’un classeur', () => {
    expect(new GrilleBornee().installer({ Asc: {} })).toBe(false);
    expect(new GrilleBornee().installer(null)).toBe(false);
  });

  it('« Ajouter 10 lignes » sous la dernière ligne agrandit la grille', async () => {
    const { win, vue } = moteur();
    const parent = document.createElement('div');
    const canevas = document.createElement('canvas');
    canevas.id = 'ws-canvas';
    canevas.getBoundingClientRect = () => ({ height: 400 }) as DOMRect;
    parent.appendChild(canevas);
    document.body.appendChild(parent);
    Object.assign(vue, {
      cellsTop: 20,
      cellsLeft: 46,
      drawingCtx: { getHeight: () => 400 },
      getScrollCorrect: () => 0,
      _getRowTop: (r: number) => r * 20,
      _getRowHeight: () => 20,
    });
    new GrilleBornee().installer(win);
    vue.visibleRange = { r1: LIGNES - 10, r2: LIGNES - 1 };
    vue.draw();
    await new Promise((fin) => setTimeout(fin, 5));
    const bouton = document.getElementById('grolot-ajout') as HTMLButtonElement;
    expect(bouton.textContent).toBe(`Ajouter ${AJOUT} lignes`);
    expect(bouton.style.display).toBe('inline-flex');
    expect(bouton.style.top).toBe('232px');
    bouton.click();
    expect(vue.nRowsCount).toBe(LIGNES + AJOUT);
    vue.visibleRange = { r1: 0, r2: 19 };
    vue.draw();
    await new Promise((fin) => setTimeout(fin, 5));
    expect(bouton.style.display).toBe('none');
  });

  it('pas de bouton quand la dernière ligne n’est pas à l’écran', () => {
    const vue = {
      nRowsCount: 1000,
      visibleRange: { r1: 0, r2: 40 },
      drawingCtx: { getHeight: () => 400 },
    };
    expect(positionAjout(vue, { height: 400 })).toBeNull();
  });
});

describe('tientAvecBouton', () => {
  const vue = (lignes: number) => ({
    nRowsCount: lignes,
    cellsTop: 20,
    drawingCtx: { getHeight: () => 400 },
    _getRowTop: (r: number) => r * 20,
    _getRowHeight: () => 20,
  });
  it('une grille courte tient avec son bouton : pas de défilement', () => {
    expect(tientAvecBouton(vue(10), 1)).toBe(true);
  });
  it('une grille qui remplit la vue défile jusqu’au bouton', () => {
    expect(tientAvecBouton(vue(18), 1)).toBe(false);
  });
});

describe('bout de la grille', () => {
  it('à la borne, le défilement ne réclame plus de lignes ni ne réinitialise la barre', () => {
    const { win, vue } = (() => {
      class Worksheet {
        selectionRange = { getLast: () => ({ r2: 0, c2: 0 }) };
        getRowsCount() {
          return 0;
        }
        getColsCount() {
          return 0;
        }
      }
      const reinit = vi.fn();
      class WorksheetView {
        nRowsCount = 0;
        nColsCount = 0;
        visibleRange = { r1: 0, r2: 0 };
        handlers = { trigger: reinit };
        calcul = 0;
        constructor(public model: Worksheet) {}
        _calcVisibleRows() {
          this.calcul++;
        }
        _updateVisibleRowsCount() {
          this.nRowsCount = this.nRowsCount + 5;
          this.handlers.trigger('reinitializeScroll');
        }
      }
      const vue = new WorksheetView(new Worksheet());
      const win: any = {
        AscCommonExcel: { WorksheetView, Worksheet, recalcType: {}, c_oAscScrollType: {} },
        Asc: { editor: { wb: { wsViews: [vue], wsActive: 0, getWorksheet: () => vue } } },
        document,
        requestAnimationFrame: (f: () => void) => setTimeout(f, 0),
        addEventListener: vi.fn(),
      };
      return { win, vue };
    })();
    new GrilleBornee().installer(win);
    vue.handlers.trigger.mockClear();
    vue.nRowsCount = LIGNES;
    vue._updateVisibleRowsCount();
    expect(vue.nRowsCount).toBe(LIGNES);
    expect(vue.handlers.trigger).not.toHaveBeenCalled();
    expect(vue.calcul).toBeGreaterThan(0);
  });
});

describe('resteVersLeBas', () => {
  const vue = (r1: number, correction: number) => ({
    visibleRange: { r1 },
    workbook: { getSmoothScrolling: () => true },
    getVScrollStep: () => 20,
    getScrollCorrect: () => correction,
    getVerticalSmoothScrollRange: () => 83,
    _getRowTop: (r: number) => 20 + r * 20,
  });
  it('s’arrête sur la dernière position de la barre de défilement', () => {
    expect(resteVersLeBas(vue(80, 0))).toBe(3);
    expect(resteVersLeBas(vue(83, 0))).toBe(0);
    expect(resteVersLeBas(vue(82, 10))).toBe(0.5);
  });
  it('sans défilement fluide, compte en lignes', () => {
    expect(resteVersLeBas({ visibleRange: { r1: 70 }, getVerticalScrollRange: () => 74 })).toBe(4);
  });
  it('laisse les volets figés au moteur', () => {
    expect(resteVersLeBas({ ...vue(0, 0), topLeftFrozenCell: {} })).toBeNull();
  });
});

describe('resteVersLaDroite', () => {
  const vue = (c1: number, correction: number) => ({
    visibleRange: { c1 },
    workbook: { getSmoothScrolling: () => true },
    getHScrollStep: () => 10,
    getHorizontalScrollCorrect: () => correction,
    getHorizontalSmoothScrollRange: () => 54,
    _getColLeft: (c: number) => 46 + c * 64,
  });
  it('s’arrête sur la dernière position de la barre de défilement', () => {
    expect(resteVersLaDroite(vue(6, 9))).toBeCloseTo(54 - 39.3);
    expect(resteVersLaDroite(vue(8, 28))).toBeCloseTo(0);
  });
  it('sans défilement fluide, compte en colonnes', () => {
    expect(resteVersLaDroite({ visibleRange: { c1: 3 }, getHorizontalScrollRange: () => 6 })).toBe(3);
  });
});

describe('bout de la grille à droite', () => {
  it('au-delà de la dernière colonne, le défilement s’arrête sur la barre sans rebondir', () => {
    const { win, vue } = moteur();
    const defile = vi.fn();
    const reinit = vi.fn();
    (win.AscCommonExcel.WorksheetView.prototype as any).scrollHorizontal = defile;
    Object.assign(vue, {
      handlers: { trigger: reinit },
      visibleRange: { r1: 0, r2: 0, c1: 6, c2: 25 },
      getHorizontalScrollRange: () => 6.5,
    });
    new GrilleBornee().installer(win);
    reinit.mockClear();
    (vue as any).scrollHorizontal(3);
    expect(defile).toHaveBeenCalledWith(0.5);
    expect(reinit).toHaveBeenCalledTimes(1);
    defile.mockClear();
    (vue as any).scrollHorizontal(-3);
    expect(defile).toHaveBeenCalledWith(-3);
  });
});

describe('feuille en construction', () => {
  it('le calcul des lignes visibles ne reconstruit pas la feuille active', () => {
    const { win, vue } = moteur();
    const construire = vi.fn(() => vue);
    win.Asc.editor.wb = { wsViews: [], wsActive: 0, getWorksheet: construire };
    (win.AscCommonExcel.WorksheetView.prototype as any)._updateVisibleRowsCount = function () {};
    new GrilleBornee().installer(win);
    (vue as any)._updateVisibleRowsCount();
    expect(construire).not.toHaveBeenCalled();
  });
});

describe('colonne entière sélectionnée', () => {
  it('n’agrandit pas la grille jusqu’au bout du format', () => {
    const { win, vue, ws } = moteur();
    ws.selectionRange = { getLast: () => ({ r2: MAX_LIGNES - 1, c2: 24 }) };
    new GrilleBornee().installer(win);
    vue.defiler();
    expect(vue.nRowsCount).toBe(LIGNES);
    ws.selectionRange = { getLast: () => ({ r2: 120, c2: MAX_COLONNES - 1 }) };
    vue.defiler();
    expect(vue.nRowsCount).toBe(121);
    expect(vue.nColsCount).toBe(COLONNES);
  });
});
