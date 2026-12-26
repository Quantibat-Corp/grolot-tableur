import { describe, expect, it, vi } from 'vitest';
import { ajustement, LargeurAuto, LARGEUR_MAX } from '../../lib/grolot/largeur-auto';

describe('ajustement', () => {
  it('ne touche pas une colonne où le texte tient', () => {
    expect(ajustement(10, 12, true)).toBeNull();
  });

  it('laisse déborder un texte dont la voisine est vide', () => {
    expect(ajustement(30, 12, false)).toBeNull();
  });

  it('élargit au besoin du texte coupé', () => {
    expect(ajustement(14.5, 10, true)).toEqual({ largeur: 14.5, retour: false });
  });

  it('plafonne et renvoie à la ligne au-delà', () => {
    expect(ajustement(90, 20, true)).toEqual({ largeur: LARGEUR_MAX, retour: true });
  });

  it('ne rétrécit jamais une colonne déjà plus large que le plafond', () => {
    expect(ajustement(90, 75, true)).toEqual({ largeur: 75, retour: true });
  });
});

type Contenu = Record<string, { texte: string; largeurPx: number; nombre?: boolean; wrap?: boolean }>;

function fenetre(contenu: Contenu, largeurs: Record<number, number>) {
  const ecrites: { colonne: number; largeur: number }[] = [];
  const retours: string[] = [];
  const rappels: Record<string, (etat: number) => void> = {};
  const cle = (l: number, c: number) => `${l}:${c}`;
  const modele = {
    selectionRange: { activeCell: { row: 3, col: 1 } },
    getCell3: (l: number, c: number) => ({
      getValueWithFormat: () => contenu[cle(l, c)]?.texte ?? '',
      getAlign: () => ({ getWrap: () => !!contenu[cle(l, c)]?.wrap }),
    }),
    // Un caractère vaut 7 px, marges comprises dans la conversion.
    colWidthToCharCount: (px: number) => Math.round((px / 7) * 100) / 100,
  };
  const vue = {
    model: modele,
    settings: { cells: { padding: 0 } },
    getZoom: () => 1,
    getRetinaPixelRatio: () => 1,
    getColumnWidthInSymbols: (c: number) => largeurs[c] ?? 8.43,
    _addCellTextToCache: vi.fn(),
    _getCellTextCache: (c: number, l: number) => {
      const cellule = contenu[cle(l, c)];
      return cellule
        ? {
            metrics: { width: cellule.largeurPx - 1 },
            cellType: cellule.nombre ? 0 : 1,
            flags: { isMerged: () => false },
          }
        : undefined;
    },
  };
  const builder = {
    GetActiveSheet: () => ({
      SetColumnWidth: (colonne: number, largeur: number) => ecrites.push({ colonne, largeur }),
      GetRangeByNumber: (l: number, c: number) => ({ SetWrap: () => retours.push(cle(l, c)) }),
    }),
  };
  const editeur = {
    wb: { getWorksheet: () => vue },
    asc_registerCallback: (nom: string, rappel: (etat: number) => void) => (rappels[nom] = rappel),
    _beforeEvalCommand: vi.fn(),
    _afterEvalCommand: (fin: () => void) => fin(),
    onEndBuilderScript: (fin: () => void) => fin(),
    evalCommand: false,
  };
  const win = {
    Asc: { editor: editeur },
    AscBuilder: { Cell: { Api: builder } },
    AscCommon: { History: { Is_LastPointEmpty: () => false } },
  };
  return { win, ecrites, retours, rappels };
}

describe('LargeurAuto', () => {
  it('élargit la colonne d’un texte saisi coupé par sa voisine', async () => {
    const { win, ecrites } = fenetre(
      { '3:1': { texte: 'Désignation', largeurPx: 84 }, '3:2': { texte: 'Quantité', largeurPx: 60 } },
      { 1: 8.43 },
    );
    await new LargeurAuto().ajuster(win, { ligne: 3, colonne: 1 });
    expect(ecrites).toEqual([{ colonne: 1, largeur: 12 }]);
  });

  it('élargit la colonne de gauche que la saisie vient de couper', async () => {
    const { win, ecrites } = fenetre(
      { '3:0': { texte: 'Désignation', largeurPx: 84 }, '3:1': { texte: 'Qté', largeurPx: 28 } },
      { 0: 8.43, 1: 8.43 },
    );
    await new LargeurAuto().ajuster(win, { ligne: 3, colonne: 1 });
    expect(ecrites).toEqual([{ colonne: 0, largeur: 12 }]);
  });

  it('laisse déborder un texte sans voisine, mais pas un nombre', async () => {
    const texte = fenetre({ '3:1': { texte: 'Désignation', largeurPx: 84 } }, {});
    await new LargeurAuto().ajuster(texte.win, { ligne: 3, colonne: 1 });
    expect(texte.ecrites).toEqual([]);

    const nombre = fenetre({ '3:1': { texte: '1 234 567,00', largeurPx: 91, nombre: true } }, {});
    await new LargeurAuto().ajuster(nombre.win, { ligne: 3, colonne: 1 });
    expect(nombre.ecrites).toEqual([{ colonne: 1, largeur: 13 }]);
  });

  it('renvoie à la ligne un texte plus long que le plafond', async () => {
    const { win, ecrites, retours } = fenetre(
      { '3:1': { texte: 'x'.repeat(100), largeurPx: 700 }, '3:2': { texte: 'm2', largeurPx: 20 } },
      {},
    );
    await new LargeurAuto().ajuster(win, { ligne: 3, colonne: 1 });
    expect(ecrites).toEqual([{ colonne: 1, largeur: LARGEUR_MAX }]);
    expect(retours).toEqual(['3:1']);
  });

  it('laisse une cellule déjà à la ligne', async () => {
    const { win, ecrites } = fenetre(
      { '3:1': { texte: 'Désignation', largeurPx: 84, wrap: true }, '3:2': { texte: 'Qté', largeurPx: 28 } },
      {},
    );
    await new LargeurAuto().ajuster(win, { ligne: 3, colonne: 1 });
    expect(ecrites).toEqual([]);
  });

  it('ajuste la cellule saisie à la fin de la saisie', async () => {
    vi.useFakeTimers();
    const { win, ecrites, rappels } = fenetre(
      { '3:1': { texte: 'Désignation', largeurPx: 84 }, '3:2': { texte: 'Quantité', largeurPx: 60 } },
      {},
    );
    expect(new LargeurAuto().installer(win)).toBe(true);
    rappels.asc_onEditCell(1);
    rappels.asc_onEditCell(0);
    await vi.runAllTimersAsync();
    vi.useRealTimers();
    expect(ecrites).toEqual([{ colonne: 1, largeur: 12 }]);
  });
});
