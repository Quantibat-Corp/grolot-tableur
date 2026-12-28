import { beforeEach, describe, expect, it, vi } from 'vitest';
import { installerEtenduesTraversees } from '../../lib/grolot/etendues-traversees';

const posees = vi.hoisted(() => ({ journal: [] as string[], formules: [] as any[] }));
vi.mock('../../lib/grolot/matrices', () => ({
  matriciellesDe: (_ws: unknown, { r1, c1, r2, c2 }: any) =>
    posees.formules.filter(({ ref }) => ref.r1 <= r2 && r1 <= ref.r2 && ref.c1 <= c2 && c1 <= ref.c2),
  poserMatricielle: (_win: unknown, _ws: unknown, l: number, c: number, texte: string, etendue: string) =>
    posees.journal.push(`${l}:${c} ${texte} ${etendue}`),
  viderLaFormule: (ws: any, { r1, c1, r2, c2 }: any) => ws.getRange3(r1, c1, r2, c2).cleanText(),
}));

class Range {
  constructor(
    public c1: number,
    public r1: number,
    public c2: number,
    public r2: number,
  ) {}
}

/** Feuille réduite au journal de ce qu'un geste lui demande ; seule, elle refuse toute étendue traversée. */
function moteur() {
  const { journal } = posees;
  const dire =
    (nom: string) =>
    (...bornes: number[]) =>
      journal.push(`${nom} ${bornes}`);
  class Feuille {
    workbook = { bUndoChanges: false, bRedoChanges: false };
    refus = false;
    checkShiftArrayFormulas() {
      return !this.refus;
    }
    getRange3(r1: number, c1: number, r2: number, c2: number) {
      return {
        getFormula: () => `F${r1}:${c1}`,
        cleanText: () => journal.push(`vide ${r1}:${c1}:${r2}:${c2}`),
      };
    }
    _insertRowsBefore(position: number, nombre: number) {
      return dire('ajoute lignes')(position, nombre);
    }
    _insertColsBefore(position: number, nombre: number) {
      return dire('ajoute colonnes')(position, nombre);
    }
    _removeRows(debut: number, fin: number) {
      return dire('retire lignes')(debut, fin);
    }
    _removeCols(debut: number, fin: number) {
      return dire('retire colonnes')(debut, fin);
    }
  }
  const ws = new Feuille();
  const History = {
    Create_NewPoint: () => {},
    StartTransaction: () => journal.push('début'),
    EndTransaction: () => journal.push('fin'),
  };
  const win = {
    Asc: { Range, editor: { wbModel: { aWorksheets: [ws] } } },
    AscCommon: { History, gc_nMaxRow0: 99, gc_nMaxCol0: 9 },
  };
  return { win, ws: ws as any };
}

const formule = (r1: number, c1: number, r2: number, c2: number, dynamique = true) => ({
  formule: { getCm: () => (dynamique ? 1 : null) },
  ref: { r1, c1, r2, c2 },
});

beforeEach(() => {
  posees.journal.length = 0;
  posees.formules = [];
});

describe('installerEtenduesTraversees', () => {
  const lignes = (r1: number, r2: number) => ({ r1, r2, c1: 0, c2: 9 });

  it.each([
    ['dynamique', [formule(1, 4, 4, 4)], true],
    ['fixe', [formule(1, 4, 4, 4, false)], false],
    ['dynamique à côté d’une fixe', [formule(1, 4, 4, 4), formule(0, 5, 3, 5, false)], false],
    ['fixe, entière dans ce qui part', [formule(2, 4, 3, 4, false)], true],
  ])('retire des lignes à travers une étendue %s', (_cas, formules, permis) => {
    const { win, ws } = moteur();
    installerEtenduesTraversees(win);
    posees.formules = formules;
    ws.refus = true;
    expect(ws.checkShiftArrayFormulas(lignes(2, 3), { row: -2, col: 0 })).toBe(permis);
  });

  it('des cases poussées sans leur ligne entière restent refusées', () => {
    const { win, ws } = moteur();
    installerEtenduesTraversees(win);
    posees.formules = [formule(1, 4, 4, 4)];
    ws.refus = true;
    expect(ws.checkShiftArrayFormulas({ r1: 2, r2: 2, c1: 4, c2: 4 }, { row: 1, col: 0 })).toBe(false);
    ws.refus = false;
    expect(ws.checkShiftArrayFormulas({ r1: 2, r2: 2, c1: 4, c2: 4 }, { row: 1, col: 0 })).toBe(true);
  });

  it.each([
    ['ajoute des lignes au milieu', '_insertRowsBefore', [3, 2], ['ajoute lignes 3,2', '1:4 =F1:4 6x1d']],
    ['retire des lignes au milieu', '_removeRows', [2, 3], ['retire lignes 2,3', '1:4 =F1:4 2x1d']],
    ['retire la fin', '_removeRows', [4, 9], ['retire lignes 4,9', '1:4 =F1:4 3x1d']],
  ])('%s d’une étendue dynamique', (_cas, geste, bornes, suite) => {
    const { win, ws } = moteur();
    installerEtenduesTraversees(win);
    posees.formules = [formule(1, 4, 4, 4)];
    ws[geste](...bornes);
    expect(posees.journal).toEqual(['début', 'vide 1:4:4:4', '1:4 =F1:4 1x1', ...suite, 'fin']);
  });

  it('ajoute une colonne au milieu d’une étendue large', () => {
    const { win, ws } = moteur();
    installerEtenduesTraversees(win);
    posees.formules = [formule(7, 0, 7, 2)];
    ws._insertColsBefore(1, 1);
    expect(posees.journal.slice(3, 5)).toEqual(['ajoute colonnes 1,1', '7:0 =F7:0 1x4d']);
  });

  it('avec sa première case, une étendue dynamique part et une étendue fixe garde ses cases restantes', () => {
    const { win, ws } = moteur();
    installerEtenduesTraversees(win);
    posees.formules = [formule(1, 4, 4, 4), formule(1, 5, 4, 5, false)];
    ws._removeRows(0, 2);
    expect(posees.journal).toEqual([
      'début',
      'vide 1:4:4:4',
      'vide 1:5:4:5',
      '3:5 =F1:5 1x1',
      'retire lignes 0,2',
      '0:5 =F0:5 2x1',
      'fin',
    ]);
  });

  it('au-dessus ou en dessous, laisse faire le moteur', () => {
    const { win, ws } = moteur();
    expect(installerEtenduesTraversees(win) && installerEtenduesTraversees(win)).toBe(true);
    posees.formules = [formule(1, 4, 4, 4)];
    ws._insertRowsBefore(1, 1);
    ws._insertRowsBefore(5, 1);
    ws._removeRows(1, 4);
    expect(posees.journal).toEqual(['ajoute lignes 1,1', 'ajoute lignes 5,1', 'retire lignes 1,4']);
  });

  it.each(['bUndoChanges', 'bRedoChanges'])(
    'une formule reçue d’un autre poste suit la ligne qu’une annulation rend, sans geste de plus (%s)',
    (passage) => {
      const { win, ws } = moteur();
      installerEtenduesTraversees(win);
      posees.formules = [formule(1, 4, 4, 4)];
      ws.workbook = { [passage]: true };
      ws._insertRowsBefore(2, 1);
      expect(posees.journal).toEqual(['vide 1:4:4:4', '1:4 =F1:4 1x1', 'ajoute lignes 2,1', '1:4 =F1:4 5x1d']);
    },
  );

  it('ne s’installe pas sur un moteur inconnu', () => {
    expect([installerEtenduesTraversees({}), installerEtenduesTraversees(null)]).toEqual([false, false]);
  });
});
