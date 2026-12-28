import { describe, expect, it } from 'vitest';
import { detacherLesListes, installerListesSuivies } from '../../lib/grolot/listes-suivies';

const GENRES = ['AddRows', 'RemoveRows', 'SetTopLeftCell', 'DataValidationAdd', 'DataValidationChange'];
const types = Object.fromEntries(
  ['Unknown', ...[...GENRES, 'DataValidationDelete'].map((nom) => `Worksheet_${nom}`)].map((nom, rang) => [
    `historyitem_${nom}`,
    rang,
  ]),
);

class Range {
  constructor(
    public c1: number,
    public r1: number,
    public c2: number,
    public r2: number,
  ) {}
}

/** Moteur réduit : un geste est une suite de déplacements, et les vues décalent ce qui suit les lignes. */
function moteur() {
  const [feuille, cellule] = [{}, {}];
  const decalees: unknown[] = [];
  class Worksheet {
    constructor(private id: string) {}
    getId() {
      return this.id;
    }
    shiftDataValidation(ajout: boolean, genre: number, { r1, r2, c1, c2 }: Range, ...reste: unknown[]) {
      decalees.push([this.id, ajout, genre, { r1, r2, c1, c2 }, ...reste]);
    }
  }
  class WorksheetView {
    model;
    constructor(id: string) {
      this.model = new Worksheet(id);
    }
    shiftCellWatches(...args: unknown[]) {
      return args.length;
    }
  }
  const vues = new Map(['f', 'g'].map((id) => [id, new WorksheetView(id)]));
  const rejouer = (geste: any) => {
    for (const { Type, SheetId } of geste.Items)
      if (Type === types.historyitem_Worksheet_AddRows)
        vues.get(SheetId)!.shiftCellWatches(false, 4, new Range(2, 5, 2, 5));
    if (geste.illisible) throw new Error('geste illisible');
    return 'rejoué';
  };
  const History = { private_UndoPoint: rejouer, RedoExecute: rejouer };
  const win = {
    Asc: {
      Range,
      c_oAscInsertOptions: { InsertColumns: 3, InsertRows: 4 },
      c_oAscDeleteOptions: { DeleteColumns: 3, DeleteRows: 4 },
    },
    AscCH: types,
    AscCommon: { History, gc_nMaxRow0: 99, gc_nMaxCol0: 9 },
    AscCommonExcel: { Worksheet, WorksheetView, g_oUndoRedoWorksheet: feuille, g_oUndoRedoCell: cellule },
  };
  const item = (nom: string, SheetId = 'f', Class = feuille) => ({
    Class,
    SheetId,
    Type: types[`historyitem_${nom}`],
  });
  return { win, History, item, cellule, decalees, vues };
}

describe('listes reçues pendant que des gestes attendent', () => {
  it('leurs gestes n’en gardent que le reste', () => {
    const { win, item, cellule } = moteur();
    const [ligne, texte] = [item('Worksheet_AddRows'), item('Worksheet_DataValidationAdd', 'f', cellule)];
    const ajoutee = { Items: [ligne, item('Worksheet_DataValidationChange'), texte] };
    const autre = { Items: [item('Worksheet_DataValidationAdd', 'g')] };
    const liste = { Items: [item('Unknown'), item('Worksheet_DataValidationDelete')] };
    const gestes = [...autre.Items];
    expect(detacherLesListes(win, [ajoutee, autre, liste], new Set(['f']))).toEqual(new Set([liste]));
    expect([ajoutee.Items, autre.Items]).toEqual([[ligne, texte], gestes]);
  });

  it('un geste qui n’a fait que défiler avec sa liste ne dit plus rien', () => {
    const { win, item } = moteur();
    const geste = { Items: [item('Worksheet_SetTopLeftCell'), item('Worksheet_DataValidationAdd')] };
    expect(detacherLesListes(win, [geste], new Set(['f']))).toEqual(new Set([geste]));
  });

  it('sans liste reçue, rien ne change', () => {
    const { win, item } = moteur();
    const geste = { Items: [item('Worksheet_DataValidationAdd')] };
    expect(detacherLesListes(win, [geste], new Set())).toEqual(new Set());
    expect(geste.Items).toHaveLength(1);
  });

  it('elles suivent les lignes que ces gestes déplacent, dans leur feuille seulement', () => {
    const { win, History, item, decalees } = moteur();
    expect([installerListesSuivies(win), installerListesSuivies(win)]).toEqual([true, true]);
    const avant = { Items: [item('Worksheet_AddRows'), item('Worksheet_AddRows', 'g')] };
    const apres = { Items: [item('Worksheet_AddRows')] };
    detacherLesListes(win, [avant], new Set(['f']));
    detacherLesListes(win, [avant], new Set(['h']));
    expect([History.private_UndoPoint(avant), History.RedoExecute(avant), History.private_UndoPoint(apres)]).toEqual([
      'rejoué',
      'rejoué',
      'rejoué',
    ]);
    expect(decalees).toEqual(Array(2).fill(['f', false, 4, { r1: 5, r2: 5, c1: 0, c2: 9 }, false]));
  });

  it('une ligne ou une colonne retirée depuis une case décale les listes de toute la feuille', () => {
    const { win, decalees, vues } = moteur();
    installerListesSuivies(win);
    const { model } = vues.get('g')!;
    model.shiftDataValidation(false, 4, new Range(2, 5, 2, 6), true);
    model.shiftDataValidation(false, 3, new Range(2, 5, 3, 5), true);
    model.shiftDataValidation(false, 2, new Range(2, 5, 3, 5), true);
    expect(decalees).toEqual([
      ['g', false, 4, { r1: 5, r2: 6, c1: 0, c2: 9 }, true],
      ['g', false, 3, { r1: 0, r2: 99, c1: 2, c2: 3 }, true],
      ['g', false, 2, { r1: 5, r2: 5, c1: 2, c2: 3 }, true],
    ]);
  });

  it('un geste en échec ne laisse rien au suivant, ni un déplacement fait hors d’un geste', () => {
    const { win, History, item, decalees, vues } = moteur();
    installerListesSuivies(win);
    const illisible = { Items: [item('Worksheet_AddRows')], illisible: true };
    detacherLesListes(win, [illisible], new Set(['f']));
    expect(() => History.private_UndoPoint(illisible)).toThrow('geste illisible');
    expect(decalees).toHaveLength(1);
    expect(vues.get('f')!.shiftCellWatches(true, 4, new Range(0, 2, 0, 2))).toBe(3);
    expect(decalees).toHaveLength(1);
  });

  it('un moteur qu’on ne connaît pas reste tel quel', () => {
    expect(installerListesSuivies({})).toBe(false);
  });
});
