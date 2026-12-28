import { describe, expect, it } from 'vitest';
import { detacherLesListes, installerListesSuivies } from '../../lib/grolot/listes-suivies';

const GENRES = ['Unknown', 'Worksheet_AddRows', 'Worksheet_DataValidationAdd', 'Worksheet_DataValidationChange'];
const types = Object.fromEntries(
  [...GENRES, 'Worksheet_DataValidationDelete'].map((nom, rang) => [`historyitem_${nom}`, rang]),
);

/** Moteur réduit : un geste est une suite de déplacements, et les vues décalent ce qui suit les lignes. */
function moteur() {
  const [feuille, cellule] = [{}, {}];
  const decalees: unknown[] = [];
  class WorksheetView {
    model;
    constructor(id: string) {
      this.model = {
        getId: () => id,
        shiftDataValidation: (...args: unknown[]) => decalees.push([id, ...args]),
      };
    }
    shiftCellWatches(...args: unknown[]) {
      return args.length;
    }
  }
  const vues = new Map(['f', 'g'].map((id) => [id, new WorksheetView(id)]));
  const rejouer = (geste: any) => {
    for (const { Type, SheetId } of geste.Items)
      if (Type === types.historyitem_Worksheet_AddRows) vues.get(SheetId)!.shiftCellWatches(false, 7, 'ligne 5');
    if (geste.illisible) throw new Error('geste illisible');
    return 'rejoué';
  };
  const History = { private_UndoPoint: rejouer, RedoExecute: rejouer };
  const win = {
    AscCH: types,
    AscCommon: { History },
    AscCommonExcel: { WorksheetView, g_oUndoRedoWorksheet: feuille, g_oUndoRedoCell: cellule },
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
    expect(decalees).toEqual(Array(2).fill(['f', false, 7, 'ligne 5', false]));
  });

  it('un geste en échec ne laisse rien au suivant, ni un déplacement fait hors d’un geste', () => {
    const { win, History, item, decalees, vues } = moteur();
    installerListesSuivies(win);
    const illisible = { Items: [item('Worksheet_AddRows')], illisible: true };
    detacherLesListes(win, [illisible], new Set(['f']));
    expect(() => History.private_UndoPoint(illisible)).toThrow('geste illisible');
    expect(decalees).toHaveLength(1);
    expect(vues.get('f')!.shiftCellWatches(true, 7, 'ligne 2')).toBe(3);
    expect(decalees).toHaveLength(1);
  });

  it('un moteur qu’on ne connaît pas reste tel quel', () => {
    expect(installerListesSuivies({})).toBe(false);
  });
});
