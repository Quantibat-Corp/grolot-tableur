import { describe, expect, it } from 'vitest';
import { emporte } from '../../lib/grolot/contenus-recus';

const TYPES = ['AddRows', 'RemoveRows', 'AddCols', 'RemoveCols', 'MoveRange', 'Sort', 'ShiftCellsTop'];
const [feuille, classeur, cellule] = [{}, {}, {}];
const win = {
  AscCH: {
    ...Object.fromEntries(TYPES.map((nom, rang) => [`historyitem_Worksheet_${nom}`, rang + 1])),
    historyitem_Workbook_SheetAdd: 1,
    historyitem_Workbook_SheetRemove: 2,
  },
  AscCommonExcel: { g_oUndoRedoWorksheet: feuille, g_oUndoRedoWorkbook: classeur, g_oUndoRedoCell: cellule },
};
/** Geste de la feuille « f » tel que le moteur le range. */
const geste = (nom: string, donnees: object, autres: object = {}) => ({
  Class: feuille,
  Type: TYPES.indexOf(nom) + 1,
  Data: donnees,
  SheetId: 'f',
  ...autres,
});
const plage = (r1: number, c1: number, r2: number, c2: number) => ({ r1, c1, r2, c2 });
const lignes = (nom: 'AddRows' | 'RemoveRows', from: number, to = from) => geste(nom, { from, to });

describe('un geste défait ou refait emporterait-il la case reçue, ligne 4, colonne 2 ?', () => {
  const CASE: [number, number] = [4, 2];
  it.each<[string, unknown[], boolean, boolean]>([
    ['sa ligne ajoutée ici', [lignes('AddRows', 4)], true, false],
    ['plusieurs, dont la sienne', [lignes('AddRows', 3, 5)], true, false],
    ['une ligne ajoutée au-dessus', [lignes('AddRows', 1)], false, false],
    ['une ligne ajoutée au-dessous', [lignes('AddRows', 5)], false, false],
    ['une ligne retirée à sa place', [lignes('RemoveRows', 4)], false, true],
    ['une ligne retirée au-dessus', [lignes('RemoveRows', 0)], false, false],
    ['sa colonne ajoutée ici', [geste('AddCols', { from: 2, to: 2 })], true, false],
    ['une colonne retirée à sa place', [geste('RemoveCols', { from: 2, to: 3 })], false, true],
    // Défaits à rebours : la ligne ajoutée au-dessus part d'abord, la case remonte en 3.
    ['sa ligne, puis une autre au-dessus', [lignes('AddRows', 3), lignes('AddRows', 0)], true, false],
    ['une ligne plus bas, puis une autre au-dessus', [lignes('AddRows', 4), lignes('AddRows', 0)], false, false],
    ['une ligne au-dessus retirée, puis la sienne', [lignes('RemoveRows', 0), lignes('RemoveRows', 3)], false, true],
    ['un tri qui la couvre', [geste('Sort', { bbox: plage(0, 0, 9, 3) })], true, true],
    [
      'un tri des colonnes voisines, qui déclare des lignes entières',
      [geste('Sort', { bbox: plage(0, 3, 9, 5) }, { Range: plage(0, 0, 9, 16383) })],
      false,
      false,
    ],
    ['des cases décalées', [geste('ShiftCellsTop', {}, { Range: plage(2, 2, 99, 2) })], true, true],
    [
      'un couper-coller parti d’elle',
      [geste('MoveRange', { from: plage(4, 2, 5, 2), to: plage(8, 0, 9, 0), sheetIdTo: 'f' })],
      true,
      true,
    ],
    [
      'un couper-coller vers une autre feuille, à la même place',
      [geste('MoveRange', { from: plage(0, 0, 0, 0), to: plage(4, 2, 4, 2), sheetIdTo: 'g' })],
      false,
      false,
    ],
    ['une saisie dans la case', [{ Class: cellule, Type: 3, Data: {}, SheetId: 'f' }], false, false],
    ['une ligne d’une autre feuille', [geste('AddRows', { from: 4, to: 4 }, { SheetId: 'g' })], false, false],
    ['sa feuille ajoutée ici', [{ Class: classeur, Type: 1, Data: { sheetid: 'f' }, SheetId: null }], true, false],
    ['une autre feuille ajoutée', [{ Class: classeur, Type: 1, Data: { sheetid: 'g' }, SheetId: null }], false, false],
  ])('%s', (_titre, Items, defait, refait) => {
    expect(emporte(win, [{ Items }], true, 'f', [CASE])).toBe(defait);
    expect(emporte(win, [{ Items }], false, 'f', [CASE])).toBe(refait);
  });

  it('sans case reçue, jamais', () => {
    expect(emporte(win, [{ Items: [lignes('AddRows', 0, 9)] }], true, 'f', [])).toBe(false);
  });
});
