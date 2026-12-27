import { describe, expect, it } from 'vitest';
import { deplacentDesCases, emporte, zonesLues, type Zone } from '../../lib/grolot/gestes-rejoues';

const TYPES = [
  'AddRows',
  'RemoveRows',
  'AddCols',
  'RemoveCols',
  'MoveRange',
  'Sort',
  'ShiftCellsTop',
  'ShiftCellsBottom',
];
const [feuille, classeur, cellule] = [{}, {}, {}];
const win = {
  AscCH: {
    ...Object.fromEntries(TYPES.map((nom, rang) => [`historyitem_Worksheet_${nom}`, rang + 1])),
    historyitem_Workbook_SheetAdd: 1,
    historyitem_Workbook_SheetRemove: 2,
  },
  AscCommon: { gc_nMaxRow0: 99, gc_nMaxCol0: 9 },
  Asc: {
    editor: { wbModel: { getWorksheetByName: (nom: string) => (nom === 'Autre' ? { getId: () => 'g' } : null) } },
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
  const CASE: Zone = { ws: 'f', ...plage(4, 2, 4, 2) };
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
    ['des cases décalées', [geste('ShiftCellsTop', plage(2, 2, 2, 2), { Range: plage(2, 2, 99, 2) })], true, true],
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
    expect(emporte(win, [{ Items }], true, [CASE])).toBe(defait);
    expect(emporte(win, [{ Items }], false, [CASE])).toBe(refait);
  });

  it('sans case reçue, jamais', () => {
    expect(emporte(win, [{ Items: [lignes('AddRows', 0, 9)] }], true, [])).toBe(false);
  });
});

describe('un geste défait ou refait retirerait-il ce que lit une formule reçue, lignes 3 à 5 de la colonne 1 ?', () => {
  const LUE: Zone = { ws: 'f', lue: true, ...plage(3, 1, 5, 1) };
  it.each<[string, unknown[], boolean, boolean]>([
    ['une de ses lignes ajoutée ici', [lignes('AddRows', 4)], false, false],
    ['toutes ses lignes ajoutées ici', [lignes('AddRows', 2, 6)], true, false],
    ['toutes ses lignes retirées ici', [lignes('RemoveRows', 3, 5)], false, true],
    ['ses lignes ajoutées en deux fois', [lignes('AddRows', 3, 4), lignes('AddRows', 5)], true, false],
    ['un tri qui la couvre', [geste('Sort', { bbox: plage(0, 0, 9, 3) })], false, false],
    [
      'ses cases collées ici depuis ailleurs, qui repartent avec elle',
      [geste('MoveRange', { from: plage(3, 7, 5, 7), to: plage(3, 1, 5, 1), sheetIdTo: 'f' })],
      false,
      true,
    ],
    [
      'ses cases copiées ici',
      [geste('MoveRange', { from: plage(3, 7, 5, 7), to: plage(3, 1, 5, 1), sheetIdTo: 'f', copyRange: true })],
      false,
      false,
    ],
    [
      'ses cases décalées, ajoutées ici',
      [geste('ShiftCellsBottom', plage(3, 1, 5, 1), { Range: plage(3, 1, 99, 1) })],
      true,
      false,
    ],
    [
      'une seule de ses colonnes décalée',
      [geste('ShiftCellsBottom', plage(3, 0, 5, 0), { Range: plage(3, 0, 99, 0) })],
      false,
      false,
    ],
  ])('%s', (_titre, Items, defait, refait) => {
    expect(emporte(win, [{ Items }], true, [LUE])).toBe(defait);
    expect(emporte(win, [{ Items }], false, [LUE])).toBe(refait);
  });

  it('plages lues : dans sa feuille, une autre, une colonne entière ; une feuille inconnue n’en donne aucune', () => {
    expect(zonesLues(win, 'f', '=B6:A2+Autre!C1+D:D+Perdue!A1')).toEqual([
      { ws: 'f', lue: true, ...plage(1, 0, 5, 1) },
      { ws: 'g', lue: true, ...plage(0, 2, 0, 2) },
      { ws: 'f', lue: true, ...plage(0, 3, 99, 3) },
    ]);
  });

  it('écrire des cases n’en déplace aucune', () => {
    expect(deplacentDesCases(win, [{ Items: [{ Class: cellule }, { Class: null }] }])).toBe(false);
    expect(deplacentDesCases(win, [{ Items: [{ Class: cellule }, lignes('AddRows', 0)] }])).toBe(true);
  });
});
