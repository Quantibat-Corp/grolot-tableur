import { describe, expect, it } from 'vitest';
import type { Structure } from '../../lib/grolot/ombre';
import { retenuesDe, suivre } from '../../lib/grolot/places-des-gestes';

const GENRES = [
  'RemoveCell',
  'RowProp',
  'ColProp',
  'RowHide',
  'ChangeMerge',
  'ChangeHyperlink',
  'MoveRange',
  'Sort',
  'ShiftCellsBottom',
  'ShiftCellsRight',
  'DataValidationChange',
  'ChangeFrozenCell',
  'Null',
];
const types = Object.fromEntries(GENRES.map((nom, rang) => [`historyitem_Worksheet_${nom}`, rang]));
const CLASSES = ['ArrayFormula', 'Cell', 'Row', 'Col', 'Comment', 'SortState', 'Worksheet'].map((nom) => [
  `g_oUndoRedo${nom}`,
  { nom },
]);

function moteur(feuille: Record<string, unknown> = {}) {
  const AscCommonExcel: Record<string, unknown> = Object.fromEntries(CLASSES);
  const win = { AscCH: types, AscCommonExcel, Asc: { editor: { wbModel: { getWorksheetById: () => feuille } } } };
  const retenues = retenuesDe(win);
  return (classe: string, Data: any, genre = '') =>
    retenues({
      Class: AscCommonExcel[`g_oUndoRedo${classe}`],
      SheetId: 'f',
      Type: types[`historyitem_Worksheet_${genre}`],
      Data,
    });
}
const deFeuille = (genre: string, donnees: any, feuille?: Record<string, unknown>) =>
  moteur(feuille)('Worksheet', donnees, genre);

const ajout = (position: number, nombre = 1, ws = 'f'): Structure => ({ type: 'lignes+', ws, position, nombre });
const retrait = (debut: number, fin = debut, ws = 'f'): Structure => ({ type: 'lignes-', ws, debut, fin });
const gauche = (position: number): Structure => ({ type: 'colonnes+', ws: 'f', position, nombre: 1 });

const jouer = (retenues: ReturnType<ReturnType<typeof retenuesDe>>, ...structures: Structure[]) =>
  retenues!.map((retenue) => suivre(retenue, structures));
const plage = (r1: number, r2: number, c1 = 1, c2 = 1) => ({ r1, c1, r2, c2 });

describe('places qu’un geste retient', () => {
  it('une case, une ligne ou une colonne suivent, et partent avec la leur', () => {
    const jouerGeste = moteur();
    const [cellule, ligne, colonne] = [
      { nRow: 3, nCol: 2 },
      { bRow: true, index: 3 },
      { bRow: false, index: 2 },
    ];
    expect(jouer(jouerGeste('Cell', cellule), ajout(0, 2), gauche(0), retrait(9))).toEqual(['suivie', 'suivie']);
    expect(cellule).toEqual({ nRow: 5, nCol: 3 });
    expect(jouer(jouerGeste('Cell', cellule), retrait(5))).toEqual(['partie', 'suivie']);
    expect(jouer(jouerGeste('Row', ligne), ajout(3), gauche(0))).toEqual(['suivie']);
    expect(jouer(jouerGeste('Col', colonne), ajout(0), gauche(0))).toEqual(['suivie']);
    expect([ligne.index, colonne.index]).toEqual([4, 3]);
    expect(jouer(deFeuille('RowProp', ligne), retrait(4))).toEqual(['partie']);
    // Une autre feuille ne les change pas.
    expect(jouer(deFeuille('RemoveCell', cellule), ajout(0, 1, 'g'))).toEqual(['suivie', 'suivie']);
    expect(cellule).toEqual({ nRow: 5, nCol: 3 });
  });

  it('des lignes masquées et une fusion s’ouvrent ou se réduisent', () => {
    const [masquees, fusion] = [
      { from: 2, to: 4 },
      { from: plage(2, 3), to: {} },
    ];
    expect(jouer(deFeuille('RowHide', masquees), ajout(3), retrait(5))).toEqual(['suivie']);
    expect(masquees).toEqual({ from: 2, to: 4 });
    expect(jouer(deFeuille('ChangeMerge', fusion), ajout(3))).toEqual(['suivie', 'suivie']);
    expect(fusion.from).toEqual(plage(2, 4));
    expect(jouer(deFeuille('ChangeHyperlink', fusion), retrait(1, 6))).toEqual(['partie', 'suivie']);
  });

  it('un tri ou un couper-coller ne se rejoue plus une fois ses cases entamées ou ouvertes', () => {
    const tri = () => deFeuille('Sort', { bbox: plage(1, 4), places: [{ from: 1, to: 4 }], sortByRow: false });
    expect(jouer(tri(), ajout(0), retrait(9))).not.toContain('impossible');
    expect(jouer(tri(), ajout(2))).toContain('impossible');
    expect(jouer(tri(), retrait(4))).toContain('impossible');
    const coupe = { from: plage(1, 2), to: plage(6, 7), sheetIdTo: 'g' };
    expect(jouer(deFeuille('MoveRange', coupe), ajout(0), ajout(0, 3, 'g'))).not.toContain('impossible');
    expect([coupe.from.r1, coupe.to.r1]).toEqual([2, 9]);
    expect(jouer(deFeuille('MoveRange', coupe), ajout(10, 1, 'g'))).toContain('impossible');
  });

  it('des cases poussées tiennent aussi tout ce qui les suit', () => {
    const poussees = () => deFeuille('ShiftCellsBottom', plage(3, 3));
    expect(jouer(poussees(), ajout(0), gauche(5))).not.toContain('impossible');
    expect(jouer(poussees(), ajout(8))).toContain('impossible');
    expect(jouer(poussees(), retrait(8))).toContain('impossible');
    expect(jouer(deFeuille('ShiftCellsRight', plage(3, 3)), ajout(8))).not.toContain('impossible');
    expect(jouer(deFeuille('ShiftCellsRight', plage(3, 3)), gauche(5))).toContain('impossible');
  });

  it('une liste tient tant qu’il lui reste une plage', () => {
    const [une, autre] = [plage(1, 2), plage(6, 8)];
    const liste = { ranges: [une, autre] };
    const [premiere, , derniere] = deFeuille('DataValidationChange', { from: null, to: liste })!;
    expect([suivre(premiere, [retrait(1, 2)]), premiere.retirer!()]).toEqual(['partie', false]);
    expect(liste.ranges).toEqual([autre]);
    expect([suivre(derniere, [retrait(6, 8)]), derniere.retirer!()]).toEqual(['partie', true]);
  });

  it('une note de la feuille l’a déjà suivie, une note gardée par le geste non', () => {
    const [montree, gardee] = [
      { nRow: 1, nCol: 1, coords: { nRow: 1, nCol: 1 } },
      { nRow: 4, nCol: 1 },
    ];
    const jouerGeste = moteur({ aComments: [montree] });
    expect(jouerGeste('Comment', { from: montree, to: gardee })!.map(({ donnees }) => donnees)).toEqual([
      gardee,
      gardee,
    ]);
  });

  it('un tri retenu avec la feuille suit sans jamais emporter son geste', () => {
    const [montre, avant] = [{ Ref: plage(1, 4) }, { Ref: plage(1, 4), SortConditions: [{ Ref: plage(1, 4) }] }];
    const retenues = moteur({ sortState: montre })('SortState', { from: avant, to: montre })!;
    expect(retenues).toHaveLength(4);
    expect([suivre(retenues[0], [retrait(0, 6)]), retenues[0].retirer!()]).toEqual(['partie', false]);
    expect(moteur()('SortState', { from: avant, to: null, bFilter: true })).toBeNull();
  });

  it('couper vers une autre feuille laisse dans celle d’arrivée un élément sans effet', () => {
    expect(deFeuille('Null', {})).toEqual([]);
  });

  it('l’étendue d’une formule suit entière, sans bouger celle que la case partage avec le geste', () => {
    const deLaCase = { ...plage(2, 4), clone: () => plage(2, 4) };
    const donnees = { range: deLaCase as ReturnType<typeof plage>, formula: '=A1:A3' };
    expect(jouer(moteur()('ArrayFormula', donnees), ajout(0), gauche(0))).toEqual(['suivie', 'suivie']);
    expect([donnees.range, deLaCase.r1]).toEqual([plage(3, 5, 2, 2), 2]);
    for (const dedans of [ajout(4), retrait(4)]) {
      donnees.range = { ...plage(3, 5), clone: () => plage(3, 5) } as ReturnType<typeof plage>;
      expect(jouer(moteur()('ArrayFormula', donnees), dedans)).toEqual(['impossible', 'suivie']);
    }
  });

  it('un geste inconnu ne se suit pas', () => {
    expect(deFeuille('ChangeFrozenCell', { from: plage(0, 0), to: plage(1, 1) })).toBeNull();
    expect(deFeuille('RemoveCell', undefined)).toBeNull();
  });
});
