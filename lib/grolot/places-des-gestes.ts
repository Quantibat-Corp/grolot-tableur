// Ce que chaque geste de l'éditeur retient de sa feuille : des lignes et des colonnes, par leur rang au moment où il a été
// fait. Une feuille remaniée ailleurs, elles changent de rang, et le geste avec elles.

import { deplacer } from './references';
import { listesARendre } from './listes-suivies';
import type { Axe, Plage } from './disposition';
import type { Structure } from './ombre';

/**
 * Lignes ou colonnes `donnees[debut]` à `donnees[fin]`. `tenue` : `entiere`, elles ne peuvent être ni entamées ni ouvertes ;
 * `decalee`, le geste pousse aussi tout ce qui les suit, et rien ne peut y changer. Parties, le geste n'a plus d'effet, sauf
 * si `retirer` le fait continuer sans elles.
 */
export type Retenue = {
  ws: string;
  axe: Axe;
  donnees: Record<string, any>;
  debut: string;
  fin: string;
  tenue?: 'entiere' | 'decalee';
  retirer?: () => boolean;
};
type Tenues = Partial<Record<Axe, Retenue['tenue']>>;
type Item = { Class: unknown; Type: number; SheetId: unknown; Data?: any };

const ENTIERE: Tenues = { lignes: 'entiere', colonnes: 'entiere' };

const rang = (ws: string, axe: Axe, donnees: any, nom: string, tenue?: Retenue['tenue']): Retenue => ({
  ws,
  axe,
  donnees,
  debut: nom,
  fin: nom,
  tenue,
});

const caseDe = (ws: string, donnees: any): Retenue[] => [
  rang(ws, 'lignes', donnees, 'nRow'),
  rang(ws, 'colonnes', donnees, 'nCol'),
];

/** Ligne ou colonne entière. */
const entiere = (ws: string, donnees: any): Retenue[] => [
  rang(ws, donnees.bRow ? 'lignes' : 'colonnes', donnees, 'index'),
];

const plageDe = (ws: string, plage: any, tenues: Tenues = {}, retirer?: () => boolean): Retenue[] =>
  plage?.r1 == null
    ? []
    : [
        { ws, axe: 'lignes', donnees: plage, debut: 'r1', fin: 'r2', tenue: tenues.lignes, retirer },
        { ws, axe: 'colonnes', donnees: plage, debut: 'c1', fin: 'c2', tenue: tenues.colonnes, retirer },
      ];

/** Étendue d'une formule, qui ne peut être ni ouverte ni entamée. Le moteur la partage avec la case : la sienne reste. */
export const retenuesDUneEtendue = (ws: string, donnees: any, nom: string): Retenue[] => {
  donnees[nom] = donnees[nom].clone();
  return plageDe(ws, donnees[nom], ENTIERE);
};

const avantApres = (ws: string, { from, to }: any): Retenue[] => [...plageDe(ws, from), ...plageDe(ws, to)];

/** Plages d'une liste ; elle tient tant qu'il lui en reste une. */
const plagesDeListe = (ws: string, liste: { ranges?: Plage[] } | null | undefined): Retenue[] =>
  (liste?.ranges ?? []).flatMap((plage) =>
    plageDe(ws, plage, {}, () => {
      liste!.ranges = liste!.ranges!.filter((autre) => autre !== plage);
      return !liste!.ranges.length;
    }),
  );

/** Ce que retient un élément de geste du moteur chargé dans `win` ; null quand on ne sait pas le suivre. */
export function retenuesDe(win: any): (item: Item) => Retenue[] | null {
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const feuilleDe = (ws: string) => win.Asc.editor.wbModel.getWorksheetById(ws);
  const parGenre = new Map<number, (ws: string, donnees: any) => Retenue[]>();
  const pour = (noms: string[], retenues: (ws: string, donnees: any) => Retenue[]) =>
    noms.forEach((nom) => parGenre.set(types[`historyitem_Worksheet_${nom}`], retenues));
  pour(['RemoveCell'], caseDe);
  pour(['RowProp', 'ColProp', 'GroupRow', 'GroupCol', 'CollapsedRow', 'CollapsedCol'], entiere);
  // Couper vers une autre feuille en laisse un, sans effet, dans celle d'arrivée.
  pour(['Null'], () => []);
  pour(['RowHide'], (ws, donnees) => [{ ws, axe: 'lignes', donnees, debut: 'from', fin: 'to' }]);
  pour(['ChangeMerge', 'ChangeHyperlink'], avantApres);
  pour(['MoveRange'], (ws, { from, to, sheetIdTo }) => [
    ...plageDe(ws, from, ENTIERE),
    ...plageDe(String(sheetIdTo ?? ws), to, ENTIERE),
  ]);
  pour(['Sort'], (ws, { bbox, places, sortByRow }) => [
    ...plageDe(ws, bbox, ENTIERE),
    ...places.flatMap((place: any) =>
      ['from', 'to'].map((nom) => rang(ws, sortByRow ? 'colonnes' : 'lignes', place, nom, 'entiere')),
    ),
  ]);
  pour(['ShiftCellsBottom', 'ShiftCellsTop'], (ws, donnees) =>
    plageDe(ws, donnees, { lignes: 'decalee', colonnes: 'entiere' }),
  );
  pour(['ShiftCellsRight', 'ShiftCellsLeft'], (ws, donnees) =>
    plageDe(ws, donnees, { lignes: 'entiere', colonnes: 'decalee' }),
  );
  pour(['DataValidationAdd', 'DataValidationChange', 'DataValidationDelete'], (ws, { from, to }) => [
    ...plagesDeListe(ws, from),
    ...plagesDeListe(ws, to),
  ]);
  const note = (ws: string, donnees: any): Retenue[] => {
    // Une note rendue par Ctrl+Z est celle de la feuille : l'éditeur l'a déjà fait suivre.
    const montrees = new Set(feuilleDe(ws)?.aComments?.flatMap((une: any) => [une, une.coords]));
    return [donnees, donnees.from, donnees.to]
      .flatMap((une) => [une, une?.coords])
      .filter((une) => typeof une?.nRow === 'number' && !montrees.has(une))
      .flatMap((une) => caseDe(ws, une));
  };
  /** Tri retenu avec la feuille : ses plages ne font que dire ce qui a été trié. */
  const tri = (ws: string, donnees: any): Retenue[] => {
    const montre = feuilleDe(ws)?.sortState;
    return [donnees.from, donnees.to]
      .filter((etat) => etat && etat !== montre)
      .flatMap(({ Ref, SortConditions }) => [Ref, ...(SortConditions ?? []).map((condition: any) => condition.Ref)])
      .flatMap((plage) => plageDe(ws, plage, {}, () => false));
  };
  return ({ Class: classe, Type: genre, SheetId, Data: donnees }) => {
    const ws = String(SheetId);
    if (!donnees) return null;
    if (classe === moteur.g_oUndoRedoCell) return caseDe(ws, donnees);
    if (classe === moteur.g_oUndoRedoRow || classe === moteur.g_oUndoRedoCol) return entiere(ws, donnees);
    if (classe === moteur.g_oUndoRedoComment) return note(ws, donnees);
    if (classe === moteur.g_oUndoRedoArrayFormula)
      return donnees.range ? retenuesDUneEtendue(ws, donnees, 'range') : null;
    if (classe === moteur.g_oUndoRedoSortState && !donnees.bFilter) return tri(ws, donnees);
    if (classe !== moteur.g_oUndoRedoWorksheet) return null;
    return parGenre.get(genre)?.(ws, donnees) ?? null;
  };
}

/** Listes à rendre avec les lignes ou les colonnes d'un geste : dans l'autre sens, elles gardent leur place. */
export const retenuesDesListes = (ws: string, donnees: object, axe: Axe): Retenue[] =>
  listesARendre(donnees).flatMap((partie) =>
    partie.plages.flatMap((plage) =>
      plageDe(ws, plage, {}, () => {
        partie.plages = partie.plages.filter((autre) => autre !== plage);
        return false;
      }).filter((retenue) => retenue.axe !== axe),
    ),
  );

/** Ce que devient une retenue : rien n'en reste (`partie`), ou son geste ne peut plus se rejouer (`impossible`). */
export type Suite = 'suivie' | 'partie' | 'impossible';

/** Fait suivre une retenue à ces changements. */
export function suivre(retenue: Retenue, structures: readonly Structure[]): Suite {
  const { ws, axe, donnees, debut, fin, tenue } = retenue;
  for (const structure of structures) {
    if (structure.ws !== ws || !structure.type.startsWith(axe)) continue;
    const [premier, dernier] = [donnees[debut], donnees[fin]];
    const bornes = deplacer([premier, dernier], structure);
    const intacte = bornes && bornes[1] - bornes[0] === dernier - premier;
    if (tenue && !intacte) return 'impossible';
    if (tenue === 'decalee' && bornes?.[0] === premier) return 'impossible';
    if (!bornes) return 'partie';
    [donnees[debut], donnees[fin]] = bornes;
  }
  return 'suivie';
}
