// Ce que le moteur note dans un geste (`AscCH.historyitem_Worksheet_…`), par famille.

/** Lignes et colonnes ajoutées ou retirées par un geste : dans une feuille remaniée, chacun des deux se rejoue après l'autre. */
export const PAR_RANGS = ['AddRows', 'RemoveRows', 'AddCols', 'RemoveCols'];

const DE_LISTES = ['DataValidationAdd', 'DataValidationChange', 'DataValidationDelete'];

/**
 * Réglages d'affichage d'une feuille, qui ne désignent aucune case : ils tiennent quoi que Grolot remanie. Le moteur note
 * ainsi le défilement (`SetTopLeftCell`) avec la saisie qui le suit.
 */
const D_AFFICHAGE = [
  'SetTopLeftCell',
  'SetDisplayGridlines',
  'SetDisplayHeadings',
  'SetShowZeros',
  'SetShowFormulas',
  'SetTabColor',
  'SetFitToPage',
  'SetSummaryBelow',
  'SetSummaryRight',
  'SetRightToLeft',
];

export const genresDe = (types: Record<string, number>, noms: string[]) =>
  new Set(noms.map((nom) => types[`historyitem_Worksheet_${nom}`]));

/** Genres d'un geste qui change les listes de choix d'une feuille. */
export const genresDeListes = (types: Record<string, number>): Set<number> => genresDe(types, DE_LISTES);

/** Un élément de geste ne change-t-il que l'affichage de sa feuille ? */
export function dAffichage(win: any): (item: { Class: unknown; Type?: number }) => boolean {
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const genres = genresDe(types, D_AFFICHAGE);
  const miseEnPage = [moteur.g_oUndoRedoLayout, moteur.g_oUndoRedoHeaderFooter].filter(Boolean);
  return ({ Class: classe, Type: genre }) =>
    miseEnPage.includes(classe) || (classe === moteur.g_oUndoRedoWorksheet && genres.has(genre as number));
}
