// Gestes à défaire ou à refaire, tenus à jour quand Grolot ajoute ou retire ailleurs des lignes et des colonnes, ou renomme
// une feuille. Le moteur les retient par leur place et par le texte de leurs formules : laissés tels quels, Ctrl+Z
// écrirait dans la case voisine, ou une formule qui lit d'autres cases.

import { enAnglais } from './formules';
import { genresDeListes } from './listes-suivies';
import type { Structure } from './ombre';
import { deplacer, referencesDe } from './references';
import type { Deplacement } from './selection';

/** Au-delà, relire toutes les formules des gestes figerait l'éditeur : la pile s'efface. */
const FORMULES_MAX = 5_000;

/** Gestes retenus par la case, la ligne ou la colonne qu'ils touchent : ils la suivent dans une feuille remaniée. */
const PAR_PLACE = ['RemoveCell', 'RowProp', 'ColProp'];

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

const genresDe = (types: Record<string, number>, noms: string[]) =>
  new Set(noms.map((nom) => types[`historyitem_Worksheet_${nom}`]));

/** Un élément de geste ne change-t-il que l'affichage de sa feuille ? */
export function dAffichage(win: any): (item: { Class: unknown; Type?: number }) => boolean {
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const genres = genresDe(types, D_AFFICHAGE);
  const miseEnPage = [moteur.g_oUndoRedoLayout, moteur.g_oUndoRedoHeaderFooter].filter(Boolean);
  return ({ Class: classe, Type: genre }) =>
    miseEnPage.includes(classe) || (classe === moteur.g_oUndoRedoWorksheet && genres.has(genre as number));
}

/** Gestes qui ne désignent que leur propre feuille : ailleurs, rien de ce que Grolot remanie ne les change. */
const DANS_LEUR_FEUILLE = [
  ...PAR_PLACE,
  'RemoveRows',
  'RemoveCols',
  'AddRows',
  'AddCols',
  'RowHide',
  'MoveRange',
  'Sort',
  'ChangeMerge',
  'ShiftCellsLeft',
  'ShiftCellsTop',
  'ShiftCellsRight',
  'ShiftCellsBottom',
  'ChangeFrozenCell',
  'GroupRow',
  'GroupCol',
  'CollapsedRow',
  'CollapsedCol',
  'Hide',
];

/** Plusieurs feuilles d'un coup (`Un:Trois!A1`) : l'éditeur les suit par leur ordre, que rien ici ne relit. */
const DE_FEUILLE_EN_FEUILLE = /:(?:'[^']*'|[\p{L}_][\p{L}\p{N}_.]*)!/u;

/** Formule gardée hors de sa case, dans l'écriture du moteur (sans `=`). */
export type Texte = { formula?: string | null; formulaRef?: unknown };
type Contenu = Texte & { value?: Texte };
type Liste = { formula1?: { text?: string | null } | null; formula2?: { text?: string | null } | null };
type Donnees = { nRow?: number; nCol?: number; index?: number; bRow?: boolean; sheetIdTo?: unknown } & {
  oOldVal?: Contenu | null;
  oNewVal?: Contenu | null;
  from?: Liste | number | null;
  to?: Liste | number | null;
};
type Item = { Class: unknown; Type: number; SheetId: unknown; Data: Donnees };
type Geste = { Items: Item[]; UpdateRigions?: Record<string, any>; UndoSheetId?: unknown } & {
  SelectRange?: any;
  SelectRangeRedo?: any;
};

/** Feuilles que la demande touche : lignes ou colonnes déplacées, feuille retirée, nom changé. */
export type Remaniees = { deplacees: ReadonlySet<string>; retirees: ReadonlySet<string>; renommage: boolean };

/**
 * Relève ce que désignent ces gestes, et les formules gardées avec eux (`gardees`), avant l'écriture de Grolot. Rend de
 * quoi les mettre à jour ensuite, qui rend les gestes devenus sans effet ; null si l'un d'eux ne peut pas suivre : il a
 * lui-même déplacé des cases d'une feuille remaniée, ou désigne une feuille par son rang.
 */
export function suivreLesGestes(
  win: any,
  gestes: readonly object[],
  gardees: { ws: string; texte: Texte }[],
  { deplacees, retirees, renommage }: Remaniees,
): ((deplacements: Deplacement[]) => Set<object>) | null {
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const { wbModel: classeur } = win.Asc.editor;
  const [parPlace, connus] = [genresDe(types, PAR_PLACE), genresDe(types, DANS_LEUR_FEUILLE)];
  const [listes, affichage] = [genresDeListes(types), dAffichage(win)];
  const { g_oUndoRedoComment: note, g_oUndoRedoRow: ligne, g_oUndoRedoCol: colonne } = moteur;
  const sansReference = [note, ligne, colonne, moteur.g_oUndoRedoAutoFilters].filter(Boolean);
  const nommees = new Map<string, string>(
    classeur.aWorksheets.map((ws: any) => [ws.getName().toLowerCase(), String(ws.getId())]),
  );
  const places = new Map<Donnees, string>();
  const textes = new Map<Texte, any>();

  /** Relève une formule qui lit une feuille remaniée ; faux quand elle ne peut pas suivre. */
  const relever = (texte: Texte | null | undefined, ici: string): boolean => {
    if (!texte?.formula || textes.has(texte)) return true;
    if (texte.formulaRef && deplacees.has(ici)) return false;
    if (DE_FEUILLE_EN_FEUILLE.test(texte.formula)) return false;
    const lues = referencesDe(texte.formula).map(({ feuille: nom }) =>
      nom === undefined ? ici : (nommees.get(nom.toLowerCase()) ?? ''),
    );
    if (lues.some((lue) => retirees.has(lue))) return false;
    if (!lues.some((lue) => deplacees.has(lue) || (renommage && lue !== ici))) return true;
    // Feuille supprimée par un geste d'ici : le moteur ne la rendrait pas avec ses formules à jour.
    const ws = classeur.getWorksheetById(ici);
    if (!ws || textes.size >= FORMULES_MAX) return false;
    const formule = new moteur.parserFormula(texte.formula, null, ws);
    if (!enAnglais(win, () => formule.parse(false, false, new moteur.ParseResult()))) return false;
    textes.set(texte, formule);
    return true;
  };

  const suit = (item: Item): boolean => {
    const { Class: classe, Type: genre, SheetId, Data: donnees } = item;
    if (genre === types.historyitem_Unknown) return true;
    if (SheetId == null) return false;
    const ici = String(SheetId);
    if (retirees.has(ici)) return false;
    if (affichage(item)) return true;
    if (sansReference.includes(classe)) return !deplacees.has(ici);
    const cellule = classe === moteur.g_oUndoRedoCell;
    const liste = !cellule && listes.has(genre) && sansLecture(donnees);
    if (!cellule && (classe !== moteur.g_oUndoRedoWorksheet || !(connus.has(genre) || liste))) return false;
    if (deplacees.has(ici)) {
      if (!cellule && !parPlace.has(genre)) return false;
      places.set(donnees, ici);
    }
    const versUneAutre = donnees?.sheetIdTo;
    if (versUneAutre != null && (deplacees.has(String(versUneAutre)) || retirees.has(String(versUneAutre))))
      return false;
    const contenus = [donnees?.oOldVal, donnees?.oNewVal].flatMap((contenu) => [contenu, contenu?.value]);
    return contenus.every((contenu) => relever(contenu, ici));
  };

  const pile = gestes as readonly Geste[];
  if (!pile.every(({ Items }) => Items.every(suit)) || !gardees.every(({ ws, texte }) => relever(texte, ws)))
    return null;
  const selections = pile.map(({ SelectRange, SelectRangeRedo }) =>
    [SelectRange, SelectRangeRedo].map((plage) => plage?.clone?.() ?? null),
  );
  return (deplacements) => {
    const structures = deplacements.map(structureDe);
    for (const [texte, formule] of textes) {
      for (const structure of structures) decaler(win, formule, structure);
      texte.formula = enAnglais(win, () => formule.assemble(true));
    }
    const perdues = new Set(
      [...places].flatMap(([donnees, ici]) => (suivre(donnees, ici, structures) ? [] : [donnees as object])),
    );
    const vides = new Set<object>();
    pile.forEach((geste, rang) => {
      if (perdues.size) {
        const restants = geste.Items.filter(({ Data }) => !perdues.has(Data));
        const effet = restants.some(({ Type }) => Type !== types.historyitem_Unknown);
        if (!effet && restants.length < geste.Items.length) vides.add(geste);
        geste.Items = restants;
      }
      for (const [ici, region] of Object.entries(geste.UpdateRigions ?? {})) glisser(region, ici, structures);
      [geste.SelectRange, geste.SelectRangeRedo] = selections[rang];
      for (const plage of selections[rang]) glisser(plage, String(geste.UndoSheetId), structures);
    });
    return vides;
  };
}

/** Liste de choix écrite en toutes lettres : elle ne lit aucune case. */
const sansLecture = ({ from, to }: Donnees): boolean =>
  [from, to].every((liste) => {
    const { formula1, formula2 } = (liste ?? {}) as Liste;
    return [formula1, formula2].every((formule) => !formule?.text || !referencesDe(formule.text).length);
  });

const structureDe = ({ wsId: ws, axe, position, nombre }: Deplacement): Structure =>
  nombre > 0
    ? { type: `${axe}+`, ws, position, nombre }
    : { type: `${axe}-`, ws, debut: position, fin: position - nombre - 1 };

/** Le moteur récrit la formule comme il le fait pour celles des cases. */
function decaler(win: any, formule: any, structure: Structure): void {
  const { gc_nMaxRow0: derniereLigne, gc_nMaxCol0: derniereColonne, CellBase, c_oNotifyType: avis } = win.AscCommon;
  const [debut, fin, sens] =
    'position' in structure
      ? [structure.position, structure.position + structure.nombre - 1, 1]
      : [structure.debut, structure.fin, -1];
  const nombre = sens * (fin - debut + 1);
  const lignes = structure.type.startsWith('lignes');
  const plage = lignes
    ? new win.Asc.Range(0, debut, derniereColonne, fin)
    : new win.Asc.Range(debut, 0, fin, derniereLigne);
  formule.shiftCells(avis.Shift, structure.ws, plage, lignes ? new CellBase(nombre, 0) : new CellBase(0, nombre));
}

/** Place d'un geste après ces déplacements ; faux quand sa ligne ou sa colonne est retirée. */
function suivre(donnees: Donnees, ici: string, structures: Structure[]): boolean {
  for (const structure of structures) {
    if (structure.ws !== ici) continue;
    const lignes = structure.type.startsWith('lignes');
    const cle = donnees.nRow === undefined ? 'index' : lignes ? 'nRow' : 'nCol';
    if (cle === 'index' && Boolean(donnees.bRow) !== lignes) continue;
    const rang = donnees[cle] ?? 0;
    const place = deplacer([rang, rang], structure);
    if (!place) return false;
    [donnees[cle]] = place;
  }
  return true;
}

/** Plage à redessiner ou à sélectionner une fois le geste défait. */
function glisser(plage: any, ici: string, structures: Structure[]): void {
  if (!plage) return;
  for (const structure of structures) {
    if (structure.ws !== ici) continue;
    const [debut, fin] = structure.type.startsWith('lignes') ? (['r1', 'r2'] as const) : (['c1', 'c2'] as const);
    const bornes = deplacer([plage[debut], plage[fin]], structure);
    if (bornes) [plage[debut], plage[fin]] = bornes;
  }
}
