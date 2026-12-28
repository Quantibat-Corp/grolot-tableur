// Gestes à défaire ou à refaire, tenus à jour quand Grolot ajoute ou retire ailleurs des lignes et des colonnes, ou renomme
// une feuille. Le moteur les retient par leur place et par le texte de leurs formules : laissés tels quels, Ctrl+Z
// écrirait dans la case voisine, ou une formule qui lit d'autres cases.

import { croiserLaPile, inverse } from './croisements';
import { enAnglais } from './formules';
import { genresDeListes } from './listes-suivies';
import type { Structure } from './ombre';
import { deplacer, referencesDe } from './references';
import type { Deplacement } from './selection';

/** Au-delà, relire toutes les formules des gestes figerait l'éditeur : la pile s'efface. */
const FORMULES_MAX = 5_000;

/** Gestes retenus par la case, la ligne ou la colonne qu'ils touchent : ils la suivent dans une feuille remaniée. */
const PAR_PLACE = ['RemoveCell', 'RowProp', 'ColProp'];

/** Lignes et colonnes ajoutées ou retirées par un geste : dans une feuille remaniée, chacun des deux se rejoue après l'autre. */
const PAR_RANGS = ['AddRows', 'RemoveRows', 'AddCols', 'RemoveCols'];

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

/** Parmi ces feuilles, celles où ce geste ajoute ou retire des lignes ou des colonnes. */
export function remanieesPar(win: any, geste: object, feuilles: ReadonlySet<string>): Set<string> {
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const genres = genresDe(types, PAR_RANGS);
  const { Items: items } = geste as Geste;
  const siennes = items.filter(({ Class, Type }) => Class === moteur.g_oUndoRedoWorksheet && genres.has(Type));
  return new Set(siennes.map(({ SheetId }) => String(SheetId)).filter((ws) => feuilles.has(ws)));
}

/** Gestes qui ne désignent que leur propre feuille : ailleurs, rien de ce que Grolot remanie ne les change. */
const DANS_LEUR_FEUILLE = [
  ...PAR_PLACE,
  ...PAR_RANGS,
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
/** Lignes ou colonnes (`from` à `to`) d'un geste qui en ajoute ou en retire. */
type Rangs = { from: number; to: number };
type Item = { Class: unknown; Type: number; SheetId: unknown; Data: Donnees };
type Geste = { Items: Item[]; UpdateRigions?: Record<string, any>; UndoSheetId?: unknown } & {
  SelectRange?: any;
  SelectRangeRedo?: any;
};

/** Feuilles que la demande touche : lignes ou colonnes déplacées, feuille retirée, nom changé. */
export type Remaniees = { deplacees: ReadonlySet<string>; retirees: ReadonlySet<string>; renommage: boolean };

/** Formule gardée hors de sa case, telle qu'elle était avant ce geste. */
export type Gardee = { ws: string; texte: Texte; geste: object };

/**
 * Relève ce que désignent ces gestes, et les formules gardées avec eux (`gardees`), avant l'écriture de Grolot ; ceux
 * jusqu'à `rang` sont faits, les autres défaits. Rend de quoi les mettre à jour ensuite, qui rend les gestes devenus sans
 * effet. Null si l'un d'eux ne peut pas suivre : il a coupé, trié ou fusionné des cases d'une feuille remaniée, désigne une
 * feuille par son rang, ou retire des lignes entre lesquelles Grolot en ajoute.
 */
export function suivreLesGestes(
  win: any,
  gestes: readonly object[],
  rang: number,
  gardees: Gardee[],
  { deplacees, retirees, renommage }: Remaniees,
): ((deplacements: Deplacement[]) => Set<object> | null) | null {
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const { wbModel: classeur } = win.Asc.editor;
  const [parPlace, connus] = [genresDe(types, PAR_PLACE), genresDe(types, DANS_LEUR_FEUILLE)];
  const parRangs = genresDe(types, PAR_RANGS);
  const [listes, affichage] = [genresDeListes(types), dAffichage(win)];
  const { g_oUndoRedoComment: note, g_oUndoRedoRow: ligne, g_oUndoRedoCol: colonne } = moteur;
  const sansReference = [note, ligne, colonne, moteur.g_oUndoRedoAutoFilters].filter(Boolean);
  const nommees = new Map<string, string>(
    classeur.aWorksheets.map((ws: any) => [ws.getName().toLowerCase(), String(ws.getId())]),
  );
  // Un geste désigne les rangs de son moment : `etat` compte les ajouts et les retraits de lignes ou de colonnes d'avant.
  const places = new Map<Donnees, { ici: string; etat: number }>();
  const textes = new Map<Texte, { formule: any; etat: number }>();
  const remaniements: { donnees: Rangs; structure: Structure }[] = [];

  /** Relève une formule qui lit une feuille remaniée ; faux quand elle ne peut pas suivre. */
  const relever = (texte: Texte | null | undefined, ici: string, etat: number): boolean => {
    if (!texte?.formula) return true;
    const relevee = textes.get(texte);
    if (relevee) return relevee.etat === etat;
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
    textes.set(texte, { formule, etat });
    return true;
  };

  const remanie = ({ Class: classe, Type: genre, SheetId }: Item) =>
    classe === moteur.g_oUndoRedoWorksheet && parRangs.has(genre) && deplacees.has(String(SheetId));

  /** Formule que le moteur récrit avant de bouger les lignes ou les colonnes qu'elle lit. */
  const recrite = ({ Class: classe, Type: genre }: Item) =>
    classe === moteur.g_oUndoRedoCell && genre === types.historyitem_Cell_ChangeValueUndo;

  const suit = (item: Item, place: number, items: Item[]): boolean => {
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
    const etat = remaniements.length;
    if (remanie(item)) {
      const { from: debut, to: fin } = donnees as Rangs;
      const axe = genre === types.historyitem_Worksheet_AddCols || genre === types.historyitem_Worksheet_RemoveCols;
      const retrait: Structure = { type: axe ? 'colonnes-' : 'lignes-', ws: ici, debut, fin };
      const ajoute = genre === types.historyitem_Worksheet_AddRows || genre === types.historyitem_Worksheet_AddCols;
      remaniements.push({ donnees: donnees as Rangs, structure: ajoute ? inverse(retrait) : retrait });
      return true;
    }
    if (deplacees.has(ici)) {
      if (!cellule && !parPlace.has(genre)) return false;
      places.set(donnees, { ici, etat });
    }
    const versUneAutre = donnees?.sheetIdTo;
    if (versUneAutre != null && (deplacees.has(String(versUneAutre)) || retirees.has(String(versUneAutre))))
      return false;
    // Elle lit déjà les rangs d'après.
    const suivant = recrite(item) && items.slice(place + 1).some(remanie) ? etat + 1 : etat;
    const relu = (contenu: Contenu | null | undefined, moment: number) =>
      relever(contenu, ici, moment) && relever(contenu?.value, ici, moment);
    return relu(donnees?.oOldVal, etat) && relu(donnees?.oNewVal, suivant);
  };

  const pile = gestes as readonly Geste[];
  const debuts: number[] = [];
  for (const { Items } of pile) {
    debuts.push(remaniements.length);
    if (!Items.every(suit)) return null;
  }
  debuts.push(remaniements.length);
  if (
    !gardees.every(({ ws, texte, geste }) => {
      const place = gestes.indexOf(geste);
      return place < 0 || relever(texte, ws, debuts[place]);
    })
  )
    return null;
  const selections = pile.map(({ SelectRange, SelectRangeRedo }) =>
    [SelectRange, SelectRangeRedo].map((plage) => plage?.clone?.() ?? null),
  );
  return (deplacements) => {
    const croises = croiserLaPile(
      remaniements.map(({ structure }) => structure),
      debuts[rang + 1],
      deplacements.map(structureDe),
    );
    if (!croises) return null;
    const { etats, remaniements: remanies } = croises;
    for (const [texte, { formule, etat }] of textes) {
      for (const structure of etats[etat]) decaler(win, formule, structure);
      texte.formula = enAnglais(win, () => formule.assemble(true));
    }
    const perdues = new Set(
      [...places].flatMap(([donnees, { ici, etat }]) => (suivre(donnees, ici, etats[etat]) ? [] : [donnees as object])),
    );
    remaniements.forEach(({ donnees }, place) => {
      const reste = remanies[place];
      if (!reste) perdues.add(donnees);
      else
        [donnees.from, donnees.to] =
          'position' in reste ? [reste.position, reste.position + reste.nombre - 1] : [reste.debut, reste.fin];
    });
    const vides = new Set<object>();
    pile.forEach((geste, place) => {
      const [avant, apres] = [etats[debuts[place]], etats[debuts[place + 1]]];
      if (perdues.size) {
        const restants = geste.Items.filter(({ Data }) => !perdues.has(Data));
        // Une formule que le moteur a récrite en bougeant des lignes ne dit plus rien quand elles sont parties.
        const effet = restants.some((item) => item.Type !== types.historyitem_Unknown && !recrite(item));
        if (!effet && restants.length < geste.Items.length) vides.add(geste);
        geste.Items = restants;
      }
      for (const [ici, region] of Object.entries(geste.UpdateRigions ?? {})) glisser(region, ici, avant);
      const [depart, arrivee] = selections[place];
      [geste.SelectRange, geste.SelectRangeRedo] = [depart, arrivee];
      glisser(depart, String(geste.UndoSheetId), avant);
      glisser(arrivee, String(geste.UndoSheetId), apres);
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
