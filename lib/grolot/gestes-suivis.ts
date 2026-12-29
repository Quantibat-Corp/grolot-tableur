// Gestes à défaire ou à refaire, tenus à jour quand Grolot ajoute ou retire ailleurs des lignes et des colonnes, ou renomme
// une feuille. Le moteur les retient par leur place et par le texte de leurs formules : laissés tels quels, Ctrl+Z
// écrirait dans la case voisine, ou une formule qui lit d'autres cases.

import type { Suivie } from './allers-retours';
import { croiserLaPile, inverse, type Remaniement } from './croisements';
import type { Axe } from './disposition';
import { enAnglais } from './formules';
import { dAffichage, genresDe, PAR_RANGS } from './genres-de-gestes';
import type { Structure } from './ombre';
import {
  retenuesDe,
  retenuesDesListes,
  retenuesDUneEtendue,
  suivre,
  type Retenue,
  type Suite,
} from './places-des-gestes';
import { deplacer, referencesDe } from './references';
import type { Deplacement } from './selection';

/** Au-delà, relire toutes les formules des gestes figerait l'éditeur : la pile s'efface. */
const FORMULES_MAX = 20_000;

/** Parmi ces feuilles, celles où ce geste ajoute ou retire des lignes ou des colonnes. */
export function remanieesPar(win: any, geste: object, feuilles: ReadonlySet<string>): Set<string> {
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const genres = genresDe(types, PAR_RANGS);
  const { Items: items } = geste as Geste;
  const siennes = items.filter(({ Class, Type }) => Class === moteur.g_oUndoRedoWorksheet && genres.has(Type));
  return new Set(siennes.map(({ SheetId }) => String(SheetId)).filter((ws) => feuilles.has(ws)));
}

/** Gestes qui ne désignent que leur propre feuille : ailleurs, rien de ce que Grolot remanie ne les change. */
const DANS_LEUR_FEUILLE = ['ChangeFrozenCell', 'Hide'];

/** Plusieurs feuilles d'un coup (`Un:Trois!A1`) : l'éditeur les suit par leur ordre, que rien ici ne relit. */
const DE_FEUILLE_EN_FEUILLE = /:(?:'[^']*'|[\p{L}_][\p{L}\p{N}_.]*)!/u;

/** Formule gardée hors de sa case, dans l'écriture du moteur (sans `=`). */
export type Texte = { formula?: string | null; formulaRef?: unknown };
/** Formule d'une étendue posée ou retirée par un geste, que le moteur écrit avec son `=` ; toujours la même pour ce geste. */
export function texteDEtendue(donnees: { formula?: string | null }): Texte {
  const connue = etendues.get(donnees);
  if (connue) return connue;
  const texte: Texte = {
    get formula() {
      return donnees.formula?.replace(/^=/, '');
    },
    set formula(suivie) {
      donnees.formula = `=${suivie}`;
    },
  };
  etendues.set(donnees, texte);
  return texte;
}
const etendues = new WeakMap<object, Texte>();
type Contenu = Texte & { value?: Texte };
type Donnees = { oOldVal?: Contenu | null; oNewVal?: Contenu | null; formula?: string | null } & {
  hyperlink?: { Location?: string | null };
  bFilter?: boolean;
};
/** Lignes ou colonnes (`from` à `to`) d'un geste qui en ajoute ou en retire. */
type Rangs = { bRow?: boolean; from: number; to: number };
type Item = { Class: unknown; Type: number; SheetId: unknown; Data: Donnees };
type Geste = { Items: Item[]; UpdateRigions?: Record<string, any>; UndoSheetId?: unknown } & {
  SelectRange?: any;
  SelectRangeRedo?: any;
};

/** Feuilles que la demande touche : lignes ou colonnes déplacées, feuille retirée, nom changé. */
export type Remaniees = { deplacees: ReadonlySet<string>; retirees: ReadonlySet<string>; renommage: boolean };

/** Gestes devenus sans effet, et formules relues, avant et après la demande. */
type Suivis = { vides: Set<object>; suivies: Map<Texte, Suivie> };

type OrdreDe = (ws: string, axe: Axe, de: { donnees: object } | { ids: readonly string[] }) => number[] | undefined;

/** Formule gardée hors de sa case, telle qu'elle était avant ce geste. */
export type Gardee = { ws: string; texte: Texte; geste: object };

/**
 * Relève ce que désignent ces gestes, et les formules gardées avec eux (`gardees`), avant l'écriture de Grolot ; ceux
 * jusqu'à `rang` sont faits, les autres défaits. Rend de quoi les mettre à jour ensuite. Null si l'un d'eux ne peut pas suivre : il désigne une feuille par son rang, tient à des cases que Grolot a ouvertes
 * ou entamées, ou n'est pas de ceux qu'on sait lire. `ordreDe` : rangs, retirées comprises, des lignes ou des colonnes qu'un
 * geste d'ici a retirées (`donnees`) ou que Grolot a ajoutées (`ids`).
 */
export function suivreLesGestes(
  win: any,
  gestes: readonly object[],
  rang: number,
  gardees: Gardee[],
  { deplacees, retirees, renommage }: Remaniees,
  ordreDe: OrdreDe = () => undefined,
): ((deplacements: Deplacement[]) => Suivis | null) | null {
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const { wbModel: classeur } = win.Asc.editor;
  const [parRangs, connus] = [genresDe(types, PAR_RANGS), genresDe(types, DANS_LEUR_FEUILLE)];
  const [retenir, affichage] = [retenuesDe(win), dAffichage(win)];
  const nommees = new Map<string, string>(
    classeur.aWorksheets.map((ws: any) => [ws.getName().toLowerCase(), String(ws.getId())]),
  );
  // Un geste désigne les rangs de son moment : `etat` compte les ajouts et les retraits de lignes ou de colonnes d'avant.
  const places = new Map<object, { retenues: Retenue[]; etat: number }>();
  const textes = new Map<Texte, { formule: any; etat: number }>();
  const remaniements: { donnees: Rangs; structure: Structure }[] = [];

  /** Relève une formule qui lit une feuille remaniée ; faux quand elle ne peut pas suivre. */
  const relever = (texte: Texte | null | undefined, ici: string, etat: number): boolean => {
    if (!texte?.formula) return true;
    const relevee = textes.get(texte);
    if (relevee) return relevee.etat === etat;
    if (DE_FEUILLE_EN_FEUILLE.test(texte.formula)) return false;
    const lues = referencesDe(texte.formula).map(({ feuille: nom }) =>
      nom === undefined ? ici : (nommees.get(nom.toLowerCase()) ?? ''),
    );
    if (lues.some((lue) => retirees.has(lue))) return false;
    if ((places.get(texte)?.etat ?? etat) !== etat) return false;
    if (texte.formulaRef && deplacees.has(ici))
      places.set(texte, { retenues: retenuesDUneEtendue(ici, texte, 'formulaRef'), etat });
    if (!lues.some((lue) => deplacees.has(lue) || (renommage && lue !== ici))) return true;
    // Feuille supprimée par un geste d'ici : le moteur ne la rendrait pas avec ses formules à jour.
    const ws = classeur.getWorksheetById(ici);
    if (!ws || textes.size >= FORMULES_MAX) return false;
    const formule = new moteur.parserFormula(texte.formula, null, ws);
    if (!formule.parse(false, false, new moteur.ParseResult())) return false;
    textes.set(texte, { formule, etat });
    return true;
  };

  const remanie = ({ Class: classe, Type: genre, SheetId }: Item) =>
    classe === moteur.g_oUndoRedoWorksheet && parRangs.has(genre) && deplacees.has(String(SheetId));

  /** Formule que le moteur récrit avant de bouger les lignes ou les colonnes qu'elle lit. */
  const recrite = ({ Class: classe, Type: genre }: Item) =>
    classe === moteur.g_oUndoRedoCell && genre === types.historyitem_Cell_ChangeValueUndo;

  /** `dernier` : rang, dans son geste, du dernier ajout ou retrait de lignes ou de colonnes. */
  const suit = (item: Item, place: number, dernier: number): boolean => {
    const { Class: classe, Type: genre, SheetId, Data: donnees } = item;
    if (genre === types.historyitem_Unknown) return true;
    if (SheetId == null) return affichage(item);
    const ici = String(SheetId);
    if (retirees.has(ici)) return false;
    if (affichage(item)) return true;
    const etat = remaniements.length;
    const parRang = classe === moteur.g_oUndoRedoWorksheet && parRangs.has(genre);
    if (parRang) {
      if (!deplacees.has(ici)) return true;
      const rangs = donnees as Rangs;
      const axe: Axe = rangs.bRow ? 'lignes' : 'colonnes';
      const siennes = retenuesDesListes(ici, donnees, axe);
      if (siennes.length) places.set(donnees, { retenues: siennes, etat });
      const retrait = { type: `${axe}-`, ws: ici, debut: rangs.from, fin: rangs.to } as Structure;
      const ajoute = genre === types.historyitem_Worksheet_AddRows || genre === types.historyitem_Worksheet_AddCols;
      remaniements.push({ donnees: rangs, structure: ajoute ? inverse(retrait) : retrait });
      return true;
    }
    if (classe === moteur.g_oUndoRedoWorksheet && connus.has(genre)) return !deplacees.has(ici);
    if (classe === moteur.g_oUndoRedoAutoFilters || (classe === moteur.g_oUndoRedoSortState && donnees.bFilter))
      return !deplacees.has(ici);
    const retenues = retenir(item);
    if (!retenues || retenues.some(({ ws }) => retirees.has(ws))) return false;
    if (renommage && donnees.hyperlink?.Location) return false;
    if (retenues.some(({ ws }) => deplacees.has(ws))) places.set(donnees, { retenues, etat });
    // Elle lit déjà les rangs d'après.
    const suivant = recrite(item) && place < dernier ? etat + 1 : etat;
    const relu = (contenu: Contenu | null | undefined, moment: number) =>
      relever(contenu, ici, moment) && relever(contenu?.value, ici, moment);
    if (classe === moteur.g_oUndoRedoArrayFormula) return relever(texteDEtendue(donnees), ici, etat);
    return relu(donnees?.oOldVal, etat) && relu(donnees?.oNewVal, suivant);
  };

  const pile = gestes as readonly Geste[];
  const debuts: number[] = [];
  const relevees = enAnglais(win, () => {
    const suivis = pile.every(({ Items }) => {
      debuts.push(remaniements.length);
      const dernier = Items.reduce((rang, item, place) => (remanie(item) ? place : rang), -1);
      return Items.every((item, place) => suit(item, place, dernier));
    });
    debuts.push(remaniements.length);
    return (
      suivis &&
      gardees.every(({ ws, texte, geste }) => {
        const place = gestes.indexOf(geste);
        return place < 0 || relever(texte, ws, debuts[place]);
      })
    );
  });
  if (!relevees) return null;
  const selections = pile.map(({ SelectRange, SelectRangeRedo }) =>
    [SelectRange, SelectRangeRedo].map((plage) => plage?.clone?.() ?? null),
  );
  return (deplacements) => {
    const avecSonOrdre = (structure: Structure, de: { donnees: object } | { ids: readonly string[] }): Remaniement => {
      const ordre = ordreDe(structure.ws, structure.type.startsWith('lignes') ? 'lignes' : 'colonnes', de);
      return ordre ? { ...structure, ordre } : structure;
    };
    // Des lignes ajoutées en bout de feuille ne déplacent que celles qu'un geste d'ici a retirées ou ajoutées.
    const compte = ({ enBout, wsId, axe }: Deplacement) =>
      !enBout || remaniements.some(({ structure: { ws, type } }) => ws === wsId && type.startsWith(axe));
    const croises = croiserLaPile(
      remaniements.map(({ donnees, structure }) => avecSonOrdre(structure, { donnees })),
      debuts[rang + 1],
      deplacements.filter(compte).map((deplacement) => {
        const structure = structureDe(deplacement);
        return deplacement.ids ? avecSonOrdre(structure, { ids: deplacement.ids }) : structure;
      }),
    );
    if (!croises) return null;
    const { etats, remaniements: remanies } = croises;
    const suivies = new Map<Texte, Suivie>();
    enAnglais(win, () => {
      for (const [texte, { formule, etat }] of textes) {
        for (const structure of etats[etat]) decaler(win, formule, structure);
        const [avant, apres] = [texte.formula!, formule.assemble(true)];
        texte.formula = apres;
        suivies.set(texte, { avant, apres });
      }
    });
    const perdues = new Set<object>();
    // Une même plage sert à plusieurs gestes : la liste d'après l'un est celle d'avant le suivant.
    const suites = new Map<object, Map<string, Suite>>();
    for (const [donnees, { retenues, etat }] of places)
      for (const retenue of retenues) {
        const siennes = suites.get(retenue.donnees) ?? new Map<string, Suite>();
        const suite = siennes.get(retenue.debut) ?? suivre(retenue, etats[etat]);
        suites.set(retenue.donnees, siennes.set(retenue.debut, suite));
        if (suite === 'impossible') return null;
        if (suite === 'partie' && (retenue.retirer?.() ?? true)) perdues.add(donnees);
      }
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
        // Une formule que le moteur a récrite en bougeant des lignes ne dit plus rien quand elles sont parties, ni le
        // défilement noté avec la saisie qui le suit.
        const effet = restants.some(
          (item) => item.Type !== types.historyitem_Unknown && !recrite(item) && !affichage(item),
        );
        if (!effet && restants.length < geste.Items.length) vides.add(geste);
        geste.Items = restants;
      }
      for (const [ici, region] of Object.entries(geste.UpdateRigions ?? {})) glisser(region, ici, avant);
      const [depart, arrivee] = selections[place];
      [geste.SelectRange, geste.SelectRangeRedo] = [depart, arrivee];
      glisser(depart, String(geste.UndoSheetId), avant);
      glisser(arrivee, String(geste.UndoSheetId), apres);
    });
    return { vides, suivies };
  };
}

const structureDe = ({ wsId: ws, axe, position, nombre }: Deplacement): Structure =>
  nombre > 0
    ? { type: `${axe}+`, ws, position, nombre }
    : { type: `${axe}-`, ws, debut: position, fin: position - nombre - 1 };

/** Le moteur récrit la formule comme il le fait pour celles des cases. */
export function decaler(win: any, formule: any, structure: Structure): void {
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
