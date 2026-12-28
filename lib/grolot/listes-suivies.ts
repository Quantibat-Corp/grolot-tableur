// Listes de choix (Statut, À prévoir) des gestes qui attendent d'être défaits ou refaits.
//
// Le moteur garde avec chaque geste les listes d'avant et d'après, par leur place et leur identifiant : une fois d'autres
// posées par Grolot, ou la feuille remaniée ailleurs, le défaire les doublerait ou les poserait à côté. Ces gestes ne gardent
// donc plus de listes : celles de la feuille suivent les lignes, les colonnes et les cases qu'ils déplacent, et ce qu'ils
// rendent reprend exactement les siennes.

import type { Plage } from './disposition';
import { dAffichage, genresDe, genresDeListes } from './genres-de-gestes';
import { litDesCasesFigees } from './references';
import { canoniques } from './validations';

const MARQUE = Symbol.for('grolot.listes-suivies');

type Formule = { text?: string | null } | null;
type Liste = { Id: unknown; ranges?: Plage[]; formula1?: Formule; formula2?: Formule } & Record<string, unknown>;
type Item = { Class: unknown; Type: number; SheetId: unknown; Data?: any };
type Geste = { Items: Item[] };

/** Liste d'une partie de ces cases ; `plages` comptées depuis la première d'entre elles. */
type Partie = { liste: Liste; plages: Plage[] };

/** Feuilles dont un geste n'a plus les listes. */
const detachees = new WeakMap<object, Set<string>>();

/** Listes de ce qu'un geste a retiré, par ce que l'éditeur garde de ce retrait. */
const retirees = new WeakMap<object, Partie[]>();

const AUCUNE: ReadonlySet<string> = new Set();

const REPERES = ['type', 'operator', 'allowBlank', 'showDropDown', 'errorStyle', 'imeMode'];
const MESSAGES = ['showErrorMessage', 'showInputMessage', 'error', 'errorTitle', 'prompt', 'promptTitle'];

const memeListe = (une: Liste, autre: Liste) =>
  [...REPERES, ...MESSAGES].every((cle) => (une[cle] ?? null) === (autre[cle] ?? null)) &&
  une.formula1?.text === autre.formula1?.text &&
  une.formula2?.text === autre.formula2?.text;

/** Une référence relative part de la première case de la liste : posée ailleurs, elle en lirait d'autres. */
const estFixe = ({ formula1, formula2 }: Liste): boolean =>
  [formula1, formula2].every((formule) => !formule?.text || litDesCasesFigees(formule.text));

/** Listes à rendre avec les lignes, les colonnes ou les cases d'un geste. */
export const listesARendre = (donnees: object): Partie[] => retirees.get(donnees) ?? [];

const partiesDe = (listes: Iterable<Liste>, bande: Plage): Partie[] =>
  [...listes].flatMap((liste) => {
    const plages = (liste.ranges ?? []).flatMap((plage) => {
      const [r1, r2] = [Math.max(plage.r1, bande.r1) - bande.r1, Math.min(plage.r2, bande.r2) - bande.r1];
      const [c1, c2] = [Math.max(plage.c1, bande.c1) - bande.c1, Math.min(plage.c2, bande.c2) - bande.c1];
      return r1 > r2 || c1 > c2 ? [] : [{ r1, c1, r2, c2 }];
    });
    return plages.length ? [{ liste, plages }] : [];
  });

/** Cases qu'un élément de geste ajoute ou retire quand il se fait ; null s'il n'en déplace pas. */
function deplaceesPar(win: any): (item: Item) => { bande: Plage; ajout: boolean } | null {
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const { gc_nMaxRow0: r2, gc_nMaxCol0: c2 } = win.AscCommon;
  const [ajouts, retraits] = [
    genresDe(types, ['AddRows', 'AddCols', 'ShiftCellsRight', 'ShiftCellsBottom']),
    genresDe(types, ['RemoveRows', 'RemoveCols', 'ShiftCellsLeft', 'ShiftCellsTop']),
  ];
  const [lignes, colonnes] = [genresDe(types, ['AddRows', 'RemoveRows']), genresDe(types, ['AddCols', 'RemoveCols'])];
  return ({ Class: classe, Type: genre, Data: donnees }) => {
    const ajout = ajouts.has(genre);
    if (classe !== moteur.g_oUndoRedoWorksheet || !(ajout || retraits.has(genre))) return null;
    if (lignes.has(genre)) return { ajout, bande: { r1: donnees.from, r2: donnees.to, c1: 0, c2 } };
    if (colonnes.has(genre)) return { ajout, bande: { r1: 0, r2, c1: donnees.from, c2: donnees.to } };
    return { ajout, bande: donnees };
  };
}

/**
 * Retire de ces gestes les listes des feuilles `posees`, dont Grolot donne les listes, et `remaniees`, où les lignes et les
 * colonnes retirées reviendront avec les leurs ; rend ceux qui ne faisaient rien d'autre.
 */
export function detacherLesListes(
  win: any,
  gestes: readonly object[],
  posees: ReadonlySet<string>,
  remaniees: ReadonlySet<string> = AUCUNE,
): Set<object> {
  const vides = new Set<object>();
  const feuilles = new Set([...posees, ...remaniees]);
  if (!feuilles.size) return vides;
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const [deListes, affichage, deplacees] = [genresDeListes(types), dAffichage(win), deplaceesPar(win)];
  for (const geste of gestes as readonly Geste[]) {
    const deja = detachees.get(geste) ?? AUCUNE;
    detachees.set(geste, new Set([...deja, ...feuilles]));
    // Listes d'avant le prochain retrait, telles que le geste les a trouvées.
    const avant = new Map<unknown, Liste>();
    const restants = geste.Items.filter((item) => {
      const { Class: classe, Type: genre, SheetId, Data: donnees } = item;
      const ws = String(SheetId);
      if (classe !== moteur.g_oUndoRedoWorksheet || !feuilles.has(ws) || deja.has(ws)) return true;
      if (deListes.has(genre)) {
        const liste: Liste | null | undefined = donnees?.from;
        if (liste && !avant.has(liste.Id)) avant.set(liste.Id, liste);
        return false;
      }
      const deplacee = deplacees(item);
      if (!deplacee) return true;
      if (!deplacee.ajout) retirees.set(donnees, partiesDe(avant.values(), deplacee.bande));
      avant.clear();
      return true;
    });
    if (restants.length === geste.Items.length) continue;
    if (restants.every((item) => item.Type === types.historyitem_Unknown || affichage(item))) vides.add(geste);
    geste.Items = restants;
  }
  return vides;
}

/** Rend à ces cases, qu'un geste vient de remettre, les listes qu'elles avaient, et elles seules. */
function rendreLesListes(win: any, ws: any, parties: Partie[], { r1, c1, r2, c2 }: Plage): void {
  const plageDe = (plage: Plage) => new win.Asc.Range(plage.c1, plage.r1, plage.c2, plage.r2);
  ws.clearDataValidation([plageDe({ r1, c1, r2, c2 })], false);
  for (const { liste, plages } of parties) {
    const listes: Liste[] = ws.dataValidations?.elems ?? [];
    const posee = listes.find(({ Id }) => Id === liste.Id) ?? listes.find((autre) => memeListe(autre, liste));
    if (!plages.length || (!posee && !estFixe(liste))) continue;
    const siennes = plages.map((plage) => ({
      r1: plage.r1 + r1,
      c1: plage.c1 + c1,
      r2: plage.r2 + r1,
      c2: plage.c2 + c1,
    }));
    const rendue = (posee ?? (liste as any)).clone(true);
    rendue.ranges = canoniques([...(posee?.ranges ?? []), ...siennes].map((plage) => ({ ...plage, valeurs: [] }))).map(
      plageDe,
    );
    if (posee) ws.dataValidations.change(ws, posee, rendue, false);
    else ws.addDataValidation(rendue, false);
  }
}

/** Fait suivre les listes aux gestes rejoués du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerListesSuivies(win: any): boolean {
  const historique = win?.AscCommon?.History;
  const { WorksheetView, Worksheet, CDataValidations } = win?.AscCommonExcel ?? {};
  const [vues, feuilles, listes] = [WorksheetView, Worksheet, CDataValidations].map((classe) => classe?.prototype);
  if (!historique?.private_UndoPoint || !historique.RedoExecute || !vues?.shiftCellWatches) return false;
  if (!feuilles?.shiftDataValidation || !listes?.change || !listes.add) return false;
  if (vues[MARQUE]) return true;
  suivreLesCasesLues(win, listes);
  const { InsertRows, InsertColumns } = win.Asc.c_oAscInsertOptions;
  const { DeleteRows, DeleteColumns } = win.Asc.c_oAscDeleteOptions;
  // Une ligne retirée depuis une de ses cases : le moteur ne décalait que les listes de cette colonne.
  const { shiftDataValidation: decaler } = feuilles;
  feuilles.shiftDataValidation = function (this: any, ajout: boolean, genre: number, plage: any, ...reste: unknown[]) {
    const { gc_nMaxRow0: derniereLigne, gc_nMaxCol0: derniereColonne } = win.AscCommon;
    let entiere = plage;
    if (plage && genre === (ajout ? InsertRows : DeleteRows))
      entiere = new win.Asc.Range(0, plage.r1, derniereColonne, plage.r2);
    if (plage && genre === (ajout ? InsertColumns : DeleteColumns))
      entiere = new win.Asc.Range(plage.c1, 0, plage.c2, derniereLigne);
    if (plage && !ajout) quitter(this, entiere, reste[0]);
    return decaler.call(this, ajout, genre, entiere, ...reste);
  };
  const deplacees = deplaceesPar(win);
  let rejeu: { geste: Geste; annuler: boolean; joues: Set<object> } | undefined;
  for (const nom of ['private_UndoPoint', 'RedoExecute']) {
    const jouer = historique[nom];
    historique[nom] = function (this: any, geste: Geste, ...reste: unknown[]) {
      rejeu = { geste, annuler: nom === 'private_UndoPoint', joues: new Set() };
      try {
        return jouer.call(this, geste, ...reste);
      } finally {
        rejeu = undefined;
      }
    };
  }
  /** Élément du geste rejoué qui ajoute ou retire ces cases de `ws` : le dernier d'abord quand il se défait. */
  const rejoue = (ws: string, ajout: boolean, plage: Plage): object | undefined => {
    const { geste, annuler, joues } = rejeu!;
    const element = (annuler ? geste.Items.toReversed() : geste.Items).find((item) => {
      if (String(item.SheetId) !== ws || joues.has(item.Data)) return false;
      const trouvee = deplacees(item);
      return (
        trouvee?.ajout === (annuler ? !ajout : ajout) &&
        (['r1', 'c1', 'r2', 'c2'] as const).every((borne) => trouvee.bande[borne] === plage[borne])
      );
    });
    if (element) joues.add(element.Data);
    return element?.Data;
  };
  // Le moteur y passe après chaque déplacement rejoué, avec sa place : ses listes, il les attend du geste.
  const { shiftCellWatches: suivre } = vues;
  vues.shiftCellWatches = function (this: any, ajout: boolean, genre: number, plage: any) {
    const ws = this.model;
    if (rejeu && detachees.get(rejeu.geste)?.has(String(ws.getId()))) {
      const element = rejoue(String(ws.getId()), ajout, plage);
      if (element && !ajout) retirees.set(element, partiesDe(ws.dataValidations?.elems ?? [], plage));
      ws.shiftDataValidation(ajout, genre, plage, false);
      const parties = ajout && element && retirees.get(element);
      if (parties) rendreLesListes(win, ws, parties, plage);
    }
    return suivre.call(this, ajout, genre, plage);
  };
  vues[MARQUE] = true;
  return true;
}

/**
 * Retire des listes leurs plages entièrement comprises dans `retirees` : quand une liste en avait d'autres, que ce retrait ne
 * change pas, le moteur les gardait toutes.
 */
function quitter(ws: any, retirees: any, historique: unknown): void {
  for (const liste of [...(ws.dataValidations?.elems ?? [])]) {
    const gardees = (liste.ranges ?? []).filter((plage: Plage) => !retirees.containsRange(plage));
    if (!gardees.length || gardees.length === liste.ranges.length) continue;
    const suite = liste.clone();
    suite.ranges = gardees.map((plage: any) => plage.clone());
    ws.dataValidations.change(ws, liste, suite, historique);
  }
}

/**
 * Une liste qui lit des cases les suit une fois sa formule liée à la feuille. Le moteur la copie sans la lier à chaque
 * changement de plage : jusqu'à ce qu'on ouvre la liste, elle ne suivait plus rien.
 */
function suivreLesCasesLues(win: any, listes: any): void {
  const { add: ajouter, change: changer } = listes;
  listes.add = function (this: any, ws: any, liste: any, ...reste: unknown[]) {
    ajouter.call(this, ws, liste, ...reste);
    // Pendant l'ouverture, les feuilles qu'elle lit ne sont pas toutes là : le moteur la lie ensuite.
    if (win.Asc.editor?.isDocumentLoadComplete) liste?._init?.(ws);
  };
  listes.change = function (this: any, ws: any, ancienne: any, suivante: any, ...reste: unknown[]) {
    changer.call(this, ws, ancienne, suivante, ...reste);
    if (suivante?.ranges?.length) suivante._init?.(ws);
  };
}
