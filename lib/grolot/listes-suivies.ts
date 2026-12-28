// Listes de choix reçues de Grolot (Statut, À prévoir) pendant que des gestes attendent d'être défaits ou refaits.
//
// Le moteur garde avec chaque geste les listes d'avant et d'après, par leur place et leur identifiant : une fois d'autres
// posées par Grolot, le défaire les doublerait. La pile s'effaçait donc entière, et une ligne ajoutée au Métré ne se défaisait
// plus : Grolot y répond toujours par la liste de ses articles. Ces gestes ne perdent plus que leurs listes ; celles de
// Grolot suivent les lignes, les colonnes et les cases qu'ils déplacent.

import type { Plage } from './disposition';
import { dAffichage, genresDe, genresDeListes } from './genres-de-gestes';
import { referencesDe } from './references';
import { canoniques } from './validations';

const MARQUE = Symbol.for('grolot.listes-suivies');

type Formule = { text?: string | null } | null;
export type Liste = { formula1?: Formule; formula2?: Formule };
type ListePosee = Liste & { Id: unknown; ranges?: Plage[] };
type Rangs = { from: number; to: number };
type Item = { Class: unknown; Type: number; SheetId: unknown; Data?: unknown };
type Geste = { Items: Item[] };

/** Feuilles dont un geste n'a plus les listes. */
const detachees = new WeakMap<object, Set<string>>();

/** Listes des lignes ou des colonnes qu'un geste a retirées, à rendre avec elles ; leur place part de la première. */
const retirees = new WeakMap<object, { liste: ListePosee; plages: Plage[] }[]>();

const AUCUNE: ReadonlySet<string> = new Set();

/** Liste de choix écrite en toutes lettres : elle ne lit aucune case. */
export const sansLecture = (liste: Liste | null | undefined): boolean =>
  [liste?.formula1, liste?.formula2].every((formule) => !formule?.text || !referencesDe(formule.text).length);

/** Part de ces plages dans les rangs `from` à `to` d'un axe, comptée depuis `from`. */
const dansLesRangs = (plages: Plage[], { from, to }: Rangs, [debut, fin]: Bornes): Plage[] =>
  plages.flatMap((plage) => {
    const [premier, dernier] = [Math.max(plage[debut], from), Math.min(plage[fin], to)];
    const { r1, c1, r2, c2 } = plage;
    return premier > dernier ? [] : [{ r1, c1, r2, c2, [debut]: premier - from, [fin]: dernier - from }];
  });

type Bornes = readonly ['r1', 'r2'] | readonly ['c1', 'c2'];
const LIGNES: Bornes = ['r1', 'r2'];
const COLONNES: Bornes = ['c1', 'c2'];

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
  const [deListes, affichage] = [genresDeListes(types), dAffichage(win)];
  const [retraits, enLignes] = [genresDe(types, ['RemoveRows', 'RemoveCols']), genresDe(types, ['RemoveRows'])];
  for (const geste of gestes as readonly Geste[]) {
    detachees.set(geste, new Set([...(detachees.get(geste) ?? []), ...feuilles]));
    let avant: ListePosee[] = [];
    const restants = geste.Items.filter(({ Class: classe, Type: genre, SheetId, Data }) => {
      if (classe !== moteur.g_oUndoRedoWorksheet || !feuilles.has(String(SheetId))) return true;
      if (deListes.has(genre)) {
        const { from: liste } = (Data ?? {}) as { from?: ListePosee | null };
        if (liste) avant.push(liste);
        return false;
      }
      if (retraits.has(genre)) {
        const bornes = enLignes.has(genre) ? LIGNES : COLONNES;
        const siennes = avant.flatMap((liste) => {
          const plages = dansLesRangs(liste.ranges ?? [], Data as Rangs, bornes);
          return plages.length ? [{ liste, plages }] : [];
        });
        if (posees.has(String(SheetId))) retirees.delete(Data as object);
        else if (siennes.length) retirees.set(Data as object, siennes);
        avant = [];
      }
      return true;
    });
    if (restants.length === geste.Items.length) continue;
    if (restants.every((item) => item.Type === types.historyitem_Unknown || affichage(item))) vides.add(geste);
    geste.Items = restants;
  }
  return vides;
}

/** Rend à ces lignes ou à ces colonnes, que le geste défait vient de remettre, les listes parties avec elles. */
function rendreLesListes(win: any, ws: any, geste: Geste, remise: Plage, bornes: Bornes): void {
  const { AscCH: types } = win;
  const retraits = genresDe(types, bornes === LIGNES ? ['RemoveRows'] : ['RemoveCols']);
  const [debut, fin] = [remise[bornes[0]], remise[bornes[1]]];
  const item = geste.Items.find(({ Type: genre, SheetId, Data }) => {
    const { from, to } = (Data ?? {}) as Partial<Rangs>;
    return retraits.has(genre) && String(SheetId) === String(ws.getId()) && from === debut && to === fin;
  });
  for (const { liste, plages } of retirees.get((item?.Data ?? {}) as object) ?? []) {
    const listes: ListePosee[] = ws.dataValidations?.elems ?? [];
    const posee = listes.find(({ Id }) => Id === liste.Id);
    // Retirée avec ces lignes, une liste qui lit des cases n'a pas suivi leurs déplacements.
    if (!posee && !sansLecture(liste)) continue;
    const libres = plages
      .map((plage) => ({ ...plage, [bornes[0]]: plage[bornes[0]] + debut, [bornes[1]]: plage[bornes[1]] + debut }))
      .map(({ r1, c1, r2, c2 }) => new win.Asc.Range(c1, r1, c2, r2))
      .filter((plage) => !listes.some(({ ranges }) => ranges?.some((occupee) => plage.intersection(occupee))));
    if (!libres.length) continue;
    const complete = (posee ?? liste) as any;
    const rendue = complete.clone(true);
    rendue.ranges = canoniques([...(posee?.ranges ?? []), ...libres].map((plage) => ({ ...plage, valeurs: [] }))).map(
      ({ r1, c1, r2, c2 }) => new win.Asc.Range(c1, r1, c2, r2),
    );
    if (posee) ws.dataValidations.change(ws, posee, rendue, false);
    else ws.addDataValidation(rendue, false);
  }
}

/** Fait suivre les listes aux gestes rejoués du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerListesSuivies(win: any): boolean {
  const historique = win?.AscCommon?.History;
  const vues = win?.AscCommonExcel?.WorksheetView?.prototype;
  const feuilles = win?.AscCommonExcel?.Worksheet?.prototype;
  if (!historique?.private_UndoPoint || !historique.RedoExecute || !vues?.shiftCellWatches) return false;
  if (!feuilles?.shiftDataValidation) return false;
  if (vues[MARQUE]) return true;
  const { InsertRows, InsertColumns } = win.Asc.c_oAscInsertOptions;
  const { DeleteRows, DeleteColumns } = win.Asc.c_oAscDeleteOptions;
  const bornesDe = (ajout: boolean, genre: number): Bornes | null => {
    if (genre === (ajout ? InsertRows : DeleteRows)) return LIGNES;
    return genre === (ajout ? InsertColumns : DeleteColumns) ? COLONNES : null;
  };
  // Une ligne retirée depuis une de ses cases : le moteur ne décalait que les listes de cette colonne.
  const { shiftDataValidation: decaler } = feuilles;
  feuilles.shiftDataValidation = function (this: any, ajout: boolean, genre: number, plage: any, ...reste: unknown[]) {
    const { gc_nMaxRow0: derniereLigne, gc_nMaxCol0: derniereColonne } = win.AscCommon;
    const bornes = plage && bornesDe(ajout, genre);
    let entiere = plage;
    if (bornes === LIGNES) entiere = new win.Asc.Range(0, plage.r1, derniereColonne, plage.r2);
    if (bornes === COLONNES) entiere = new win.Asc.Range(plage.c1, 0, plage.c2, derniereLigne);
    return decaler.call(this, ajout, genre, entiere, ...reste);
  };
  let rejoue: Geste | undefined;
  for (const nom of ['private_UndoPoint', 'RedoExecute']) {
    const jouer = historique[nom];
    historique[nom] = function (this: any, geste: Geste, ...reste: unknown[]) {
      rejoue = geste;
      try {
        return jouer.call(this, geste, ...reste);
      } finally {
        rejoue = undefined;
      }
    };
  }
  // Le moteur y passe après chaque déplacement rejoué, avec sa place : ses listes, il les attend du geste.
  const { shiftCellWatches: suivre } = vues;
  vues.shiftCellWatches = function (this: any, ajout: boolean, genre: number, plage: any) {
    if (rejoue && detachees.get(rejoue)?.has(String(this.model.getId()))) {
      this.model.shiftDataValidation(ajout, genre, plage, false);
      const bornes = ajout && bornesDe(ajout, genre);
      if (bornes) rendreLesListes(win, this.model, rejoue, plage, bornes);
    }
    return suivre.call(this, ajout, genre, plage);
  };
  vues[MARQUE] = true;
  return true;
}
