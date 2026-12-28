// Listes de choix reçues de Grolot (Statut, À prévoir) pendant que des gestes attendent d'être défaits ou refaits.
//
// Le moteur garde avec chaque geste les listes d'avant et d'après, par leur place et leur identifiant : une fois d'autres
// posées par Grolot, le défaire les doublerait. La pile s'effaçait donc entière, et une ligne ajoutée au Métré ne se défaisait
// plus : Grolot y répond toujours par la liste de ses articles. Ces gestes ne perdent plus que leurs listes ; celles de
// Grolot suivent les lignes, les colonnes et les cases qu'ils déplacent.

const MARQUE = Symbol.for('grolot.listes-suivies');
const TYPES = ['DataValidationAdd', 'DataValidationChange', 'DataValidationDelete'];

type Geste = { Items: { Class: unknown; Type: number; SheetId: unknown }[] };

/** Feuilles dont un geste n'a plus les listes. */
const detachees = new WeakMap<object, Set<string>>();

/** Genres d'un geste qui change les listes d'une feuille. */
export const genresDeListes = (types: any): Set<number> =>
  new Set(TYPES.map((nom) => types[`historyitem_Worksheet_${nom}`]));

/** Retire de ces gestes les listes de ces feuilles ; rend ceux qui ne faisaient rien d'autre. */
export function detacherLesListes(win: any, gestes: readonly object[], feuilles: ReadonlySet<string>): Set<object> {
  const vides = new Set<object>();
  if (!feuilles.size) return vides;
  const { AscCH: types, AscCommonExcel: moteur } = win;
  const genres = genresDeListes(types);
  for (const geste of gestes as readonly Geste[]) {
    detachees.set(geste, new Set([...(detachees.get(geste) ?? []), ...feuilles]));
    const restants = geste.Items.filter(
      ({ Class: classe, Type: genre, SheetId }) =>
        classe !== moteur.g_oUndoRedoWorksheet || !genres.has(genre) || !feuilles.has(String(SheetId)),
    );
    if (restants.length === geste.Items.length) continue;
    if (restants.every(({ Type }) => Type === types.historyitem_Unknown)) vides.add(geste);
    geste.Items = restants;
  }
  return vides;
}

/** Fait suivre les listes aux gestes rejoués du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerListesSuivies(win: any): boolean {
  const historique = win?.AscCommon?.History;
  const vues = win?.AscCommonExcel?.WorksheetView?.prototype;
  if (!historique?.private_UndoPoint || !historique.RedoExecute || !vues?.shiftCellWatches) return false;
  if (vues[MARQUE]) return true;
  let sansListes: ReadonlySet<string> | undefined;
  for (const nom of ['private_UndoPoint', 'RedoExecute']) {
    const jouer = historique[nom];
    historique[nom] = function (this: any, geste: object, ...reste: unknown[]) {
      sansListes = detachees.get(geste);
      try {
        return jouer.call(this, geste, ...reste);
      } finally {
        sansListes = undefined;
      }
    };
  }
  // Le moteur y passe après chaque déplacement rejoué, avec sa place : ses listes, il les attend du geste.
  const { shiftCellWatches: suivre } = vues;
  vues.shiftCellWatches = function (this: any, ajout: boolean, genre: number, plage: unknown) {
    if (sansListes?.has(String(this.model.getId()))) this.model.shiftDataValidation(ajout, genre, plage, false);
    return suivre.call(this, ajout, genre, plage);
  };
  vues[MARQUE] = true;
  return true;
}
