// Formules sur un tableau Excel (`=SOMME(Ouvrages[Total])`) après une annulation ou un rétablissement : le moteur relit
// l'étendue du tableau pendant qu'il rejoue les lignes, avant de la lui rendre, puis la garde. Le total restait celui
// d'un tableau plus court. Une fois tout rejoué, elles la relisent et se recalculent.

const MARQUE = Symbol.for('grolot.recalcul-tableaux');

/** Corrige le calcul du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerRecalculTableaux(win: any): boolean {
  const graphe = win?.AscCommonExcel?.DependencyGraph?.prototype;
  if (!graphe?.calcTree || !graphe.notifyChanged) return false;
  if (graphe[MARQUE]) return true;
  const calculer = graphe.calcTree;
  graphe.calcTree = function (this: any, ...args: unknown[]) {
    if (!this.isLockRecal() && (this.wb.bUndoChanges || this.wb.bRedoChanges))
      this.notifyChanged(relireLesTableaux(win, this.wb));
    return calculer.apply(this, args);
  };
  graphe[MARQUE] = true;
  return true;
}

/** Oublie l'étendue gardée par les formules du classeur qui citent un tableau, et rend ces formules. */
function relireLesTableaux(win: any, classeur: any): any[] {
  if (!classeur.aWorksheets.some((ws: any) => ws.TableParts?.length)) return [];
  const { table } = win.AscCommonExcel.cElementType;
  const toutes: any[] = [];
  for (const ws of classeur.aWorksheets) ws.getAllFormulas(toutes);
  return toutes.filter((formule) => {
    const citees = formule.outStack?.filter((element: any) => element?.type === table) ?? [];
    for (const citee of citees) citee.area = null;
    return citees.length > 0;
  });
}
