// Noms définis (plages et taux nommés, zones d'impression) et tableaux Excel cités par une formule. Grolot ne garde ni les
// uns ni les autres : la formule part avec les cases qu'ils désignent, et reste un calcul sur chaque poste et à la
// réouverture au lieu de garder sa dernière valeur.

import { enAnglais, poserEnAnglais } from './formules';

const estUnNom = (element: any): boolean => typeof element?.getDefName === 'function';
const estUnTableau = (element: any): boolean => element?.tableName !== undefined;
const seRemplace = (element: any): boolean => estUnNom(element) || estUnTableau(element);

/**
 * Cases ou nombre que désigne un élément de formule lu depuis `place` ; lui-même s'il ne se remplace pas : nom inconnu, nom
 * dont le calcul choisit ses cases (`DECALER`), dont le résultat du moment ne dirait pas la règle.
 */
function designe(element: any, place: any): any {
  if (!seRemplace(element)) return element;
  if (estUnNom(element) && element.getDefName()?.parsedRef?.outStack?.length !== 1) return element;
  const cible = element.toRef(place, true);
  return typeof cible?.getRange === 'function' || typeof cible?.value === 'number' ? cible : element;
}

/** Texte en anglais (sans « = ») de la formule analysée, ses noms et tableaux remplacés ; `undefined` si elle n'en cite pas. */
export function sansNoms(formule: any, place: any): string | undefined {
  if (!formule?.outStack?.some(seRemplace)) return undefined;
  const copie = formule.clone();
  copie.outStack = copie.outStack.map((element: any) => designe(element, place));
  return copie.assemble(true);
}

/** Noms définis du classeur, ceux de ses tableaux compris, par portée : le classeur, puis chaque feuille. */
const portees = (noms: any): Record<string, any>[] => [noms.wb, ...Object.values<any>(noms.sheet)];

/**
 * Prépare un classeur lu à part, dont le moteur laisse les noms sans les analyser et ne sait alors plus copier les
 * feuilles : ses formules lisent les cases que les noms et les tableaux désignaient, celles qui n'ont pas pu être
 * remplacées gardent la valeur du fichier, puis les noms et les tableaux disparaissent.
 */
export function retirerLesNoms(win: any, classeur: any): void {
  const { defNames } = classeur.dependencyFormulas;
  if (!portees(defNames).some((noms) => Object.keys(noms).length)) return;
  const moteur = win.AscCommonExcel;
  // Un nom s'analyse dans le classeur de cette feuille.
  const feuilleDesNoms = moteur.g_DefNameWorksheet;
  moteur.g_DefNameWorksheet = classeur.aWorksheets[0];
  try {
    enAnglais(win, () => classeur.dependencyFormulas.initOpen());
    for (const ws of classeur.aWorksheets) remplacerLesNoms(win, ws);
  } finally {
    moteur.g_DefNameWorksheet = feuilleDesNoms;
  }
  for (const noms of portees(defNames)) for (const cle of Object.keys(noms)) delete noms[cle];
  // Gardé sur cet écran seul, un tableau que l'on complète y agrandirait des sommes que les autres postes ne voient pas.
  for (const ws of classeur.aWorksheets) ws.TableParts = [];
}

function remplacerLesNoms(win: any, ws: any): void {
  const [lignes, colonnes] = [ws.getRowsCount(), ws.getColsCount()];
  if (!lignes || !colonnes) return;
  const reecrites: { place: any; contenu: string; etendue: any }[] = [];
  ws.getRange3(0, 0, lignes - 1, colonnes - 1)._foreachNoEmpty((cell: any) => {
    const formule = cell.getFormulaParsed?.();
    const etendue = formule?.getArrayFormulaRef?.() ?? null;
    if (!formule || (etendue && (etendue.r1 !== cell.nRow || etendue.c1 !== cell.nCol))) return;
    if (!formule.isParsed) enAnglais(win, () => formule.parse());
    if (!formule.outStack.some(seRemplace)) return;
    const { r1, c1, r2, c2 } = etendue ?? { r1: cell.nRow, c1: cell.nCol, r2: cell.nRow, c2: cell.nCol };
    const place = ws.getRange3(r1, c1, r2, c2);
    const texte = sansNoms(formule, place.bbox);
    const reste = formule.outStack.some(
      (element: any) => seRemplace(element) && designe(element, place.bbox) === element,
    );
    reecrites.push(
      reste
        ? { place, contenu: cell.getValueWithoutFormat(), etendue: null }
        : { place, contenu: `=${texte}`, etendue },
    );
  });
  for (const { place, contenu, etendue } of reecrites) poserEnAnglais(win, place, contenu, etendue);
}
