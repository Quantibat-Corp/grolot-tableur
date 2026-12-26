// Formules matricielles : une formule, posée sur sa première case, dont le résultat occupe une ou plusieurs cases. Soit
// l'utilisateur en a fixé l'étendue (Ctrl+Maj+Entrée), soit elle suit la taille du résultat (FILTRE, `=A2:A4*2`). Chaque
// case de l'étendue montre la même formule ; écrite comme une formule simple, elle donnerait partout la première
// valeur, ou une erreur. Grolot en garde l'étendue avec la première case.

import type { Plage } from './disposition';
import { enAnglais, formuleLisible, memeFormule, recalculer } from './formules';

/** Étendue « lignes x colonnes », suivie de `d` si elle suit la taille du résultat : « 3x1 », « 2x1d ». */
export type Etendue = string;

type Matricielle = { ligne: number; colonne: number; cellule: { f?: string; m?: Etendue } };

const LUE = /^(\d+)x(\d+)(d?)$/;

/** Fonctions dont le résultat occupe d'office plusieurs cases, enregistrées ou écrites par un agent sans leur étendue. */
const DYNAMIQUES =
  /\b(FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|RANDARRAY|TOCOL|TOROW|VSTACK|HSTACK|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSECOLS|CHOOSEROWS|EXPAND|TEXTSPLIT)\(/i;
const sansTextes = (formule: string) => formule.replace(/"[^"]*"/g, '""');

/** Étendue de la formule matricielle dont `cell` est la première case. */
export function lireEtendue(cell: any): Etendue | undefined {
  const formule = cell.getFormulaParsed?.();
  const ref = formule?.getArrayFormulaRef?.();
  if (!ref || ref.r1 !== cell.nRow || ref.c1 !== cell.nCol) return undefined;
  const dynamique = formule.getCm?.() ?? null;
  return `${ref.r2 - ref.r1 + 1}x${ref.c2 - ref.c1 + 1}${dynamique === null ? '' : 'd'}`;
}

/** Cases couvertes par une étendue à partir de sa première case. */
export function plageDe(etendue: Etendue | undefined, ligne: number, colonne: number): Plage {
  const [, lignes, colonnes] = LUE.exec(etendue ?? '') ?? ['', '1', '1'];
  return { r1: ligne, c1: colonne, r2: ligne + Number(lignes) - 1, c2: colonne + Number(colonnes) - 1 };
}

const contient = (p: Plage, ligne: number, colonne: number) =>
  p.r1 <= ligne && ligne <= p.r2 && p.c1 <= colonne && colonne <= p.c2;

/** Cases que des formules matricielles remplissent, sans leur première case. */
export function casesRemplies(matricielles: Matricielle[]): (ligne: number, colonne: number) => boolean {
  const plages = matricielles
    .map(({ ligne, colonne, cellule }) => plageDe(cellule.m, ligne, colonne))
    .filter((p) => p.r1 !== p.r2 || p.c1 !== p.c2);
  return (ligne, colonne) => plages.some((p) => contient(p, ligne, colonne) && (p.r1 !== ligne || p.c1 !== colonne));
}

/** Case d'une feuille et étendue de la formule matricielle qui la remplit, si c'est `formule`. */
function matricielleLa(range: any, formule: string): { cell: any; ref: any } | null {
  let trouvee: { cell: any; ref: any } | null = null;
  range._foreachNoEmpty?.((cell: any) => {
    const ref = cell.getFormulaParsed?.()?.getArrayFormulaRef?.();
    if (ref && memeFormule(`=${range.getFormula()}`, formule)) trouvee = { cell, ref };
  });
  return trouvee;
}

/** Vide une case dont le contenu viendra d'une formule matricielle, sauf si cette formule y est déjà. */
export function reserver(range: any, formule: string): void {
  if (!matricielleLa(range, formule)) range.cleanText();
}

/** Parmi des cases à écrire, celles qui portent une formule matricielle que l'éditeur sait lire. */
export function matricielles<T extends Matricielle>(win: any, ws: any, ecritures: T[]): T[] {
  return ecritures.filter(
    ({ cellule: { f, m } }) => f && (m || DYNAMIQUES.test(sansTextes(f))) && formuleLisible(win, ws, f),
  );
}

/** Étendue que l'éditeur donnerait à cette formule à la saisie ; null si son résultat tient dans sa case. */
function etendueSaisie(win: any, ws: any, ligne: number, colonne: number, formule: string): any | null {
  const { parserFormula: Formule, CCellWithFormula: Case, ParseResult } = win.AscCommonExcel;
  const lue = new Formule(formule.slice(1), new Case(ws, ligne, colonne), ws);
  lue.parse(false, false, new ParseResult());
  return ws.dynamicArrayManager.getDynamicRangeByFormula(lue, null, true, false);
}

function poserMatricielle(win: any, ws: any, ligne: number, colonne: number, formule: string, etendue?: Etendue) {
  const seule = ws.getRange3(ligne, colonne, ligne, colonne);
  const deja = matricielleLa(seule, formule);
  // Case remplie par la même formule, posée plus haut ; ou formule déjà là, de la même étendue.
  if (deja && (!etendue || lireEtendue(deja.cell) === etendue)) return;
  if (deja) ws.getRange3(deja.ref.r1, deja.ref.c1, deja.ref.r2, deja.ref.c2).cleanText();
  enAnglais(win, () => {
    const poser = (p: Plage, options?: unknown) => {
      const bbox = new win.Asc.Range(p.c1, p.r1, p.c2, p.r2);
      ws.getRange3(p.r1, p.c1, p.r2, p.c2).setValue(formule, undefined, null, bbox, null, options);
      ws.workbook.handlers?.trigger('cleanCellCache', ws.getId(), [bbox], true);
    };
    if (etendue && !etendue.endsWith('d')) return poser(plageDe(etendue, ligne, colonne));
    const resultat = etendueSaisie(win, ws, ligne, colonne, formule);
    if (!resultat) return seule.setValue(formule, undefined, true);
    // Comme une saisie : sans la place de s'étendre, elle reste sur sa case et le dit (#PROPAGATION!).
    if (ws.dynamicArrayManager.isAutoExpandBBox(resultat)) return poser(resultat, { range: resultat });
    const reduite = new win.Asc.Range(colonne, ligne, colonne, ligne);
    return poser(reduite, { range: reduite, beforeSpillRange: resultat });
  });
}

/** Pose des formules matricielles une fois écrites toutes les valeurs dont leur étendue dépend. */
export function poserMatricielles(win: any, aPoser: (Matricielle & { ws: any })[]): void {
  if (!aPoser.length) return;
  recalculer(win);
  for (const { ws, ligne, colonne, cellule } of aPoser)
    poserMatricielle(win, ws, ligne, colonne, cellule.f ?? '', cellule.m);
}
