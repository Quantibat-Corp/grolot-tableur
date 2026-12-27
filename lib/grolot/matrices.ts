// Formules matricielles : une formule, posée sur sa première case, dont le résultat occupe une ou plusieurs cases. Soit
// l'utilisateur en a fixé l'étendue (Ctrl+Maj+Entrée), soit elle suit la taille du résultat (FILTRE, `=A2:A4*2`). Chaque
// case de l'étendue montre la même formule ; écrite comme une formule simple, elle donnerait partout la première
// valeur, ou une erreur. Grolot en garde l'étendue avec la première case.

import type { Axe, Plage } from './disposition';
import { cleDeFormule, enAnglais, formuleLisible, memeFormule, recalculer } from './formules';

/** Étendue « lignes x colonnes », suivie de `d` si elle suit la taille du résultat : « 3x1 », « 2x1d ». */
export type Etendue = string;

type Matricielle = { ligne: number; colonne: number; cellule: { v?: string; f?: string; m?: Etendue } };

const LUE = /^(\d+)x(\d+)(d?)$/;

/** Fonctions dont le résultat occupe d'office plusieurs cases, enregistrées ou écrites par un agent sans leur étendue. */
const DYNAMIQUES =
  'FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|RANDARRAY|TOCOL|TOROW|VSTACK|HSTACK|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSECOLS|CHOOSEROWS|EXPAND|TEXTSPLIT';
const APPEL = new RegExp(`\\b(${DYNAMIQUES})\\(`, 'i');
const NOMS = new Set(DYNAMIQUES.split('|'));

/** Une de ces fonctions est-elle dans cette formule, hors de ses textes ? */
const estDynamique = (formule: string) => APPEL.test(formule.replace(/"[^"]*"/g, '""'));

/** La même question, pour une formule lue par l'éditeur. */
export const luDynamique = ({ outStack }: any): boolean => outStack?.some((element: any) => NOMS.has(element?.name));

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

/** Étendue fixe réduite, depuis sa première case, à ce que `libre` lui laisse : jamais sur le contenu d'une autre case. */
function etendueLibre({ r1, c1, r2, c2 }: Plage, libre: (ligne: number, colonne: number) => boolean): Etendue {
  let [bas, droite] = [r2, c2];
  for (let c = c1 + 1; c <= droite; c += 1) if (!libre(r1, c)) droite = c - 1;
  for (let r = r1 + 1; r <= bas; r += 1) {
    for (let c = c1; c <= droite; c += 1) if (!libre(r, c)) bas = r - 1;
  }
  return `${bas - r1 + 1}x${droite - c1 + 1}`;
}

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

/**
 * Vide les autres cases d'une formule dont la première va recevoir autre chose : l'éditeur ne retirerait que celle-ci, et
 * laisserait leurs anciennes valeurs aux autres.
 */
export function viderRemplacees(ws: any, ecritures: Matricielle[]): void {
  for (const { ligne, colonne, cellule } of ecritures) {
    let suite: Plage | null = null;
    ws._getCellNoEmpty(ligne, colonne, (cell: any) => {
      const ref = cell?.getFormulaParsed?.()?.getArrayFormulaRef?.();
      if (!ref || ref.r1 !== ligne || ref.c1 !== colonne || (ref.r1 === ref.r2 && ref.c1 === ref.c2)) return;
      if (!memeFormule(`=${cell.getFormula()}`, cellule.f ?? '')) suite = ref;
    });
    if (!suite) continue;
    const range = ws.getRange3(ligne, colonne, (suite as Plage).r2, (suite as Plage).c2);
    range.cleanText();
    ws.workbook.handlers?.trigger('cleanCellCache', ws.getId(), [range.bbox], true);
  }
}

/** Les cases à écrire et celles de la feuille laissent-elles `formule` remplir cette case ? */
function placeLibre(ws: any, ecrites: Map<string, Matricielle['cellule']>, formule: string) {
  const convient = (f: string, v: string) => (f ? memeFormule(f, formule) : v === '');
  return (ligne: number, colonne: number): boolean => {
    const ecrite = ecrites.get(`${ligne}:${colonne}`);
    if (ecrite) return convient(ecrite.f ?? '', ecrite.v ?? '');
    let libre = true;
    ws._getCellNoEmpty(ligne, colonne, (cell: any) => {
      if (cell) libre = convient(cell.isFormula() ? `=${cell.getFormula()}` : '', cell.getValueWithoutFormat());
    });
    return libre;
  };
}

/**
 * Cases à écrire qui portent la formule d'une autre sans être dans son étendue : elle les remplissait avant qu'une ligne ou
 * une colonne ne s'y insère. Plus nombreuses que les étendues n'en couvrent, ce sont des formules à part entière.
 */
export function casesQuittees(ecritures: Matricielle[]): (ecriture: Matricielle) => boolean {
  const tetes = ecritures.filter(({ cellule: { f, m } }) => f && m);
  const places = new Map<string, number>();
  for (const { ligne, colonne, cellule } of tetes) {
    const { r1, c1, r2, c2 } = plageDe(cellule.m, ligne, colonne);
    const cle = cleDeFormule(cellule.f!);
    places.set(cle, (places.get(cle) ?? 0) + (r2 - r1 + 1) * (c2 - c1 + 1));
  }
  if (!places.size) return () => false;
  for (const { cellule } of ecritures) {
    const cle = cellule.f && cleDeFormule(cellule.f);
    if (cle && places.has(cle)) places.set(cle, places.get(cle)! - 1);
  }
  const remplie = casesRemplies(tetes);
  return ({ ligne, colonne, cellule: { f, m } }) =>
    Boolean(f && !m) && (places.get(cleDeFormule(f!)) ?? -1) >= 0 && !remplie(ligne, colonne);
}

/**
 * Parmi des cases à écrire, celles qui portent une formule matricielle que l'éditeur sait lire, dans l'ordre de la
 * feuille : la première case d'une formule passe avant celles qu'elle remplit.
 */
export function matricielles<T extends Matricielle>(win: any, ws: any, ecritures: T[]): T[] {
  const lisibles = (liste: T[]) => liste.filter(({ cellule: { f, v } }) => f && formuleLisible(win, ws, { f, v }));
  let ecrites: Map<string, Matricielle['cellule']> | undefined;
  const parPlace = () =>
    (ecrites ??= new Map(ecritures.map(({ ligne, colonne, cellule }) => [`${ligne}:${colonne}`, cellule])));
  const tetes = lisibles(ecritures.filter(({ cellule }) => cellule.m)).map((tete) => {
    const { ligne, colonne, cellule } = tete;
    if (cellule.m!.endsWith('d') || cellule.m === '1x1') return tete;
    const libre = placeLibre(ws, parPlace(), cellule.f!);
    return { ...tete, cellule: { ...cellule, m: etendueLibre(plageDe(cellule.m, ligne, colonne), libre) } };
  });
  const remplie = casesRemplies(tetes);
  const sansEtendue = ecritures.filter(
    ({ ligne, colonne, cellule: { f, m } }) => f && !m && estDynamique(f) && !remplie(ligne, colonne),
  );
  return [...tetes, ...lisibles(sansEtendue)].sort((a, b) => a.ligne - b.ligne || a.colonne - b.colonne);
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

/** Formules matricielles qui ont une case dans `plage`, avec leur étendue. */
function matriciellesDe(ws: any, plage: Plage): { formule: any; ref: Plage }[] {
  const trouvees = new Map<string, { formule: any; ref: Plage }>();
  ws.getRange3(plage.r1, plage.c1, plage.r2, plage.c2)._foreachNoEmpty((cell: any) => {
    const formule = cell.getFormulaParsed?.();
    const ref = formule?.getArrayFormulaRef?.();
    if (ref) trouvees.set(`${ref.r1}:${ref.c1}`, { formule, ref: { r1: ref.r1, c1: ref.c1, r2: ref.r2, c2: ref.c2 } });
  });
  return [...trouvees.values()];
}

/**
 * Formules matricielles que des lignes ou des colonnes insérées ou retirées traversent : l'éditeur refuse ce geste à
 * l'utilisateur, et leur laisserait leur ancienne étendue, sur les cases voisines. Une étendue fixe suit ses cases
 * restantes ; une formule qui suit la taille de son résultat se repose à sa place, et part avec sa première case.
 * Rend la suite, à jouer après le geste, `fait` ou refusé par l'éditeur.
 */
export function traverser(win: any, ws: any, axe: Axe, plage: Plage, ajout: boolean): (fait: boolean) => void {
  const [debut, fin] = axe === 'lignes' ? (['r1', 'r2'] as const) : (['c1', 'c2'] as const);
  const [premier, dernier] = [plage[debut], plage[fin]];
  const suites: ((fait: boolean) => void)[] = [];
  for (const { formule, ref } of matriciellesDe(ws, ajout ? { ...plage, [fin]: premier } : plage)) {
    if (ajout ? ref[debut] >= premier : ref[debut] >= premier && ref[fin] <= dernier) continue;
    const teteRetiree = !ajout && ref[debut] >= premier;
    const suit = (formule.getCm?.() ?? null) === null ? '' : 'd';
    const texte = `=${ws.getRange3(ref.r1, ref.c1, ref.r1, ref.c1).getFormula()}`;
    ws.getRange3(ref.r1, ref.c1, ref.r2, ref.c2).cleanText();
    if (suit && teteRetiree) continue;
    const seule = { ...ref, [debut]: teteRetiree ? dernier + 1 : ref[debut] };
    const retirees = Math.min(ref[fin], dernier) - Math.max(ref[debut], premier) + 1;
    const taille = ref[fin] - ref[debut] + 1 + (ajout ? dernier - premier + 1 : -retirees);
    poserMatricielle(win, ws, seule.r1, seule.c1, texte, '1x1');
    suites.push((fait) => {
      if (!fait) {
        ws.getRange3(seule.r1, seule.c1, seule.r1, seule.c1).cleanText();
        poserMatricielle(win, ws, ref.r1, ref.c1, texte, `${ref.r2 - ref.r1 + 1}x${ref.c2 - ref.c1 + 1}${suit}`);
        return;
      }
      const [r1, c1] = axe === 'lignes' ? [Math.min(seule.r1, premier), ref.c1] : [ref.r1, Math.min(seule.c1, premier)];
      const autre = axe === 'lignes' ? ref.c2 - ref.c1 + 1 : ref.r2 - ref.r1 + 1;
      const suivie = `=${ws.getRange3(r1, c1, r1, c1).getFormula()}`;
      poserMatricielle(
        win,
        ws,
        r1,
        c1,
        suivie,
        `${axe === 'lignes' ? `${taille}x${autre}` : `${autre}x${taille}`}${suit}`,
      );
    });
  }
  return (fait) => suites.forEach((suite) => suite(fait));
}

/** Pose des formules matricielles une fois écrites toutes les valeurs dont leur étendue dépend. */
export function poserMatricielles(win: any, aPoser: (Matricielle & { ws: any })[]): void {
  if (!aPoser.length) return;
  recalculer(win);
  for (const { ws, ligne, colonne, cellule } of aPoser)
    poserMatricielle(win, ws, ligne, colonne, cellule.f ?? '', cellule.m);
}
