// Formules matricielles : une formule, posée sur sa première case, dont le résultat occupe une ou plusieurs cases. Soit
// l'utilisateur en a fixé l'étendue (Ctrl+Maj+Entrée), soit elle suit la taille du résultat (FILTRE, `=A2:A4*2`). Chaque
// case de l'étendue montre la même formule ; écrite comme une formule simple, elle donnerait partout la première
// valeur, ou une erreur. Grolot en garde l'étendue avec la première case.

import type { Plage } from './disposition';
import { enAnglais, formuleLisible, memeFormule, poserEnAnglais, recalculer } from './formules';

/** Étendue « lignes x colonnes », suivie de `d` si elle suit la taille du résultat : « 3x1 », « 2x1d ». */
export type Etendue = string;

type Matricielle = { ligne: number; colonne: number; cellule: { v?: string; f?: string; m?: Etendue; s?: object } };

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

/** Cases de la formule matricielle qui remplit une case, si c'est `formule`, et son étendue si c'est la première. */
function matricielleLa(range: any, formule: string): { ref: Plage; etendue?: Etendue } | null {
  let trouvee: { ref: Plage; etendue?: Etendue } | null = null;
  range._foreachNoEmpty?.((cell: any) => {
    const ref = cell.getFormulaParsed?.()?.getArrayFormulaRef?.();
    if (ref && memeFormule(`=${range.getFormula()}`, formule)) trouvee = { ref, etendue: lireEtendue(cell) };
  });
  return trouvee;
}

const caseDe = (ws: any, ligne: number, colonne: number) => ws.getRange3(ligne, colonne, ligne, colonne);

/** La formule qui part de cette première case remplit-elle encore toute son étendue ? Une écriture a pu en vider une case. */
function entiere(ws: any, { r1, c1, r2, c2 }: Plage): boolean {
  let remplies = 0;
  ws.getRange3(r1, c1, r2, c2)._foreachNoEmpty((cell: any) => {
    const ref = cell.getFormulaParsed?.()?.getArrayFormulaRef?.();
    if (ref?.r1 === r1 && ref.c1 === c1) remplies += 1;
  });
  return remplies === (r2 - r1 + 1) * (c2 - c1 + 1);
}

/**
 * Vide les cases de cette formule, et elles seules : tant que l'éditeur n'a pas recalculé, son étendue couvre encore la case
 * où un autre vient d'écrire.
 */
export function viderLaFormule(ws: any, { r1, c1, r2, c2 }: Plage): void {
  const range = ws.getRange3(r1, c1, r2, c2);
  const siennes: any[] = [];
  let seule = true;
  range._foreachNoEmpty((cell: any) => {
    const ref = cell.getFormulaParsed?.()?.getArrayFormulaRef?.();
    if (ref?.r1 === r1 && ref.c1 === c1) siennes.push(caseDe(ws, cell.nRow, cell.nCol));
    else if (cell.isFormula() || cell.getValueWithoutFormat() !== '') seule = false;
  });
  if (seule) range.cleanText();
  else for (const sienne of siennes) sienne.cleanText();
}

/**
 * Parmi ces écritures, celles qu'une même formule écrite avec elles remplit depuis une autre case. Une autre formule dans
 * son étendue n'est pas à elle : elle la gêne, comme une valeur.
 */
export function rempliesParLeurFormule(ecritures: Matricielle[]): (ecriture: Matricielle) => boolean {
  const tetes = ecritures.filter(({ cellule: { m } }) => m).map((tete) => [tete, casesRemplies([tete])] as const);
  return ({ ligne, colonne, cellule: { f, m } }) =>
    Boolean(f) && !m && tetes.some(([tete, la]) => la(ligne, colonne) && memeFormule(tete.cellule.f ?? '', f!));
}

/**
 * Formule que Grolot renvoie sans son étendue ni aucune mise en forme : rien n'y a changé, elle garde l'étendue qu'elle a,
 * `enAttente` d'être posée ou à l'écran.
 */
export function avecEtendueGardee<T extends Matricielle>(ws: any, ecriture: T, enAttente?: Matricielle): T {
  const { ligne, colonne, cellule } = ecriture;
  if (!cellule.f || cellule.m || cellule.s) return ecriture;
  const attendue = enAttente?.cellule;
  const etendue = attendue
    ? memeFormule(attendue.f ?? '', cellule.f) && attendue.m
    : matricielleLa(caseDe(ws, ligne, colonne), cellule.f)?.etendue;
  return etendue ? { ...ecriture, cellule: { ...cellule, m: etendue } } : ecriture;
}

/**
 * Formules de la feuille que des cases occupées empêchent de s'étendre, avec l'étendue qu'elles prendront dès qu'elles le
 * pourront. L'éditeur les tient à part, et en garde qui ont quitté leur case.
 */
function geneesDe(win: any, ws: any): Matricielle[] {
  const tenues: any[] = Object.values(ws.workbook?.dependencyFormulas?.getVolatileArrays?.() ?? {});
  return tenues.flatMap((formule) => {
    if (formule.ws !== ws || !formule.parent) return [];
    const { nRow: ligne, nCol: colonne } = formule.parent;
    const f = `=${formule.getFormula()}`;
    if (!matricielleLa(caseDe(ws, ligne, colonne), f)?.etendue) return [];
    const voulue = enAnglais(win, () => etendueSaisie(win, ws, ligne, colonne, f));
    if (!voulue) return [];
    const m = `${voulue.r2 - voulue.r1 + 1}x${voulue.c2 - voulue.c1 + 1}d`;
    return [{ ligne, colonne, cellule: { f, m } }];
  });
}

/**
 * Cases à écrire que leur formule remplit déjà depuis une autre case, à l'écran ou `enAttente` d'être posée, ou remplira
 * dès qu'elle ne sera plus gênée, et que cette demande n'écrit pas : posée là, elle en deviendrait une seconde.
 */
export function casesDejaRemplies(win: any, ws: any, ecritures: Matricielle[], enAttente: Matricielle[]): Set<string> {
  const cle = (ligne: number, colonne: number) => `${ligne}:${colonne}`;
  const ecrites = new Set(ecritures.map(({ ligne, colonne }) => cle(ligne, colonne)));
  const attendue = rempliesParLeurFormule(enAttente);
  let liberee: ((ecriture: Matricielle) => boolean) | undefined;
  const bientotRemplie = (ecriture: Matricielle) => {
    liberee ??= rempliesParLeurFormule(
      geneesDe(win, ws).filter(({ ligne, colonne }) => !ecrites.has(cle(ligne, colonne))),
    );
    return liberee(ecriture);
  };
  const remplie = (ecriture: Matricielle) => {
    const {
      ligne,
      colonne,
      cellule: { f, m },
    } = ecriture;
    if (!f || m) return false;
    if (attendue(ecriture)) return true;
    const montree = matricielleLa(caseDe(ws, ligne, colonne), f);
    if (montree) return !montree.etendue && !ecrites.has(cle(montree.ref.r1, montree.ref.c1));
    return bientotRemplie(ecriture);
  };
  return new Set(ecritures.filter(remplie).map(({ ligne, colonne }) => cle(ligne, colonne)));
}

/**
 * Formules de l'écran qui suivent la taille de leur résultat, dont une case revient à une autre formule, parmi `aPoser` ou
 * non. Vidées, puis à reposer après elle sur leur seule case : d'elles-mêmes, elles reprendraient la place avant que l'autre
 * soit posée. La même formule posée depuis une autre première case en est une autre.
 */
export function deloger(ws: any, reservees: Matricielle[], aPoser: Matricielle[] = []): Matricielle[] {
  const delogees = new Map<string, Matricielle>();
  const attendue = rempliesParLeurFormule(aPoser);
  const posee = ({ r1, c1 }: Plage, f: string) =>
    aPoser.some((tete) => tete.ligne === r1 && tete.colonne === c1 && memeFormule(tete.cellule.f ?? '', f));
  for (const { ligne, colonne, cellule } of reservees)
    for (const { formule, ref } of matriciellesDe(ws, { r1: ligne, c1: colonne, r2: ligne, c2: colonne })) {
      const f = `=${formule.getFormula()}`;
      const premiere = ref.r1 === ligne && ref.c1 === colonne;
      if (premiere || (formule.getCm?.() ?? null) === null) continue;
      if (memeFormule(f, cellule.f ?? '') && (posee(ref, f) || !attendue({ ligne, colonne, cellule }))) continue;
      viderLaFormule(ws, ref);
      delogees.set(`${ref.r1}:${ref.c1}`, { ligne: ref.r1, colonne: ref.c1, cellule: { f, m: '1x1d' } });
    }
  return [...delogees.values()];
}

/** Vide une case dont le contenu viendra d'une formule matricielle, sauf si cette formule y est déjà. */
export function reserver(range: any, formule: string): void {
  if (!matricielleLa(range, formule)) range.cleanText();
}

/**
 * Formules que Grolot dit sans étendue à elles, avec leur mise en forme ou `remplies` par la même depuis une autre case :
 * l'écran qui les étend encore les vide avant de les réécrire. À l'ouverture, une étendue absente est seulement inconnue.
 */
export function rendreSimples(ws: any, ecritures: Matricielle[], remplie: (ecriture: Matricielle) => boolean): void {
  const simples = ecritures.filter((ecriture) => {
    const { f, m, s } = ecriture.cellule;
    return f && !m && (remplie(ecriture) || (s && !estDynamique(f)));
  });
  viderRemplacees(
    ws,
    simples.map((ecriture) => ({ ...ecriture, cellule: {} })),
  );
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
      if (!ref || ref.r1 !== ligne || ref.c1 !== colonne) return;
      if (!memeFormule(`=${cell.getFormula()}`, cellule.f ?? '')) suite = ref;
    });
    if (!suite) continue;
    const { r2, c2 } = suite as Plage;
    viderLaFormule(ws, { r1: ligne, c1: colonne, r2, c2 });
    const { bbox } = ws.getRange3(ligne, colonne, r2, c2);
    ws.workbook.handlers?.trigger('cleanCellCache', ws.getId(), [bbox], true);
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
 * Parmi des cases à écrire, celles qui portent une formule matricielle que l'éditeur sait lire. `dejaRemplies` : celles
 * d'une autre case.
 */
export function matricielles<T extends Matricielle>(
  win: any,
  ws: any,
  ecritures: T[],
  dejaRemplies: ReadonlySet<string> = new Set(),
): T[] {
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
  const remplie = rempliesParLeurFormule(tetes);
  const sansEtendue = ecritures.filter((ecriture) => {
    const { f, m } = ecriture.cellule;
    return (
      f && !m && estDynamique(f) && !remplie(ecriture) && !dejaRemplies.has(`${ecriture.ligne}:${ecriture.colonne}`)
    );
  });
  return [...tetes, ...lisibles(sansEtendue)];
}

/** Étendue que l'éditeur donnerait à cette formule à la saisie ; null si son résultat tient dans sa case. */
function etendueSaisie(win: any, ws: any, ligne: number, colonne: number, formule: string): any | null {
  const { parserFormula: Formule, CCellWithFormula: Case, ParseResult } = win.AscCommonExcel;
  const lue = new Formule(formule.slice(1), new Case(ws, ligne, colonne), ws);
  lue.parse(false, false, new ParseResult());
  return ws.dynamicArrayManager.getDynamicRangeByFormula(lue, null, true, false);
}

export function poserMatricielle(
  win: any,
  ws: any,
  ligne: number,
  colonne: number,
  formule: string,
  etendue?: Etendue,
) {
  const seule = caseDe(ws, ligne, colonne);
  const deja = matricielleLa(seule, formule);
  // Case remplie par la même formule, posée plus haut ; ou formule déjà là, de la même étendue, sans case perdue.
  if (deja && (!etendue || (deja.etendue === etendue && entiere(ws, deja.ref)))) return;
  // Remplie depuis une autre case, elle n'emporte pas la formule qui la remplissait.
  if (deja?.etendue) viderLaFormule(ws, deja.ref);
  else if (deja) seule.cleanText();
  enAnglais(win, () => {
    const poser = (p: Plage, options?: unknown) => {
      const bbox = new win.Asc.Range(p.c1, p.r1, p.c2, p.r2);
      poserEnAnglais(win, ws.getRange3(p.r1, p.c1, p.r2, p.c2), formule, bbox, options);
      ws.workbook.handlers?.trigger('cleanCellCache', ws.getId(), [bbox], true);
    };
    if (etendue && !etendue.endsWith('d')) return poser(plageDe(etendue, ligne, colonne));
    const resultat = etendueSaisie(win, ws, ligne, colonne, formule);
    if (!resultat && !etendue) return poserEnAnglais(win, seule, formule);
    const reduite = new win.Asc.Range(colonne, ligne, colonne, ligne);
    // Une seule valeur pour l'instant (référence perdue, SI, faute de frappe) : elle s'étendra quand son résultat le fera.
    if (!resultat) return poser(reduite, { range: reduite });
    // Comme une saisie : sans la place de s'étendre, elle reste sur sa case et le dit (#PROPAGATION!).
    if (ws.dynamicArrayManager.isAutoExpandBBox(resultat)) return poser(resultat, { range: resultat });
    return poser(reduite, { range: reduite, beforeSpillRange: resultat });
  });
}

/** Formules matricielles qui ont une case dans `plage`, avec leur étendue. */
export function matriciellesDe(ws: any, plage: Plage): { formule: any; ref: Plage }[] {
  const trouvees = new Map<string, { formule: any; ref: Plage }>();
  ws.getRange3(plage.r1, plage.c1, plage.r2, plage.c2)._foreachNoEmpty((cell: any) => {
    const formule = cell.getFormulaParsed?.();
    const ref = formule?.getArrayFormulaRef?.();
    if (ref) trouvees.set(`${ref.r1}:${ref.c1}`, { formule, ref: { r1: ref.r1, c1: ref.c1, r2: ref.r2, c2: ref.c2 } });
  });
  return [...trouvees.values()];
}

/**
 * Parmi ces formules, celles dont une case reçoit autre chose ne sont dites que sur la leur : la formule qui leur a pris
 * cette case passe avant elles.
 */
export function cederLaPlace<T extends Matricielle>(tetes: T[], ecritures: Matricielle[]): T[] {
  const occupees = ecritures.filter(({ cellule: { f, v } }) => f || v);
  let parPlace: Map<string, Matricielle> | undefined;
  return tetes.map((tete) => {
    const { ligne, colonne, cellule } = tete;
    if (!surPlusieursCases(tete) || !cellule.m!.endsWith('d')) return tete;
    const { r1, c1, r2, c2 } = plageDe(cellule.m, ligne, colonne);
    const la = casesRemplies([tete]);
    const autre = (ecriture?: Matricielle) =>
      Boolean(ecriture) &&
      la(ecriture!.ligne, ecriture!.colonne) &&
      !memeFormule(ecriture!.cellule.f ?? '', cellule.f ?? '');
    let prise = false;
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > occupees.length) prise = occupees.some(autre);
    else {
      parPlace ??= new Map(occupees.map((ecriture) => [`${ecriture.ligne}:${ecriture.colonne}`, ecriture]));
      for (let r = r1; r <= r2 && !prise; r += 1)
        for (let c = c1; c <= c2 && !prise; c += 1) prise = autre(parPlace.get(`${r}:${c}`));
    }
    return prise ? { ...tete, cellule: { ...cellule, m: '1x1d' } } : tete;
  });
}

const surPlusieursCases = ({ cellule: { m } }: Matricielle) => Boolean(m) && !/^1x1d?$/.test(m!);

/**
 * Une formule gênée par une autre est enregistrée sur sa seule case : posée avant celle qui a la place, elle la lui
 * prendrait. Sinon, dans l'ordre de la feuille : la première case d'une formule passe avant celles qu'elle remplit.
 */
const ordreDePose = (a: Matricielle, b: Matricielle) =>
  Number(surPlusieursCases(b)) - Number(surPlusieursCases(a)) || a.ligne - b.ligne || a.colonne - b.colonne;

/** Pose des formules matricielles une fois écrites toutes les valeurs dont leur étendue dépend. */
export function poserMatricielles(win: any, aPoser: (Matricielle & { ws: any })[]): void {
  if (!aPoser.length) return;
  recalculer(win);
  const parFeuille = [...new Set(aPoser.map(({ ws }) => ws))].flatMap((ws) =>
    aPoser.filter((ecriture) => ecriture.ws === ws).sort(ordreDePose),
  );
  for (const { ws, ligne, colonne, cellule } of parFeuille)
    poserMatricielle(win, ws, ligne, colonne, cellule.f ?? '', cellule.m);
}

/** Case de tête de la formule qui remplit celle-ci depuis une autre case ; null sinon. */
export function teteDe(ws: any, ligne: number, colonne: number): [ligne: number, colonne: number] | null {
  const ref = matriciellesDe(ws, { r1: ligne, c1: colonne, r2: ligne, c2: colonne })[0]?.ref;
  return ref && (ref.r1 !== ligne || ref.c1 !== colonne) ? [ref.r1, ref.c1] : null;
}

/** Vide toutes les cases de la formule sur plusieurs cases qui passe ici : reposée, elle les reprend toutes. */
export function viderEtendue(ws: any, ligne: number, colonne: number): void {
  for (const { ref } of matriciellesDe(ws, { r1: ligne, c1: colonne, r2: ligne, c2: colonne })) viderLaFormule(ws, ref);
}
