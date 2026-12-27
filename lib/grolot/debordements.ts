// Cases qu'occupe une formule sur plusieurs cases, dans la copie d'une feuille et à l'écran. Leur nombre suit son
// résultat : elle en gagne et en perd sans que personne ne saisisse.

import type { CelluleLue } from './editeur';
import { memeFormule } from './formules';
import { casesRemplies, plageDe } from './matrices';

/** Première case d'une formule sur plusieurs cases, à sa place dans la feuille. */
export type Tete = { ligne: number; colonne: number; cellule: CelluleLue };

export const seule = (etendue: string) => /^1x1d?$/.test(etendue);

/** Étendue que Grolot n'a pas encore : elle part au prochain envoi, comme un résultat. */
export const A_RENDRE = '?';

/** Étendue qui suit la taille du résultat, ou à rendre : elle change sans saisie. Une étendue fixe, elle, se saisit. */
const suitLeResultat = (etendue: string | undefined) => Boolean(etendue?.endsWith('d')) || etendue === A_RENDRE;

/** Cette case porte-t-elle une formule qui en remplit d'autres ? */
export const deborde = (cellule: CelluleLue | undefined): cellule is CelluleLue & { f: string; m: string } =>
  Boolean(cellule?.f && cellule.m && !seule(cellule.m));

const placeDe = (position: string) => {
  const [ligne, colonne] = position.split(':').map(Number);
  return { ligne, colonne };
};

type Occupee = (ligne: number, colonne: number) => boolean;

/** Cases que ces formules occupent, leur première comprise. */
function occupees(tetes: Tete[]): Occupee {
  const premieres = new Set(tetes.map(({ ligne, colonne }) => `${ligne}:${colonne}`));
  const remplie = casesRemplies(tetes);
  return (ligne, colonne) => premieres.has(`${ligne}:${colonne}`) || remplie(ligne, colonne);
}

/** Cases d'une feuille à l'écran que des formules sur plusieurs cases occupent, la première comprise. */
export function matricesDe(cellules: ReadonlyMap<string, CelluleLue>): Occupee {
  return occupees(
    [...cellules].flatMap(([position, cellule]) => (deborde(cellule) ? [{ ...placeDe(position), cellule }] : [])),
  );
}

/**
 * Cases gagnées et perdues par les formules que personne n'a touchées : les mêmes, à la même place, dans la copie
 * (`connues`) et à l'écran (`montrees`).
 */
export function debordements(
  connues: Tete[],
  montrees: ReadonlyMap<string, CelluleLue>,
): { gagnee: Occupee; perdue: (ligne: number, colonne: number, portait?: CelluleLue) => boolean } {
  const gardees = connues.flatMap((connue) => {
    if (!suitLeResultat(connue.cellule.m)) return [];
    const montree = montrees.get(`${connue.ligne}:${connue.colonne}`);
    // Sans étendue à elle, sa case est maintenant remplie par une autre : une saisie, pas un résultat.
    return montree?.f && montree.m && memeFormule(montree.f, connue.cellule.f ?? '') ? [{ connue, montree }] : [];
  });
  const perdue = occupees(gardees.map(({ connue }) => connue));
  return {
    gagnee: occupees(gardees.map(({ connue, montree }) => ({ ...connue, cellule: montree }))),
    perdue: (ligne, colonne, portait) =>
      perdue(ligne, colonne) || gardees.some(({ connue }) => ecartee(connue, ligne, colonne, portait)),
  };
}

/** Case remplie par cette formule, qu'une ligne ou une colonne rendue au milieu vient d'écarter de son étendue. */
function ecartee({ cellule, ...tete }: Tete, ligne: number, colonne: number, portait?: CelluleLue): boolean {
  if (!portait?.f || portait.m || !memeFormule(portait.f, cellule.f ?? '')) return false;
  const { r1, c1, r2, c2 } = plageDe(cellule.m, tete.ligne, tete.colonne);
  return r1 <= ligne && c1 <= colonne && (ligne <= r2 || colonne <= c2);
}
