// Cases qu'occupe une formule sur plusieurs cases, dans la copie d'une feuille et à l'écran. Leur nombre suit son
// résultat : elle en gagne et en perd sans que personne ne saisisse.

import type { CelluleLue } from './editeur';
import { cleDeFormule, memeFormule } from './formules';
import { casesRemplies, plageDe } from './matrices';
import type { CelluleDb, FeuilleOmbre } from './ombre';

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

/** Formule dont l'étendue change, à sa place, et ce que la copie avait dans sa case. */
export type Agrandie = Tete & { cellule: CelluleLue & { f: string; m: string }; avant?: CelluleLue };

type Copie = Pick<FeuilleOmbre, 'lignes' | 'colonnes' | 'cellules'>;

/**
 * Cases qu'une formule a prises à la même, posée ailleurs (`connues`, dans la copie) et toujours là : le texte n'y change
 * pas, et ne dit donc pas aux autres postes laquelle des deux les remplit maintenant. `ecrites` : cases déjà dans l'envoi.
 */
export function casesReprises(
  copie: Copie,
  connues: Tete[],
  agrandies: Agrandie[],
  ecrites: Set<string>,
): [string, string, CelluleLue][] {
  if (!agrandies.length) return [];
  const autres = new Map<string, Tete[]>();
  for (const tete of connues) {
    if (!deborde(tete.cellule) || tete.cellule.m === A_RENDRE) continue;
    if (ecrites.has(`${copie.lignes[tete.ligne]}|${copie.colonnes[tete.colonne]}`)) continue;
    const cle = cleDeFormule(tete.cellule.f);
    autres.set(cle, [...(autres.get(cle) ?? []), tete]);
  }
  return agrandies.flatMap(({ ligne, colonne, cellule }) => {
    const voisines = (autres.get(cleDeFormule(cellule.f)) ?? []).filter(
      (tete) => (tete.ligne !== ligne || tete.colonne !== colonne) && memeFormule(tete.cellule.f ?? '', cellule.f),
    );
    const ici = plageDe(cellule.m, ligne, colonne);
    return voisines.flatMap((tete) => {
      const la = plageDe(tete.cellule.m, tete.ligne, tete.colonne);
      return copie.lignes.slice(Math.max(ici.r1, la.r1), Math.min(ici.r2, la.r2) + 1).flatMap((l) =>
        copie.colonnes
          .slice(Math.max(ici.c1, la.c1), Math.min(ici.c2, la.c2) + 1)
          .flatMap((c): [string, string, CelluleLue][] => {
            const remplie = ecrites.has(`${l}|${c}`) ? undefined : copie.cellules.get(`${l}|${c}`);
            return remplie?.f && !remplie.m ? [[l, c, remplie]] : [];
          }),
      );
    });
  });
}

/**
 * Cases qu'une formule remplit depuis que son étendue s'est agrandie et que l'envoi ne dit pas (`dites`) : la copie les
 * tient d'une réponse de Grolot, qui les a pourtant vidées si l'étendue s'est réduite un moment après cette réponse.
 */
export function casesGagnees(copie: Copie, agrandies: Agrandie[], dites: Set<string>): [string, string, CelluleLue][] {
  return agrandies.flatMap(({ ligne, colonne, cellule, avant }) => {
    const tenues = deborde(avant) && memeFormule(avant.f, cellule.f) ? plageDe(avant.m, ligne, colonne) : null;
    const { r1, c1, r2, c2 } = plageDe(cellule.m, ligne, colonne);
    return copie.lignes.slice(r1, r2 + 1).flatMap((l, dl) =>
      copie.colonnes.slice(c1, c2 + 1).flatMap((c, dc): [string, string, CelluleLue][] => {
        const tenue = tenues && r1 + dl <= tenues.r2 && c1 + dc <= tenues.c2;
        const remplie = tenue || dites.has(`${l}|${c}`) ? undefined : copie.cellules.get(`${l}|${c}`);
        return remplie?.f && !remplie.m ? [[l, c, remplie]] : [];
      }),
    );
  });
}

/**
 * Formules que personne n'a touchées et qui viennent de prendre une case écrite ici : à une autre formule, ou à une valeur
 * effacée. Elles partent avec elle. Seule, la case serait chez Grolot une formule à elle dès que la première change ailleurs.
 */
export function premieresDe(copie: Copie, montrees: Tete[], ecritures: CelluleDb[]): Tete[] {
  const seules = ecritures.filter(({ f, m, s, r }) => f && !m && !s?.mat && r !== 'contenu');
  if (!seules.length || !montrees.length) return [];
  const ecrites = new Set(ecritures.map(({ l, c }) => `${l}|${c}`));
  const formules = new Set(seules.map(({ f }) => cleDeFormule(f!)));
  const candidates = montrees.filter(
    ({ ligne, colonne, cellule }) =>
      formules.has(cleDeFormule(cellule.f!)) && !ecrites.has(`${copie.lignes[ligne]}|${copie.colonnes[colonne]}`),
  );
  if (!candidates.length) return [];
  const [lignes, colonnes] = [copie.lignes, copie.colonnes].map((ids) => new Map(ids.map((id, rang) => [id, rang])));
  const places = seules.map(({ l, c, f }) => ({ ligne: lignes.get(l) ?? -1, colonne: colonnes.get(c) ?? -1, f: f! }));
  return candidates.filter((tete) => {
    const remplie = casesRemplies([tete]);
    return places.some(({ ligne, colonne, f }) => remplie(ligne, colonne) && memeFormule(f, tete.cellule.f!));
  });
}

/** Case remplie par cette formule, qu'une ligne ou une colonne rendue au milieu vient d'écarter de son étendue. */
function ecartee({ cellule, ...tete }: Tete, ligne: number, colonne: number, portait?: CelluleLue): boolean {
  if (!portait?.f || portait.m || !memeFormule(portait.f, cellule.f ?? '')) return false;
  const { r1, c1, r2, c2 } = plageDe(cellule.m, tete.ligne, tete.colonne);
  return r1 <= ligne && c1 <= colonne && (ligne <= r2 || colonne <= c2);
}
