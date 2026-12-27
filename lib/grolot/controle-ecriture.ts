// Contrôle du résultat d'une écriture de Grolot. L'éditeur peut l'annuler en refermant son action, sans le dire (lecture
// seule, règle d'une version à venir), ou toucher à d'autres cases, et répondre comme si tout était fait. Ce contrôle
// compare des lectures de l'éditeur entre elles, avant, juste après l'écriture et à la fin, jamais la demande, qu'il
// peut récrire à sa façon (`='Métré'!D8` relu `=Métré!D8`).

import { memesVolets } from './disposition';
import { executerPourGrolot, feuilles, lireCases, lireFeuille, type CelluleLue, type FeuilleLue } from './editeur';
import { recalculer } from './formules';
import { casesRemplies } from './matrices';
import { celluleEgale, type FeuilleOmbre, type Ombre } from './ombre';

/** Écriture demandée par Grolot que l'éditeur n'a pas gardée. */
export class EcriturePerdue extends Error {
  constructor() {
    super('L’éditeur n’a pas gardé un changement de Grolot.');
  }
}

/** Ce que l'éditeur montre juste après une écriture : la feuille, ou seulement les cases écrites. */
export type Ecrite = FeuilleLue | Map<string, CelluleLue>;

const ordonnes = (a: Iterable<unknown>) => JSON.stringify([...a].map((item) => JSON.stringify(item)).sort());
const memes = (a: Iterable<unknown>, b: Iterable<unknown>) => ordonnes(a) === ordonnes(b);

const vide = (c: CelluleLue) => c.v === '' && !c.f && !c.n && !c.h;

const etendues = (cellules: Map<string, CelluleLue>) => {
  const tetes = [...cellules].filter(([, { m }]) => m);
  return casesRemplies(
    tetes.map(([position, cellule]) => {
      const [ligne, colonne] = position.split(':').map(Number);
      return { ligne, colonne, cellule };
    }),
  );
};

/**
 * Mêmes cases. Une case vide en plus n'est pas une perte : l'éditeur en crée de lui-même, au format de leur ligne ou de
 * leur colonne. Les cases qu'une formule remplit au-delà de la sienne non plus : leur nombre suit son résultat.
 */
function memesCases(
  ecrites: Map<string, CelluleLue>,
  finales: Map<string, CelluleLue>,
  positions: Iterable<string> = new Set([...ecrites.keys(), ...finales.keys()]),
): boolean {
  const [avant, apres] = [etendues(ecrites), etendues(finales)];
  const remplie = (position: string) => {
    const [ligne, colonne] = position.split(':').map(Number);
    return avant(ligne, colonne) || apres(ligne, colonne);
  };
  const seule = (cellule: CelluleLue | undefined) => cellule && { ...cellule, m: undefined };
  for (const position of positions) {
    const [ecrite, finale] = [ecrites.get(position), finales.get(position)];
    const gardee = ecrite || (finale && !vide(finale)) ? celluleEgale(seule(ecrite), seule(finale)) : true;
    if (!gardee && !remplie(position)) return false;
  }
  return true;
}

/**
 * Les valeurs que Grolot n'a pas écrites (`demandees`) sont restées sous leur ligne et leur colonne, dans la copie
 * amenée à l'écran. L'éditeur touche parfois aux voisines : retirer l'en-tête d'un tableau Excel recopie ses noms de
 * colonnes sur la ligne suivante.
 */
export function voisinesGardees(
  avant: Map<string, CelluleLue>,
  { lignes, colonnes, cellules }: Pick<FeuilleOmbre, 'lignes' | 'colonnes' | 'cellules'>,
  demandees: { has(id: string): boolean },
): boolean {
  const presentes = [new Set(lignes), new Set(colonnes)];
  for (const [id, { v, f }] of avant) {
    if (f || v === '' || demandees.has(id) || cellules.get(id)?.v === v) continue;
    if (id.split('|').every((rang, axe) => presentes[axe].has(rang))) return false;
  }
  return true;
}

/** Même feuille à l'écran. Les tailles n'en sont pas : l'éditeur ajuste les hauteurs au contenu en refermant son action. */
export function memeFeuille(a: FeuilleLue, b: FeuilleLue): boolean {
  if (a.nom !== b.nom || a.masquee !== b.masquee) return false;
  return (
    memesCases(a.cellules, b.cellules) &&
    memes(a.lignesMasquees, b.lignesMasquees) &&
    memes(a.colonnesMasquees, b.colonnesMasquees) &&
    memes(a.niveauxLignes, b.niveauxLignes) &&
    memes(a.niveauxColonnes, b.niveauxColonnes) &&
    memes(a.fusions, b.fusions) &&
    memes(a.sourcesValidations, b.sourcesValidations) &&
    memesVolets(a.volets, b.volets)
  );
}

export function wsDe(win: any, wsId: string): any {
  return feuilles(win).find((ws) => String(ws.getId()) === wsId);
}

/**
 * Écrit dans l'éditeur ; `touchees` se remplit pendant l'écriture. Rend chacune de ces feuilles telle que l'éditeur la
 * montre alors, avant de refermer son action. Recalcul compris : il change parfois une case, comme le souligné qu'il
 * donne à un LIEN_HYPERTEXTE. `cases` : celles que l'écriture a touchées, quand elle ne fait rien d'autre ; une grande
 * feuille n'est alors relue en entier qu'une fois, à la fin.
 */
export async function ecrireFeuilles(
  win: any,
  touchees: Set<FeuilleOmbre>,
  ecrire: (builder: any) => void,
  cases?: Map<FeuilleOmbre, Set<string>>,
): Promise<Map<FeuilleOmbre, Ecrite>> {
  const ecrites = new Map<FeuilleOmbre, Ecrite>();
  await executerPourGrolot(win, (builder) => {
    ecrire(builder);
    recalculer(win);
    for (const feuille of touchees) {
      const ws = wsDe(win, feuille.wsId);
      ecrites.set(feuille, cases ? lireCases(ws, cases.get(feuille) ?? []) : lireFeuille(ws, win));
    }
  });
  return ecrites;
}

/** Ce qu'une demande a écrit : ses cases par feuille quand elle n'écrit que des cellules, le contenu donné à chaque case
 * (par identifiants), et les feuilles dont des lignes ou des colonnes ont bougé. */
type Demande = {
  cases?: Map<FeuilleOmbre, Set<string>>;
  contenus?: ReadonlyMap<string, CelluleLue>;
  deplacees?: ReadonlySet<string>;
};

/**
 * Copie de ces feuilles amenée à l'écran, action refermée, sans rien émettre. Rend faux si l'éditeur n'a pas gardé ce
 * qui avait été écrit (`ecrites`).
 */
export function absorberFeuilles(
  win: any,
  ombre: Ombre,
  touchees: Iterable<FeuilleOmbre>,
  ecrites: Map<FeuilleOmbre, Ecrite>,
  { cases, contenus, deplacees }: Demande = {},
): boolean {
  let gardees = true;
  for (const feuille of touchees) {
    const ws = wsDe(win, feuille.wsId);
    if (!ws) {
      ombre.feuilles.splice(ombre.feuilles.indexOf(feuille), 1);
      gardees = false;
      continue;
    }
    const lue = lireFeuille(ws, win);
    const ecrite = ecrites.get(feuille);
    if (ecrite instanceof Map) gardees &&= memesCases(ecrite, lue.cellules, cases?.get(feuille));
    else if (ecrite) gardees &&= memeFeuille(ecrite, lue);
    ombre.absorber(feuille, lue, contenus, deplacees?.has(feuille.wsId));
  }
  ombre.rendreLesReferencesPerdues();
  return gardees;
}
