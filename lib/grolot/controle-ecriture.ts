// Contrôle du résultat d'une écriture de Grolot. L'éditeur peut l'annuler en refermant son action, sans le dire (lecture
// seule, règle d'une version à venir), ou toucher à d'autres cases, et répondre comme si tout était fait. Ce contrôle
// compare des lectures de l'éditeur entre elles, avant, juste après l'écriture et à la fin, jamais la demande, qu'il
// peut récrire à sa façon (`='Métré'!D8` relu `=Métré!D8`).

import { memesVolets } from './disposition';
import { cle, executerPourGrolot, feuilles, lireFeuille, type CelluleLue, type FeuilleLue } from './editeur';
import { recalculer } from './formules';
import { casesRemplies } from './matrices';
import { celluleEgale, type FeuilleOmbre, type Ombre } from './ombre';

/** Écriture demandée par Grolot que l'éditeur n'a pas gardée. */
export class EcriturePerdue extends Error {
  constructor() {
    super('L’éditeur n’a pas gardé un changement de Grolot.');
  }
}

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
function memesCases(ecrites: Map<string, CelluleLue>, finales: Map<string, CelluleLue>): boolean {
  const [avant, apres] = [etendues(ecrites), etendues(finales)];
  const remplie = (position: string) => {
    const [ligne, colonne] = position.split(':').map(Number);
    return avant(ligne, colonne) || apres(ligne, colonne);
  };
  const seule = (cellule: CelluleLue | undefined) => cellule && { ...cellule, m: undefined };
  for (const [position, cellule] of ecrites)
    if (!celluleEgale(seule(cellule), seule(finales.get(position))) && !remplie(position)) return false;
  for (const [position, cellule] of finales)
    if (!vide(cellule) && !ecrites.has(position) && !remplie(position)) return false;
  return true;
}

const rangs = (ids: string[]) => new Map(ids.map((id, rang) => [id, rang]));

/**
 * Les valeurs que Grolot n'a pas écrites (`demandees`) sont restées sous leur ligne et leur colonne. L'éditeur touche
 * parfois aux voisines : retirer l'en-tête d'un tableau Excel recopie ses noms de colonnes sur la ligne suivante.
 */
export function voisinesGardees(
  avant: Map<string, CelluleLue>,
  ecrite: FeuilleLue,
  { lignes, colonnes }: Pick<FeuilleOmbre, 'lignes' | 'colonnes'>,
  demandees: Set<string>,
): boolean {
  const [ligne, colonne] = [rangs(lignes), rangs(colonnes)];
  for (const [id, { v, f }] of avant) {
    if (f || v === '' || demandees.has(id)) continue;
    const [l, c] = id.split('|');
    const [r, k] = [ligne.get(l), colonne.get(c)];
    if (r !== undefined && k !== undefined && ecrite.cellules.get(cle(r, k))?.v !== v) return false;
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
 * donne à un LIEN_HYPERTEXTE.
 */
export async function ecrireFeuilles(
  win: any,
  touchees: Set<FeuilleOmbre>,
  ecrire: (builder: any) => void,
): Promise<Map<FeuilleOmbre, FeuilleLue>> {
  const ecrites = new Map<FeuilleOmbre, FeuilleLue>();
  await executerPourGrolot(win, (builder) => {
    ecrire(builder);
    recalculer(win);
    for (const feuille of touchees) ecrites.set(feuille, lireFeuille(wsDe(win, feuille.wsId), win));
  });
  return ecrites;
}

/**
 * Copie de ces feuilles amenée à l'écran, action refermée, sans rien émettre. Rend faux si l'éditeur n'a pas gardé ce
 * qui avait été écrit (`ecrites`).
 */
export function absorberFeuilles(
  win: any,
  ombre: Ombre,
  touchees: Iterable<FeuilleOmbre>,
  ecrites: Map<FeuilleOmbre, FeuilleLue>,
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
    if (ecrite && !memeFeuille(ecrite, lue)) gardees = false;
    ombre.absorber(feuille, lue);
  }
  return gardees;
}
