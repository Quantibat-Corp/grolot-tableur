// Contrôle du résultat d'une écriture de Grolot. L'éditeur peut l'annuler en refermant son action, sans le dire (lecture
// seule, règle d'une version à venir), ou toucher à d'autres cases, et répondre comme si tout était fait. Ce contrôle
// compare des lectures de l'éditeur entre elles, avant, juste après l'écriture et à la fin, jamais la demande, qu'il
// peut récrire à sa façon (`='Métré'!D8` relu `=Métré!D8`).

import { memesVolets } from './disposition';
import { cle, type CelluleLue, type FeuilleLue } from './editeur';
import { celluleEgale, type FeuilleOmbre } from './ombre';

/** Écriture demandée par Grolot que l'éditeur n'a pas gardée. */
export class EcriturePerdue extends Error {
  constructor() {
    super('L’éditeur n’a pas gardé un changement de Grolot.');
  }
}

const memes = (a: Iterable<unknown>, b: Iterable<unknown>) => JSON.stringify([...a]) === JSON.stringify([...b]);

const vide = (c: CelluleLue) => c.v === '' && !c.f && !c.n && !c.h;

/**
 * Mêmes cases. Une case vide en plus n'est pas une perte : l'éditeur en crée de lui-même, au format de leur ligne ou de
 * leur colonne.
 */
function memesCases(ecrites: Map<string, CelluleLue>, finales: Map<string, CelluleLue>): boolean {
  for (const [position, cellule] of ecrites) if (!celluleEgale(cellule, finales.get(position))) return false;
  for (const [position, cellule] of finales) if (!vide(cellule) && !ecrites.has(position)) return false;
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
    memes(a.validations, b.validations) &&
    memesVolets(a.volets, b.volets)
  );
}
