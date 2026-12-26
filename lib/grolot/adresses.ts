// Adresses A1 de la grille : colonnes et plages.

import type { Plage } from './disposition';

/** Lettres d'une colonne, d'après sa position. */
export function lettre(position: number): string {
  let texte = '';
  for (let n = position + 1; n > 0; n = Math.floor((n - 1) / 26))
    texte = String.fromCharCode(65 + ((n - 1) % 26)) + texte;
  return texte;
}

/** Adresse d'une plage : lignes entières, colonnes entières ou cellules. */
export function adresse(plage: Plage, max: { lignes: number; colonnes: number }): string {
  if (plage.c1 === 0 && plage.c2 >= max.colonnes - 1) return `${plage.r1 + 1}:${plage.r2 + 1}`;
  if (plage.r1 === 0 && plage.r2 >= max.lignes - 1) return `${lettre(plage.c1)}:${lettre(plage.c2)}`;
  return `${lettre(plage.c1)}${plage.r1 + 1}:${lettre(plage.c2)}${plage.r2 + 1}`;
}
