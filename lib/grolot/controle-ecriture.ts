// Contrôle du résultat d'une écriture de Grolot. L'éditeur peut l'annuler sans le dire (lecture seule, protection,
// règle d'une version à venir) et répondre comme si elle était faite : l'écran garderait les anciennes valeurs, et une
// ligne refusée décalerait les saisies suivantes. Le résultat est donc comparé à la demande, quelle que soit la cause.

import type { CelluleLue } from './editeur';

type Contenu = Pick<CelluleLue, 't' | 'v' | 'f'>;

export type Perte = 'ordre' | 'valeurs';

/** Écriture demandée par Grolot que l'éditeur n'a pas gardée ; `ordre` : ses lignes ne sont plus celles de Grolot. */
export class EcriturePerdue extends Error {
  constructor(readonly perte: Perte) {
    super('L’éditeur n’a pas gardé un changement de Grolot.');
  }
}

/** Même contenu à l'écran, mise en forme à part ; une case absente est vide. */
function memeContenu(a: Contenu | undefined, b: Contenu | undefined): boolean {
  if (a?.f || b?.f) return (a?.f ?? '').toUpperCase() === (b?.f ?? '').toUpperCase();
  const [va, vb] = [a?.v ?? '', b?.v ?? ''];
  return va === vb || (a?.t === 'n' && b?.t === 'n' && Number(va) === Number(vb));
}

/**
 * Ce que l'éditeur a perdu d'une demande, d'après le contenu d'une feuille avant et après, par identifiants.
 * `ordre` : des lignes ou colonnes ont bougé (`deplacee`) et un contenu que la demande ne touchait pas n'est plus à sa
 * place. `valeurs` : aucune des cases à changer n'a changé ; une seule suffit à écarter un refus, car l'éditeur
 * réécrit certaines valeurs à sa façon (une date devient un nombre).
 */
export function perte(
  avant: ReadonlyMap<string, Contenu>,
  apres: ReadonlyMap<string, Contenu>,
  demandees: ReadonlyMap<string, Contenu>,
  deplacee: boolean,
  presente: (cle: string) => boolean,
): Perte | null {
  if (deplacee) {
    for (const [cle, cellule] of avant) {
      if (cellule.f || demandees.has(cle) || !presente(cle)) continue;
      if (!memeContenu(cellule, apres.get(cle))) return 'ordre';
    }
  }
  const aChanger = [...demandees].filter(([cle, voulue]) => presente(cle) && !memeContenu(avant.get(cle), voulue));
  const perdue = aChanger.length > 0 && aChanger.every(([cle]) => memeContenu(avant.get(cle), apres.get(cle)));
  return perdue ? 'valeurs' : null;
}
