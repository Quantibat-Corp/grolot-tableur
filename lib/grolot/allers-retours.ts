// Lignes et colonnes retirées ailleurs, puis rendues par le Ctrl+Z de l'autre. Le retrait a cassé ou raccourci les formules
// que gardent les gestes d'ici, et ce qui revient ne les répare pas : elles reprennent alors le texte qu'elles avaient.

import type { Texte } from './gestes-suivis';

/** Au-delà, les plus anciennes demandes s'oublient. */
const DEMANDES_MAX = 20;

/** Texte d'une formule, avant et après une demande. */
export type Suivie = { avant: string; apres: string };
/** `rangs` : ce qu'une demande de Grolot a ajouté ou retiré, chaque ligne et chaque colonne par le premier nom qu'elle a eu. */
type Demande = { rangs: readonly string[]; textes: ReadonlyMap<Texte, Suivie> };

export class AllersRetours {
  private demandes: Demande[] = [];

  vider(): void {
    this.demandes = [];
  }

  /**
   * Retient une demande, et toutes les formules que gardaient alors les gestes ; quand elle achève de défaire les
   * précédentes, ces formules reprennent leur texte d'avant.
   */
  noter(rangs: readonly string[], textes: ReadonlyMap<Texte, Suivie>): void {
    if (!rangs.length) return;
    this.demandes.push({ rangs, textes });
    const changes = new Set<string>();
    for (let debut = this.demandes.length - 1; debut >= 0; debut -= 1) {
      for (const rang of this.demandes[debut].rangs) if (!changes.delete(rang)) changes.add(rang);
      if (changes.size) continue;
      reparer(this.demandes.splice(debut));
      return;
    }
    if (this.demandes.length > DEMANDES_MAX) this.demandes.shift();
  }
}

/** Une formule changée entre-temps par autre chose que ces demandes garde le texte qu'elle a. */
function reparer([premiere, ...suivantes]: readonly Demande[]): void {
  for (const [texte, { avant, apres }] of premiere.textes) {
    let dernier: string | null = apres;
    for (const { textes } of suivantes) {
      const suivie = textes.get(texte);
      if (suivie) dernier = suivie.avant === dernier ? suivie.apres : null;
      if (dernier === null) break;
    }
    if (texte.formula === dernier) texte.formula = avant;
  }
}
