// Lignes et colonnes supprimées ici. Ctrl+Z les rend, et l'éditeur ne dit pas que ce sont elles : elles reviennent sous
// d'autres identifiants, que ce registre relie aux premiers. Grolot leur rend ainsi leur ouvrage et leur place dans le
// fichier de l'acheteur, et ce qu'un autre y avait écrit s'y retrouve.

import type { Axe } from './disposition';
import type { Structure } from './ombre';

type Retrait = { geste: object; ws: string; axe: Axe; position: number; nombre: number; ids: string[] };

export const axeDe = ({ type }: Structure): Axe => (type.startsWith('lignes') ? 'lignes' : 'colonnes');

export class Retraits {
  private retraits: Retrait[] = [];

  vider(): void {
    this.retraits = [];
  }

  /**
   * `ids` ajoutés ou retirés par `gestes`, ceux que l'éditeur rejoue ou celui de l'utilisateur. Rend les identifiants que
   * portaient des lignes ou des colonnes rendues. `points` : gestes que l'éditeur peut encore défaire ou refaire.
   */
  suivre(
    evenement: Structure,
    ids: string[] | undefined,
    gestes: readonly object[],
    points: readonly object[],
  ): string[] | null {
    if (!ids?.length) return null;
    const [ws, axe] = [evenement.ws, axeDe(evenement)];
    if ('debut' in evenement) {
      const geste = gestes[gestes.length - 1];
      this.retraits = this.retraits.filter((retrait) => points.includes(retrait.geste));
      if (geste) this.retraits.push({ geste, ws, axe, position: evenement.debut, nombre: ids.length, ids });
      return null;
    }
    for (let rang = this.retraits.length - 1; rang >= 0; rang -= 1) {
      const retrait = this.retraits[rang];
      const rendu =
        gestes.includes(retrait.geste) &&
        retrait.ws === ws &&
        retrait.axe === axe &&
        retrait.position === evenement.position &&
        retrait.nombre === evenement.nombre;
      if (rendu) return this.retraits.splice(rang, 1)[0].ids;
    }
    return null;
  }
}
