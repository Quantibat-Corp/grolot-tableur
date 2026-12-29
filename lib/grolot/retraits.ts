// Lignes et colonnes supprimées ici. Ctrl+Z les rend, et l'éditeur ne dit pas que ce sont elles : elles reviennent sous
// d'autres identifiants, que ce registre relie aux premiers. Grolot leur rend ainsi leur ouvrage et leur place dans le
// fichier de l'acheteur, et ce qu'un autre y avait écrit s'y retrouve.

import type { Axe } from './disposition';
import type { Structure } from './ombre';

/** Lignes ou colonnes d'un geste, telles que l'éditeur les garde : à jour de ce que Grolot remanie entre-temps. */
type Rangs = { from: number; to: number };
type Retrait = { geste: object; ws: string; axe: Axe; rangs: Rangs; ids: string[] };
type Item = { SheetId?: unknown; Data?: Partial<Rangs> & { bRow?: boolean } };

export const axeDe = ({ type }: Structure): Axe => (type.startsWith('lignes') ? 'lignes' : 'colonnes');

export class Retraits {
  private retraits: Retrait[] = [];
  /** Retraits défaits, et les identifiants sous lesquels leurs lignes ou leurs colonnes sont revenues. */
  private defaits: Pick<Retrait, 'geste' | 'ids'>[] = [];

  vider(): void {
    this.retraits = [];
    this.defaits = [];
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
      this.defaits = this.defaits.filter((defait) => defait.geste !== geste && points.includes(defait.geste));
      const rangs = geste && this.rangsDe(geste, evenement);
      if (rangs) this.retraits.push({ geste, ws, axe, rangs, ids });
      return null;
    }
    for (let rang = this.retraits.length - 1; rang >= 0; rang -= 1) {
      const retrait = this.retraits[rang];
      const { from, to } = retrait.rangs;
      const rendu =
        gestes.includes(retrait.geste) &&
        retrait.ws === ws &&
        retrait.axe === axe &&
        from === evenement.position &&
        to - from + 1 === evenement.nombre;
      if (!rendu) continue;
      this.defaits.push({ geste: retrait.geste, ids });
      return this.retraits.splice(rang, 1)[0].ids;
    }
    return null;
  }

  /** Lignes et colonnes rendues par Ctrl+Z, tant que « Rétablir » peut les retirer encore. */
  rendues(points: readonly object[]): Set<string> {
    return new Set(this.defaits.flatMap(({ geste, ids }) => (points.includes(geste) ? ids : [])));
  }

  /** Identifiants des lignes ou des colonnes que ce geste a retirées, d'après ce que l'éditeur garde de lui. */
  idsDe(rangs: object): string[] {
    return this.retraits.find((retrait) => retrait.rangs === rangs)?.ids ?? [];
  }

  /** Ce que l'éditeur garde de ce retrait ; deux fois les mêmes rangs dans un geste, chaque retrait a les siens. */
  private rangsDe(
    geste: object,
    { ws, type, debut, fin }: Structure & { debut: number; fin: number },
  ): Rangs | undefined {
    const pris = new Set(this.retraits.map(({ rangs }) => rangs));
    return (geste as { Items: Item[] }).Items.find(
      ({ SheetId, Data }) =>
        String(SheetId) === ws &&
        Data?.from === debut &&
        Data.to === fin &&
        Boolean(Data.bRow) === type.startsWith('lignes') &&
        !pris.has(Data as Rangs),
    )?.Data as Rangs | undefined;
  }
}
