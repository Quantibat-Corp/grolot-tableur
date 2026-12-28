// Ordre des lignes et des colonnes de chaque feuille, celles qui ont été retirées comprises. Deux lignes voisines, retirées
// de deux côtés puis rendues par Ctrl+Z, reviennent à la même place : seul cet ordre dit laquelle va au-dessus.

import type { Axe } from './disposition';

/** `rangs` : relevé de `ids`, refait après chaque ajout. */
type Ordre = { ids: string[]; rangs: Map<string, number> | null };

const cle = (ws: string, axe: Axe) => `${ws}|${axe}`;

export class OrdreDesRangs {
  private ordres = new Map<string, Ordre>();
  /** Premier identifiant d'une ligne ou d'une colonne rendue sous un autre. */
  private origines = new Map<string, string>();

  vider(): void {
    this.ordres.clear();
    this.origines.clear();
  }

  /** Avant un premier changement : l'ordre part des lignes ou des colonnes que montre la feuille. */
  tenir(ws: string, axe: Axe, montres: readonly string[]): void {
    if (!this.ordres.has(cle(ws, axe))) this.ordres.set(cle(ws, axe), { ids: [...montres], rangs: null });
  }

  /** Place `ids`, ajoutés avant `suivant` ; `ancien` : identifiant que portait une ligne ou une colonne rendue. */
  ajouter(
    ws: string,
    axe: Axe,
    ids: readonly string[],
    suivant: string | undefined,
    ancien: (id: string) => string | undefined,
  ): void {
    const ordre = this.ordres.get(cle(ws, axe));
    if (!ordre) return;
    const neufs = ids.filter((id) => {
      const avant = ancien(id);
      const origine = avant === undefined ? undefined : (this.origines.get(avant) ?? avant);
      if (origine === undefined || !this.rangsDe(ws, axe, [origine])) return true;
      this.origines.set(id, origine);
      return false;
    });
    if (!neufs.length) return;
    // Après celles retirées au même endroit : rien ne dit où une ligne neuve va parmi elles.
    const [place] = (suivant !== undefined && this.rangsDe(ws, axe, [suivant])) || [ordre.ids.length];
    ordre.ids.splice(place, 0, ...neufs);
    ordre.rangs = null;
  }

  /** Rangs de ces lignes ou de ces colonnes dans cet ordre ; rien si l'une d'elles n'y est pas. */
  rangsDe(ws: string, axe: Axe, ids: readonly string[]): number[] | undefined {
    const ordre = this.ordres.get(cle(ws, axe));
    if (!ordre || !ids.length) return undefined;
    const rangs = (ordre.rangs ??= new Map(ordre.ids.map((id, rang) => [id, rang])));
    const trouves = ids.flatMap((id) => rangs.get(this.origines.get(id) ?? id) ?? []);
    return trouves.length === ids.length ? trouves : undefined;
  }
}
