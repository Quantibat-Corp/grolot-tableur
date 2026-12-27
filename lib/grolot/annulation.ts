// Ctrl+Z ne défait que les gestes de l'utilisateur. Défait, un changement venu de Grolot repartirait comme une saisie d'ici :
// celui qui l'a fait ailleurs le perdrait.

import type { Ombre, Operation } from './ombre';

/**
 * Ce que l'écriture de Grolot devient dans la pile : elle en sort ; elle y reste, défaite comme un geste d'ici ; ou elle
 * l'efface.
 */
export type Effet = 'sortir' | 'rester' | 'effacer';

/** Gestes à défaire et à refaire, relevés avant une écriture de Grolot. */
export class Annulation {
  /** Gestes faits ou défaits avant l'écriture, tels que le moteur les garde. */
  readonly points: readonly { Items: { Class: unknown }[] }[];
  private index: number;

  constructor(private historique: any) {
    this.points = [...historique.Points];
    this.index = historique.Index;
  }

  terminer(effet: Effet): void {
    const { historique } = this;
    if (effet === 'effacer') historique.Clear();
    if (effet === 'sortir') {
      historique.Points = [...this.points];
      historique.Index = this.index;
      historique._sendCanUndoRedo();
    }
    // Le fichier a changé, même sans geste à défaire.
    historique.ForceSave = true;
  }
}

/**
 * Rejouer un geste ouvre et ferme des transactions. Quand le geste d'avant est vide, le moteur le retirait à cette
 * fermeture, avec tous ceux à rétablir : « Rétablir » ne faisait plus rien. Aucune ne se ferme donc avant la fin.
 */
export function garderCeQuiSeRetablit(historique: any): void {
  const { private_UndoPoint: rejouer } = historique;
  historique.private_UndoPoint = function (this: any, ...args: any[]) {
    this.Transaction += 1;
    try {
      return rejouer.apply(this, args);
    } finally {
      this.Transaction -= 1;
    }
  };
}

/**
 * Effet d'une écriture qui déplace des lignes, des colonnes ou des feuilles : les gestes d'avant, retenus par leur place, ne
 * se défont qu'après elle. Elle reste donc dans la pile quand la défaire n'enlève rien à personne (ligne que l'utilisateur
 * ajoute par la page, lignes ou colonnes vides retirées), et l'efface sinon.
 */
export function effetDunDeplacement(operations: Operation[], ombre: Ombre): Effet {
  const retirees = new Map<string, Set<string>>();
  for (const { op, feuille, ids, decaler } of operations) {
    if (op === 'lignes.inserer' && decaler) continue;
    if (op !== 'lignes.supprimer' && op !== 'colonnes.supprimer') return 'effacer';
    retirees.set(feuille, new Set([...(retirees.get(feuille) ?? []), ...ids]));
  }
  for (const [feuille, ids] of retirees)
    for (const [id, { v, f, n, h }] of ombre.parId(feuille)?.cellules ?? [])
      if ((v || f || n || h) && id.split('|').some((rang) => ids.has(rang))) return 'effacer';
  return 'rester';
}

const DISPOSITION = ['hauteur', 'largeur', 'masquee', 'o', 'fusions', 'volets', 'validations'];

/** Change-t-elle autre chose que des cases : tailles, masquages, niveaux, fusions, volets ou listes ? */
export const changeLaDisposition = (operation: Operation): boolean =>
  /^(ligne|colonne|feuille)\.modifier$/.test(operation.op) && DISPOSITION.some((cle) => cle in operation);
