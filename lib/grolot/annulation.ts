// Ctrl+Z ne défait que les gestes de l'utilisateur. Défait, un changement venu de Grolot repartirait comme une saisie d'ici :
// celui qui l'a fait ailleurs le perdrait.

import { dAffichage } from './genres-de-gestes';
import type { Ombre, Operation } from './ombre';

/**
 * Ce que l'écriture de Grolot devient dans la pile : elle en sort ; elle y reste, défaite comme un geste d'ici ; ou elle
 * l'efface.
 */
export type Effet = 'sortir' | 'rester' | 'effacer';

type Geste = { Items: { Class: unknown; SheetId: unknown; Type?: number }[] };

/** Gestes à défaire et à refaire, relevés avant une écriture de Grolot. */
export class Annulation {
  /** Gestes faits ou défaits avant l'écriture, tels que le moteur les garde. */
  points: readonly Geste[];
  /** Rang du dernier geste fait ; les suivants sont défaits. */
  index: number;

  constructor(private historique: any) {
    this.points = [...historique.Points];
    this.index = historique.Index;
  }

  /** Un de ces gestes change-t-il, dans une de ces feuilles ou dans le classeur, autre chose que des cases et l'affichage ? */
  concernent(win: any, feuilles: ReadonlySet<string>): boolean {
    if (!feuilles.size) return false;
    const affichage = dAffichage(win);
    return this.points.some(({ Items }) =>
      Items.some(
        (item) =>
          item.Class !== win.AscCommonExcel.g_oUndoRedoCell &&
          !affichage(item) &&
          (item.SheetId == null || feuilles.has(String(item.SheetId))),
      ),
    );
  }

  /** Retire des gestes devenus sans effet : « Annuler » passe au précédent. */
  oublier(vides: ReadonlySet<object>): void {
    this.index -= this.points.slice(0, this.index + 1).filter((geste) => vides.has(geste)).length;
    this.points = this.points.filter((geste) => !vides.has(geste));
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
 * Un geste ne peut plus être défait, ou refait : il sort de la pile avec ceux qu'il cache. Ceux de l'autre sens partent de
 * l'état présent et restent.
 */
export function renoncer(historique: any, annuler: boolean): void {
  const { Points: gestes, Index: rang } = historique;
  historique.Points = annuler ? gestes.slice(rang + 1) : gestes.slice(0, rang + 1);
  if (annuler) historique.Index = -1;
  historique.ForceSave = true;
  historique._sendCanUndoRedo();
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

const DISPOSITION = ['masquee', 'fusions', 'volets'];

/** Feuilles de l'éditeur dont ces opérations changent les fusions, les volets ou le masquage, ou les `champs` donnés. */
export const feuillesDisposees = (
  operations: Operation[],
  ombre: Ombre,
  champs: readonly string[] = DISPOSITION,
): Set<string> =>
  new Set(
    operations.flatMap((operation) =>
      operation.op === 'feuille.modifier' && champs.some((cle) => cle in operation)
        ? (ombre.parId(operation.feuille)?.wsId ?? [])
        : [],
    ),
  );
