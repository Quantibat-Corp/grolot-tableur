// Gestes que l'éditeur retient par leur place : fenêtre ouverte (« Supprimer la feuille ? »), plage en cours de choix pour
// une fenêtre, nom d'onglet en cours de frappe, onglet en cours de glissement. Une feuille ou une ligne ajoutée, rangée ou
// retirée par Grolot pendant ce temps, le geste porterait sur sa voisine.

import { nomDemande } from './nom-feuille';
import type { Operation } from './ombre';

/** L'opération change-t-elle le rang d'une feuille ? */
export const changeLesRangs = ({ op, position }: Operation): boolean =>
  op === 'feuille.creer' || op === 'feuille.supprimer' || (op === 'feuille.modifier' && position !== undefined);

/** L'opération renomme-t-elle une feuille ? */
export const renomme = ({ op, nom }: Operation): boolean => op === 'feuille.modifier' && Boolean(nom);

/** L'opération déplace-t-elle ce qu'un geste ouvert désigne par sa place ? */
export const deplaceLesPlaces = (operation: Operation): boolean =>
  changeLesRangs(operation) || /^(lignes|colonnes)\./.test(operation.op);

/** Fin d'un glissement : `dragend` ne remonte pas quand l'onglet a été redessiné, et la souris ne parle plus qu'après. */
const FINS = ['dragend', 'drop', 'mousemove', 'mousedown', 'keydown'];

export class GestesOuverts {
  private glissement = false;

  /** `win` : le cadre de l'éditeur ; `hote` : la page autour, où Grolot demande le nom d'une feuille. */
  constructor(
    private win: any,
    private hote: Document = document,
  ) {
    const doc: Document | undefined = win.document;
    doc?.addEventListener('dragstart', () => (this.glissement = true), true);
    for (const fin of FINS) doc?.addEventListener(fin, () => (this.glissement = false), true);
  }

  ouvert(): boolean {
    const doc: Document | undefined = this.win.document;
    return Boolean(
      this.glissement ||
      this.win.Asc?.editor?.wb?.selectionDialogMode ||
      Number(doc?.querySelector('.modals-mask')?.getAttribute('counter')) > 0 ||
      doc?.querySelector('input.inline-rename') ||
      nomDemande(this.hote),
    );
  }
}
