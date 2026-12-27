// Gestes que l'éditeur retient par leur place : fenêtre ouverte (« Supprimer la feuille ? »), plage en cours de choix pour
// une fenêtre, nom d'onglet en cours de frappe, bouton de la souris tenu (bord de colonne, poignée de recopie, plage ou
// onglet qu'on glisse). Une feuille ou une ligne ajoutée, rangée ou retirée par Grolot pendant ce temps, le geste porterait
// sur sa voisine.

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

/** Fin d'un glissement ; `dragend` ne remonte pas quand l'onglet a été redessiné : un mouvement sans bouton le dit alors. */
const FINS = ['pointerup', 'dragend', 'drop', 'keydown'];

export class GestesOuverts {
  /** Bouton de la souris enfoncé dans l'éditeur, qui en suit les mouvements même hors de son cadre. */
  private tenu = false;

  /** `win` : le cadre de l'éditeur ; `hote` : la page autour, où Grolot demande le nom d'une feuille. */
  constructor(
    private win: any,
    private hote: Document = document,
  ) {
    const doc: Document | undefined = win.document;
    // L'éditeur retient les événements de souris derrière ceux du pointeur : seuls ceux-ci arrivent toujours.
    const noter = (type: string, tenu: (evenement: PointerEvent) => boolean) =>
      doc?.addEventListener(type, (evenement) => (this.tenu = tenu(evenement as PointerEvent)), true);
    for (const debut of ['pointerdown', 'dragstart']) noter(debut, () => true);
    for (const fin of FINS) noter(fin, () => false);
    noter('pointermove', ({ buttons }) => Boolean(buttons));
    // Un onglet qu'on glisse retire le pointeur à la page : le glissement, lui, continue.
    noter('pointercancel', ({ pointerType }) => pointerType === 'mouse' && this.tenu);
    win.addEventListener?.('blur', () => (this.tenu = false));
  }

  ouvert(): boolean {
    const doc: Document | undefined = this.win.document;
    return Boolean(
      this.tenu ||
      this.win.Asc?.editor?.wb?.selectionDialogMode ||
      Number(doc?.querySelector('.modals-mask')?.getAttribute('counter')) > 0 ||
      doc?.querySelector('input.inline-rename') ||
      nomDemande(this.hote),
    );
  }
}
