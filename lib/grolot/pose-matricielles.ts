// Écriture de cases dont certaines portent une formule sur plusieurs cases, par Grolot ou en remettant ce qu'une annulation
// a défait.

import { cle, ecrireCellules, type Ecriture } from './editeur';
import { avecEtendueGardee, cederLaPlace, poserMatricielles, rempliesParLeurFormule, rendreSimples } from './matrices';

/**
 * Formules matricielles d'une demande, posées une fois écrites les valeurs qui les suivent : à la fin, ou avant ce qui
 * décale ou récrit les formules de l'écran (lignes, colonnes, nom de feuille).
 */
export class Matricielles {
  private restantes = new Map<string, Map<string, Ecriture>>();

  /**
   * Écrit des cellules ; une case récrite plus loin dans la demande ne garde que son dernier contenu. Rend chacune telle
   * qu'elle est comprise : une formule redite sans étendue garde la sienne.
   */
  ecrire(win: any, sheet: any, wsId: string, ecritures: Ecriture[]): Ecriture[] {
    const ws = win.Asc.editor.wbModel.getWorksheetById(wsId);
    const attente = this.restantes.get(wsId) ?? new Map<string, Ecriture>();
    this.restantes.set(wsId, attente);
    const remplie = rempliesParLeurFormule([...attente.values(), ...ecritures]);
    const suivies = ecritures.map((ecriture) => {
      const place = cle(ecriture.ligne, ecriture.colonne);
      const suivie = remplie(ecriture) ? ecriture : avecEtendueGardee(ws, ecriture, attente.get(place));
      attente.delete(place);
      return suivie;
    });
    for (const [place, tete] of attente) attente.set(place, cederLaPlace([tete], suivies)[0]);
    rendreSimples(ws, suivies, remplie);
    for (const ecriture of ecrireCellules(win, ws, sheet, suivies, [...attente.values()]))
      attente.set(cle(ecriture.ligne, ecriture.colonne), ecriture);
    return suivies;
  }

  /** Avant ce qui change une place : celles des formules en attente valent encore. */
  poser(win: any): void {
    const aPoser = [...this.restantes].flatMap(([wsId, attente]) => {
      const ws = win.Asc.editor.wbModel.getWorksheetById(wsId);
      return ws ? [...attente.values()].map((ecriture) => ({ ws, ...ecriture })) : [];
    });
    this.restantes.clear();
    poserMatricielles(win, aPoser);
  }
}
