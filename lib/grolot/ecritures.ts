// Écritures de Grolot dans un document ouvert, jouées une par une. Un autre document en a de nouvelles : une écriture
// restée en attente dans le précédent ne retarde ni ne fait taire celles du suivant.

import type { Structure } from './ombre';

export class Ecritures {
  /** Demandes de Grolot en train d'écrire ou de sélectionner : rien n'en est renvoyé. */
  silences = 0;
  /** Lignes et colonnes déplacées par l'écriture en cours ; null hors écriture. */
  signales: Structure[] | null = null;
  private derniere: Promise<unknown> = Promise.resolve();

  /** Joue une écriture une fois la précédente finie, même en erreur. */
  aSonTour<T>(ecriture: () => Promise<T>): Promise<T> {
    const tour = this.derniere.then(ecriture, ecriture);
    this.derniere = tour.catch(() => undefined);
    return tour;
  }

  async enSilence<T>(fn: () => Promise<T>): Promise<T> {
    this.silences += 1;
    try {
      return await fn();
    } finally {
      this.silences -= 1;
    }
  }
}
