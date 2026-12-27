// Ctrl+Z ne défait que les gestes de l'utilisateur. Défait, un changement venu de Grolot repartirait comme une saisie d'ici :
// celui qui l'a fait ailleurs le perdrait.

/** Gestes à défaire et à refaire, relevés avant une écriture de Grolot. */
export class Annulation {
  private points: unknown[];
  private index: number;

  constructor(private historique: any) {
    this.points = [...historique.Points];
    this.index = historique.Index;
  }

  /**
   * Retire l'écriture de Grolot de ce que Ctrl+Z défait. `deplacee` : des lignes, des colonnes ou des feuilles ont changé
   * de place ou de nom, et les gestes d'avant, retenus par leur place, toucheraient d'autres cases : aucun ne se défait plus.
   */
  terminer(deplacee: boolean): void {
    const { historique } = this;
    if (deplacee) historique.Clear();
    else {
      historique.Points = this.points;
      historique.Index = this.index;
      historique._sendCanUndoRedo();
    }
    // Le fichier a changé, même sans geste à défaire.
    historique.ForceSave = true;
  }
}
