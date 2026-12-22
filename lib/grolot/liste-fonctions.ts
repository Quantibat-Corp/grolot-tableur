// Liste des fonctions proposée pendant la saisie d'une formule. L'éditeur l'ouvre avec un léger retard et n'annule pas
// cette ouverture quand la frappe suivante l'a rendue sans objet : la liste du « C » s'ouvrait après « C2 » et prenait
// la touche Entrée, si bien que la case restait en cours de saisie. Seule la dernière demande du moteur compte ici.

const MARQUE = Symbol.for('grolot.liste-fonctions');

export class ListeFonctions {
  private essais = 0;

  installer(win: any): boolean {
    const api = win?.Asc?.editor;
    const liste = win?.SSE?.getController?.('DocumentHolder')?.getView?.('DocumentHolder')?.funcMenu;
    if (!liste || typeof api?.asc_registerCallback !== 'function') {
      // La vue se construit après l'ouverture du document : elle est attendue un moment.
      if (win?.SSE && (this.essais += 1) <= 40) setTimeout(() => this.installer(win), 250);
      return false;
    }
    if (liste[MARQUE]) return true;
    liste[MARQUE] = true;

    let demandee = false;
    api.asc_registerCallback('asc_onFormulaCompleteMenu', (fonctions: unknown[] | null) => {
      demandee = Boolean(fonctions);
      if (!demandee && liste.isVisible()) liste.hide();
    });
    const ouvrir = liste.show;
    liste.show = (...args: any[]) => {
      if (demandee) return ouvrir.apply(liste, args);
    };
    return true;
  }
}
