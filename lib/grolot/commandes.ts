// Raccourcis d'Excel et de Google Sheets que le tableur OnlyOffice ne connaît pas :
// - Cmd+Maj+Z (Ctrl+Maj+Z) rétablit, en plus de Cmd+Y ;
// - Cmd+D recopie la première ligne de la sélection vers le bas, Cmd+R la première colonne vers la droite ;
// - Cmd+Maj+V colle les valeurs seules (sans formats ni formules), comme Google Sheets.
// Les touches sont prises avant le moteur, seulement quand la feuille a la main (pas pendant la saisie d'une
// cellule ni dans un champ d'une fenêtre de l'éditeur).

export type Commande = 'retablir' | 'recopierBas' | 'recopierDroite' | 'collerValeurs';

export type Touche = { key: string; metaKey: boolean; ctrlKey: boolean; shiftKey: boolean; altKey: boolean };

const MARQUE = Symbol.for('grolot.commandes');

/** La commande d'une touche, ou null. Sur Mac la touche Cmd, ailleurs Ctrl. */
export function commandeDe(touche: Touche, mac: boolean): Commande | null {
  const principale = mac ? touche.metaKey && !touche.ctrlKey : touche.ctrlKey && !touche.metaKey;
  if (!principale || touche.altKey) return null;
  const lettre = touche.key.toLowerCase();
  if (touche.shiftKey) {
    if (lettre === 'z') return 'retablir';
    if (lettre === 'v') return 'collerValeurs';
    return null;
  }
  if (lettre === 'd') return 'recopierBas';
  if (lettre === 'r') return 'recopierDroite';
  return null;
}

/** La feuille a la main : la zone de saisie cachée du moteur a le focus et aucune cellule n'est en édition. */
function feuilleActive(win: any, cible: EventTarget | null): boolean {
  const api = win.Asc?.editor;
  if (!api?.wb) return false;
  if ((cible as HTMLElement | null)?.id !== 'area_id') return false;
  return !api.wb.getCellEditMode?.();
}

export class CommandesTableur {
  /** Prend les raccourcis dans la fenêtre du tableur ; sans effet si c'est déjà fait. */
  installer(win: any): boolean {
    if (!win?.document || win[MARQUE]) return Boolean(win?.[MARQUE]);
    win[MARQUE] = true;
    const mac = /Mac/i.test(win.navigator?.platform ?? '');
    win.addEventListener(
      'keydown',
      (ev: KeyboardEvent) => {
        const commande = commandeDe(ev, mac);
        if (!commande || !feuilleActive(win, ev.target)) return;
        ev.preventDefault();
        ev.stopPropagation();
        void this.executer(win, commande);
      },
      true,
    );
    return true;
  }

  async executer(win: any, commande: Commande): Promise<boolean> {
    const api = win.Asc?.editor;
    if (!api) return false;
    switch (commande) {
      case 'retablir':
        api.asc_Redo();
        return true;
      case 'recopierBas':
        return this.recopier(win, 'fillDown');
      case 'recopierDroite':
        return this.recopier(win, 'fillRight');
      case 'collerValeurs':
        return this.collerValeurs(win);
    }
  }

  /** Recopie comme le menu Remplissage de l'éditeur ; une sélection d'une seule ligne (ou colonne) recopie celle d'au-dessus (de gauche), comme Excel. */
  private recopier(win: any, sens: 'fillDown' | 'fillRight'): boolean {
    const api = win.Asc.editor;
    const type = win.Asc.c_oAscFillType?.[sens];
    if (type === undefined || typeof api.asc_FillCells !== 'function') return false;
    const ws = api.wb.getWorksheet();
    const plage = ws?.model?.selectionRange?.getLast?.();
    if (!plage) return false;
    const unique = sens === 'fillDown' ? plage.r1 === plage.r2 : plage.c1 === plage.c2;
    if (unique) {
      // Excel : Cmd+D sur une seule ligne recopie la cellule du dessus ; la sélection est étendue d'une ligne le temps de la recopie.
      if ((sens === 'fillDown' ? plage.r1 : plage.c1) === 0) return false;
      const etendue = plage.clone();
      if (sens === 'fillDown') etendue.r1 -= 1;
      else etendue.c1 -= 1;
      ws.setSelection(etendue);
      api.asc_FillCells(type);
      ws.setSelection(plage);
      return true;
    }
    api.asc_FillCells(type);
    return true;
  }

  /**
   * Colle le texte du presse-papiers seul, comme Google Sheets colle les valeurs : le moteur le lit comme une
   * saisie, sans formules ni formats. Cmd+Maj+V ne déclenche pas d'événement de collage : le texte est lu ici puis
   * remis au moteur par un événement de collage.
   */
  private async collerValeurs(win: any): Promise<boolean> {
    const zone = win.document.getElementById('area_id');
    if (!zone || !win.navigator.clipboard?.readText) return false;
    let texte: string;
    try {
      texte = await win.navigator.clipboard.readText();
    } catch {
      return false;
    }
    if (!texte) return false;
    const donnees = new win.DataTransfer();
    donnees.setData('text/plain', texte);
    zone.focus();
    zone.dispatchEvent(new win.ClipboardEvent('paste', { clipboardData: donnees, bubbles: true, cancelable: true }));
    return true;
  }
}
