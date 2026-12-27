// Entrées de l'hôte en tête du menu du clic droit : sur une cellule ou une plage (menu d'édition, ou menu de
// lecture quand le document est en lecture seule) et sur l'onglet d'une feuille. Le contrôleur de l'éditeur règle
// ses entrées puis ouvre le menu ; l'ouverture attend la réponse de l'hôte (contexte.ts), au plus 300 ms, puis les
// entrées reçues sont posées en tête, suivies d'un séparateur. Hors classeur lié, ou sans entrée, le menu de
// l'éditeur s'ouvre seul et tout de suite. Un clic ou une touche pendant l'attente l'annule.
//
// Une entrée `checked` porte la coche de l'éditeur devant son libellé.
//
// Émis : host:action { id, context } au choix d'une entrée, `context` étant ce qui a été envoyé à l'hôte.

import { type Contexte, type DemandesContexte, type EntreeContexte } from './contexte';

type Envoi = (type: string, payload?: Record<string, any>) => void;

/** Ce qui est sous le clic droit, en identifiants de Grolot ; null hors classeur lié. */
export interface SourceContexte {
  contexte(onglet?: boolean): Contexte | null;
}

const MARQUE = Symbol.for('grolot.menu-contextuel');
/** Entrée posée par Grolot dans un menu de l'éditeur, avec l'état qu'elle y avait. */
const HOTE = Symbol.for('grolot.menu-contextuel.entree');

export class MenuContextuel {
  private essais = 0;
  /** Ouverture en attente : une nouvelle, un clic ou une touche rend la précédente caduque. */
  private jeton = 0;

  constructor(
    private source: SourceContexte,
    private demandes: DemandesContexte,
    private envoyer: Envoi,
  ) {}

  installer(win: any): boolean {
    const controleur = win?.SSE?.getController?.('DocumentHolder');
    const vue = controleur?.getView?.('DocumentHolder');
    const barre = win?.SSE?.getController?.('Statusbar')?.getView?.('Statusbar');
    if (!vue || !barre?.tabMenu || typeof controleur.showPopupMenu !== 'function') {
      // Les menus se construisent après l'ouverture du document : ils sont attendus un moment.
      if (win?.SSE && (this.essais += 1) <= 40) setTimeout(() => this.installer(win), 250);
      return false;
    }
    if (controleur[MARQUE]) return true;
    controleur[MARQUE] = true;

    const natif = controleur.showPopupMenu;
    const montrer = (...args: any[]) => natif.apply(controleur, args);
    controleur.showPopupMenu = (menu: any, ...args: any[]) => {
      // Menu d'une cellule ou d'une plage, en édition (ssMenu) ou en lecture (viewModeMenu).
      if (!menu || (menu !== vue.ssMenu && menu !== vue.viewModeMenu)) return montrer(menu, ...args);
      // Sans clic (`args[1]`), l'éditeur ne fait que mettre à jour le menu ouvert : une écriture de Grolot ne le ferme pas.
      if (!args[1]) {
        this.garderLeurEtat(menu);
        return montrer(menu, ...args);
      }
      win.Common?.UI?.Menu?.Manager?.hideAll?.();
      this.retirer(menu);
      const contexte = this.source.contexte(false);
      if (!contexte) return montrer(menu, ...args);
      this.attendre(win, contexte, (entrees) => {
        this.poser(win, menu, entrees, contexte);
        montrer(menu, ...args);
      });
    };

    // Menu de l'onglet : le contrôleur désigne ses entrées par leur rang avant de l'ouvrir ; les nôtres sont
    // posées après, et retirées avant qu'il ne les règle de nouveau.
    const onglets = barre.tabMenu;
    const afficher = onglets.show;
    onglets.show = (...args: any[]) => {
      this.retirer(onglets);
      const contexte = this.source.contexte(true);
      if (!contexte) return afficher.apply(onglets, args);
      this.attendre(
        win,
        contexte,
        (entrees) => {
          this.poser(win, onglets, entrees, contexte);
          afficher.apply(onglets, args);
        },
        // Le contrôleur a coupé le clavier de la feuille pour le menu ; il le rend à la fermeture du menu.
        () => win.Asc?.editor?.asc_enableKeyEvents?.(true),
      );
    };
    onglets.on?.('hide:after', () => this.retirer(onglets));
    // Un clic droit sur un onglet, menu ouvert, fait régler ses entrées par rang avant qu'il ne se referme : les
    // nôtres partent dès le clic, avant le contrôleur.
    win.document.addEventListener('contextmenu', () => this.retirer(onglets), true);
    return true;
  }

  private attendre(win: any, contexte: Contexte, suite: (entrees: EntreeContexte[]) => void, abandon?: () => void) {
    const jeton = ++this.jeton;
    const doc: Document = win.document;
    const annuler = () => {
      if (this.jeton === jeton) this.jeton += 1;
    };
    doc.addEventListener('pointerdown', annuler, true);
    doc.addEventListener('keydown', annuler, true);
    void this.demandes.demander(contexte).then((entrees) => {
      doc.removeEventListener('pointerdown', annuler, true);
      doc.removeEventListener('keydown', annuler, true);
      if (this.jeton !== jeton) {
        abandon?.();
        return;
      }
      suite(entrees);
    });
  }

  /** Entrées de l'hôte posées en tête du menu, suivies d'un séparateur. */
  private poser(win: any, menu: any, entrees: EntreeContexte[], contexte: Contexte): void {
    if (!entrees.length) return;
    const items = [...this.items(win, entrees, contexte), new win.Common.UI.MenuItem({ caption: '--' })];
    items.forEach((item, index) => {
      item[HOTE] = { disabled: Boolean(item.isDisabled?.()) };
      menu.insertItem(index, item);
    });
  }

  private items(win: any, entrees: EntreeContexte[], contexte: Contexte): any[] {
    return entrees.map((entree) => {
      if ('separator' in entree) return new win.Common.UI.MenuItem({ caption: '--' });
      const options: Record<string, any> = { caption: entree.label, value: entree.id, disabled: entree.disabled };
      // Coche dessinée par l'éditeur pour ses propres options cochées, dans le retrait gauche commun à tous les
      // éléments du menu (`shifted-right` pour les menus de case et les sous-menus) : rien ne se décale.
      if (entree.checked) Object.assign(options, { checkable: true, checked: true });
      if (entree.children) {
        const sousMenu = new win.Common.UI.Menu({
          cls: 'shifted-right',
          menuAlign: 'tl-tr',
          items: this.items(win, entree.children, contexte),
        });
        options.menu = sousMenu;
      }
      const item = new win.Common.UI.MenuItem(options);
      if (!entree.children) item.on('click', (choisi: any) => this.choisir(choisi, contexte));
      return item;
    });
  }

  private choisir(item: any, contexte: Contexte): void {
    // Une entrée à sous-menu ne fait qu'ouvrir son sous-menu.
    if (typeof item?.value !== 'string' || item.menu || item.isDisabled?.()) return;
    this.envoyer('host:action', { id: item.value, context: contexte });
  }

  /** L'éditeur règle l'état de toutes les entrées de son menu : celles de Grolot gardent le leur. */
  private garderLeurEtat(menu: any): void {
    for (const item of menu.items) if (item[HOTE]) item.setDisabled(item[HOTE].disabled);
  }

  /** Retire du menu les entrées posées par Grolot. */
  private retirer(menu: any): void {
    // Copie de la liste : chaque retrait la modifie.
    for (const item of (menu?.items ?? []).slice()) if (item?.[HOTE]) menu.removeItem(item);
  }
}
