// Insertion de lignes et de colonnes comme dans Excel et Google Sheets : le menu contextuel propose d'insérer
// au-dessus ou en dessous de la sélection, à gauche ou à droite, autant de lignes ou de colonnes qu'elle en couvre.
// OnlyOffice n'insère qu'au-dessus ou à gauche, et seulement depuis un en-tête ou le sous-menu des cellules.

export type Selection = { r1: number; r2: number; c1: number; c2: number };
export type Portee = 'lignes' | 'colonnes' | 'cellules';
export type Insertion = { axe: 'lignes' | 'colonnes'; position: number; nombre: number };
export type Entree = Insertion & { sens: 'avant' | 'apres'; libelle: string };

const MARQUE = Symbol.for('grolot.insertion');

const pluriel = (nombre: number, mot: string) => `${nombre} ${mot}${nombre > 1 ? 's' : ''}`;

/** Les insertions proposées pour une sélection : lignes pour un en-tête de ligne, colonnes pour un en-tête de colonne, les deux pour des cellules. */
export function entrees(selection: Selection, portee: Portee): Entree[] {
  const lignes = selection.r2 - selection.r1 + 1;
  const colonnes = selection.c2 - selection.c1 + 1;
  const resultat: Entree[] = [];
  if (portee !== 'colonnes') {
    resultat.push(
      {
        axe: 'lignes',
        sens: 'avant',
        position: selection.r1,
        nombre: lignes,
        libelle: `Insérer ${pluriel(lignes, 'ligne')} au-dessus`,
      },
      {
        axe: 'lignes',
        sens: 'apres',
        position: selection.r2 + 1,
        nombre: lignes,
        libelle: `Insérer ${pluriel(lignes, 'ligne')} en dessous`,
      },
    );
  }
  if (portee !== 'lignes') {
    resultat.push(
      {
        axe: 'colonnes',
        sens: 'avant',
        position: selection.c1,
        nombre: colonnes,
        libelle: `Insérer ${pluriel(colonnes, 'colonne')} à gauche`,
      },
      {
        axe: 'colonnes',
        sens: 'apres',
        position: selection.c2 + 1,
        nombre: colonnes,
        libelle: `Insérer ${pluriel(colonnes, 'colonne')} à droite`,
      },
    );
  }
  return resultat;
}

/** Une insertion qui pousserait la grille au-delà des limites du format n'est pas proposée. */
export function possible(insertion: Insertion, max: { lignes: number; colonnes: number }, occupees: number): boolean {
  return occupees + insertion.nombre <= max[insertion.axe] && insertion.position < max[insertion.axe];
}

/** Ce que la sélection devient après l'insertion : les lignes ou colonnes créées, sur l'étendue sélectionnée. */
export function selectionApres(
  insertion: Insertion,
  selection: Selection,
  portee: Portee,
  max: { lignes: number; colonnes: number },
): Selection {
  const fin = insertion.position + insertion.nombre - 1;
  if (insertion.axe === 'lignes') {
    const pleine = portee === 'lignes';
    return {
      r1: insertion.position,
      r2: fin,
      c1: pleine ? 0 : selection.c1,
      c2: pleine ? max.colonnes - 1 : selection.c2,
    };
  }
  const pleine = portee === 'colonnes';
  return { r1: pleine ? 0 : selection.r1, r2: pleine ? max.lignes - 1 : selection.r2, c1: insertion.position, c2: fin };
}

const lettre = (index: number): string => {
  let n = index + 1;
  let s = '';
  while (n > 0) {
    const reste = (n - 1) % 26;
    s = String.fromCharCode(65 + reste) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
};

/** Adresse A1 d'une plage : lignes entières, colonnes entières ou cellules. */
export function adresse(selection: Selection, max: { lignes: number; colonnes: number }): string {
  if (selection.c1 === 0 && selection.c2 >= max.colonnes - 1) return `${selection.r1 + 1}:${selection.r2 + 1}`;
  if (selection.r1 === 0 && selection.r2 >= max.lignes - 1) return `${lettre(selection.c1)}:${lettre(selection.c2)}`;
  return `${lettre(selection.c1)}${selection.r1 + 1}:${lettre(selection.c2)}${selection.r2 + 1}`;
}

// isVisible lit l'affichage réel, faux tant que le menu est fermé : l'état voulu est dans la classe posée par setVisible.
const affichee = (item: any): boolean => (item.cmpEl ? !item.cmpEl.hasClass('hidden') : item.visible !== false);

function portee(win: any, info: any): Portee | null {
  const types = win.Asc?.c_oAscSelectionType ?? {};
  const type = info?.asc_getSelectionType?.();
  if (type === types.RangeRow) return 'lignes';
  if (type === types.RangeCol) return 'colonnes';
  if (type === types.RangeCells) return 'cellules';
  return null;
}

export class InsertionGrille {
  private essais = 0;

  /** Ajoute les entrées au menu contextuel du tableur chargé dans `win` ; sans effet hors d'un classeur ou si c'est déjà fait. */
  installer(win: any): boolean {
    const controleur = win?.SSE?.getController?.('DocumentHolder');
    const vue = controleur?.getView?.('DocumentHolder');
    const menu = vue?.ssMenu;
    if (!menu || !vue.pmiInsertEntire || !vue.pmiInsertCells) {
      // Le menu se construit après l'ouverture du document : il est attendu un moment.
      if (win?.SSE && (this.essais += 1) <= 40) setTimeout(() => this.installer(win), 250);
      return false;
    }
    if (menu[MARQUE]) return true;
    const items: any[] = [];
    // Le contrôleur règle les entrées visibles puis appelle showPopupMenu : les nôtres se règlent entre les deux,
    // avant que le menu ne mesure sa hauteur.
    const montrer = controleur.showPopupMenu;
    if (typeof montrer !== 'function') return false;
    controleur.showPopupMenu = function (this: any, cible: any, ...args: any[]) {
      if (cible === menu) preparer(cible);
      return montrer.call(this, cible, ...args);
    };
    const preparer = (_cible: any) => this.preparer(win, vue, items);
    menu[MARQUE] = true;
    return true;
  }

  private preparer(win: any, vue: any, items: any[]): void {
    const menu = vue.ssMenu;
    for (const item of items) item.setVisible(false);
    const api = win.Asc?.editor;
    const ws = api?.wb?.getWorksheet?.();
    const derniere = ws?.model?.selectionRange?.getLast?.();
    // L'entrée d'origine ne s'affiche qu'avec un en-tête ; le sous-menu des cellules, avec une plage de cellules.
    const enTete = affichee(vue.pmiInsertEntire);
    const cellules = affichee(vue.pmiInsertCells);
    const p = portee(win, api?.asc_getCellInfo?.());
    if (!derniere || !p || !(enTete || cellules) || api.asc_getCellInfo().asc_getMultiselect?.()) return;
    const selection: Selection = { r1: derniere.r1, r2: derniere.r2, c1: derniere.c1, c2: derniere.c2 };
    const max = { lignes: win.AscCommon?.gc_nMaxRow ?? 1048576, colonnes: win.AscCommon?.gc_nMaxCol ?? 16384 };
    const occupees = { lignes: ws.model.getRowsCount?.() ?? 0, colonnes: ws.model.getColsCount?.() ?? 0 };
    const bloque = (enTete ? vue.pmiInsertEntire : vue.pmiInsertCells).isDisabled();
    const liste = entrees(selection, p);
    const ancre = menu.items.indexOf(enTete ? vue.pmiInsertEntire : vue.pmiInsertCells);
    liste.forEach((entree, index) => {
      let item = items[index];
      if (!item) {
        item = menu.insertItem(ancre + index, { caption: entree.libelle });
        item = menu.items[ancre + index] ?? item;
        item.on('click', () => item.grolotAction?.());
        items[index] = item;
      }
      item.setCaption(entree.libelle);
      item.setVisible(true);
      item.setDisabled(bloque || !possible(entree, max, occupees[entree.axe]));
      item.grolotAction = () => this.inserer(win, entree, selection, p, max);
    });
    // Au-dessus et à gauche remplacent l'entrée d'origine, qui ne proposait que ce sens.
    if (enTete) vue.pmiInsertEntire.setVisible(false);
  }

  private inserer(
    win: any,
    insertion: Insertion,
    selection: Selection,
    p: Portee,
    max: { lignes: number; colonnes: number },
  ): void {
    const api = win.Asc?.editor;
    const feuille = win.AscBuilder?.Cell?.Api?.GetActiveSheet?.();
    const options = win.Asc?.c_oAscInsertOptions;
    if (!api || !feuille || !options) return;
    // Le moteur insère devant la sélection des lignes ou colonnes entières, autant qu'elle en couvre : elle est
    // placée là où vont les nouvelles, sur l'étendue choisie par l'utilisateur, pour que la vue ne saute pas et
    // qu'une annulation rende une sélection de même forme. Elle reste sur les lignes ou colonnes créées.
    const range = feuille.GetRange(adresse(selectionApres(insertion, selection, p, max), max));
    range.Select();
    api.asc_insertCells(insertion.axe === 'lignes' ? options.InsertRows : options.InsertColumns);
    range.Select();
    win.Common?.NotificationCenter?.trigger?.('edit:complete');
  }
}
