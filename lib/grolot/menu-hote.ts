// Menu déroulant des boutons que Grolot pose dans la barre de l'éditeur (vues, sélecteurs et « … » du module) :
// ouvert sous son bouton, refermé par Échap, un clic dehors ou un choix ; flèches haut et bas, Début et Fin
// parcourent les entrées actives, Entrée ou Espace choisit.

export type EntreeMenu =
  | {
      id: string;
      label: string;
      disabled?: boolean;
      /** Infobulle d'une phrase (motif d'une entrée désactivée). */
      hint?: string;
      /** Entrée de l'élément courant (choix d'une liste) : cochée pour une vue, en gras dans un sélecteur. */
      courante?: boolean;
      /** Nœuds posés avant le libellé (coche, icône). */
      avant?: Node[];
    }
  | { separator: true };

export type OptionsMenu = {
  /** Identifiant de l'élément du menu dans la page de l'éditeur. */
  id: string;
  label: string;
  /** Bord du bouton sur lequel le menu s'aligne. */
  alignement: 'gauche' | 'droite';
  /** Entrées de 28 px, comme les menus du module ; 32 px sinon, comme le menu des vues. */
  dense?: boolean;
  /** Rôle des entrées : `menuitemradio` pour un choix parmi une liste. */
  role?: 'menuitem' | 'menuitemradio';
};

const CSS = `
.grolot-menu { position: fixed; z-index: 10000; min-width: 200px; padding: 6px 0; background: #fff;
  border: 1px solid #cbcbcb; border-radius: 2px; box-shadow: 0 2px 8px rgba(0, 0, 0, .15); }
.grolot-menu.dense { min-width: 240px; border-color: #d0d0d0; }
.grolot-menu button { display: flex; width: 100%; align-items: center; gap: 10px; height: 32px; padding: 0 12px;
  border: 0; background: transparent; cursor: pointer; color: #444; font: 12px Arial, Helvetica, sans-serif;
  text-align: left; white-space: nowrap; }
.grolot-menu.dense button { height: 28px; padding: 0 16px; }
.grolot-menu button:hover:not(:disabled), .grolot-menu button:focus-visible, .grolot-menu button.actif {
  background: #e0e0e0; outline: none; }
.grolot-menu button:disabled { cursor: default; color: #b2b2b2; }
.grolot-menu.dense button.courante { font-weight: bold; }
.grolot-menu [role="separator"] { height: 1px; margin: 4px 0; background: #e1e1e1; }
`;

const ouverts = new WeakMap<Document, { id: string; fermer: (rendreFocus: boolean) => void }>();

function poserStyle(doc: Document): void {
  if (doc.getElementById('grolot-menu-css')) return;
  const style = doc.createElement('style');
  style.id = 'grolot-menu-css';
  style.textContent = CSS;
  (doc.head || doc.documentElement).appendChild(style);
}

/** Menu ouvert dans ce document, s'il y en a un. */
export function menuOuvert(doc: Document): string | null {
  return ouverts.get(doc)?.id ?? null;
}

/** Ferme le menu ouvert dans ce document ; sans effet s'il n'y en a pas. */
export function fermerMenu(doc: Document, rendreFocus = false): void {
  ouverts.get(doc)?.fermer(rendreFocus);
}

/**
 * Ouvre un menu sous `ancre`. Un seul menu est ouvert à la fois par document : un autre se ferme. `choisir`
 * reçoit l'identifiant de l'entrée choisie, après la fermeture.
 */
export function ouvrirMenu(
  doc: Document,
  ancre: HTMLElement,
  entrees: EntreeMenu[],
  options: OptionsMenu,
  choisir: (id: string) => void,
): HTMLElement {
  fermerMenu(doc);
  poserStyle(doc);
  const menu = doc.createElement('div');
  menu.id = options.id;
  menu.className = options.dense ? 'grolot-menu dense' : 'grolot-menu';
  menu.setAttribute('role', 'menu');
  menu.setAttribute('aria-label', options.label);
  for (const entree of entrees) {
    if ('separator' in entree) {
      const separateur = doc.createElement('div');
      separateur.setAttribute('role', 'separator');
      menu.appendChild(separateur);
      continue;
    }
    const item = doc.createElement('button');
    item.type = 'button';
    item.tabIndex = -1;
    item.dataset.id = entree.id;
    const role = options.role ?? 'menuitem';
    item.setAttribute('role', role);
    if (role === 'menuitemradio') item.setAttribute('aria-checked', String(Boolean(entree.courante)));
    if (entree.courante) item.classList.add('courante');
    item.disabled = Boolean(entree.disabled);
    if (entree.hint) item.title = entree.hint;
    item.append(...(entree.avant ?? []), doc.createTextNode(entree.label));
    item.addEventListener('click', () => {
      if (item.disabled) return;
      fermer(false);
      choisir(entree.id);
    });
    menu.appendChild(item);
  }
  const rect = ancre.getBoundingClientRect();
  menu.style.top = `${rect.bottom + 2}px`;
  if (options.alignement === 'droite')
    menu.style.right = `${Math.max(0, doc.documentElement.clientWidth - rect.right)}px`;
  else menu.style.left = `${Math.max(0, rect.left)}px`;
  doc.body.appendChild(menu);
  ancre.setAttribute('aria-expanded', 'true');

  const actives = () => [...menu.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
  // L'entrée active est suivie ici : l'éditeur reprend le focus clavier pour sa zone de saisie, si bien que le
  // focus du document ne dit pas où en est l'utilisateur.
  let active: HTMLButtonElement | null = null;
  const activer = (item: HTMLButtonElement | null, visible: boolean) => {
    active?.classList.remove('actif');
    active = item;
    if (!item) return;
    if (visible) item.classList.add('actif');
    item.focus();
  };
  const deplacer = (pas: number | 'debut' | 'fin') => {
    const liste = actives();
    if (!liste.length) return;
    const courant = active ? liste.indexOf(active) : -1;
    let suivant: number;
    if (pas === 'debut') suivant = 0;
    else if (pas === 'fin') suivant = liste.length - 1;
    else if (courant < 0) suivant = pas > 0 ? 0 : liste.length - 1;
    else suivant = (courant + pas + liste.length) % liste.length;
    activer(liste[suivant], true);
  };
  const clavier = (event: KeyboardEvent) => {
    const touches: Record<string, () => void> = {
      ArrowDown: () => deplacer(1),
      ArrowUp: () => deplacer(-1),
      Home: () => deplacer('debut'),
      End: () => deplacer('fin'),
      Escape: () => fermer(true),
      Tab: () => fermer(false),
      Enter: () => active?.click(),
      ' ': () => active?.click(),
    };
    const action = touches[event.key];
    if (!action) return;
    // L'éditeur écoute le clavier sur tout le document : la touche reste au menu.
    event.preventDefault();
    event.stopPropagation();
    action();
  };
  const dehors = (event: Event) => {
    const cible = event.target as Node;
    if (menu.contains(cible) || ancre.contains(cible)) return;
    fermer(false);
  };
  const fermer = (rendreFocus: boolean) => {
    if (ouverts.get(doc)?.fermer !== fermer) return;
    ouverts.delete(doc);
    doc.removeEventListener('keydown', clavier, true);
    doc.removeEventListener('pointerdown', dehors, true);
    menu.remove();
    ancre.setAttribute('aria-expanded', 'false');
    if (rendreFocus) ancre.focus();
  };
  doc.addEventListener('keydown', clavier, true);
  doc.addEventListener('pointerdown', dehors, true);
  ouverts.set(doc, { id: options.id, fermer });
  activer(menu.querySelector<HTMLButtonElement>('button.courante:not(:disabled)') ?? actives()[0] ?? null, false);
  return menu;
}
