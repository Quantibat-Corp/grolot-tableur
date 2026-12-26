// Module de l'hôte dans la rangée du titre : choix et actions du Métré ou du Chiffrage quand le classeur s'affiche
// seul (host:module). Sélecteurs, puis actions, puis le bouton « … » de son menu, à droite de la rangée du titre,
// à la place de la pièce d'un document (host:piece). Libellés, états et entrées viennent tous de l'hôte ; le
// tableur ne décide d'aucun : il ne désactive rien de lui-même, même en lecture seule.
//
// Émis : host:action { id } (action ou entrée du menu), host:select { id: sélecteur, value: élément choisi }.

import { CHEVRON, icone, teinteBarre } from './hote-dom';
import { fermerMenu, menuOuvert, ouvrirMenu, type EntreeMenu } from './menu-hote';

type Envoi = (type: string, payload?: Record<string, any>) => void;

export type SelecteurModule = {
  id: string;
  label: string;
  items: { id: string; label: string }[];
  current: string | null;
};
/** `hint` : infobulle d'une phrase, posée sur le bouton ou l'entrée (motif d'une action désactivée). */
export type ActionModule = {
  id: string;
  label: string;
  tone: 'primary' | 'default';
  disabled: boolean;
  busy: boolean;
  hint?: string;
};
export type EntreeModule = { id: string; label: string; disabled: boolean; hint?: string } | { separator: true };
export type Module = {
  selectors: SelecteurModule[];
  actions: ActionModule[];
  menu: { label: string; items: EntreeModule[] } | null;
};

const POINTS = ['M5 12h.01M12 12h.01M19 12h.01'];
const ID_MENU = 'grolot-module-menu';

const texte = (valeur: unknown): valeur is string => typeof valeur === 'string';

/** Module reçu de l'hôte, débarrassé de ce qui est mal formé ; null s'il n'y a rien à montrer. */
export function lireModule(payload: unknown): Module | null {
  const brut = (payload ?? {}) as Record<string, any>;
  const selectors: SelecteurModule[] = (Array.isArray(brut.selectors) ? brut.selectors : [])
    .filter((s: any) => texte(s?.id) && texte(s?.label))
    .map((s: any) => ({
      id: s.id,
      label: s.label,
      items: (Array.isArray(s.items) ? s.items : [])
        .filter((i: any) => texte(i?.id) && texte(i?.label))
        .map((i: any) => ({ id: i.id, label: i.label })),
      current: texte(s.current) ? s.current : null,
    }));
  const actions: ActionModule[] = (Array.isArray(brut.actions) ? brut.actions : [])
    .filter((a: any) => texte(a?.id) && texte(a?.label))
    .map((a: any) => ({
      id: a.id,
      label: a.label,
      tone: a.tone === 'primary' ? 'primary' : 'default',
      disabled: a.disabled === true,
      busy: a.busy === true,
      ...(texte(a.hint) && a.hint ? { hint: a.hint } : {}),
    }));
  const items: EntreeModule[] = (Array.isArray(brut.menu?.items) ? brut.menu.items : [])
    .filter((i: any) => i?.separator === true || (texte(i?.id) && texte(i?.label)))
    .map((i: any) =>
      i.separator === true
        ? { separator: true }
        : {
            id: i.id,
            label: i.label,
            disabled: i.disabled === true,
            ...(texte(i.hint) && i.hint ? { hint: i.hint } : {}),
          },
    );
  const menu =
    brut.menu && texte(brut.menu.label) && items.some((i) => !('separator' in i))
      ? { label: brut.menu.label, items }
      : null;
  return selectors.length || actions.length || menu ? { selectors, actions, menu } : null;
}

const CSS = `
#grolot-module { display: flex; align-items: center; gap: 6px; margin: 0 8px; white-space: nowrap;
  color: var(--text-toolbar-header, #fff); font: 12px Arial, Helvetica, sans-serif; line-height: 28px; }
#grolot-module[hidden] { display: none !important; }
#grolot-module button { display: inline-flex; align-items: center; height: 20px; border: 0; border-radius: 2px;
  cursor: pointer; white-space: nowrap; font: 12px Arial, Helvetica, sans-serif; }
#grolot-module .selecteur { gap: 4px; padding: 0 6px; background: transparent; color: inherit; }
#grolot-module .action { margin-left: 4px; padding: 0 10px; font-weight: bold; }
#grolot-module .action.primary { background: #fff; }
#grolot-module .action.default { background: transparent; color: inherit; }
#grolot-module .autres { width: 24px; justify-content: center; padding: 0; background: transparent; color: inherit; }
#grolot-module .selecteur:hover, #grolot-module .selecteur[aria-expanded="true"],
#grolot-module .autres:hover, #grolot-module .autres[aria-expanded="true"],
#grolot-module .action.default:hover:not(:disabled) { background: var(--highlight-header-button-hover, rgba(255, 255, 255, .2)); }
#grolot-module .action.primary:hover:not(:disabled) { background: rgba(255, 255, 255, .85); }
#grolot-module .action:disabled { cursor: default; background: rgba(255, 255, 255, .25); color: inherit; }
#grolot-module .action.default:disabled { background: transparent; opacity: .55; }
#grolot-module .action[aria-busy="true"] { cursor: progress; opacity: .7; }
`;

export class ModuleHote {
  private module: Module | null = null;
  private cle = '';

  constructor(private envoyer: Envoi) {}

  get present(): boolean {
    return this.module !== null;
  }

  definir(payload: unknown): void {
    this.module = payload === null ? null : lireModule(payload);
  }

  /** Pose ou met à jour le module dans la rangée du titre de cet éditeur. */
  rendreDans(doc: Document): void {
    const titre = doc.getElementById('box-document-title');
    if (!titre) return;
    let boite = doc.getElementById('grolot-module');
    if (!boite) {
      if (!this.module) return;
      if (!doc.getElementById('grolot-module-css')) {
        const style = doc.createElement('style');
        style.id = 'grolot-module-css';
        style.textContent = CSS;
        (doc.head || doc.documentElement).appendChild(style);
      }
      boite = doc.createElement('div');
      boite.id = 'grolot-module';
      boite.setAttribute('role', 'toolbar');
    }
    // À droite de la rangée du titre, avant le groupe de l'utilisateur et de la fermeture.
    const groupes = titre.querySelectorAll(':scope > .hedset');
    const dernier = groupes[groupes.length - 1] ?? null;
    if (boite.parentElement !== titre || boite.nextElementSibling !== dernier) titre.insertBefore(boite, dernier);
    boite.hidden = !this.module;
    const cle = JSON.stringify(this.module);
    if (boite.dataset.cle === cle) return;
    boite.dataset.cle = cle;
    // Un menu ouvert sur l'ancien contenu n'a plus de sens.
    if (menuOuvert(doc)?.startsWith('grolot-module')) fermerMenu(doc);
    boite.replaceChildren();
    if (!this.module) return;
    for (const selecteur of this.module.selectors) boite.appendChild(this.selecteur(doc, selecteur));
    for (const action of this.module.actions) boite.appendChild(this.action(doc, titre, action));
    if (this.module.menu) boite.appendChild(this.autres(doc, this.module.menu));
  }

  private selecteur(doc: Document, selecteur: SelecteurModule): HTMLButtonElement {
    const bouton = doc.createElement('button');
    bouton.type = 'button';
    bouton.className = 'selecteur';
    bouton.dataset.selecteur = selecteur.id;
    bouton.setAttribute('aria-haspopup', 'menu');
    bouton.setAttribute('aria-expanded', 'false');
    const courant = selecteur.items.find((item) => item.id === selecteur.current);
    bouton.setAttribute('aria-label', courant ? `${selecteur.label} : ${courant.label}` : selecteur.label);
    bouton.append(doc.createTextNode(courant?.label ?? selecteur.label), icone(doc, CHEVRON, 10, '2.4'));
    const id = `grolot-module-menu-${selecteur.id}`;
    bouton.addEventListener('click', () => {
      if (menuOuvert(doc) === id) return fermerMenu(doc);
      const entrees: EntreeMenu[] = selecteur.items.map((item) => ({
        id: item.id,
        label: item.label,
        courante: item.id === selecteur.current,
      }));
      ouvrirMenu(doc, bouton, entrees, { id, label: selecteur.label, alignement: 'gauche', dense: true }, (valeur) =>
        this.envoyer('host:select', { id: selecteur.id, value: valeur }),
      );
    });
    return bouton;
  }

  private action(doc: Document, titre: HTMLElement, action: ActionModule): HTMLButtonElement {
    const bouton = doc.createElement('button');
    bouton.type = 'button';
    bouton.className = `action ${action.tone}`;
    bouton.dataset.action = action.id;
    bouton.textContent = action.label;
    bouton.disabled = action.disabled || action.busy;
    bouton.setAttribute('aria-busy', String(action.busy));
    if (action.hint) bouton.title = action.hint;
    // Le texte du bouton blanc prend la teinte de la barre de l'éditeur, comme l'action d'une pièce.
    if (action.tone === 'primary' && !bouton.disabled) bouton.style.color = teinteBarre(titre);
    bouton.addEventListener('click', () => {
      if (!bouton.disabled) this.envoyer('host:action', { id: action.id });
    });
    return bouton;
  }

  private autres(doc: Document, menu: NonNullable<Module['menu']>): HTMLButtonElement {
    const bouton = doc.createElement('button');
    bouton.type = 'button';
    bouton.className = 'autres';
    bouton.setAttribute('aria-haspopup', 'menu');
    bouton.setAttribute('aria-expanded', 'false');
    bouton.setAttribute('aria-label', menu.label);
    bouton.title = menu.label;
    bouton.appendChild(icone(doc, POINTS, 14, '2.6'));
    bouton.addEventListener('click', () => {
      if (menuOuvert(doc) === ID_MENU) return fermerMenu(doc);
      ouvrirMenu(doc, bouton, menu.items, { id: ID_MENU, label: menu.label, alignement: 'droite', dense: true }, (id) =>
        this.envoyer('host:action', { id }),
      );
    });
    return bouton;
  }
}
