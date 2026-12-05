// Barre de l'hôte : ce que Grolot affiche dans la barre de l'éditeur, le même pour le texte, le classeur et le PDF.
//
// Messages reçus de la page hôte (même contrôle d'origine que l'API d'intégration) :
//   host:status { state: 'saved' | 'saving' | 'waiting' } : état d'enregistrement du fichier chez l'hôte, montré
//     après le nom du fichier (icône seule une fois enregistré, texte pendant un envoi ou hors ligne) ;
//   host:views { items: [{ id, label }], current } : vues proposées par l'hôte, en sélecteur à gauche des boutons
//     de droite de la ligne des onglets ; une liste vide retire le sélecteur.
//   host:piece { status: { label, tone } | null, action: { id, label, disabled?, busy? } | null } : état du fichier
//     chez l'hôte et son action (pièce « En cours », « Marquer prête »), à droite de la ligne du titre ; null les
//     retire.
// Messages émis : host:action { id } (« Réessayer » : retry ; action de host:piece : son id), host:view { id }
// (choix d'une vue).

type Envoi = (type: string, payload?: Record<string, any>) => void;
export type EtatHote = 'saved' | 'saving' | 'waiting';
export type VueHote = { id: string; label: string };
export type PieceHote = {
  status: { label: string; tone: string } | null;
  action: { id: string; label: string; disabled: boolean; busy: boolean } | null;
};

/** Un envoi bref ne fait pas clignoter l'état : « Enregistrement… » s'affiche après ce délai. */
const DELAI_ENVOI = 300;
const ETATS: readonly EtatHote[] = ['saved', 'saving', 'waiting'];
const NS = 'http://www.w3.org/2000/svg';
const NUAGE = 'M7 18a5 5 0 1 1 .9-9.9A6 6 0 0 1 19 10a4 4 0 0 1-1 8z';
const ICONES: Record<EtatHote, string[]> = {
  saved: [NUAGE, 'm9.5 13 2 2 3.5-3.5'],
  saving: [NUAGE, 'M12 15v-4', 'm10 12.5 2-2 2 2'],
  waiting: ['M7 18a5 5 0 1 1 .9-9.9', 'M11 6.3A6 6 0 0 1 19 10a4 4 0 0 1 1.6 7.4', 'm3 3 18 18'],
};
const VUE_ICONES: Record<string, string[]> = {
  classeur: ['M3 4h18v16H3z', 'M3 10h18M3 15h18M9 4v16M15 4v16'],
  grille: ['M4 6h16M4 12h16M4 18h16'],
};

const CSS = `
#grolot-etat-place { width: 0; overflow: visible; display: flex; align-items: center; }
#grolot-etat { display: inline-flex; align-items: center; gap: 6px; margin-left: 8px; white-space: nowrap;
  color: var(--text-toolbar-header, #fff); font-size: 12px; line-height: 28px; }
#grolot-etat[hidden], #grolot-vues[hidden], #grolot-vues-menu[hidden] { display: none !important; }
#grolot-etat[data-etat="saved"] svg { opacity: .8; }
#grolot-etat button { height: 20px; padding: 0 4px; border: 0; background: transparent; cursor: pointer;
  color: inherit; font: bold 12px Arial, Helvetica, sans-serif; text-decoration: underline; text-underline-offset: 2px; }
#grolot-piece { display: flex; align-items: center; gap: 10px; margin: 0 8px; white-space: nowrap;
  color: var(--text-toolbar-header, #fff); font-size: 12px; line-height: 28px; }
#grolot-piece[hidden] { display: none !important; }
#grolot-piece .etat { display: inline-flex; align-items: center; gap: 4px; opacity: .85; }
#grolot-piece button { height: 20px; padding: 0 10px; border: 0; border-radius: 2px; cursor: pointer;
  background: #fff; font: bold 12px Arial, Helvetica, sans-serif; }
#grolot-piece button:hover:not(:disabled) { background: rgba(255, 255, 255, .85); }
#grolot-piece button:disabled { cursor: default; background: rgba(255, 255, 255, .25); color: inherit; }
#grolot-piece button[aria-busy="true"] { cursor: progress; opacity: .7; }
#grolot-vues { display: flex; align-items: center; }
#grolot-vues > button { display: flex; align-items: center; gap: 6px; height: 22px; margin: 0 4px; padding: 0 8px;
  border: 0; border-radius: 2px; background: transparent; cursor: pointer;
  color: var(--text-toolbar-header, #fff); font: 12px Arial, Helvetica, sans-serif; }
#grolot-vues > button:hover, #grolot-vues > button[aria-expanded="true"] {
  background: var(--highlight-header-button-hover, rgba(255, 255, 255, .2)); }
#grolot-vues-menu { position: fixed; z-index: 10000; min-width: 200px; padding: 6px 0; background: #fff;
  border: 1px solid #cbcbcb; border-radius: 2px; box-shadow: 0 2px 8px rgba(0, 0, 0, .15); }
#grolot-vues-menu button { display: flex; width: 100%; align-items: center; gap: 10px; height: 32px; padding: 0 12px;
  border: 0; background: transparent; cursor: pointer; color: #444; font: 12px Arial, Helvetica, sans-serif; text-align: left; }
#grolot-vues-menu button:hover, #grolot-vues-menu button:focus-visible { background: #e0e0e0; outline: none; }
#grolot-vues-menu .coche { width: 12px; }
@media (prefers-reduced-motion: no-preference) { #grolot-etat span { animation: grolot-entree 120ms ease-out; } }
@keyframes grolot-entree { from { opacity: 0; } to { opacity: 1; } }
`;

function icone(doc: Document, chemins: string[], taille = 16): SVGSVGElement {
  const svg = doc.createElementNS(NS, 'svg');
  for (const [nom, valeur] of Object.entries({
    width: String(taille), height: String(taille), viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor',
    'stroke-width': '1.8', 'stroke-linecap': 'round', 'stroke-linejoin': 'round', 'aria-hidden': 'true',
  }))
    svg.setAttribute(nom, valeur);
  for (const d of chemins) {
    const path = doc.createElementNS(NS, 'path');
    path.setAttribute('d', d);
    svg.appendChild(path);
  }
  return svg;
}

/** Documents des éditeurs ouverts dans cette page (iframes de même origine). */
function documentsEditeurs(): Document[] {
  const docs: Document[] = [];
  for (let i = 0; i < window.frames.length; i++) {
    try {
      const doc = window.frames[i].document;
      if (doc?.getElementById('box-document-title')) docs.push(doc);
    } catch {
      // Cadre d'une autre origine : pas un éditeur.
    }
  }
  return docs;
}

function lirePiece(payload: Record<string, any>): PieceHote | null {
  const status = payload?.status;
  const action = payload?.action;
  const piece: PieceHote = {
    status:
      status && typeof status.label === 'string'
        ? { label: status.label, tone: typeof status.tone === 'string' ? status.tone : 'neutral' }
        : null,
    action:
      action && typeof action.id === 'string' && typeof action.label === 'string'
        ? { id: action.id, label: action.label, disabled: action.disabled === true, busy: action.busy === true }
        : null,
  };
  return piece.status || piece.action ? piece : null;
}

/** Couleur de fond de la barre du titre, remontée jusqu'au premier fond opaque. */
function teinteBarre(element: HTMLElement): string {
  for (let noeud: HTMLElement | null = element; noeud; noeud = noeud.parentElement) {
    const fond = noeud.ownerDocument.defaultView?.getComputedStyle(noeud).backgroundColor;
    if (fond && fond !== 'transparent' && !/rgba\(.*,\s*0\)$/.test(fond)) return fond;
  }
  return '#446995';
}

export class BarreHote {
  private etat: EtatHote | null = null;
  private envoiLent = false;
  private minuteur: ReturnType<typeof setTimeout> | null = null;
  private vues: VueHote[] = [];
  private vueCourante: string | null = null;
  private piece: PieceHote | null = null;

  constructor(private envoyer: Envoi) {}

  /** Message de l'hôte : `true` s'il est pris en charge. */
  recevoir(type: string, payload: Record<string, any>): boolean {
    if (type === 'host:status') {
      this.changerEtat(ETATS.includes(payload.state) ? payload.state : null);
      return true;
    }
    if (type === 'host:views') {
      const items = Array.isArray(payload.items) ? payload.items : [];
      this.vues = items
        .filter((vue: any) => typeof vue?.id === 'string' && typeof vue?.label === 'string')
        .map((vue: any) => ({ id: vue.id, label: vue.label }));
      this.vueCourante = typeof payload.current === 'string' ? payload.current : null;
      this.rendre();
      return true;
    }
    if (type === 'host:piece') {
      this.piece = lirePiece(payload);
      this.rendre();
      return true;
    }
    return false;
  }

  /** Nouveau fichier ouvert : la barre repart vide jusqu'aux messages de l'hôte. */
  reinitialiser(): void {
    this.changerEtat(null);
    this.vues = [];
    this.vueCourante = null;
    this.piece = null;
    this.rendre();
  }

  /** Pose ou met à jour la barre dans chaque éditeur ouvert ; sans effet tant que l'hôte n'a rien envoyé. */
  rendre(): void {
    for (const doc of documentsEditeurs()) this.rendreDans(doc);
  }

  private changerEtat(etat: EtatHote | null): void {
    if (this.minuteur) clearTimeout(this.minuteur);
    this.minuteur = null;
    this.etat = etat;
    this.envoiLent = false;
    if (etat === 'saving')
      this.minuteur = setTimeout(() => {
        this.envoiLent = true;
        this.rendre();
      }, DELAI_ENVOI);
    this.rendre();
  }

  private rendreDans(doc: Document): void {
    if (!doc.getElementById('grolot-barre-css')) {
      if (this.etat === null && !this.vues.length && !this.piece) return;
      const style = doc.createElement('style');
      style.id = 'grolot-barre-css';
      style.textContent = CSS;
      (doc.head || doc.documentElement).appendChild(style);
    }
    this.rendreEtat(doc);
    this.rendrePiece(doc);
    this.rendreVues(doc);
  }

  private rendrePiece(doc: Document): void {
    const titre = doc.getElementById('box-document-title');
    if (!titre) return;
    let boite = doc.getElementById('grolot-piece');
    if (!boite) {
      boite = doc.createElement('div');
      boite.id = 'grolot-piece';
      const etat = doc.createElement('span');
      etat.className = 'etat';
      etat.setAttribute('role', 'status');
      const bouton = doc.createElement('button');
      bouton.type = 'button';
      bouton.addEventListener('click', () => {
        const id = bouton.dataset.action;
        if (id && !bouton.disabled) this.envoyer('host:action', { id });
      });
      boite.append(etat, bouton);
    }
    // À droite de la ligne du titre, avant le groupe de l'utilisateur et de la fermeture.
    const groupes = titre.querySelectorAll(':scope > .hedset');
    const dernier = groupes[groupes.length - 1] ?? null;
    if (boite.parentElement !== titre || boite.nextElementSibling !== dernier) titre.insertBefore(boite, dernier);
    const piece = this.piece;
    boite.hidden = !piece || (!piece.status && !piece.action);
    if (!piece) return;
    const etat = boite.querySelector('.etat') as HTMLElement;
    etat.hidden = !piece.status;
    const cle = piece.status ? `${piece.status.tone}|${piece.status.label}` : '';
    if (etat.dataset.cle !== cle) {
      etat.dataset.cle = cle;
      etat.replaceChildren();
      if (piece.status?.tone === 'success') etat.appendChild(icone(doc, ['m5 12 5 5 9-10'], 12));
      if (piece.status) etat.appendChild(doc.createTextNode(piece.status.label));
    }
    const bouton = boite.querySelector('button') as HTMLButtonElement;
    bouton.hidden = !piece.action;
    if (!piece.action) return;
    bouton.dataset.action = piece.action.id;
    bouton.textContent = piece.action.label;
    bouton.disabled = piece.action.disabled || piece.action.busy;
    bouton.setAttribute('aria-busy', String(piece.action.busy));
    // Le texte du bouton prend la teinte de la barre de l'éditeur (texte, classeur ou PDF).
    bouton.style.color = piece.action.disabled ? '' : teinteBarre(titre);
  }

  private rendreEtat(doc: Document): void {
    const boite = doc.getElementById('id-box-doc-name');
    if (!boite) return;
    let place = doc.getElementById('grolot-etat-place');
    if (!place) {
      place = doc.createElement('div');
      place.id = 'grolot-etat-place';
      const etat = doc.createElement('div');
      etat.id = 'grolot-etat';
      etat.setAttribute('role', 'status');
      etat.setAttribute('aria-label', 'Enregistrement du fichier');
      place.appendChild(etat);
    }
    if (place.parentElement !== boite || place.previousElementSibling?.id !== 'title-doc-name') {
      const titre = doc.getElementById('title-doc-name');
      if (titre?.parentElement === boite) titre.after(place);
      else boite.appendChild(place);
    }
    const noeud = doc.getElementById('grolot-etat')!;
    // « saving » bref : l'icône d'enregistrement reste, sans texte.
    const etat: EtatHote | null = this.etat === 'saving' && !this.envoiLent ? 'saved' : this.etat;
    noeud.hidden = etat === null;
    if (etat === null || noeud.dataset.etat === etat) return;
    noeud.dataset.etat = etat;
    noeud.title = {
      saved: 'Enregistré dans Grolot',
      saving: 'Enregistrement dans Grolot',
      waiting: 'Modifications gardées sur ce poste',
    }[etat];
    noeud.replaceChildren(icone(doc, ICONES[etat]));
    const texte = { saved: '', saving: 'Enregistrement…', waiting: 'En attente du réseau' }[etat];
    if (texte) {
      const span = doc.createElement('span');
      span.textContent = texte;
      noeud.appendChild(span);
    }
    if (etat === 'waiting') {
      const bouton = doc.createElement('button');
      bouton.type = 'button';
      bouton.textContent = 'Réessayer';
      bouton.addEventListener('click', () => this.envoyer('host:action', { id: 'retry' }));
      noeud.appendChild(bouton);
    }
  }

  private rendreVues(doc: Document): void {
    const groupe = doc.getElementById('box-right-btn-group');
    if (!groupe) return;
    let boite = doc.getElementById('grolot-vues');
    if (!boite) {
      boite = doc.createElement('div');
      boite.id = 'grolot-vues';
      boite.className = 'hedset';
      const bouton = doc.createElement('button');
      bouton.type = 'button';
      bouton.setAttribute('aria-haspopup', 'menu');
      bouton.setAttribute('aria-expanded', 'false');
      bouton.addEventListener('click', () => this.basculerMenu(doc, bouton));
      boite.appendChild(bouton);
    }
    if (groupe.firstElementChild !== boite) groupe.prepend(boite);
    const courante = this.vues.find((vue) => vue.id === this.vueCourante);
    boite.hidden = !courante;
    this.fermerMenu(doc);
    if (!courante) return;
    const bouton = boite.querySelector('button')!;
    if (bouton.dataset.vue === courante.id) return;
    bouton.dataset.vue = courante.id;
    bouton.setAttribute('aria-label', `Vue : ${courante.label}`);
    bouton.replaceChildren(
      icone(doc, VUE_ICONES[courante.id] ?? VUE_ICONES.classeur, 14),
      doc.createTextNode(courante.label),
      icone(doc, ['m6 9 6 6 6-6'], 10),
    );
  }

  private basculerMenu(doc: Document, bouton: HTMLButtonElement): void {
    if (doc.getElementById('grolot-vues-menu')) {
      this.fermerMenu(doc);
      return;
    }
    const menu = doc.createElement('div');
    menu.id = 'grolot-vues-menu';
    menu.setAttribute('role', 'menu');
    menu.setAttribute('aria-label', 'Vue');
    for (const vue of this.vues) {
      const item = doc.createElement('button');
      item.type = 'button';
      item.setAttribute('role', 'menuitemradio');
      const choisie = vue.id === this.vueCourante;
      item.setAttribute('aria-checked', String(choisie));
      const coche = doc.createElement('span');
      coche.className = 'coche';
      if (choisie) coche.appendChild(icone(doc, ['m5 12 5 5 9-10'], 12));
      item.append(coche, icone(doc, VUE_ICONES[vue.id] ?? VUE_ICONES.classeur), doc.createTextNode(vue.label));
      item.addEventListener('click', () => {
        this.fermerMenu(doc);
        if (!choisie) this.envoyer('host:view', { id: vue.id });
      });
      menu.appendChild(item);
    }
    const rect = bouton.getBoundingClientRect();
    menu.style.top = `${rect.bottom + 2}px`;
    menu.style.right = `${Math.max(0, doc.documentElement.clientWidth - rect.right)}px`;
    doc.body.appendChild(menu);
    bouton.setAttribute('aria-expanded', 'true');
    (menu.querySelector('[aria-checked="true"]') as HTMLElement | null)?.focus();
    const fermer = (event: Event) => {
      if (event instanceof KeyboardEvent && event.key !== 'Escape') return;
      if (event.type === 'pointerdown' && (menu.contains(event.target as Node) || bouton.contains(event.target as Node)))
        return;
      this.fermerMenu(doc);
      if (event instanceof KeyboardEvent) bouton.focus();
    };
    doc.addEventListener('pointerdown', fermer, true);
    doc.addEventListener('keydown', fermer, true);
    menu.addEventListener('remove-listeners', () => {
      doc.removeEventListener('pointerdown', fermer, true);
      doc.removeEventListener('keydown', fermer, true);
    });
  }

  private fermerMenu(doc: Document): void {
    const menu = doc.getElementById('grolot-vues-menu');
    if (!menu) return;
    menu.dispatchEvent(new Event('remove-listeners'));
    menu.remove();
    doc.querySelector('#grolot-vues > button')?.setAttribute('aria-expanded', 'false');
  }
}
