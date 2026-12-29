// Grille bornée : une feuille montre 100 lignes et 26 colonnes (ou jusqu'à ses données si elles vont plus loin),
// comme Google Sheets, au lieu de s'étendre à chaque défilement jusqu'aux limites du format (1 048 576 × 16 384).
//
// Le moteur affecte `nRowsCount` et `nColsCount` de la vue de la feuille par de nombreux chemins (ouverture,
// défilement, sélection, zoom) ; une propriété accesseur sur le prototype les borne tous au même endroit.
// Une insertion de lignes ou de colonnes agrandit la borne, une suppression la réduit ; « Ajouter 10 lignes »,
// sous la dernière ligne, l'agrandit à la demande. Rien de tout cela n'est écrit dans le fichier.

export const LIGNES = 100;
export const COLONNES = 26;
export const AJOUT = 10;
/** Lignes de défilement au-delà de la dernière, où s'affiche « Ajouter 10 lignes ». */
export const MARGE = 3;

type Bornes = { lignes: number; colonnes: number };

const BORNEES = Symbol.for('grolot.grille');
const LIGNES_VUE = Symbol.for('grolot.grille.lignes');
const COLONNES_VUE = Symbol.for('grolot.grille.colonnes');

const CSS = `
#grolot-ajout { position: absolute; z-index: 5; display: none; align-items: center; height: 28px; padding: 0 12px;
  border: 1px solid #cbcbcb; border-radius: 2px; background: #fff; cursor: pointer; color: #444;
  font: 12px Arial, Helvetica, sans-serif; white-space: nowrap; }
#grolot-ajout:hover, #grolot-ajout:focus-visible { background: #e0e0e0; outline: none; }
`;

const bornes = new WeakMap<object, Bornes>();

export function bornesDe(ws: object): Bornes {
  let b = bornes.get(ws);
  if (!b) {
    b = { lignes: LIGNES, colonnes: COLONNES };
    bornes.set(ws, b);
  }
  return b;
}

/** Lignes et colonnes que la vue peut montrer : la borne, ou les données et la sélection si elles vont plus loin. */
export function limites(vue: any): { lignes: number; colonnes: number } | null {
  const ws = vue?.model;
  if (!ws?.getRowsCount) return null;
  const b = bornesDe(ws);
  const selection = ws.selectionRange?.getLast?.();
  // Une colonne ou une ligne entière sélectionnée va jusqu'au bout du format : elle n'agrandit pas la grille.
  const jusquA = (fin: number | undefined, max: number) => (fin !== undefined && fin < max - 1 ? fin + 1 : 0);
  return {
    lignes: Math.max(b.lignes, ws.getRowsCount(), jusquA(selection?.r2, MAX_LIGNES)),
    colonnes: Math.max(b.colonnes, ws.getColsCount(), jusquA(selection?.c2, MAX_COLONNES)),
  };
}

function borner(proto: any, nom: string, cle: symbol, axe: 'lignes' | 'colonnes'): void {
  Object.defineProperty(proto, nom, {
    configurable: true,
    get(this: any) {
      return this[cle] ?? 0;
    },
    set(this: any, valeur: number) {
      // Le moteur recalcule le compte sur la dernière ligne visible : borné, il reste sur la borne, sans quoi il
      // varie au défilement et la barre de défilement saute.
      const l = limites(this);
      this[cle] = l ? l[axe] : valeur;
    },
  });
}

function suivre(proto: any, nom: string, axe: 'lignes' | 'colonnes', signe: 1 | -1, apres: () => void): void {
  const origine = proto[nom];
  if (typeof origine !== 'function') return;
  proto[nom] = function (this: any, a: number, b: number, ...reste: any[]) {
    const resultat = origine.call(this, a, b, ...reste);
    const n = signe > 0 ? b : b - a + 1;
    if (Number.isFinite(n) && n > 0) {
      const borne = bornesDe(this);
      borne[axe] = Math.max(1, borne[axe] + signe * n);
    }
    apres();
    return resultat;
  };
}

function vueActive(win: any): any {
  const wb = win.Asc?.editor?.wb;
  // Lue sans `getWorksheet()`, qui construit la vue quand elle manque : appelée pendant cette construction (calcul
  // des lignes visibles), elle en relancerait une autre, sans fin.
  return wb?.wsViews?.[wb.wsActive] ?? null;
}

/** Recalcule la vue après un changement de borne : hauteurs, lignes visibles, barre de défilement, dessin. */
function rafraichir(win: any, vue: any): void {
  const l = limites(vue);
  if (!l) return;
  vue.nRowsCount = l.lignes;
  if (typeof vue.setColsCount === 'function') vue.setColsCount(l.colonnes);
  else vue.nColsCount = l.colonnes;
  vue._calcHeightRows?.(win.AscCommonExcel.recalcType?.newLines);
  vue._updateVisibleRowsCount?.(true);
  vue.handlers?.trigger?.('reinitializeScroll', win.AscCommonExcel.c_oAscScrollType?.ScrollVertical);
  vue.draw?.();
}

/** Position du bouton : sous la dernière ligne quand elle est à l'écran, en pixels CSS du cadre de l'éditeur. */
export function positionAjout(vue: any, canevas: { height: number }): { left: number; top: number } | null {
  const n = vue.nRowsCount;
  const r1 = vue.visibleRange?.r1 ?? 0;
  if (!n || vue.visibleRange?.r2 !== n - 1) return null;
  const hauteur = vue.drawingCtx?.getHeight?.();
  if (!hauteur || !canevas.height) return null;
  const gele = vue.topLeftFrozenCell?.getRow0?.();
  const depart = gele ? vue._getRowTop(gele) : vue.cellsTop;
  const bas =
    depart - (vue.getScrollCorrect?.() ?? 0) + vue._getRowTop(n - 1) + vue._getRowHeight(n - 1) - vue._getRowTop(r1);
  const ratio = canevas.height / hauteur;
  const top = (bas + 12) * ratio;
  if (top + 28 > canevas.height) return null;
  return { left: (vue.cellsLeft + 12) * ratio, top };
}

/** Vrai si toutes les lignes et le bouton tiennent dans la hauteur de la vue, sans défiler. */
export function tientAvecBouton(vue: any, ratio: number): boolean {
  const n = vue.nRowsCount;
  const hauteur = vue.drawingCtx?.getHeight?.();
  if (!n || !hauteur) return false;
  const gele = vue.topLeftFrozenCell?.getRow0?.();
  const depart = gele ? vue._getRowTop(gele) : vue.cellsTop;
  const bas = depart + vue._getRowTop(n - 1) + vue._getRowHeight(n - 1) - vue._getRowTop(0);
  return bas + (12 + 28 + 8) * ratio <= hauteur;
}

/**
 * Défilement encore possible vers le bas, dans l'unité de `scrollVertical` (lignes, fractionnaires en défilement
 * fluide), jusqu'à la dernière position de la barre de défilement ; null avec des volets figés, laissés au moteur.
 */
export function resteVersLeBas(vue: any): number | null {
  if (vue.topLeftFrozenCell) return null;
  const r1 = vue.visibleRange?.r1 ?? 0;
  if (!vue.workbook?.getSmoothScrolling?.()) return vue.getVerticalScrollRange() - r1;
  const pas = vue.getVScrollStep?.() || 1;
  const position = vue._getRowTop(r1) - vue._getRowTop(0) + (vue.getScrollCorrect?.() ?? 0);
  return vue.getVerticalSmoothScrollRange() - position / pas;
}

/** Défilement encore possible vers la droite, dans l'unité de `scrollHorizontal` ; null avec des volets figés. */
export function resteVersLaDroite(vue: any): number | null {
  if (vue.topLeftFrozenCell) return null;
  const c1 = vue.visibleRange?.c1 ?? 0;
  if (!vue.workbook?.getSmoothScrolling?.()) return vue.getHorizontalScrollRange() - c1;
  const pas = vue.getHScrollStep?.() || 1;
  const position = vue._getColLeft(c1) - vue._getColLeft(0) + (vue.getHorizontalScrollCorrect?.() ?? 0);
  return vue.getHorizontalSmoothScrollRange() - position / pas;
}

export const MAX_LIGNES = 1048576;
export const MAX_COLONNES = 16384;

/** Ce qui distingue les deux axes de défilement dans le moteur. */
type Axe = {
  defiler: string;
  completer: string;
  calculer: string;
  compte: 'nRowsCount' | 'nColsCount';
  borne: 'lignes' | 'colonnes';
  fin: 'r2' | 'c2';
  barre: 'ScrollVertical' | 'ScrollHorizontal';
  max: number;
  reste: (vue: any) => number | null;
};

function axes(win: any): Axe[] {
  return [
    {
      defiler: 'scrollVertical',
      completer: '_updateVisibleRowsCount',
      calculer: '_calcVisibleRows',
      compte: 'nRowsCount',
      borne: 'lignes',
      fin: 'r2',
      barre: 'ScrollVertical',
      max: win.AscCommon?.gc_nMaxRow ?? MAX_LIGNES,
      reste: resteVersLeBas,
    },
    {
      defiler: 'scrollHorizontal',
      completer: '_updateVisibleColsCount',
      calculer: '_calcVisibleColumns',
      compte: 'nColsCount',
      borne: 'colonnes',
      fin: 'c2',
      barre: 'ScrollHorizontal',
      max: win.AscCommon?.gc_nMaxCol ?? MAX_COLONNES,
      reste: resteVersLaDroite,
    },
  ];
}

export class GrilleBornee {
  private bouton: HTMLButtonElement | null = null;
  private image = 0;

  /** Borne la grille du tableur chargé dans `win` ; sans effet hors d'un classeur ou si c'est déjà fait. */
  installer(win: any): boolean {
    const Vue = win?.AscCommonExcel?.WorksheetView;
    const Feuille = win?.AscCommonExcel?.Worksheet;
    if (!Vue || !Feuille) return false;
    if (!Vue.prototype[BORNEES]) {
      Vue.prototype[BORNEES] = true;
      borner(Vue.prototype, 'nRowsCount', LIGNES_VUE, 'lignes');
      borner(Vue.prototype, 'nColsCount', COLONNES_VUE, 'colonnes');
      const placer = () => this.planifier(win);
      const max = win.AscCommon?.gc_nMaxRow ?? MAX_LIGNES;
      // La mesure du défilement va MARGE lignes au-delà de la dernière, pour laisser la place du bouton ; une
      // grille qui tient à l'écran avec le bouton dessous ne défile pas. En défilement fluide, la mesure par ligne
      // passe par la mesure fluide : une seule des deux porte la marge.
      const etendre = (nom: string, fluide: boolean) => {
        const plage = Vue.prototype[nom];
        if (typeof plage !== 'function') return;
        Vue.prototype[nom] = function (this: any, ...args: any[]) {
          const r = plage.apply(this, args);
          if (Boolean(this.workbook?.getSmoothScrolling?.()) !== fluide || this.nRowsCount >= max) return r;
          if (r === 0 && tientAvecBouton(this, win.devicePixelRatio || 1)) return 0;
          return r + MARGE;
        };
      };
      etendre('getVerticalScrollRange', false);
      etendre('getVerticalSmoothScrollRange', true);
      // Le moteur n'a pas de fin de grille : au-delà, il défile puis la barre le ramène, et la vue rebondit à
      // chaque cran. Sur chaque axe, le défilement vers la fin s'arrête donc sur la dernière position de la barre,
      // et arrivé à la borne le moteur recalcule seulement ce qui est visible, sans réclamer de lignes ni de
      // colonnes ni réinitialiser la barre, qui sauterait.
      for (const axe of axes(win)) {
        const defiler = Vue.prototype[axe.defiler];
        if (typeof defiler === 'function') {
          Vue.prototype[axe.defiler] = function (this: any, ...args: any[]) {
            if (this[axe.compte] < axe.max && args[0] > 0) {
              const reste = axe.reste(this);
              if (reste !== null && reste < args[0]) {
                // La barre a déjà avancé du cran entier : elle est recalée sur la vue, sinon elle garde l'avance et
                // le retour suivant ne fait que la résorber.
                if (reste > 0) {
                  defiler.call(this, reste, ...args.slice(1));
                  this.draw?.();
                }
                this.handlers?.trigger?.('reinitializeScroll', win.AscCommonExcel?.c_oAscScrollType?.[axe.barre]);
                return null;
              }
            }
            const resultat = defiler.apply(this, args);
            // Le moteur dessine par morceaux ce qui entre à l'écran, sans regarder la borne : au bout de la grille,
            // la vue est redessinée en entier pour ne montrer que ses lignes et ses colonnes.
            if (args[0] && this[axe.compte] < axe.max && this.visibleRange?.[axe.fin] >= this[axe.compte] - 1)
              this.draw?.();
            return resultat;
          };
        }
        const completer = Vue.prototype[axe.completer];
        if (typeof completer === 'function') {
          Vue.prototype[axe.completer] = function (this: any, ...args: any[]) {
            const l = limites(this);
            if (
              l &&
              this[axe.compte] < axe.max &&
              this[axe.compte] >= l[axe.borne] &&
              typeof this[axe.calculer] === 'function'
            ) {
              this[axe.calculer]();
              this._updateDrawingArea?.();
              return undefined;
            }
            return completer.apply(this, args);
          };
        }
      }
      // Le bouton suit la dernière ligne dans la même image que le dessin, sans retard d'une image au défilement.
      const suivreDessin = () => this.placer(win);
      for (const nom of ['draw', 'scrollVertical', 'scrollHorizontal', '_updateVisibleRowsCount']) {
        const origine = Vue.prototype[nom];
        if (typeof origine !== 'function') continue;
        Vue.prototype[nom] = function (this: any, ...args: any[]) {
          const resultat = origine.apply(this, args);
          if (this === vueActive(win)) suivreDessin();
          return resultat;
        };
      }
      suivre(Feuille.prototype, '_insertRowsBefore', 'lignes', 1, placer);
      suivre(Feuille.prototype, '_removeRows', 'lignes', -1, placer);
      suivre(Feuille.prototype, '_insertColsBefore', 'colonnes', 1, placer);
      suivre(Feuille.prototype, '_removeCols', 'colonnes', -1, placer);
      win.addEventListener?.('resize', placer);
    }
    // Les vues construites avant l'installation portent leurs propres compteurs, qui masquent l'accesseur.
    for (const existante of win.Asc?.editor?.wb?.wsViews ?? []) {
      if (!existante) continue;
      for (const nom of ['nRowsCount', 'nColsCount']) {
        if (!Object.prototype.hasOwnProperty.call(existante, nom)) continue;
        const valeur = existante[nom];
        delete existante[nom];
        existante[nom] = valeur;
      }
    }
    const vue = vueActive(win);
    if (vue) rafraichir(win, vue);
    this.planifier(win);
    return true;
  }

  private planifier(win: any): void {
    if (this.image) return;
    const raf = win.requestAnimationFrame?.bind(win) ?? ((f: () => void) => setTimeout(f, 16));
    this.image = raf(() => {
      this.image = 0;
      this.placer(win);
    });
  }

  private placer(win: any): void {
    const doc: Document = win.document;
    const canevas = doc.getElementById('ws-canvas') as HTMLCanvasElement | null;
    const vue = vueActive(win);
    const bouton = this.creerBouton(win, canevas);
    if (!bouton) return;
    const modifiable = win.Asc?.editor?.canEdit?.() !== false;
    const position = vue && canevas && modifiable ? positionAjout(vue, canevas.getBoundingClientRect()) : null;
    bouton.style.display = position ? 'inline-flex' : 'none';
    if (position) {
      bouton.style.left = `${canevas!.offsetLeft + position.left}px`;
      bouton.style.top = `${canevas!.offsetTop + position.top}px`;
    }
  }

  private creerBouton(win: any, canevas: HTMLCanvasElement | null): HTMLButtonElement | null {
    const parent = canevas?.parentElement;
    if (!parent) return null;
    if (this.bouton?.isConnected && this.bouton.parentElement === parent) return this.bouton;
    const doc: Document = win.document;
    if (!doc.getElementById('grolot-grille-css')) {
      const style = doc.createElement('style');
      style.id = 'grolot-grille-css';
      style.textContent = CSS;
      doc.head.appendChild(style);
    }
    doc.getElementById('grolot-ajout')?.remove();
    const bouton = doc.createElement('button');
    bouton.type = 'button';
    bouton.id = 'grolot-ajout';
    bouton.textContent = `Ajouter ${AJOUT} lignes`;
    bouton.addEventListener('mousedown', (e) => e.stopPropagation());
    bouton.addEventListener('click', () => {
      const vue = vueActive(win);
      if (!vue?.model) return;
      const borne = bornesDe(vue.model);
      borne.lignes = Math.max(borne.lignes, vue.nRowsCount) + AJOUT;
      rafraichir(win, vue);
      this.planifier(win);
    });
    if (getComputedStyle(parent).position === 'static') parent.style.position = 'relative';
    parent.appendChild(bouton);
    this.bouton = bouton;
    return bouton;
  }
}
