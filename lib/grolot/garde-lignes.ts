// Lignes à leur place dans le cadre de l'acheteur et les feuilles tenues par Grolot (Métré, Chiffrage) : Grolot
// reconnaît une ligne à sa place, si bien qu'un tri ou un déplacement de lignes ferait écrire les valeurs sur les
// mauvaises lignes (dans le Métré, renommerait des articles). Ces gestes y sont refusés à la source, avec un
// message court ; les feuilles ajoutées par l'utilisateur gardent tous les gestes. La suppression d'une feuille
// tenue et d'une ligne liée du Chiffrage, que Grolot refuse, l'est aussi.

import type { ReglesFeuilles } from './pont';
import type { Role } from './ombre';

export type Geste = 'tri' | 'deplacement' | 'suppressionFeuille' | 'suppressionLigne';

const MARQUE = Symbol.for('grolot.garde-lignes');
/** Durée d'affichage d'un refus, comme un avertissement de l'hôte. */
const DUREE_REFUS = 6_000;

const FEUILLE_DE_GROLOT = 'Feuille tenue par Grolot.';
const CADRE_DE_L_ACHETEUR = "Cadre de l'acheteur.";
const LIGNE_DU_METRE = 'Ligne tenue par le métré.';

const tenue = (role: Role | null): role is 'acheteur' | 'metre' | 'chiffrage' =>
  role === 'acheteur' || role === 'metre' || role === 'chiffrage';

/** Motif du refus d'un geste sur une feuille de ce rôle, ou null s'il est permis. */
export function motifRefus(geste: Geste, role: Role | null): string | null {
  if (geste === 'suppressionLigne') return role === 'chiffrage' ? LIGNE_DU_METRE : null;
  if (!tenue(role)) return null;
  const lieu = role === 'acheteur' ? CADRE_DE_L_ACHETEUR : FEUILLE_DE_GROLOT;
  if (geste === 'suppressionFeuille') return lieu;
  const action = geste === 'tri' ? 'Tri impossible' : 'Déplacement de lignes impossible';
  return `${action} : ${lieu.charAt(0).toLowerCase()}${lieu.slice(1)}`;
}

type Plage = { r1: number; r2: number; c1: number; c2: number; getType?: () => number };

/** Un déplacement de cellules (glisser) change-t-il leurs lignes ? */
export function deplaceLignes(source: Plage, destination: Plage): boolean {
  return source.r1 !== destination.r1 || source.r2 !== destination.r2;
}

const CSS = `
#grolot-refus { position: fixed; right: 16px; bottom: 40px; z-index: 10002; display: flex; align-items: flex-start;
  gap: 8px; max-width: 360px; box-sizing: border-box; padding: 10px 12px; background: #fff; border: 1px solid #e6e6e6;
  border-radius: 4px; box-shadow: 0 6px 16px rgba(0, 0, 0, .12); font: 12px/18px Arial, Helvetica, sans-serif;
  color: #333; }
#grolot-refus[hidden] { display: none; }
#grolot-refus svg { flex: none; margin-top: 1px; color: #d48806; }
#grolot-refus span { flex: 1; }
#grolot-refus button { flex: none; width: 18px; height: 18px; padding: 0; border: 0; background: transparent;
  cursor: pointer; color: #8a8a8a; font: 14px/18px Arial, Helvetica, sans-serif; }
#grolot-refus button:hover, #grolot-refus button:focus-visible { color: #333; outline: none; }
@media (prefers-reduced-motion: no-preference) { #grolot-refus { animation: grolot-refus-entree 120ms ease-out; } }
@keyframes grolot-refus-entree { from { opacity: 0; } to { opacity: 1; } }
`;

const ALERTE = 'M12 3 2 20h20L12 3zm0 6v5m0 3v.5';

/** Affiche le motif d'un refus, à la façon d'un avertissement de l'hôte ; il se ferme seul ou à la croix. */
export function afficherRefus(doc: Document, motif: string): void {
  if (!doc.getElementById('grolot-refus-style')) {
    const style = doc.createElement('style');
    style.id = 'grolot-refus-style';
    style.textContent = CSS;
    (doc.head || doc.documentElement).appendChild(style);
  }
  doc.getElementById('grolot-refus')?.remove();
  const boite = doc.createElement('div');
  boite.id = 'grolot-refus';
  boite.setAttribute('role', 'alert');
  const ns = 'http://www.w3.org/2000/svg';
  const svg = doc.createElementNS(ns, 'svg');
  for (const [nom, valeur] of Object.entries({
    width: '16',
    height: '16',
    viewBox: '0 0 24 24',
    fill: 'none',
    stroke: 'currentColor',
    'stroke-width': '2',
    'stroke-linecap': 'round',
    'stroke-linejoin': 'round',
    'aria-hidden': 'true',
  }))
    svg.setAttribute(nom, valeur);
  const chemin = doc.createElementNS(ns, 'path');
  chemin.setAttribute('d', ALERTE);
  svg.appendChild(chemin);
  const texte = doc.createElement('span');
  texte.textContent = motif;
  const fermer = doc.createElement('button');
  fermer.type = 'button';
  fermer.setAttribute('aria-label', 'Fermer');
  fermer.textContent = '×';
  const minuteur = setTimeout(() => boite.remove(), DUREE_REFUS);
  fermer.addEventListener('click', () => {
    clearTimeout(minuteur);
    boite.remove();
  });
  boite.append(svg, texte, fermer);
  doc.body.appendChild(boite);
}

function envelopper(cible: any, nom: string, garde: (self: any, args: any[]) => boolean, refus?: (self: any) => any) {
  const origine = cible?.[nom];
  if (typeof origine !== 'function') return;
  cible[nom] = function (this: any, ...args: any[]) {
    if (garde(this, args)) return refus ? refus(this) : false;
    return origine.apply(this, args);
  };
}

/** Refus, à la source, des gestes qui changeraient l'ordre des lignes d'une feuille tenue. */
export class GardeLignes {
  private essais = 0;

  constructor(
    private regles: ReglesFeuilles,
    private doc: Document,
    private avertir: (doc: Document, motif: string) => void = afficherRefus,
  ) {}

  installer(win: any): boolean {
    const vue = win?.AscCommonExcel?.WorksheetView?.prototype;
    const classeur = win?.AscCommonExcel?.WorkbookView?.prototype;
    const api = win?.Asc?.editor;
    if (!vue || !api) {
      if (win && (this.essais += 1) <= 40) setTimeout(() => this.installer(win), 250);
      return false;
    }
    if (vue[MARQUE]) return true;
    vue[MARQUE] = true;
    // Une écriture par l'API de construction (alignement sur Grolot, opérations reçues) passe toujours.
    const programme = () => api.evalCommand === true;
    const refuser = (wsId: string, geste: Geste, position?: number): boolean => {
      if (programme()) return false;
      const role = this.regles.role(wsId);
      if (geste === 'suppressionLigne' && !(position !== undefined && this.regles.ligneLiee(wsId, position)))
        return false;
      const motif = motifRefus(geste, role);
      if (!motif) return false;
      this.avertir(this.doc, motif);
      return true;
    };
    const idVue = (self: any) => String(self.model.getId());
    const types = () => win.Asc.c_oAscSelectionType ?? {};
    const lignesEntieres = (plage: Plage) => {
      const type = plage.getType?.();
      return type === types().RangeRow || type === types().RangeMax;
    };

    envelopper(vue, 'sortRange', (self) => refuser(idVue(self), 'tri'));
    envelopper(vue, 'setSortProps', (self) => refuser(idVue(self), 'tri'));
    envelopper(vue, 'setSelectionInfo', (self, [prop]) =>
      prop === 'sort' || prop === 'customSort' ? refuser(idVue(self), 'tri') : false,
    );
    envelopper(
      vue,
      'applyMoveRangeHandle',
      (self, [copie]) => {
        const source = self.model?.selectionRange?.getLast?.();
        const destination = self.activeMoveRange;
        if (copie || !source || !destination || !deplaceLignes(source, destination)) return false;
        return refuser(idVue(self), 'deplacement');
      },
      (self) => self._cleanSelectionMoveRange?.(),
    );
    envelopper(vue, 'changeWorksheet', (self, [prop, option]) => {
      const insertion = win.Asc.c_oAscInsertOptions ?? {};
      const suppression = win.Asc.c_oAscDeleteOptions ?? {};
      if (prop === 'insCell' && option === insertion.InsertCellsAndShiftDown)
        return refuser(idVue(self), 'deplacement');
      if (prop === 'delCell' && option === suppression.DeleteCellsAndShiftTop)
        return refuser(idVue(self), 'deplacement');
      if (prop === 'delCell' && option === suppression.DeleteRows) {
        for (const plage of self.model?.selectionRange?.ranges ?? [])
          for (let r = plage.r1; r <= plage.r2; r++) if (refuser(idVue(self), 'suppressionLigne', r)) return true;
      }
      return false;
    });
    // Couper des lignes entières : le moteur les déplace au collage (plage coupée) ou les vide tout de suite.
    envelopper(vue, 'setCutRange', (self, [plages]) =>
      Array.isArray(plages) && plages.some(lignesEntieres) ? refuser(idVue(self), 'deplacement') : false,
    );
    envelopper(classeur, 'selectionCut', (self) => {
      const ws = self.getWorksheet?.();
      const plages: Plage[] = ws?.model?.selectionRange?.ranges ?? [];
      if (self.getCellEditMode?.() || !ws || !plages.some(lignesEntieres)) return false;
      return refuser(idVue(ws), 'deplacement');
    });
    envelopper(api, 'asc_deleteWorksheet', (self, [indices]) => {
      const liste: number[] = indices ?? [self.wbModel.getActive()];
      return liste.some((index) => {
        const ws = self.wbModel.getWorksheet(index);
        return ws ? refuser(String(ws.getId()), 'suppressionFeuille') : false;
      });
    });
    return true;
  }
}
