// Largeur des colonnes à la saisie : un texte saisi qui serait coupé élargit sa colonne, comme le texte de
// gauche que la saisie vient de cacher. La largeur monte jusqu'au plafond ; au-delà, le texte revient à la ligne.
// Un texte dont la voisine de droite est vide déborde sans être coupé : la colonne garde sa largeur, sauf pour un
// nombre, que le tableur remplacerait par des dièses. Les écritures programmées (alignement sur Grolot, fichier de
// l'acheteur à l'ouverture) ne passent pas par la saisie et gardent leurs largeurs.

import { executer } from './editeur';

const MARQUE = Symbol.for('grolot.largeur-auto');
/** Largeur des colonnes à la ligne du métreur dans le jeu d'or (45 à 49 caractères). */
export const LARGEUR_MAX = 48;
const FIN_DE_SAISIE = 0;
const DEBUT_DE_SAISIE = 1;

export type Ajustement = { largeur: number; retour: boolean } | null;

/**
 * Ajustement d'une colonne pour une cellule : `besoin` et `actuelle` en caractères. Rien quand le texte tient ou
 * peut déborder ; sinon la largeur voulue, au plus le plafond, et le retour à la ligne au-delà.
 */
export function ajustement(besoin: number, actuelle: number, coupe: boolean, plafond = LARGEUR_MAX): Ajustement {
  if (!coupe || besoin <= actuelle + 0.01) return null;
  if (besoin <= plafond) return { largeur: besoin, retour: false };
  return { largeur: Math.max(actuelle, plafond), retour: true };
}

type Cellule = { ligne: number; colonne: number };

/** Mesure d'une cellule dans la vue de la feuille : largeur du texte en caractères, ou null si rien à mesurer. */
function mesurer(vue: any, { ligne, colonne }: Cellule): { besoin: number; nombre: boolean } | null {
  const cellule = vue.model.getCell3(ligne, colonne);
  if (!cellule.getValueWithFormat?.()) return null;
  if (cellule.getAlign?.()?.getWrap?.()) return null;
  vue._addCellTextToCache(colonne, ligne);
  const cache = vue._getCellTextCache(colonne, ligne, true);
  if (!cache?.metrics) return null;
  if (cache.flags?.isMerged?.()) return null;
  const echelle = vue.getZoom(true) * vue.getRetinaPixelRatio();
  const marges = 2 * vue.settings.cells.padding + 1;
  return {
    besoin: vue.model.colWidthToCharCount(cache.metrics.width / echelle + marges),
    nombre: cache.cellType === 0,
  };
}

function voisineRemplie(vue: any, { ligne, colonne }: Cellule): boolean {
  return !!vue.model.getCell3(ligne, colonne + 1).getValueWithFormat?.();
}

/** Élargit les colonnes à la fin de chaque saisie dans l'éditeur. */
export class LargeurAuto {
  private essais = 0;
  private saisie: Cellule | null = null;

  installer(win: any): boolean {
    const api = win?.Asc?.editor;
    if (!api?.asc_registerCallback || !api.wb) {
      if (win && (this.essais += 1) <= 40) setTimeout(() => this.installer(win), 250);
      return false;
    }
    if (api[MARQUE]) return true;
    api[MARQUE] = true;
    api.asc_registerCallback('asc_onEditCell', (etat: number) => {
      if (etat === DEBUT_DE_SAISIE) {
        const active = api.wb.getWorksheet()?.model?.selectionRange?.activeCell;
        this.saisie = active ? { ligne: active.row, colonne: active.col } : null;
      } else if (etat === FIN_DE_SAISIE && this.saisie) {
        const cellule = this.saisie;
        this.saisie = null;
        // La valeur saisie est écrite dans le modèle juste après la fin de la saisie.
        setTimeout(() => void this.ajuster(win, cellule).catch(() => undefined), 0);
      }
    });
    return true;
  }

  /** Cellule saisie, puis celle de gauche, que la saisie a pu couper. */
  async ajuster(win: any, saisie: Cellule): Promise<void> {
    const vue = win.Asc.editor.wb.getWorksheet();
    if (!vue?.model) return;
    const cellules = [saisie];
    if (saisie.colonne > 0) cellules.push({ ligne: saisie.ligne, colonne: saisie.colonne - 1 });
    const ecritures: { cellule: Cellule; ajustement: NonNullable<Ajustement> }[] = [];
    for (const cellule of cellules) {
      const mesure = mesurer(vue, cellule);
      if (!mesure) continue;
      const actuelle = vue.getColumnWidthInSymbols(cellule.colonne);
      const voulu = ajustement(mesure.besoin, actuelle, mesure.nombre || voisineRemplie(vue, cellule));
      if (voulu) ecritures.push({ cellule, ajustement: voulu });
    }
    if (!ecritures.length) return;
    await executer(win, (builder) => {
      const feuille = builder.GetActiveSheet();
      for (const { cellule, ajustement: voulu } of ecritures) {
        feuille.SetColumnWidth(cellule.colonne, voulu.largeur);
        if (voulu.retour) feuille.GetRangeByNumber(cellule.ligne, cellule.colonne).SetWrap(true);
      }
    });
  }
}
