// Recopier une formule sur plusieurs cases à la poignée, par Ctrl+D ou Ctrl+R.
//
// - Le moteur posait la copie comme une saisie dans la langue de l'éditeur : en français, une formule à virgule décimale ou à
//   plusieurs arguments n'était pas recopiée du tout, sans rien dire.
// - Il recopiait une formule dynamique (FILTRE, SEQUENCE, `=A2:A4*2`) comme une étendue fixe, taillée à la sélection : la
//   copie d'une seule case ne s'étendait plus, et les autres cases différaient d'un poste à l'autre. Comme dans Excel, chaque
//   copie s'étend d'elle-même depuis sa première case.

import type { Plage } from './disposition';
import { premiereCase } from './etendues';
import { enReposant } from './formules';

const MARQUE = Symbol.for('grolot.recopie-matrices');

/** Corrige la recopie du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerRecopieMatrices(win: any): boolean {
  const plages = win?.AscCommonExcel?.Range?.prototype;
  if (!plages?.promote || !win.AscCommonExcel.Cell?.prototype.duplicate) return false;
  if (plages[MARQUE]) return true;
  const { promote: recopier } = plages;
  plages.promote = function (this: any, ...args: unknown[]) {
    return enReposant(win, () => enPremieresCases(win, this.bbox, () => recopier.apply(this, args)));
  };
  plages[MARQUE] = true;
  return true;
}

/**
 * Exécute une recopie du moteur, qui copie d'abord les cases de `source` une à une : une formule dynamique n'y a que sa
 * première case, qui la porte seule ; les suivantes y sont vides, ou gardent leur valeur si la première n'y est pas.
 */
function enPremieresCases<T>(win: any, source: any, action: () => T): T {
  const { Cell, Range } = win.AscCommonExcel;
  const { duplicate: copier } = Cell.prototype;
  const { setValue: ecrire } = Range.prototype;
  let dynamique = false;
  Cell.prototype.duplicate = function (this: any) {
    const copie = copier.call(this);
    const etendue: Plage | null =
      this.getFormulaParsed()?.getCm() == null ? null : this.getFormulaParsed().getArrayFormulaRef();
    if (!etendue) return copie;
    if (etendue.r1 !== this.nRow || etendue.c1 !== this.nCol) {
      copie.setFormulaInternal(null, true);
      if (source.contains(etendue.c1, etendue.r1)) copie.cleanText();
      return copie;
    }
    const seule = copie.getFormulaParsed();
    seule.setArrayFormulaRef(premiereCase(win, seule));
    const { clone: cloner } = seule;
    // Le moteur la clone juste avant d'écrire chaque copie.
    seule.clone = function (this: any, ...args: unknown[]) {
      dynamique = true;
      return cloner.apply(this, args);
    };
    return copie;
  };
  Range.prototype.setValue = function (this: any, ...args: any[]) {
    if (dynamique && args[3]) args[5] = { range: args[3] };
    dynamique = false;
    return ecrire.apply(this, args);
  };
  try {
    return action();
  } finally {
    Cell.prototype.duplicate = copier;
    Range.prototype.setValue = ecrire;
  }
}
