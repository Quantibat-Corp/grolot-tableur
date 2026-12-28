// Formule dynamique (FILTRE, SEQUENCE, `=A2:A4*2`) tapée sans la place de s'étendre, dans une case qu'une autre remplit. Le
// moteur l'écrivait sur toutes les cases de l'autre, comme on modifie une étendue fixe : la première formule était perdue,
// et ses cases gardaient des copies de la nouvelle. Elle reste sur la case tapée, comme dans Excel.

import type { Plage } from './disposition';

const MARQUE = Symbol.for('grolot.saisie-etendues');
/** Place d'une formule dynamique posée par le moteur ; `beforeSpillRange` : celle qu'il lui faudrait, si on la lui prend. */
type Options = { range: Plage; beforeSpillRange?: Plage | null } | null | undefined;

/** Corrige la saisie du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerSaisieEtendues(win: any): boolean {
  const plages = win?.AscCommonExcel?.Range?.prototype;
  if (!plages?.setValue) return false;
  if (plages[MARQUE]) return true;
  const ecrire = plages.setValue;
  plages.setValue = function (this: any, ...args: any[]) {
    const { range: tapee, beforeSpillRange: voulue } = (args[5] as Options) ?? {};
    if (!tapee || !voulue || this.bbox.isEqual(tapee)) return ecrire.apply(this, args);
    args[3] = tapee;
    return ecrire.apply(this.worksheet.getRange3(tapee.r1, tapee.c1, tapee.r2, tapee.c2), args);
  };
  plages[MARQUE] = true;
  return true;
}
