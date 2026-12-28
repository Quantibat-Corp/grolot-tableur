// Formule tapée dans une case qu'une formule dynamique (FILTRE, SEQUENCE, `=A2:A4*2`) remplit. Le moteur l'écrivait sur toutes
// les cases de l'autre, comme on modifie une étendue fixe : la première formule était perdue, et chacune de ses cases gardait
// la nouvelle, un total compté autant de fois. Elle reste sur la case tapée, comme dans Excel.
//
// - Dynamique elle aussi, sans la place de s'étendre.
// - Validée par Ctrl+Maj+Entrée, une seule case sélectionnée.

import type { Plage } from './disposition';

const MARQUE = Symbol.for('grolot.saisie-etendues');
/** Place d'une formule dynamique posée par le moteur ; `beforeSpillRange` : celle qu'il lui faudrait, si on la lui prend. */
type Options = { range: Plage; beforeSpillRange?: Plage | null } | null | undefined;

/** Corrige la saisie du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerSaisieEtendues(win: any): boolean {
  const plages = win?.AscCommonExcel?.Range?.prototype;
  const vues = win?.AscCommonExcel?.WorksheetView?.prototype;
  if (!plages?.setValue || !vues?._saveCellValueAfterEdit) return false;
  if (plages[MARQUE]) return true;
  let matrice: Plage | null = null;
  const valider = vues._saveCellValueAfterEdit;
  vues._saveCellValueAfterEdit = function (this: any, ...args: any[]) {
    const touches = args[2];
    // Plusieurs cases sélectionnées : la formule les remplit toutes, comme le moteur le fait.
    const choisie: Plage & { isOneCell(): boolean } = this.getSelectedRange().bbox;
    matrice =
      touches?.ctrlKey && touches.shiftKey && choisie.isOneCell() && remplieParUneDynamique(this.model, choisie)
        ? choisie
        : null;
    try {
      return valider.apply(this, args);
    } finally {
      matrice = null;
    }
  };
  const ecrire = plages.setValue;
  plages.setValue = function (this: any, ...args: any[]) {
    const { range, beforeSpillRange } = (args[5] as Options) ?? {};
    const tapee = args[3] && beforeSpillRange ? range : args[3] && matrice;
    if (!tapee || this.bbox.isEqual(tapee)) return ecrire.apply(this, args);
    args[3] = tapee;
    return ecrire.apply(this.worksheet.getRange3(tapee.r1, tapee.c1, tapee.r2, tapee.c2), args);
  };
  plages[MARQUE] = true;
  return true;
}

function remplieParUneDynamique(ws: any, { r1, c1 }: Plage): boolean {
  let dynamique = false;
  ws._getCellNoEmpty(r1, c1, (cellule: any) => {
    dynamique = (cellule?.getFormulaParsed()?.getCm() ?? null) !== null;
  });
  return dynamique;
}
