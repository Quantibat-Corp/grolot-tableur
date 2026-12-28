// Annuler et rétablir une formule sur plusieurs cases. Le moteur la reposait comme une saisie, dans la langue de l'éditeur,
// et rendait à une formule à étendue fixe (Ctrl+Maj+Entrée) une étendue qui suit la taille de son résultat : elle changeait
// à l'écran, puis dans Grolot.

import { enReposant } from './formules';

const MARQUE = Symbol.for('grolot.annulation-matrices');

/** Corrige l'annulation du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerAnnulationMatrices(win: any): boolean {
  const formules = win?.AscCommonExcel?.UndoRedoArrayFormula?.prototype;
  if (!formules?.UndoRedo) return false;
  if (formules[MARQUE]) return true;
  const { UndoRedo: jouer } = formules;
  const EFFACEE = win.AscCH.historyitem_ArrayFromula_DeleteFormula;
  formules.UndoRedo = function (
    this: any,
    type: number,
    donnees: any,
    wsId: string,
    annuler: boolean,
    ...reste: any[]
  ) {
    const { range, formula, cmIndex, vmIndex } = donnees ?? {};
    const fixe = annuler && type === EFFACEE && (cmIndex ?? vmIndex ?? null) === null;
    const ws = fixe && range && this.wb.getWorksheetById(wsId);
    return enReposant(win, () =>
      ws
        ? ws.getRange3(range.r1, range.c1, range.r2, range.c2).setValue(formula, null, null, range, null, null)
        : jouer.call(this, type, donnees, wsId, annuler, ...reste),
    );
  };
  formules[MARQUE] = true;
  return true;
}
