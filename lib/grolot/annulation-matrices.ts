// Annuler et rétablir une formule sur plusieurs cases. Le moteur la reposait comme une saisie, dans la langue de l'éditeur,
// et rendait à une formule à étendue fixe (Ctrl+Maj+Entrée) une étendue qui suit la taille de son résultat : elle changeait
// à l'écran, puis dans Grolot. À l'inverse, il ne notait pas qu'une formule collée ou recopiée suit la sienne : rétablie,
// elle ne s'étendait plus.

import { enReposant } from './formules';

const MARQUE = Symbol.for('grolot.annulation-matrices');

/** Corrige l'annulation du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerAnnulationMatrices(win: any): boolean {
  const formules = win?.AscCommonExcel?.UndoRedoArrayFormula?.prototype;
  const historique = win?.AscCommon?.History;
  if (!formules?.UndoRedo || !historique?.Add) return false;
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
  const { Add: ajouter } = historique;
  historique.Add = function (this: any, classe: any, type: number, ...reste: any[]) {
    if (classe === win.AscCommonExcel.g_oUndoRedoArrayFormula && type === win.AscCH.historyitem_ArrayFromula_AddFormula)
      decrire(win, reste[0], reste[2]);
    return ajouter.call(this, classe, type, ...reste);
  };
  formules[MARQUE] = true;
  return true;
}

/** Complète le geste noté par ce que la formule posée dit d'elle : étendue qui suit son résultat, ou gênée. */
function decrire(win: any, wsId: string, donnees: any): void {
  if (!donnees?.range || (donnees.cmIndex ?? donnees.vmIndex ?? null) !== null) return;
  const { r1, c1 } = donnees.range;
  win.Asc.editor.wbModel.getWorksheetById(wsId)?._getCellNoEmpty(r1, c1, (cellule: any) => {
    const formule = cellule?.getFormulaParsed();
    if (formule?.getCm() == null) return;
    donnees.cmIndex = formule.getCm();
    donnees.vmIndex = formule.getVm();
  });
}
