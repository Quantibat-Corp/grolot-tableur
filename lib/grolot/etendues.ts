// Cases d'une formule dynamique telles que le moteur les garde : la première porte son étendue, les suivantes la même
// formule, ou une copie rendue par une annulation.

import type { Plage } from './disposition';
import { poserEnAnglais } from './formules';

export const premiereCase = (win: any, { parent }: any): Plage =>
  new win.Asc.Range(parent.nCol, parent.nRow, parent.nCol, parent.nRow);

/**
 * Vide les cases que la formule remplit encore, sa première comprise sauf avec `gardee`, tant qu'elle porte leur étendue :
 * le moteur le fait après l'avoir changée, et une annulation rendait alors à chaque case une formule à elle, en erreur.
 */
export function vider(formule: any, { r1, r2, c1, c2 }: Plage, gardee = false): void {
  const { nRow, nCol } = formule.parent;
  for (let r = r1; r <= r2; r += 1)
    for (let c = c1; c <= c2; c += 1) {
      if (gardee && r === nRow && c === nCol) continue;
      formule.ws._getCell(r, c, (cellule: any) => {
        if (cellule && porte(cellule.getFormulaParsed(), formule)) cellule.setValue('');
      });
    }
}

/** La formule remplit-elle encore toutes les cases de son étendue ? Le moteur en vide parfois sans changer celle-ci. */
export function estEntiere(formule: any, { r1, r2, c1, c2 }: Plage): boolean {
  let portees = 0;
  formule.ws.getRange3(r1, c1, r2, c2)._foreachNoEmpty((cellule: any) => {
    if (porte(cellule.getFormulaParsed(), formule)) portees += 1;
  });
  return portees === (r2 - r1 + 1) * (c2 - c1 + 1);
}

/** La case porte-t-elle cette formule ? Annuler en rend une copie à chacune des cases de l'étendue. */
export function porte(posee: any, formule: any): boolean {
  if (!posee || posee === formule) return Boolean(posee);
  const { nRow, nCol } = formule.parent;
  return posee.getFormula() === formule.getFormula() && Boolean(posee.getArrayFormulaRef()?.contains(nCol, nRow));
}

/**
 * Ramène une formule à sa première case : le calcul qui suit lui rend la place de son résultat. Récrite dans sa case, comme
 * une saisie : changer sa seule étendue ne laisserait rien à annuler. Ce qui lit les cases vidées est à recalculer : le
 * moteur ne le dit que pour la première. Rend la formule posée.
 */
export function reduire(win: any, formule: any, etendue: Plage): any {
  const { ws } = formule;
  const premiere = premiereCase(win, formule);
  vider(formule, etendue);
  let posee: any = null;
  ws._getCell(premiere.r1, premiere.c1, (cellule: any) => {
    poserEnAnglais(win, cellule, `=${formule.Formula}`, premiere, { range: premiere });
    posee = cellule.getFormulaParsed();
  });
  ws.workbook.dependencyFormulas.addToChangedRange2(ws.getId(), etendue);
  return posee;
}

/** La formule est-elle encore celle de sa case, dans une feuille du classeur ? Annuler ou rétablir en pose une neuve. */
export function estPosee(formule: any): boolean {
  const { ws, parent } = formule ?? {};
  if (!ws || !parent || ws.workbook.getWorksheetById(ws.getId()) !== ws) return false;
  let posee = false;
  ws._getCellNoEmpty(parent.nRow, parent.nCol, (cellule: any) => {
    posee = cellule?.getFormulaParsed() === formule;
  });
  return posee;
}

export function aRecalculer({ ws, parent }: any): void {
  ws._getCellNoEmpty(parent.nRow, parent.nCol, (cellule: any) => cellule?.setIsDirty(true));
}

/** Sans attendre qu'on lise la case : l'étendue que la formule reprend compte alors dans le calcul en cours. */
export function calculerMaintenant(formule: any): void {
  aRecalculer(formule);
  const { ws, parent } = formule;
  ws._getCellNoEmpty(parent.nRow, parent.nCol, (cellule: any) => cellule?._checkDirty());
}
