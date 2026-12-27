// Ordre des feuilles : celui que l'utilisateur montre part vers Grolot, celui de Grolot se pose dans l'éditeur.

import type { FeuilleOmbre, Operation, Ombre } from './ombre';

/** Place d'une feuille : son rang, et celle qui la précède (vide pour la première), qu'un rang décalé ailleurs ne perd pas. */
export type Place = { position: number; apres_feuille: string };

/** Place de `wsId` dans la copie, contre la feuille qui la précède à l'écran (`montrees`, dans l'ordre des onglets). */
export function placeDe(copie: FeuilleOmbre[], montrees: string[], wsId: string): Place {
  const voisine = montrees[montrees.indexOf(wsId) - 1];
  const rang = copie.findIndex((feuille) => feuille.wsId === voisine);
  return { position: rang + 1, apres_feuille: copie[rang]?.id ?? '' };
}

/**
 * Déplacements qui amènent la copie à l'ordre montré, un par feuille que l'utilisateur a bougée : une feuille envoyée au
 * bout ne déplace pas toutes les autres.
 */
export function rangements(copie: FeuilleOmbre[], montrees: string[]): Operation[] {
  const ops: Operation[] = [];
  montrees.forEach((wsId, rang) => {
    if (copie[rang]?.wsId === wsId) return;
    const partie = copie[rang + 1]?.wsId === wsId ? rang : copie.findIndex((feuille) => feuille.wsId === wsId);
    if (partie < 0) return;
    const [feuille] = copie.splice(partie, 1);
    const place = placeDe(copie, montrees, feuille.wsId);
    copie.splice(place.position, 0, feuille);
    ops.push({ op: 'feuille.modifier', feuille: feuille.id, ...place });
  });
  return ops;
}

/**
 * Amène une feuille au rang que Grolot lui donne, la copie avec elle, au bout s'il n'y a pas tant de feuilles. Rend faux si
 * elle y est déjà, ou si l'éditeur ne l'a pas déplacée : la copie garde l'ordre de l'écran, sinon il repartirait à Grolot.
 */
export function ranger(
  win: any,
  { feuilles }: Pick<Ombre, 'feuilles'>,
  feuille: FeuilleOmbre,
  position: number,
): boolean {
  const [depuis, vers] = [feuilles.indexOf(feuille), Math.min(position, feuilles.length - 1)];
  if (depuis === vers) return false;
  const api = win.Asc.editor;
  // Dans le modèle : le déplacement de l'interface ouvre la feuille, et échoue quand elle est masquée.
  api.wbModel.replaceWorksheet(depuis, vers);
  api.wb.updateWorksheetByModel();
  api.sheetsChanged();
  if (String(api.wbModel.getWorksheet(vers).getId()) !== feuille.wsId) return false;
  feuilles.splice(depuis, 1);
  feuilles.splice(vers, 0, feuille);
  return true;
}
