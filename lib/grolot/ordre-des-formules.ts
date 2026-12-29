// Formules écrites pour un autre ordre des lignes et des colonnes que celui de l'écran. Une ligne supprimée ici, pas encore
// enregistrée, est toujours dans celui de Grolot : une formule qu'un autre vient d'écrire compte cette ligne, et lirait à
// l'écran la case d'à côté.

import { intervalles } from './contexte';
import type { Axe } from './disposition';
import { enAnglais } from './formules';
import { decaler } from './gestes-suivis';
import type { Ombre, Structure } from './ombre';

/** Lignes et colonnes d'une feuille de Grolot, dans l'ordre pour lequel des formules sont écrites. */
export type OrdreDeFeuille = { feuille: string; lignes: readonly string[]; colonnes: readonly string[] };

/** Retraits puis ajouts qui mènent d'un ordre à l'autre. */
function ecart(ws: string, axe: Axe, avant: readonly string[], apres: readonly string[]): Structure[] {
  const [etaient, restent] = [new Set(avant), new Set(apres)];
  const retirees = intervalles(avant.flatMap((id, rang) => (restent.has(id) ? [] : [rang])));
  const ajoutees = intervalles(apres.flatMap((id, rang) => (etaient.has(id) ? [] : [rang])));
  return [
    ...retirees.reverse().map(({ debut, fin }): Structure => ({ type: `${axe}-`, ws, debut, fin })),
    ...ajoutees
      // En bout de feuille, une ligne prend une place vide : rien ne bouge.
      .filter(({ fin }) => fin < apres.length - 1)
      .map(({ debut, fin }): Structure => ({ type: `${axe}+`, ws, position: debut, nombre: fin - debut + 1 })),
  ];
}

/**
 * De quoi écrire à l'écran, dans la feuille `ici` de l'éditeur, une formule (avec son `=`) écrite pour ces `ordres` : elle y
 * lit les mêmes lignes et les mêmes colonnes. Une formule que l'éditeur ne sait pas lire reste telle quelle.
 */
export function pourLOrdreDeLEcran(
  win: any,
  ombre: Ombre,
  ordres: readonly OrdreDeFeuille[],
): (formule: string, ici: string) => string {
  const structures = ordres.flatMap(({ feuille: id, lignes, colonnes }) => {
    const feuille = ombre.parId(id);
    if (!feuille) return [];
    return [
      ...ecart(feuille.wsId, 'lignes', lignes, feuille.lignes),
      ...ecart(feuille.wsId, 'colonnes', colonnes, feuille.colonnes),
    ];
  });
  if (!structures.length) return (formule) => formule;
  const { parserFormula: Formule, ParseResult } = win.AscCommonExcel;
  return (formule, ici) =>
    enAnglais(win, () => {
      const lue = new Formule(formule.slice(1), null, win.Asc.editor.wbModel.getWorksheetById(ici));
      if (!lue.parse(false, false, new ParseResult())) return formule;
      const avant = lue.assemble(true);
      for (const structure of structures) decaler(win, lue, structure);
      const apres = lue.assemble(true);
      return apres === avant ? formule : `=${apres}`;
    });
}
