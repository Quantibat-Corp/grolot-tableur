// Ce que des gestes défaits ou refaits par l'éditeur emporteraient de ce qui a été reçu depuis : une case, avec sa ligne,
// sa colonne, sa feuille ou un déplacement ; ou les cases que lit une formule, qui rendrait alors #REF!.

import type { Plage } from './disposition';
import type { Structure } from './ombre';
import { deplacer, referencesDe } from './references';

/** Case reçue, ou plage que lit une formule reçue (`lue`), dans la feuille `ws`. */
export type Zone = Plage & { ws: string; lue?: boolean };

const contient = (a: Plage, b: Plage) => a.r1 <= b.r1 && b.r2 <= a.r2 && a.c1 <= b.c1 && b.c2 <= a.c2;

/** Plages que lit la formule `f` de la feuille `ws` ; `feuilleDe` : identifiant d'une feuille par son nom. */
export function zonesLues(
  win: any,
  ws: string,
  f: string,
  feuilleDe: (nom: string) => string | undefined = (nom) => win.Asc.editor.wbModel.getWorksheetByName(nom)?.getId(),
): Zone[] {
  const { gc_nMaxRow0: derniereLigne, gc_nMaxCol0: derniereColonne } = win.AscCommon;
  return referencesDe(f).flatMap(({ feuille, l1 = 0, c1 = 0, l2 = derniereLigne, c2 = derniereColonne }) => {
    const lue = feuille === undefined ? ws : feuilleDe(feuille);
    if (lue === undefined) return [];
    const [r1, r2] = l1 <= l2 ? [l1, l2] : [l2, l1];
    return { ws: String(lue), lue: true, r1, r2, c1: Math.min(c1, c2), c2: Math.max(c1, c2) };
  });
}

/** Zone après ce geste sur les lignes ou les colonnes de sa feuille ; null quand il la retire toute. */
function suivre(zone: Zone, geste: Structure): Zone | null {
  if (zone.ws !== geste.ws) return zone;
  const [debut, fin] = geste.type.startsWith('lignes') ? (['r1', 'r2'] as const) : (['c1', 'c2'] as const);
  const bornes = deplacer([zone[debut], zone[fin]], geste);
  return bornes && { ...zone, [debut]: bornes[0], [fin]: bornes[1] };
}

/** Effet d'un geste sur une zone ; null quand il l'emporte. */
export type Effet = (zone: Zone) => Zone | null;

/** Effet de cet élément de geste, défait ou refait ; null quand il ne déplace rien. */
export function effetDe(win: any, item: any, annuler: boolean): Effet | null {
  const { AscCH: types, AscCommonExcel } = win;
  const { Class: classe, Type: type, Data: donnees, Range: plage } = item;
  const est = (nom: string) => type === types[`historyitem_${nom}`];
  if (classe === AscCommonExcel.g_oUndoRedoWorkbook) {
    if (!est(`Workbook_Sheet${annuler ? 'Add' : 'Remove'}`)) return null;
    const retiree = String(donnees?.sheetid ?? donnees?.sheetId);
    return (zone) => (zone.ws === retiree ? null : zone);
  }
  if (classe !== AscCommonExcel.g_oUndoRedoWorksheet) return null;
  const ws = String(item.SheetId);
  if (est('Worksheet_MoveRange')) return deplacement(ws, donnees, annuler);
  if (est('Worksheet_Sort')) {
    // Un tri déclare des lignes entières ; ses cases sont dans ses données.
    const triee = donnees.bbox ?? plage;
    return (zone) => (!zone.lue && zone.ws === ws && contient(triee, zone) ? null : zone);
  }
  for (const [axe, nom] of [
    ['lignes', 'Rows'],
    ['colonnes', 'Cols'],
  ] as const) {
    const [ajoutees, retirees] = [est(`Worksheet_Add${nom}`), est(`Worksheet_Remove${nom}`)];
    if (!ajoutees && !retirees) continue;
    const { from: debut, to: fin } = donnees;
    const geste: Structure =
      ajoutees === annuler
        ? { type: `${axe}-`, ws, debut, fin }
        : { type: `${axe}+`, ws, position: debut, nombre: fin - debut + 1 };
    return (zone) => suivre(zone, geste);
  }
  for (const [sens, axe, ajout] of [
    ['Bottom', 'lignes', true],
    ['Top', 'lignes', false],
    ['Right', 'colonnes', true],
    ['Left', 'colonnes', false],
  ] as const) {
    if (!est(`Worksheet_ShiftCells${sens}`)) continue;
    const { r1, r2, c1, c2 } = donnees;
    const [debut, fin] = axe === 'lignes' ? [r1, r2] : [c1, c2];
    const geste: Structure =
      ajout === annuler
        ? { type: `${axe}-`, ws, debut, fin }
        : { type: `${axe}+`, ws, position: debut, nombre: fin - debut + 1 };
    return (zone) => {
      if (zone.ws !== ws) return zone;
      if (!zone.lue) return contient(plage, zone) ? null : zone;
      const enTravers = axe === 'lignes' ? c1 <= zone.c1 && zone.c2 <= c2 : r1 <= zone.r1 && zone.r2 <= r2;
      return enTravers ? suivre(zone, geste) : zone;
    };
  }
  return null;
}

/** Couper-coller : les cases de `from` vont en `to`, et reviennent quand on l'annule. */
function deplacement(ws: string, { from, to, sheetIdTo, copyRange }: any, annuler: boolean): Effet {
  const [ici, la] = [
    { plage: from, ws },
    { plage: to, ws: String(sheetIdTo ?? ws) },
  ];
  const [depart, arrivee] = annuler ? [la, ici] : [ici, la];
  const dans = (zone: Zone, lieu: typeof ici) => zone.ws === lieu.ws && contient(lieu.plage, zone);
  return (zone) => {
    if (!zone.lue) return dans(zone, depart) || dans(zone, arrivee) ? null : zone;
    if (copyRange) return zone;
    if (!dans(zone, depart)) return dans(zone, arrivee) ? null : zone;
    const [lignes, colonnes] = [arrivee.plage.r1 - depart.plage.r1, arrivee.plage.c1 - depart.plage.c1];
    const { r1, r2, c1, c2 } = zone;
    return { ...zone, ws: arrivee.ws, r1: r1 + lignes, r2: r2 + lignes, c1: c1 + colonnes, c2: c2 + colonnes };
  };
}

/** Défaits ou refaits, ces gestes emportent-ils une de ces zones ? */
export function emporte(win: any, points: any[], annuler: boolean, zones: Zone[]): boolean {
  let suivies = zones;
  for (const item of points.flatMap(({ Items }) => (annuler ? [...Items].reverse() : Items))) {
    const effet = suivies.length ? effetDe(win, item, annuler) : null;
    if (!effet) continue;
    const apres = suivies.map(effet);
    if (apres.includes(null)) return true;
    suivies = apres as Zone[];
  }
  return false;
}

/** Ces gestes changent-ils la place de cases, ou le nom d'une feuille ? Écrire des cases n'en change aucun. */
export const deplacentDesCases = (win: any, points: any[]): boolean =>
  points.some(({ Items }) => Items.some(({ Class }: any) => Class && Class !== win.AscCommonExcel.g_oUndoRedoCell));
