// Disposition d'une feuille gardée par Grolot : cellules fusionnées, volets figés, niveaux du plan (regroupement
// des lignes et des colonnes). Lecture dans le modèle de l'éditeur et écriture par ses accesseurs, qui tiennent
// l'historique.

import { lettre } from './adresses';

export type Axe = 'lignes' | 'colonnes';
export type Plage = { r1: number; c1: number; r2: number; c2: number };
export type Volets = { l?: number; c?: number };
export const NIVEAU_MAX = 7;

export function lireFusions(ws: any): Plage[] {
  const fusions = ws.mergeManager?.getAll?.() ?? [];
  return fusions
    .map((item: any) => item?.bbox)
    .filter((bbox: any) => bbox && (bbox.r1 !== bbox.r2 || bbox.c1 !== bbox.c2))
    .map((bbox: any) => ({ r1: bbox.r1, c1: bbox.c1, r2: bbox.r2, c2: bbox.c2 }));
}

/** Volets figés : nombre de lignes et de colonnes figées ; `{}` sans volet. */
export function lireVolets(ws: any): Volets {
  const cellule = ws.sheetViews?.[0]?.pane?.topLeftFrozenCell;
  if (!cellule) return {};
  const volets: Volets = {};
  const l = cellule.getRow0?.() ?? 0;
  const c = cellule.getCol0?.() ?? 0;
  if (l > 0) volets.l = l;
  if (c > 0) volets.c = c;
  return volets;
}

export function niveauLigne(ws: any, ligne: number): number {
  let niveau = 0;
  ws._getRowNoEmpty?.(ligne, (row: any) => {
    niveau = row?.getOutlineLevel?.() ?? 0;
  });
  return niveau || 0;
}

export function niveauColonne(ws: any, colonne: number): number {
  return ws._getColNoEmpty?.(colonne)?.getOutlineLevel?.() || 0;
}

export const cleFusion = (p: Plage) => `${p.r1}:${p.c1}:${p.r2}:${p.c2}`;

/** Fusions de la feuille amenées à `voulues` : les autres sont défusionnées, les manquantes posées. */
export function poserFusions(ws: any, voulues: Plage[]): void {
  const cles = new Set(voulues.map(cleFusion));
  const presentes = lireFusions(ws);
  for (const p of presentes) if (!cles.has(cleFusion(p))) ws.getRange3(p.r1, p.c1, p.r2, p.c2).unmerge();
  const restantes = new Set(lireFusions(ws).map(cleFusion));
  // Pose sans réécrire les cellules couvertes (la fusion du menu vide les cellules et reprend les bordures).
  for (const p of voulues) if (!restantes.has(cleFusion(p))) ws.getRange3(p.r1, p.c1, p.r2, p.c2).mergeOpen();
}

export function memesVolets(a: Volets, b: Volets): boolean {
  return (a.l || 0) === (b.l || 0) && (a.c || 0) === (b.c || 0);
}

/** Volets figés posés comme « Figer les volets » depuis la cellule sous les lignes et à droite des colonnes. */
export function poserVolets(win: any, ws: any, volets: Volets): void {
  if (memesVolets(lireVolets(ws), volets)) return;
  const vue = win.Asc.editor.wb?.getWorksheet?.(ws.getIndex());
  vue?._updateFreezePane?.(volets.c || 0, volets.l || 0, true);
}

/** Volets figés après des lignes ou des colonnes insérées ou retirées : les mêmes restent figées. */
export function voletsApres(volets: Volets, axe: Axe, position: number, nombre: number, ajout: boolean): Volets {
  const cle = axe === 'lignes' ? 'l' : 'c';
  const figees = volets[cle] ?? 0;
  if (position >= figees) return volets;
  return { ...volets, [cle]: ajout ? figees + nombre : Math.max(position, figees - nombre) };
}

export function poserNiveau(ws: any, axe: Axe, position: number, niveau: number): void {
  const voulu = Math.max(0, Math.min(NIVEAU_MAX, Math.trunc(niveau || 0)));
  if (axe === 'lignes') {
    if (niveauLigne(ws, position) !== voulu) ws.setOutlineRow(voulu, position, position);
  } else if (niveauColonne(ws, position) !== voulu) ws.setOutlineCol(voulu, position, position);
}

/**
 * Largeur d'une colonne en caractères, l'unité de Grolot et de « Largeur de colonne » ; 0 si elle n'en a pas à elle. Le
 * moteur garde celle du fichier, marges comprises : reposée telle quelle, elle élargirait la colonne.
 */
export function largeurColonne(ws: any, colonne: number): number {
  const largeur = ws.getColWidth(colonne);
  const { maxDigitWidth: chiffre, paddingPlusBorder: marges } = ws.workbook;
  return largeur > 0 ? Math.max(0.01, Math.round((largeur - marges / chiffre) * 100) / 100) : 0;
}

/** Hauteur fixée par l'utilisateur ou par le fichier ; 0 pour une ligne qui suit son contenu, sur chaque écran. */
export function hauteurLigne(ws: any, ligne: number): number {
  let hauteur = 0;
  ws._getRowNoEmpty?.(ligne, (row: any) => {
    if (row?.getCustomHeight?.()) hauteur = row.getHeight() ?? 0;
  });
  return hauteur > 0 && Math.abs(hauteur - (ws.getDefaultHeight?.() ?? 0)) > 0.01 ? hauteur : 0;
}

/** Lignes ou colonnes rendues à leur taille d'origine. */
function rendreLaTaille(win: any, ws: any, axe: Axe, debut: number, fin: number): void {
  if (axe === 'lignes') {
    ws.setRowBestFit(true, win.AscCommonExcel.oDefaultMetrics.RowHeight, debut, fin);
    return;
  }
  for (let c = debut; c <= fin; c += 1) if (ws._getColNoEmpty(c)) ws._getColNoEmpty(c).CustomWidth = null;
  ws.setColBestFit(false, null, debut, fin);
}

/** Taille et masquage d'une ligne ou d'une colonne ; ce qui est absent reste en place, `null` rend la taille d'origine. */
export function poserTaille(
  win: any,
  sheet: any,
  axe: Axe,
  position: number,
  taille: number | null | undefined,
  masquee?: boolean,
): void {
  if (taille === null) rendreLaTaille(win, sheet.worksheet, axe, position, position);
  else if (taille !== undefined && axe === 'lignes') sheet.SetRowHeight(position, taille);
  else if (taille !== undefined) sheet.SetColumnWidth(position, taille);
  if (masquee === undefined) return;
  const nom = axe === 'lignes' ? String(position + 1) : lettre(position);
  sheet.GetRange(`${nom}:${nom}`).SetHidden(masquee);
}

/** Lignes ou colonnes que Grolot insère : l'éditeur leur recopie la taille et le masquage de leur voisine. */
export function rendreLesTailles(win: any, ws: any, axe: Axe, plage: Plage): void {
  const [debut, fin] = axe === 'lignes' ? [plage.r1, plage.r2] : [plage.c1, plage.c2];
  rendreLaTaille(win, ws, axe, debut, fin);
  if (axe === 'lignes') ws.setRowHidden(false, debut, fin);
  else ws.setColHidden(false, debut, fin);
}

/** Dit si une ligne est prise dans un filtre appliqué, celui de la feuille ou d'un de ses tableaux Excel. */
export function lignesFiltrees(ws: any): (ligne: number) => boolean {
  const filtres = [ws.AutoFilter, ...(ws.TableParts ?? [])].filter((filtre) => filtre?.isApplyAutoFilter?.());
  return (ligne) => filtres.some(({ Ref }) => Ref.r1 < ligne && ligne <= Ref.r2);
}

const sansStyle = (cible: any) => cible.setStyle(null);

/**
 * Les mêmes, sans la mise en forme ni le niveau de leur voisine : ce que Grolot en sait suit dans la même demande. Une
 * fusion qui les traverse reste, que `cleanFormat` déferait.
 */
export function rendreNeuves(win: any, ws: any, axe: Axe, plage: Plage): void {
  rendreLesTailles(win, ws, axe, plage);
  ws.getRange3(plage.r1, plage.c1, plage.r2, plage.c2)._setPropertyNoEmpty(sansStyle, sansStyle, sansStyle);
  const [debut, fin] = axe === 'lignes' ? [plage.r1, plage.r2] : [plage.c1, plage.c2];
  for (let position = debut; position <= fin; position += 1) poserNiveau(ws, axe, position, 0);
}

/** Ce que Grolot garde d'une ligne ou d'une colonne : sa taille (0 : celle d'origine), son masquage et son niveau de plan. */
export type Taille = { taille: number; masquee: boolean; niveau: number };

export function lireTaille(ws: any, axe: Axe, rang: number): Taille {
  if (axe === 'lignes')
    return { taille: hauteurLigne(ws, rang), masquee: Boolean(ws.getRowHidden(rang)), niveau: niveauLigne(ws, rang) };
  return { taille: largeurColonne(ws, rang), masquee: Boolean(ws.getColHidden(rang)), niveau: niveauColonne(ws, rang) };
}

/** Rend à une ligne ou à une colonne la taille `voulue` ; ce qu'elle a déjà (`montree`) n'est pas touché. */
export function poserLaTaille(win: any, ws: any, axe: Axe, rang: number, voulue: Taille, montree: Taille): void {
  const sheet = win.AscBuilder.Cell.Api.GetSheet(ws.getName());
  const taille = voulue.taille === montree.taille ? undefined : voulue.taille || null;
  const masquee = voulue.masquee === montree.masquee ? undefined : voulue.masquee;
  if (taille !== undefined || masquee !== undefined) poserTaille(win, sheet, axe, rang, taille, masquee);
  poserNiveau(ws, axe, rang, voulue.niveau);
}
