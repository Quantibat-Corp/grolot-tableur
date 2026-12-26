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

/** Taille et masquage d'une ligne ou d'une colonne ; ce qui est absent reste en place. */
export function poserTaille(sheet: any, axe: Axe, position: number, taille: number | null, masquee?: boolean): void {
  if (taille !== null && taille !== undefined) {
    if (axe === 'lignes') sheet.SetRowHeight(position, taille);
    else sheet.SetColumnWidth(position, taille);
  }
  if (masquee === undefined) return;
  const nom = axe === 'lignes' ? String(position + 1) : lettre(position);
  sheet.GetRange(`${nom}:${nom}`).SetHidden(masquee);
}
