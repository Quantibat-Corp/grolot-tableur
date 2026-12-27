// Lignes et colonnes insérées ou retirées par Grolot, avec ce que l'interface de l'éditeur fait suivre et que son API de
// construction laisse en place : notes, listes de validation, cellules surveillées, images, volets figés et formules
// matricielles traversées.

import { lireVolets, poserVolets, voletsApres, type Axe, type Plage } from './disposition';
import { traverser } from './matrices';

function entieres(win: any, axe: Axe, position: number, nombre: number): Plage {
  const fin = position + nombre - 1;
  const { gc_nMaxRow0: derniereLigne, gc_nMaxCol0: derniereColonne } = win.AscCommon;
  if (axe === 'lignes') return { r1: position, r2: fin, c1: 0, c2: derniereColonne };
  return { r1: 0, r2: derniereLigne, c1: position, c2: fin };
}

/** Vue de la feuille, coûteuse à créer : seulement si elle porte de quoi déplacer. */
function vueUtile(win: any, ws: any): any | null {
  if (!ws.aComments?.length && !ws.aCellWatches?.length && !ws.Drawings?.length) return null;
  return win.Asc.editor.wb?.getWorksheet?.(ws.getIndex()) ?? null;
}

/** Notes, cellules surveillées et listes de validation, dans l'ordre de l'interface. */
function faireSuivre(win: any, ws: any, vue: any, ajout: boolean, option: number, plage: Plage): void {
  const bbox = new win.Asc.Range(plage.c1, plage.r1, plage.c2, plage.r2);
  vue?.cellCommentator.updateCommentsDependencies(ajout, option, bbox);
  vue?.shiftCellWatches(ajout, option, bbox);
  ws.shiftDataValidation(ajout, option, bbox, true);
}

function images(win: any, vue: any, ajout: boolean, option: number, plage: Plage): void {
  vue?.objectRender?.updateDrawingObject(ajout, option, new win.Asc.Range(plage.c1, plage.r1, plage.c2, plage.r2));
}

/** Insère `nombre` lignes ou colonnes à `position` et rend leur plage ; null si l'éditeur refuse (bout de feuille occupé). */
export function inserer(win: any, ws: any, axe: Axe, position: number, nombre: number): Plage | null {
  const plage = entieres(win, axe, position, nombre);
  const range = ws.getRange3(plage.r1, plage.c1, plage.r2, plage.c2);
  const volets = voletsApres(lireVolets(ws), axe, position, nombre, true);
  const suite = traverser(win, ws, axe, plage, true);
  const inseree = axe === 'lignes' ? range.addCellsShiftBottom() : range.addCellsShiftRight();
  suite(inseree);
  if (!inseree) return null;
  const { InsertRows, InsertColumns } = win.Asc.c_oAscInsertOptions;
  const option = axe === 'lignes' ? InsertRows : InsertColumns;
  const vue = vueUtile(win, ws);
  faireSuivre(win, ws, vue, true, option, plage);
  images(win, vue, true, option, plage);
  poserVolets(win, ws, volets);
  return plage;
}

/** Retire `nombre` lignes ou colonnes à partir de `position`. */
export function supprimer(win: any, ws: any, axe: Axe, position: number, nombre: number): void {
  const plage = entieres(win, axe, position, nombre);
  const range = ws.getRange3(plage.r1, plage.c1, plage.r2, plage.c2);
  const { DeleteRows, DeleteColumns } = win.Asc.c_oAscDeleteOptions;
  const option = axe === 'lignes' ? DeleteRows : DeleteColumns;
  const vue = vueUtile(win, ws);
  const avant = () => faireSuivre(win, ws, vue, false, option, plage);
  const volets = voletsApres(lireVolets(ws), axe, position, nombre, false);
  const suite = traverser(win, ws, axe, plage, false);
  const retiree = axe === 'lignes' ? range.deleteCellsShiftUp(avant) : range.deleteCellsShiftLeft(avant);
  suite(retiree);
  if (!retiree) return;
  images(win, vue, false, option, plage);
  poserVolets(win, ws, volets);
}

/** `fn` sans rien garder pour l'annulation. L'éditeur laisserait l'historique coupé si `fn` échouait à l'intérieur. */
export function sansHistorique(win: any, fn: () => void): void {
  const echecs: unknown[] = [];
  win.AscFormat.ExecuteNoHistory(() => {
    try {
      fn();
    } catch (erreur) {
      echecs.push(erreur);
    }
  });
  if (echecs.length) throw echecs[0];
}
