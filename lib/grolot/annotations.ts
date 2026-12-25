// Notes (commentaires) et liens hypertexte des cellules, gardés par Grolot : `n` est le texte de la note, `h` le
// lien, une adresse web ou un emplacement du classeur précédé de `#` (« #Feuil1!A1 »), comme dans Excel. Les fils
// de commentaires de Grolot (commentaires.ts) ne sont pas des notes : ils ne sont ni lus ni écrits ici.

import { filDe } from './commentaires';
import { cle } from './editeur';

/** Au-delà, un lien posé sur une très grande plage n'est lu que sur ses premières cellules. */
const CELLULES_MAX_PAR_LIEN = 10_000;

/** Grolot ne garde d'une note que son texte : la bulle dit « Note », jamais un auteur qu'on ne connaît pas. */
const AUTEUR_D_UNE_NOTE = 'Note';

/** Auteur montré sur ce que l'utilisateur vient d'écrire, à la place du nom générique de l'éditeur. */
const AUTEUR_EN_COURS = 'Vous';

export function nommerUtilisateur(win: any): void {
  win?.AscCommon?.UserInfoParser?.setCurrentName?.(AUTEUR_EN_COURS);
}

/** Notes de la feuille par position `ligne:colonne`. */
export function lireNotes(ws: any): Map<string, string> {
  const notes = new Map<string, string>();
  for (const note of ws.aComments ?? []) {
    if (!note || note.bDocument || note.oParent || filDe(note)) continue;
    const texte = note.asc_getText?.() ?? note.sText;
    if (typeof texte === 'string' && texte !== '') notes.set(cle(note.nRow, note.nCol), texte);
  }
  return notes;
}

function cibleLien(data: any): string | null {
  if (!data) return null;
  if (data.Hyperlink) return String(data.Hyperlink);
  const emplacement = data.getLocation?.() ?? data.Location;
  return emplacement ? `#${emplacement}` : null;
}

/** Liens de la feuille par position `ligne:colonne` ; un lien sur une plage vaut pour chacune de ses cellules. */
export function lireLiens(ws: any): Map<string, string> {
  const liens = new Map<string, string>();
  for (const item of ws.hyperlinkManager?.getAll?.() ?? []) {
    const cible = cibleLien(item?.data);
    const bbox = item?.bbox;
    if (!cible || !bbox) continue;
    let nombre = 0;
    for (let r = bbox.r1; r <= bbox.r2 && nombre < CELLULES_MAX_PAR_LIEN; r++)
      for (let c = bbox.c1; c <= bbox.c2 && nombre < CELLULES_MAX_PAR_LIEN; c++, nombre++)
        if (!liens.has(cle(r, c))) liens.set(cle(r, c), cible);
  }
  return liens;
}

/** Note d'une cellule remplacée par `texte` ; une chaîne vide la retire. */
export function poserNote(win: any, ws: any, ligne: number, colonne: number, texte: string): void {
  const commentateur = win.Asc.editor.wb?.getWorksheet?.(ws.getIndex())?.cellCommentator;
  if (!commentateur) return;
  const actuelle = lireNotes(ws).get(cle(ligne, colonne)) ?? '';
  if (actuelle === texte) return;
  commentateur.deleteCommentsRange(new win.Asc.Range(colonne, ligne, colonne, ligne));
  if (!texte) return;
  const note = new win.Asc.asc_CCommentData();
  note.asc_putText(texte);
  note.asc_putUserName(AUTEUR_D_UNE_NOTE);
  note.asc_putCol(colonne);
  note.asc_putRow(ligne);
  note.asc_putDocumentFlag(false);
  commentateur.addComment(note, true);
}

/** Lien d'une cellule remplacé par `cible` ; une chaîne vide le retire. La mise en forme n'est pas touchée. */
export function poserLien(win: any, ws: any, ligne: number, colonne: number, cible: string): void {
  const actuel = lireLiens(ws).get(cle(ligne, colonne)) ?? '';
  if (actuel === cible) return;
  const plage = ws.getRange3(ligne, colonne, ligne, colonne);
  plage.cleanHyperlinks();
  if (!cible) return;
  const lien = new win.AscCommonExcel.Hyperlink();
  lien.Ref = plage;
  if (cible.startsWith('#')) lien.setLocation(cible.slice(1));
  else lien.Hyperlink = cible;
  plage.setHyperlink(lien, true);
}
