// Application dans l'éditeur des opérations venues de Grolot (synchronisation, refus, journal d'un autre
// poste) et alignement d'un fichier fraîchement ouvert sur le classeur enregistré.

import { cle, ecrireCellule, executer, feuilles, lireFeuille, separateurDecimal, type CelluleLue } from './editeur';
import { celluleEgale, type CelluleDb, type FeuilleOmbre, type Ombre, type Operation } from './ombre';

export type InstantaneFeuille = {
  id: string;
  nom: string;
  position: number;
  masquee: boolean;
  lignes: { id: string; p: number; ps: number | null; h: number | null; m: boolean }[];
  colonnes: { id: string; p: number; ps: number | null; w: number | null; m: boolean }[];
  cellules: CelluleDb[];
};

export type Instantane = { id: string; version: number; feuilles: InstantaneFeuille[] };

const lettre = (position: number): string => {
  let texte = '';
  let n = position + 1;
  while (n) {
    const reste = (n - 1) % 26;
    texte = String.fromCharCode(65 + reste) + texte;
    n = Math.floor((n - 1) / 26);
  }
  return texte;
};

const lue = (cellule: CelluleDb): CelluleLue | null => {
  if (!cellule.v && !cellule.f && !cellule.s) return null;
  const resultat: CelluleLue = { t: (cellule.t as CelluleLue['t']) || 's', v: cellule.v || '' };
  if (cellule.f) resultat.f = cellule.f;
  if (cellule.s && Object.keys(cellule.s).length) resultat.s = cellule.s;
  return resultat;
};

function wsDe(win: any, wsId: string): any {
  return feuilles(win).find((ws) => String(ws.getId()) === wsId);
}

function inserer(sheet: any, axe: 'lignes' | 'colonnes', position: number, nombre: number) {
  if (axe === 'lignes') sheet.GetRange(`${position + 1}:${position + nombre}`).Insert('down');
  else sheet.GetRange(`${lettre(position)}:${lettre(position + nombre - 1)}`).Insert('right');
}

function supprimer(sheet: any, axe: 'lignes' | 'colonnes', position: number) {
  if (axe === 'lignes') sheet.GetRange(`${position + 1}:${position + 1}`).Delete('up');
  else sheet.GetRange(`${lettre(position)}:${lettre(position)}`).Delete('left');
}

function dimension(sheet: any, axe: 'lignes' | 'colonnes', position: number, taille: number | null, masquee?: boolean) {
  const range =
    axe === 'lignes'
      ? sheet.GetRange(`${position + 1}:${position + 1}`)
      : sheet.GetRange(`${lettre(position)}:${lettre(position)}`);
  if (taille !== null && taille !== undefined) {
    if (axe === 'lignes') sheet.SetRowHeight(position, taille);
    else sheet.SetColumnWidth(position, taille);
  }
  if (masquee !== undefined) range.SetHidden(masquee);
}

/** Applique des opérations de Grolot ; la copie fantôme suit sans rien émettre. */
/**
 * Formules recalculées sur tout le classeur : les écritures par l'API de construction ne réévaluent pas les
 * formules qui dépendent des cellules écrites (une quantité restait à 0 sous un VPP renseigné).
 */
function recalculer(win: any): void {
  win.Asc.editor.asc_calculate(win.Asc.c_oAscCalculateType.All);
}

export async function appliquer(win: any, ombre: Ombre, operations: Operation[]): Promise<void> {
  const touchees = new Set<FeuilleOmbre>();
  const actif = win.AscBuilder.Cell.Api.GetActiveSheet?.();
  const separateur = separateurDecimal(win);
  await executer(win, (builder) => {
    for (const op of operations) {
      if (op.op === 'feuille.creer') {
        const nom = String(op.nom);
        builder.AddSheet(nom);
        const ws = feuilles(win).find((item) => item.getName() === nom);
        const feuille: FeuilleOmbre = {
          id: op.id,
          wsId: String(ws.getId()),
          nom,
          masquee: false,
          lignes: [],
          colonnes: [],
          cellules: new Map(),
          hauteurs: new Map(),
          largeurs: new Map(),
          lignesMasquees: new Set(),
          colonnesMasquees: new Set(),
        };
        ombre.feuilles.push(feuille);
        touchees.add(feuille);
        continue;
      }
      const feuille = op.feuille ? ombre.parId(op.feuille) : undefined;
      const sheet = feuille ? builder.GetSheet(feuille.nom) : null;
      switch (op.op) {
        case 'feuille.modifier':
          if (!feuille || !sheet) break;
          if (op.nom) {
            sheet.SetName(op.nom);
            feuille.nom = op.nom;
          }
          if (op.masquee !== undefined) sheet.SetVisible(!op.masquee);
          break;
        case 'feuille.supprimer':
          if (!feuille || !sheet) break;
          sheet.Delete();
          ombre.feuilles.splice(ombre.feuilles.indexOf(feuille), 1);
          break;
        case 'lignes.inserer':
        case 'colonnes.inserer': {
          if (!feuille || !sheet) break;
          const axe = op.op.startsWith('lignes') ? 'lignes' : 'colonnes';
          const liste = feuille[axe];
          if (op.position < liste.length) inserer(sheet, axe, op.position, op.ids.length);
          liste.splice(Math.min(op.position, liste.length), 0, ...op.ids);
          touchees.add(feuille);
          break;
        }
        case 'lignes.supprimer':
        case 'colonnes.supprimer': {
          if (!feuille || !sheet) break;
          const axe = op.op.startsWith('lignes') ? 'lignes' : 'colonnes';
          const positions = op.ids
            .map((id: string) => feuille[axe].indexOf(id))
            .filter((p: number) => p >= 0)
            .sort((a: number, b: number) => b - a);
          for (const p of positions) {
            supprimer(sheet, axe, p);
            feuille[axe].splice(p, 1);
          }
          touchees.add(feuille);
          break;
        }
        case 'ligne.modifier':
        case 'colonne.modifier': {
          const axe = op.op === 'ligne.modifier' ? 'lignes' : 'colonnes';
          const id = op.op === 'ligne.modifier' ? op.ligne : op.colonne;
          const cible = ombre.feuilles.find((f) => f[axe].includes(id));
          if (!cible) break;
          const taille = axe === 'lignes' ? op.hauteur : op.largeur;
          if (taille === undefined && op.masquee === undefined) break;
          dimension(builder.GetSheet(cible.nom), axe, cible[axe].indexOf(id), taille ?? null, op.masquee);
          touchees.add(cible);
          break;
        }
        case 'cellules.ecrire':
          if (!feuille || !sheet) break;
          for (const cellule of op.cellules as CelluleDb[]) {
            const r = feuille.lignes.indexOf(cellule.l);
            const c = feuille.colonnes.indexOf(cellule.c);
            if (r >= 0 && c >= 0) ecrireCellule(builder, sheet, r, c, lue(cellule), separateur, win);
          }
          touchees.add(feuille);
          break;
        default:
          break;
      }
    }
    actif?.SetActive?.();
  });
  recalculer(win);
  for (const feuille of touchees) {
    const ws = wsDe(win, feuille.wsId);
    if (ws) ombre.absorber(feuille, lireFeuille(ws));
  }
}

/** Aligne le fichier ouvert (fichier de l'acheteur ou classeur vide) sur le classeur enregistré. */
export async function aligner(win: any, ombre: Ombre, instantane: Instantane): Promise<void> {
  ombre.feuilles = [];
  const actif = win.AscBuilder.Cell.Api.GetActiveSheet?.();
  const separateur = separateurDecimal(win);
  const nomsDb = new Set(instantane.feuilles.map((f) => f.nom));
  await executer(win, (builder) => {
    for (const ws of feuilles(win)) {
      if (!nomsDb.has(ws.getName()) && feuilles(win).length > 1) builder.GetSheet(ws.getName()).Delete();
    }
    const neuves = new Set<string>();
    for (const db of instantane.feuilles) {
      if (feuilles(win).some((item) => item.getName() === db.nom)) continue;
      builder.AddSheet(db.nom);
      neuves.add(db.nom);
    }
    for (const db of instantane.feuilles) {
      const ws = feuilles(win).find((item) => item.getName() === db.nom);
      const neuve = neuves.has(db.nom);
      const sheet = builder.GetSheet(db.nom);
      if (!neuve) {
        restructurer(sheet, 'lignes', db.lignes, ws.getRowsCount());
        restructurer(sheet, 'colonnes', db.colonnes, ws.getColsCount());
      }
      const actuelle = lireFeuille(ws);
      const voulues = new Map<string, CelluleLue>();
      const ligne = new Map(db.lignes.map((l) => [l.id, l.p]));
      const colonne = new Map(db.colonnes.map((c) => [c.id, c.p]));
      for (const cellule of db.cellules) {
        const r = ligne.get(cellule.l);
        const c = colonne.get(cellule.c);
        const contenu = lue(cellule);
        if (r !== undefined && c !== undefined && contenu) voulues.set(cle(r, c), contenu);
      }
      for (const [position, contenu] of voulues) {
        if (!celluleEgale(actuelle.cellules.get(position), contenu)) {
          const [r, c] = position.split(':').map(Number);
          ecrireCellule(builder, sheet, r, c, contenu, separateur, win);
        }
      }
      for (const position of actuelle.cellules.keys()) {
        if (voulues.has(position)) continue;
        const [r, c] = position.split(':').map(Number);
        ecrireCellule(builder, sheet, r, c, null);
      }
      for (const l of db.lignes) if (l.h || l.m) dimension(sheet, 'lignes', l.p, l.h, l.m || undefined);
      for (const c of db.colonnes) if (c.w || c.m) dimension(sheet, 'colonnes', c.p, c.w, c.m || undefined);
      if (db.masquee) sheet.SetVisible(false);
      ombre.feuilles.push({
        id: db.id,
        wsId: String(ws.getId()),
        nom: db.nom,
        masquee: db.masquee,
        lignes: db.lignes.map((l) => l.id),
        colonnes: db.colonnes.map((c) => c.id),
        cellules: new Map(),
        hauteurs: new Map(),
        largeurs: new Map(),
        lignesMasquees: new Set(),
        colonnesMasquees: new Set(),
      });
    }
    instantane.feuilles.forEach((db, index) => {
      const sheet = builder.GetSheet(db.nom);
      const avant = index > 0 ? builder.GetSheet(instantane.feuilles[index - 1].nom) : null;
      if (avant && sheet.GetIndex() !== avant.GetIndex() + 1) sheet.Move(null, avant);
    });
    actif?.SetActive?.();
  });
  recalculer(win);
  for (const feuille of ombre.feuilles) {
    const ws = wsDe(win, feuille.wsId);
    if (ws) ombre.absorber(feuille, lireFeuille(ws));
  }
}

/**
 * Lignes (ou colonnes) du fichier d'origine retirées du classeur supprimées, lignes ajoutées dans le
 * classeur insérées : ensuite la ligne i de l'éditeur est la ligne i enregistrée.
 */
function restructurer(
  sheet: any,
  axe: 'lignes' | 'colonnes',
  db: { p: number; ps: number | null }[],
  nombre: number,
): void {
  const gardees = new Set(db.filter((item) => item.ps !== null).map((item) => item.ps as number));
  for (let p = nombre - 1; p >= 0; p--) if (!gardees.has(p)) supprimer(sheet, axe, p);
  let presentes = [...gardees].filter((p) => p < nombre).length;
  for (const item of [...db].sort((a, b) => a.p - b.p)) {
    if (item.ps !== null || item.p >= presentes) continue;
    inserer(sheet, axe, item.p, 1);
    presentes += 1;
  }
}
