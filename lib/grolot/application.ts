// Application dans l'éditeur des opérations venues de Grolot (synchronisation, refus, journal d'un autre
// poste) et alignement d'un fichier fraîchement ouvert sur le classeur enregistré.

import { EcriturePerdue, perte } from './controle-ecriture';
import { poserFusions, poserNiveau, poserVolets, type Volets } from './disposition';
import {
  cle,
  ecrireCellule,
  executerPourGrolot,
  feuilles,
  lireFeuille,
  separateurDecimal,
  type CelluleEcrite,
  type CelluleLue,
} from './editeur';
import { decritMiseEnForme, styleEgal, styleVoulu } from './mise-en-forme';
import {
  celluleEgale,
  feuilleVide,
  type CelluleDb,
  type FeuilleOmbre,
  type FusionDb,
  type Ombre,
  type Operation,
  type Role,
  type ValidationDb,
} from './ombre';
import { type Deplacement, suivreLaSelection } from './selection';
import { poserValidations } from './validations';

type Lien = { type: string; id: string } | null;

export type InstantaneFeuille = {
  id: string;
  nom: string;
  position: number;
  masquee: boolean;
  role?: Role;
  fusions?: FusionDb[];
  volets?: Volets;
  validations?: ValidationDb[];
  lignes: { id: string; p: number; ps: number | null; h: number | null; m: boolean; o?: number; lien?: Lien }[];
  colonnes: { id: string; p: number; ps: number | null; w: number | null; m: boolean; o?: number }[];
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

/** Cellule d'une opération de Grolot : une clé absente laisse en place, `{}` ou `''` retire. */
export function aEcrire(cellule: CelluleDb): CelluleEcrite {
  const resultat: CelluleEcrite = { t: (cellule.t as CelluleLue['t']) || 's', v: cellule.v || '' };
  if (cellule.f) resultat.f = cellule.f;
  if (cellule.s !== undefined && cellule.s !== null) resultat.s = cellule.s;
  if (cellule.n !== undefined && cellule.n !== null) resultat.n = cellule.n;
  if (cellule.h !== undefined && cellule.h !== null) resultat.h = cellule.h;
  return resultat;
}

/** Cellule enregistrée, telle qu'elle doit apparaître ; null si elle n'a rien à montrer. */
function enregistree(cellule: CelluleDb): CelluleLue | null {
  const s = cellule.s && Object.keys(cellule.s).length ? cellule.s : undefined;
  if (!cellule.v && !cellule.f && !s && !cellule.n && !cellule.h) return null;
  const resultat: CelluleLue = { t: (cellule.t as CelluleLue['t']) || 's', v: cellule.v || '' };
  if (cellule.f) resultat.f = cellule.f;
  if (s) resultat.s = s;
  if (cellule.n) resultat.n = cellule.n;
  if (cellule.h) resultat.h = cellule.h;
  return resultat;
}

/**
 * Ce qu'une cellule d'un fichier ouvert doit montrer : la cellule enregistrée ; tant que la feuille enregistrée
 * ne décrit pas la mise en forme fine (``decrite`` faux), les bordures, polices, notes et liens du fichier restent.
 */
export function cibleAlignement(
  actuelle: CelluleLue | undefined,
  voulue: CelluleLue | undefined,
  decrite: boolean,
): CelluleLue | undefined {
  const s = styleVoulu(actuelle?.s, voulue?.s, decrite);
  const n = voulue?.n ?? (decrite ? undefined : actuelle?.n);
  const h = voulue?.h ?? (decrite ? undefined : actuelle?.h);
  if (!voulue && !s && !n && !h) return undefined;
  const cible: CelluleLue = { t: voulue?.t ?? 's', v: voulue?.v ?? '' };
  if (voulue?.f) cible.f = voulue.f;
  if (s) cible.s = s;
  if (n) cible.n = n;
  if (h) cible.h = h;
  return cible;
}

/** Écriture qui amène ``actuelle`` à ``cible`` : la mise en forme, la note et le lien seulement s'ils changent. */
export function ecritureVers(actuelle: CelluleLue | undefined, cible: CelluleLue | undefined): CelluleEcrite {
  const ecriture: CelluleEcrite = { t: cible?.t ?? 's', v: cible?.v ?? '' };
  if (cible?.f) ecriture.f = cible.f;
  if (!styleEgal(actuelle?.s, cible?.s)) ecriture.s = cible?.s ?? {};
  if ((actuelle?.n ?? '') !== (cible?.n ?? '')) ecriture.n = cible?.n ?? '';
  if ((actuelle?.h ?? '') !== (cible?.h ?? '')) ecriture.h = cible?.h ?? '';
  return ecriture;
}

/** La feuille enregistrée décrit-elle sa mise en forme fine et sa disposition ? */
export function feuilleDecrite(db: InstantaneFeuille): boolean {
  return (
    decritMiseEnForme(db.cellules) ||
    Boolean(db.fusions?.length) ||
    Boolean(db.volets && (db.volets.l || db.volets.c)) ||
    Boolean(db.validations?.length) ||
    db.lignes.some((l) => l.o) ||
    db.colonnes.some((c) => c.o)
  );
}

/**
 * Feuille de départ d'un fichier vide, enregistrée dans Grolot par une ancienne réouverture : libre, sans rien dedans,
 * au nom de cette feuille (`nom`) et citée par aucune formule ni aucun lien. Une feuille affichée reste toujours dans le classeur.
 */
export function feuilleDeDepartEnregistree(
  instantane: Pick<Instantane, 'feuilles'>,
  nom: string,
): InstantaneFeuille | undefined {
  const depart = instantane.feuilles.find((f) => f.nom === nom);
  if (!depart || (depart.role ?? 'libre') !== 'libre') return undefined;
  if (depart.lignes.length || depart.colonnes.length || depart.cellules.length) return undefined;
  const autres = instantane.feuilles.filter((f) => f !== depart);
  if (!autres.some((f) => !f.masquee)) return undefined;
  const cherche = nom.toLowerCase();
  const citee = autres.some((f) => f.cellules.some((c) => `${c.f ?? ''} ${c.h ?? ''}`.toLowerCase().includes(cherche)));
  return citee ? undefined : depart;
}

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

/**
 * Formules recalculées sur tout le classeur : les écritures par l'API de construction ne réévaluent pas les
 * formules qui dépendent des cellules écrites (une quantité restait à 0 sous un VPP renseigné).
 */
function recalculer(win: any): void {
  win.Asc.editor.asc_calculate(win.Asc.c_oAscCalculateType.All);
}

/** Lignes liées à un article, d'après le lien d'une ligne (`ligne.modifier` de Grolot). */
function suivreLien(feuille: FeuilleOmbre, ligne: string, op: Record<string, any>): void {
  const lie = 'lien' in op ? Boolean(op.lien) : 'lien_type' in op ? Boolean(op.lien_type) : undefined;
  if (lie === undefined) return;
  if (lie) feuille.liees.add(ligne);
  else feuille.liees.delete(ligne);
}

/** Nom le plus long d'une feuille. */
const NOM_MAX = 31;

/**
 * Laisse `nom` à la feuille `id` venue de Grolot, où chaque nom est unique : une feuille nommée pareil ici n'a donc pas
 * encore ce nom chez Grolot. Elle prend le premier numéro libre, comme Grolot le fera en l'enregistrant.
 */
function libererNom(builder: any, ombre: Ombre, nom: string, id: string): void {
  const nommee = (cherche: string) => ombre.feuilles.find((f) => f.nom.toLowerCase() === cherche.toLowerCase());
  const autre = nommee(nom);
  if (!autre || autre.id === id) return;
  for (let numero = 2; ; numero += 1) {
    const suffixe = ` (${numero})`;
    const libre = nom.slice(0, NOM_MAX - suffixe.length) + suffixe;
    if (nommee(libre)) continue;
    builder.GetSheet(autre.nom).SetName(libre);
    autre.nom = libre;
    return;
  }
}

/** Applique des opérations de Grolot ; la copie fantôme suit sans rien émettre. */
export async function appliquer(win: any, ombre: Ombre, operations: Operation[]): Promise<void> {
  const touchees = new Set<FeuilleOmbre>();
  const deplacements: Deplacement[] = [];
  const actif = win.AscBuilder.Cell.Api.GetActiveSheet?.();
  const separateur = separateurDecimal(win);
  // `absorber` remplace le contenu connu d'une feuille : celui-ci reste celui d'avant l'écriture.
  const avant = new Map(ombre.feuilles.map((feuille) => [feuille, feuille.cellules]));
  const demandees = new Map<FeuilleOmbre, Map<string, CelluleLue>>();
  const supprimees: string[] = [];
  await executerPourGrolot(win, (builder) => {
    for (const op of operations) {
      if (op.op === 'feuille.creer') {
        if (ombre.parId(op.id)) continue;
        const nom = String(op.nom);
        libererNom(builder, ombre, nom, op.id);
        builder.AddSheet(nom);
        const ws = feuilles(win).find((item) => item.getName() === nom);
        const feuille = feuilleVide(op.id, String(ws.getId()), nom, (op.role as Role) || 'libre');
        ombre.feuilles.push(feuille);
        touchees.add(feuille);
        continue;
      }
      const feuille = op.feuille ? ombre.parId(op.feuille) : undefined;
      const sheet = feuille ? builder.GetSheet(feuille.nom) : null;
      switch (op.op) {
        case 'feuille.modifier': {
          if (!feuille || !sheet) break;
          if (op.nom) {
            libererNom(builder, ombre, op.nom, feuille.id);
            sheet.SetName(op.nom);
            feuille.nom = op.nom;
          }
          if (op.masquee !== undefined) sheet.SetVisible(!op.masquee);
          const ws = wsDe(win, feuille.wsId);
          if (ws && Array.isArray(op.fusions)) poserFusions(ws, ombre.plages(feuille, op.fusions));
          if (ws && op.volets && typeof op.volets === 'object') poserVolets(win, ws, op.volets);
          if (ws && Array.isArray(op.validations))
            poserValidations(win, ws, ombre.plagesValidations(feuille, op.validations));
          touchees.add(feuille);
          break;
        }
        case 'feuille.supprimer':
          if (!feuille || !sheet) break;
          sheet.Delete();
          supprimees.push(feuille.wsId);
          touchees.delete(feuille);
          ombre.feuilles.splice(ombre.feuilles.indexOf(feuille), 1);
          break;
        case 'lignes.inserer':
        case 'colonnes.inserer': {
          if (!feuille || !sheet) break;
          const axe = op.op.startsWith('lignes') ? 'lignes' : 'colonnes';
          const liste = feuille[axe];
          // Une demande renouvelée ne réinsère pas ce qui est déjà là.
          const ids = op.ids.filter((id: string) => !liste.includes(id));
          if (!ids.length) break;
          if (op.position < liste.length) {
            inserer(sheet, axe, op.position, ids.length);
            deplacements.push({ wsId: feuille.wsId, axe, position: op.position, nombre: ids.length });
          }
          liste.splice(Math.min(op.position, liste.length), 0, ...ids);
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
            deplacements.push({ wsId: feuille.wsId, axe, position: p, nombre: -1 });
            feuille[axe].splice(p, 1);
          }
          for (const id of op.ids) feuille.liees.delete(id);
          touchees.add(feuille);
          break;
        }
        case 'ligne.modifier':
        case 'colonne.modifier': {
          const axe = op.op === 'ligne.modifier' ? 'lignes' : 'colonnes';
          const id = op.op === 'ligne.modifier' ? op.ligne : op.colonne;
          const cible = ombre.feuilles.find((f) => f[axe].includes(id));
          if (!cible) break;
          if (axe === 'lignes') suivreLien(cible, id, op);
          const position = cible[axe].indexOf(id);
          const taille = axe === 'lignes' ? op.hauteur : op.largeur;
          if (taille !== undefined || op.masquee !== undefined)
            dimension(builder.GetSheet(cible.nom), axe, position, taille ?? null, op.masquee);
          const ws = wsDe(win, cible.wsId);
          if (ws && op.o !== undefined) poserNiveau(ws, axe, position, Number(op.o) || 0);
          touchees.add(cible);
          break;
        }
        case 'cellules.ecrire':
          if (!feuille || !sheet) break;
          for (const cellule of op.cellules as CelluleDb[]) {
            const r = feuille.lignes.indexOf(cellule.l);
            const c = feuille.colonnes.indexOf(cellule.c);
            if (r < 0 || c < 0) continue;
            const ecrite = aEcrire(cellule);
            ecrireCellule(builder, sheet, r, c, ecrite, separateur, win);
            if (!demandees.has(feuille)) demandees.set(feuille, new Map());
            demandees.get(feuille)!.set(`${cellule.l}|${cellule.c}`, ecrite);
          }
          touchees.add(feuille);
          break;
        default:
          break;
      }
    }
    actif?.SetActive?.();
  });
  suivreLaSelection(win, deplacements);
  recalculer(win);
  for (const feuille of touchees) {
    const ws = wsDe(win, feuille.wsId);
    if (ws) ombre.absorber(feuille, lireFeuille(ws, win));
  }
  if (supprimees.some((wsId) => wsDe(win, wsId))) throw new EcriturePerdue('ordre');
  for (const feuille of touchees) {
    const [lignes, colonnes] = [new Set(feuille.lignes), new Set(feuille.colonnes)];
    const perdue = perte(
      avant.get(feuille) ?? new Map(),
      feuille.cellules,
      demandees.get(feuille) ?? new Map(),
      deplacements.some(({ wsId }) => wsId === feuille.wsId),
      (cle) => {
        const [ligne, colonne] = cle.split('|');
        return lignes.has(ligne) && colonnes.has(colonne);
      },
    );
    if (perdue) throw new EcriturePerdue(perdue);
  }
}

/**
 * Aligne le fichier ouvert (fichier de l'acheteur ou classeur vide) sur le classeur enregistré. Rend les
 * feuilles du fichier dont Grolot ne connaît pas encore la mise en forme fine : leur copie garde la mise en forme
 * enregistrée, si bien que le prochain envoi lui transmet celle du fichier. `depart` : feuille de départ d'un fichier
 * vide que Grolot a enregistrée, retirée ici.
 */
export async function aligner(
  win: any,
  ombre: Ombre,
  instantane: Instantane,
): Promise<{ aCompleter: string[]; depart: string | null }> {
  ombre.feuilles = [];
  const actif = win.AscBuilder.Cell.Api.GetActiveSheet?.();
  const nomActif = actif?.GetName?.();
  const separateur = separateurDecimal(win);
  const nomsDb = new Set(instantane.feuilles.map((f) => f.nom));
  const ouvertes = feuilles(win);
  const vide = ouvertes.length === 1 && lireFeuille(ouvertes[0], win).cellules.size === 0;
  const depart = vide ? feuilleDeDepartEnregistree(instantane, ouvertes[0].getName()) : undefined;
  let retiree: string | null = null;
  const aCompleter = new Map<string, InstantaneFeuille>();
  await executerPourGrolot(win, (builder) => {
    for (const ws of feuilles(win)) {
      if (!nomsDb.has(ws.getName()) && feuilles(win).length > 1) builder.GetSheet(ws.getName()).Delete();
    }
    const neuves = new Set<string>();
    for (const db of instantane.feuilles) {
      if (feuilles(win).some((item) => item.getName() === db.nom)) continue;
      builder.AddSheet(db.nom);
      neuves.add(db.nom);
    }
    // Un fichier garde toujours une feuille : la dernière à retirer ne part qu'une fois les feuilles enregistrées posées.
    for (const ws of feuilles(win)) {
      if (!nomsDb.has(ws.getName()) && feuilles(win).length > 1) builder.GetSheet(ws.getName()).Delete();
    }
    for (const db of instantane.feuilles) {
      const ws = feuilles(win).find((item) => item.getName() === db.nom);
      const neuve = neuves.has(db.nom);
      const sheet = builder.GetSheet(db.nom);
      if (!neuve) {
        restructurer(sheet, 'lignes', db.lignes, ws.getRowsCount());
        restructurer(sheet, 'colonnes', db.colonnes, ws.getColsCount());
      }
      // Une feuille reconstruite n'a que ce que Grolot décrit ; un fichier garde ce que Grolot ne décrit pas encore.
      const decrite = neuve || feuilleDecrite(db);
      const actuelle = lireFeuille(ws, win);
      const voulues = new Map<string, CelluleLue>();
      const ligne = new Map(db.lignes.map((l) => [l.id, l.p]));
      const colonne = new Map(db.colonnes.map((c) => [c.id, c.p]));
      for (const cellule of db.cellules) {
        const r = ligne.get(cellule.l);
        const c = colonne.get(cellule.c);
        const contenu = enregistree(cellule);
        if (r !== undefined && c !== undefined && contenu) voulues.set(cle(r, c), contenu);
      }
      for (const position of new Set([...voulues.keys(), ...actuelle.cellules.keys()])) {
        const presente = actuelle.cellules.get(position);
        const cible = cibleAlignement(presente, voulues.get(position), decrite);
        if (celluleEgale(presente, cible)) continue;
        const [r, c] = position.split(':').map(Number);
        ecrireCellule(builder, sheet, r, c, ecritureVers(presente, cible), separateur, win);
      }
      for (const l of db.lignes) if (l.h || l.m) dimension(sheet, 'lignes', l.p, l.h, l.m || undefined);
      for (const c of db.colonnes) if (c.w || c.m) dimension(sheet, 'colonnes', c.p, c.w, c.m || undefined);
      if (db.masquee) sheet.SetVisible(false);
      const feuille = feuilleVide(db.id, String(ws.getId()), db.nom, db.role || 'libre');
      feuille.masquee = db.masquee;
      feuille.lignes = db.lignes.map((l) => l.id);
      feuille.colonnes = db.colonnes.map((c) => c.id);
      for (const l of db.lignes) if (l.lien) feuille.liees.add(l.id);
      if (decrite) {
        poserFusions(ws, ombre.plages(feuille, db.fusions ?? []));
        poserVolets(win, ws, db.volets ?? {});
        poserValidations(win, ws, ombre.plagesValidations(feuille, db.validations ?? []));
        for (const l of db.lignes) poserNiveau(ws, 'lignes', l.p, l.o || 0);
        for (const c of db.colonnes) poserNiveau(ws, 'colonnes', c.p, c.o || 0);
      } else aCompleter.set(feuille.wsId, db);
      ombre.feuilles.push(feuille);
    }
    instantane.feuilles.forEach((db, index) => {
      const sheet = builder.GetSheet(db.nom);
      const avant = index > 0 ? builder.GetSheet(instantane.feuilles[index - 1].nom) : null;
      if (avant && sheet.GetIndex() !== avant.GetIndex() + 1) sheet.Move(null, avant);
    });
    if (depart) {
      retiree = ombre.parId(depart.id)!.wsId;
      builder.GetSheet(depart.nom).Delete();
    }
    if (feuilles(win).some((ws) => ws.getName() === nomActif)) actif?.SetActive?.();
  });
  recalculer(win);
  for (const feuille of ombre.feuilles) {
    const ws = wsDe(win, feuille.wsId);
    if (!ws) continue;
    ombre.absorber(feuille, lireFeuille(ws, win));
    const db = aCompleter.get(feuille.wsId);
    if (db) ombre.reprendreMiseEnForme(feuille, db);
  }
  return { aCompleter: [...aCompleter.keys()], depart: retiree };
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
