// Alignement d'un fichier fraîchement ouvert (fichier de l'acheteur ou classeur vide) sur le classeur enregistré.

import { intervalles } from './contexte';
import { absorberFeuilles, ecrireFeuilles, EcriturePerdue } from './controle-ecriture';
import {
  largeurColonne,
  poserFusions,
  poserNiveau,
  poserTaille,
  poserVolets,
  rendreLesTailles,
  type Axe,
  type Volets,
} from './disposition';
import {
  cle,
  ecarterCasesVides,
  ecrireCellules,
  feuilles,
  lireFeuille,
  type CelluleEcrite,
  type CelluleLue,
  type Ecriture,
} from './editeur';
import { memeFormule, recalculer } from './formules';
import { poserMatricielles } from './matrices';
import { decritMiseEnForme, styleEgal, styleVoulu } from './mise-en-forme';
import { inserer, sansHistorique, supprimer } from './mouvements';
import { celluleEgale, depuisDb, feuilleVide, ident, type CelluleDb, type FusionDb, type ValidationDb } from './ombre';
import type { FeuilleOmbre, Ombre, Role } from './ombre';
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

/** Cellule enregistrée, telle qu'elle doit apparaître ; null si elle n'a rien à montrer. */
function enregistree(db: CelluleDb): CelluleLue | null {
  const { s, n, h, ...contenu } = depuisDb(db);
  const cellule: CelluleLue = contenu;
  if (s && Object.keys(s).length) cellule.s = s;
  if (n) cellule.n = n;
  if (h) cellule.h = h;
  return cellule.v || cellule.f || cellule.s || cellule.n || cellule.h ? cellule : null;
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
  if (voulue?.f) {
    cible.f = voulue.f;
    // Un classeur enregistré avant que Grolot ne garde l'étendue des formules matricielles laisse celle du fichier.
    const etendue = voulue.m ?? (actuelle?.f && memeFormule(actuelle.f, voulue.f) ? actuelle.m : undefined);
    if (etendue) cible.m = etendue;
  }
  if (s) cible.s = s;
  if (n) cible.n = n;
  if (h) cible.h = h;
  return cible;
}

/** Écriture qui amène ``actuelle`` à ``cible`` : la mise en forme, la note et le lien seulement s'ils changent. */
export function ecritureVers(actuelle: CelluleLue | undefined, cible: CelluleLue | undefined): CelluleEcrite {
  const ecriture: CelluleEcrite = { t: cible?.t ?? 's', v: cible?.v ?? '' };
  if (cible?.f) ecriture.f = cible.f;
  if (cible?.m) ecriture.m = cible.m;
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

/** Feuilles du fichier que Grolot n'a pas retirées, feuilles enregistrées créées ; rend le nom de celles-ci. */
function alignerListe(win: any, builder: any, enregistrees: InstantaneFeuille[]): Set<string> {
  const noms = new Set(enregistrees.map((f) => f.nom));
  // Un fichier garde toujours une feuille : la dernière à retirer ne part qu'une fois les feuilles enregistrées posées.
  const retirer = () => {
    for (const ws of feuilles(win))
      if (!noms.has(ws.getName()) && feuilles(win).length > 1) builder.GetSheet(ws.getName()).Delete();
  };
  retirer();
  const neuves = new Set<string>();
  for (const { nom } of enregistrees) {
    if (feuilles(win).some((ws) => ws.getName() === nom)) continue;
    builder.AddSheet(nom);
    neuves.add(nom);
  }
  retirer();
  return neuves;
}

/** Feuille de la copie, ses lignes et colonnes telles qu'enregistrées. */
function copie(db: InstantaneFeuille, ws: any): FeuilleOmbre {
  const feuille = feuilleVide(db.id, String(ws.getId()), db.nom, db.role || 'libre');
  feuille.masquee = db.masquee;
  feuille.lignes = db.lignes.map((l) => l.id);
  feuille.colonnes = db.colonnes.map((c) => c.id);
  for (const l of db.lignes) if (l.lien) feuille.liees.add(l.id);
  return feuille;
}

/** Cases de la feuille amenées à ce que Grolot a enregistré ; rend les formules matricielles, à poser ensuite. */
function alignerCellules(win: any, ws: any, sheet: any, db: InstantaneFeuille, decrite: boolean): Ecriture[] {
  const actuelles = lireFeuille(ws, win).cellules;
  const voulues = new Map<string, CelluleLue>();
  const lignes = new Map(db.lignes.map((l) => [l.id, l.p]));
  const colonnes = new Map(db.colonnes.map((c) => [c.id, c.p]));
  for (const cellule of db.cellules) {
    const [ligne, colonne, contenu] = [lignes.get(cellule.l), colonnes.get(cellule.c), enregistree(cellule)];
    if (ligne !== undefined && colonne !== undefined && contenu) voulues.set(cle(ligne, colonne), contenu);
  }
  const ecritures: Ecriture[] = [];
  for (const position of new Set([...voulues.keys(), ...actuelles.keys()])) {
    const presente = actuelles.get(position);
    const cible = cibleAlignement(presente, voulues.get(position), decrite);
    if (celluleEgale(presente, cible)) continue;
    const [ligne, colonne] = position.split(':').map(Number);
    ecritures.push({ ligne, colonne, cellule: ecritureVers(presente, cible) });
  }
  return ecrireCellules(win, ws, sheet, ecritures);
}

/** Tailles et masquages, puis fusions, volets, listes et niveaux si Grolot les décrit. */
function alignerDisposition(win: any, ombre: Ombre, ws: any, sheet: any, { db, feuille, decrite }: Liee): void {
  for (const { p, h, m } of db.lignes)
    poserTaille(win, sheet, 'lignes', p, h || undefined, m === ws.getRowHidden(p) ? undefined : m);
  // Une largeur enregistrée avant la 1.0.27 est celle du fichier, marges comprises.
  const dejaLa = (p: number, w: number) =>
    [largeurColonne(ws, p), ws.getColWidth(p)].some((l) => Math.abs(l - w) < 0.01);
  for (const { p, w, m } of db.colonnes)
    poserTaille(
      win,
      sheet,
      'colonnes',
      p,
      !w || dejaLa(p, w) ? undefined : w,
      m === ws.getColHidden(p) ? undefined : m,
    );
  if (db.masquee) sheet.SetVisible(false);
  if (!decrite) return;
  poserFusions(ws, ombre.plages(feuille, db.fusions ?? []));
  poserVolets(win, ws, db.volets ?? {});
  poserValidations(win, ws, ombre.plagesValidations(feuille, db.validations ?? []));
  for (const l of db.lignes) poserNiveau(ws, 'lignes', l.p, l.o || 0);
  for (const c of db.colonnes) poserNiveau(ws, 'colonnes', c.p, c.o || 0);
}

/**
 * Feuille enregistrée et sa copie. `decrite` : seulement ce que Grolot décrit, comme pour une feuille reconstruite ;
 * sinon le fichier garde ce que Grolot ne décrit pas encore.
 */
type Liee = { db: InstantaneFeuille; feuille: FeuilleOmbre; decrite: boolean };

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
  ecarterCasesVides(win);
  const actif = win.AscBuilder.Cell.Api.GetActiveSheet?.();
  const nomActif = actif?.GetName?.();
  const ouvertes = feuilles(win);
  const vide = ouvertes.length === 1 && lireFeuille(ouvertes[0], win).cellules.size === 0;
  const depart = vide ? feuilleDeDepartEnregistree(instantane, ouvertes[0].getName()) : undefined;
  ombre.sansFichier = vide && instantane.feuilles.some(({ lignes }) => lignes.some(({ ps }) => ps !== null));
  let retiree: string | null = null;
  let liees: Liee[] = [];
  const touchees = new Set<FeuilleOmbre>();
  const ecrites = await ecrireFeuilles(win, touchees, (builder) => {
    const neuves = alignerListe(win, builder, instantane.feuilles);
    const wsDe = (nom: string) => feuilles(win).find((item) => item.getName() === nom);
    // Toutes les feuilles prennent leurs lignes et colonnes avant toute écriture : une formule d'une autre feuille suit
    // les lignes déplacées, écrite avant elles, elle se décalerait une seconde fois.
    liees = instantane.feuilles.map((db) => {
      const [ws, neuve] = [wsDe(db.nom), neuves.has(db.nom)];
      if (!neuve) {
        restructurer(win, ws, 'lignes', db.lignes, ws.getRowsCount());
        restructurer(win, ws, 'colonnes', db.colonnes, ws.getColsCount());
      }
      return { db, feuille: copie(db, ws), decrite: neuve || feuilleDecrite(db) };
    });
    ombre.feuilles.push(...liees.map(({ feuille }) => feuille));
    const aPoser = liees.flatMap(({ db, decrite }) => {
      const ws = wsDe(db.nom);
      return alignerCellules(win, ws, builder.GetSheet(db.nom), db, decrite).map((ecriture) => ({ ws, ...ecriture }));
    });
    poserMatricielles(win, aPoser);
    // Une liste de validation lit parfois ses choix dans d'autres cases : à jour, elle se reconnaît et reste en place.
    recalculer(win);
    for (const liee of liees) alignerDisposition(win, ombre, wsDe(liee.db.nom), builder.GetSheet(liee.db.nom), liee);
    instantane.feuilles.forEach((db, index) => {
      const sheet = builder.GetSheet(db.nom);
      const avant = index > 0 ? builder.GetSheet(instantane.feuilles[index - 1].nom) : null;
      if (avant && sheet.GetIndex() !== avant.GetIndex() + 1) sheet.Move(null, avant);
    });
    if (depart) {
      retiree = ombre.parId(depart.id)!.wsId;
      builder.GetSheet(depart.nom).Delete();
    }
    for (const { db, feuille } of liees) if (db !== depart) touchees.add(feuille);
    if (feuilles(win).some((ws) => ws.getName() === nomActif)) actif?.SetActive?.();
  });
  win.Asc.editor.wb.drawWS();
  const contenus = new Map(
    instantane.feuilles.flatMap(({ cellules }) => cellules.map((c) => [ident(c.l, c.c), depuisDb(c)] as const)),
  );
  if (!absorberFeuilles(win, ombre, touchees, ecrites, { contenus })) throw new EcriturePerdue();
  const aCompleter = liees.filter(({ decrite }) => !decrite);
  for (const { db, feuille } of aCompleter) if (touchees.has(feuille)) ombre.reprendreMiseEnForme(feuille, db);
  // L'ouverture n'est pas un geste de l'utilisateur : l'annuler rendrait à Grolot le fichier d'origine, prix compris.
  win.AscCommon.History.Clear();
  return { aCompleter: aCompleter.map(({ feuille }) => feuille.wsId), depart: retiree };
}

/**
 * Lignes (ou colonnes) du fichier d'origine retirées du classeur supprimées, lignes ajoutées dans le
 * classeur insérées : ensuite la ligne i de l'éditeur est la ligne i enregistrée.
 */
function restructurer(win: any, ws: any, axe: Axe, db: { p: number; ps: number | null }[], nombre: number): void {
  const gardees = new Set(db.filter((item) => item.ps !== null).map((item) => item.ps as number));
  const retirees = Array.from({ length: nombre }, (_, p) => p).filter((p) => !gardees.has(p));
  // Par blocs et sans historique : un fichier peut descendre à la dernière ligne possible, ou mettre en forme des millions
  // de cases vides ; retirées une à une, ou gardées pour l'annulation, elles figeaient l'éditeur.
  sansHistorique(win, () => {
    for (const { debut, fin } of intervalles(retirees).reverse()) supprimer(win, ws, axe, debut, fin - debut + 1);
  });
  let presentes = nombre - retirees.length;
  for (const { debut, fin } of intervalles(db.filter((item) => item.ps === null).map((item) => item.p))) {
    if (debut >= presentes) continue;
    const ajoutees = fin - debut + 1;
    const inserees = inserer(win, ws, axe, debut, ajoutees);
    if (inserees) rendreLesTailles(win, ws, axe, inserees);
    presentes += ajoutees;
  }
}
