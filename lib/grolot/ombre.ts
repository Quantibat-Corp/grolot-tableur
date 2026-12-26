// Copie fantôme du classeur tel qu'enregistré par Grolot : identifiants des feuilles, lignes et colonnes, et
// dernier contenu connu de chaque cellule. Les écarts entre l'éditeur et cette copie deviennent les opérations
// envoyées à Grolot.

import { memesVolets, type Plage, type Volets } from './disposition';
import { type CelluleLue, type FeuilleLue, type Style, type TypeCellule } from './editeur';
import { memeFormule } from './formules';
import { styleEgal } from './mise-en-forme';
import { canoniques, type ValidationLue } from './validations';

export type Operation = Record<string, any> & { op: string };

/** Mise en forme au format de Grolot : `mat`, l'étendue d'une formule matricielle, est gardée avec elle. */
type StyleDb = Style & { mat?: string };

/** Cellule au format de Grolot : `s`, `n` et `h` absents laissent en place, `{}` ou `''` retirent. */
export type CelluleDb = {
  l: string;
  c: string;
  t: string;
  v: string;
  f?: string;
  s?: StyleDb | null;
  n?: string | null;
  h?: string | null;
};

/** Rôle d'une feuille dans le classeur : cadre de l'acheteur, feuilles tenues par Grolot, feuilles ajoutées. */
export type Role = 'acheteur' | 'metre' | 'chiffrage' | 'libre';

/** Fusion désignée par les identifiants de ses lignes et colonnes de bord. */
export type FusionDb = { l1: string; c1: string; l2: string; c2: string };

/** Liste de validation désignée comme une fusion, avec ses valeurs dans l'ordre. */
export type ValidationDb = FusionDb & { valeurs: string[] };

export type FeuilleOmbre = {
  id: string;
  wsId: string;
  nom: string;
  masquee: boolean;
  role: Role;
  lignes: string[];
  colonnes: string[];
  cellules: Map<string, CelluleLue>; // clé `${ligneId}|${colonneId}`
  hauteurs: Map<string, number>;
  largeurs: Map<string, number>;
  lignesMasquees: Set<string>;
  colonnesMasquees: Set<string>;
  niveauxLignes: Map<string, number>;
  niveauxColonnes: Map<string, number>;
  fusions: FusionDb[];
  volets: Volets;
  validations: ValidationDb[];
  /** Lignes liées à un article (Chiffrage) : Grolot refuse leur suppression. */
  liees: Set<string>;
};

/** Feuille connue de Grolot, sans contenu. */
export function feuilleVide(id: string, wsId: string, nom: string, role: Role = 'libre'): FeuilleOmbre {
  return {
    id,
    wsId,
    nom,
    masquee: false,
    role,
    lignes: [],
    colonnes: [],
    cellules: new Map(),
    hauteurs: new Map(),
    largeurs: new Map(),
    lignesMasquees: new Set(),
    colonnesMasquees: new Set(),
    niveauxLignes: new Map(),
    niveauxColonnes: new Map(),
    fusions: [],
    volets: {},
    validations: [],
    liees: new Set(),
  };
}

const cleFusionDb = (f: FusionDb) => `${f.l1}|${f.c1}|${f.l2}|${f.c2}`;

export function memesFusions(a: FusionDb[], b: FusionDb[]): boolean {
  const ka = a.map(cleFusionDb).sort();
  const kb = b.map(cleFusionDb).sort();
  return ka.length === kb.length && ka.every((k, i) => k === kb[i]);
}

const cleValidationDb = (v: ValidationDb) => `${cleFusionDb(v)}|${JSON.stringify(v.valeurs)}`;

/** Même sens : les mêmes listes sur les mêmes plages, dans n'importe quel ordre. */
export function memesValidations(a: ValidationDb[], b: ValidationDb[]): boolean {
  const ka = a.map(cleValidationDb).sort();
  const kb = b.map(cleValidationDb).sort();
  return ka.length === kb.length && ka.every((k, i) => k === kb[i]);
}

/** Volets au format de Grolot : `{}` sans volet. */
export function voletsDb(v: Volets): Volets {
  const resultat: Volets = {};
  if (v.l) resultat.l = v.l;
  if (v.c) resultat.c = v.c;
  return resultat;
}

export type Structure =
  | { type: 'lignes+'; ws: string; position: number; nombre: number }
  | { type: 'lignes-'; ws: string; debut: number; fin: number }
  | { type: 'colonnes+'; ws: string; position: number; nombre: number }
  | { type: 'colonnes-'; ws: string; debut: number; fin: number };

export const nouvelId = (): string => crypto.randomUUID();

/** Clé d'une case de la copie. */
export const ident = (ligne: string, colonne: string) => `${ligne}|${colonne}`;

export function celluleEgale(a: CelluleLue | undefined, b: CelluleLue | undefined): boolean {
  if (!a || !b) return !a && !b;
  if (!styleEgal(a.s, b.s)) return false;
  if ((a.n || '') !== (b.n || '') || (a.h || '') !== (b.h || '')) return false;
  if (a.f || b.f) return memeFormule(a.f || '', b.f || '') && a.m === b.m;
  if (a.t === 'n' && b.t === 'n') return Number(a.v) === Number(b.v);
  return a.t === b.t && a.v === b.v;
}

/** Cellule de Grolot au format du tableur : une clé absente le reste, `{}` ou `''` demandent un retrait. */
export function depuisDb({ t, v, f, s, n, h }: CelluleDb): CelluleLue {
  const cellule: CelluleLue = { t: (t as TypeCellule) || 's', v: v || '' };
  const { mat, ...style } = s ?? {};
  if (f) cellule.f = f;
  if (f && mat) cellule.m = mat;
  if (s) cellule.s = style;
  if (n !== undefined && n !== null) cellule.n = n;
  if (h !== undefined && h !== null) cellule.h = h;
  return cellule;
}

/**
 * Cellule envoyée à Grolot. Une mise en forme, une note ou un lien que la cellule avait (``precedente``) et n'a
 * plus est envoyé vide, pour être retiré ; sinon la clé est omise et Grolot garde ce qu'il a.
 */
function versDb(ligne: string, colonne: string, cellule: CelluleLue | null, precedente?: CelluleLue): CelluleDb {
  const db: CelluleDb = cellule
    ? { l: ligne, c: colonne, t: cellule.t, v: cellule.v }
    : { l: ligne, c: colonne, t: 's', v: '' };
  if (cellule?.f) db.f = cellule.f;
  if (cellule?.s || cellule?.m) db.s = { ...cellule.s, ...(cellule.m ? { mat: cellule.m } : {}) };
  else if (precedente?.s || precedente?.m) db.s = {};
  if (cellule?.n) db.n = cellule.n;
  else if (precedente?.n) db.n = '';
  if (cellule?.h) db.h = cellule.h;
  else if (precedente?.h) db.h = '';
  return db;
}

export class Ombre {
  feuilles: FeuilleOmbre[] = [];

  parWs(wsId: string): FeuilleOmbre | undefined {
    return this.feuilles.find((f) => f.wsId === wsId);
  }

  parId(id: string): FeuilleOmbre | undefined {
    return this.feuilles.find((f) => f.id === id);
  }

  /** Remplace le contenu connu d'une feuille par ce que l'éditeur affiche, sans rien émettre. */
  absorber(feuille: FeuilleOmbre, lue: FeuilleLue): void {
    this.etendre(feuille, lue, []);
    feuille.nom = lue.nom;
    feuille.masquee = lue.masquee;
    feuille.cellules = new Map();
    for (const [position, cellule] of lue.cellules) {
      const [r, c] = position.split(':').map(Number);
      feuille.cellules.set(ident(feuille.lignes[r], feuille.colonnes[c]), cellule);
    }
    feuille.hauteurs = new Map([...lue.hauteurs].map(([r, h]) => [feuille.lignes[r], h]));
    feuille.largeurs = new Map([...lue.largeurs].map(([c, w]) => [feuille.colonnes[c], w]));
    feuille.lignesMasquees = new Set([...lue.lignesMasquees].map((r) => feuille.lignes[r]));
    feuille.colonnesMasquees = new Set([...lue.colonnesMasquees].map((c) => feuille.colonnes[c]));
    feuille.niveauxLignes = new Map([...lue.niveauxLignes].map(([r, n]) => [feuille.lignes[r], n]));
    feuille.niveauxColonnes = new Map([...lue.niveauxColonnes].map(([c, n]) => [feuille.colonnes[c], n]));
    feuille.fusions = this.fusionsDb(feuille, lue);
    feuille.volets = voletsDb(lue.volets);
    feuille.validations = this.validationsDb(feuille, lue.validations);
  }

  /**
   * Mise en forme de la copie ramenée à celle que Grolot a enregistrée (styles, notes, liens, fusions, volets,
   * plan), le contenu restant celui de l'éditeur : le prochain écart envoie à Grolot la mise en forme du fichier
   * qu'il ne connaissait pas encore.
   */
  reprendreMiseEnForme(
    feuille: FeuilleOmbre,
    enregistree: {
      cellules: CelluleDb[];
      fusions?: FusionDb[];
      volets?: Volets;
      validations?: ValidationDb[];
      lignes: { id: string; o?: number }[];
      colonnes: { id: string; o?: number }[];
    },
  ): void {
    const connues = new Map(enregistree.cellules.map((c) => [ident(c.l, c.c), c]));
    for (const [id, cellule] of feuille.cellules) {
      const db = connues.get(id);
      if (!db) {
        feuille.cellules.delete(id);
        continue;
      }
      const { m, s, n, h } = depuisDb(db);
      const reprise: CelluleLue = { t: cellule.t, v: cellule.v };
      if (cellule.f) reprise.f = cellule.f;
      if (cellule.f && m) reprise.m = m;
      if (s && Object.keys(s).length) reprise.s = s;
      if (n) reprise.n = n;
      if (h) reprise.h = h;
      feuille.cellules.set(id, reprise);
    }
    feuille.fusions = [...(enregistree.fusions ?? [])];
    feuille.volets = voletsDb(enregistree.volets ?? {});
    feuille.validations = this.validationsDb(
      feuille,
      canoniques(this.plagesValidations(feuille, enregistree.validations ?? [])),
    );
    feuille.niveauxLignes = new Map(enregistree.lignes.filter((l) => l.o).map((l) => [l.id, l.o as number]));
    feuille.niveauxColonnes = new Map(enregistree.colonnes.filter((c) => c.o).map((c) => [c.id, c.o as number]));
  }

  /** Fusions de l'éditeur désignées par les identifiants de la copie. */
  private fusionsDb(feuille: FeuilleOmbre, lue: FeuilleLue): FusionDb[] {
    return lue.fusions
      .map((p) => ({
        l1: feuille.lignes[p.r1],
        c1: feuille.colonnes[p.c1],
        l2: feuille.lignes[p.r2],
        c2: feuille.colonnes[p.c2],
      }))
      .filter((f) => f.l1 && f.c1 && f.l2 && f.c2);
  }

  /** Listes de validation de l'éditeur désignées par les identifiants de la copie. */
  validationsDb(feuille: FeuilleOmbre, validations: ValidationLue[]): ValidationDb[] {
    return validations
      .map((v) => ({
        l1: feuille.lignes[v.r1],
        c1: feuille.colonnes[v.c1],
        l2: feuille.lignes[v.r2],
        c2: feuille.colonnes[v.c2],
        valeurs: [...v.valeurs],
      }))
      .filter((v) => v.l1 && v.c1 && v.l2 && v.c2);
  }

  /** Listes de validation de Grolot en positions de l'éditeur ; une liste dont une borne manque est ignorée. */
  plagesValidations(feuille: FeuilleOmbre, validations: ValidationDb[]): ValidationLue[] {
    return validations
      .filter((v) => Array.isArray(v?.valeurs))
      .map((v) => ({ ...this.plages(feuille, [v])[0], valeurs: v.valeurs.map(String) }))
      .filter((v): v is ValidationLue => v.r1 !== undefined);
  }

  /** Fusions de Grolot en positions de l'éditeur ; une fusion dont une borne manque est ignorée. */
  plages(feuille: FeuilleOmbre, fusions: FusionDb[]): Plage[] {
    return fusions
      .map((f) => ({
        r1: feuille.lignes.indexOf(f.l1),
        c1: feuille.colonnes.indexOf(f.c1),
        r2: feuille.lignes.indexOf(f.l2),
        c2: feuille.colonnes.indexOf(f.c2),
      }))
      .filter((p) => p.r1 >= 0 && p.c1 >= 0 && p.r2 >= 0 && p.c2 >= 0);
  }

  /** Lignes et colonnes ajoutées en bout de feuille quand l'éditeur en montre plus que la copie. */
  private etendre(feuille: FeuilleOmbre, lue: FeuilleLue, ops: Operation[]): void {
    if (lue.lignes > feuille.lignes.length) {
      const ids = Array.from({ length: lue.lignes - feuille.lignes.length }, nouvelId);
      ops.push({ op: 'lignes.inserer', feuille: feuille.id, position: feuille.lignes.length, ids });
      feuille.lignes.push(...ids);
    }
    if (lue.colonnes > feuille.colonnes.length) {
      const ids = Array.from({ length: lue.colonnes - feuille.colonnes.length }, nouvelId);
      ops.push({ op: 'colonnes.inserer', feuille: feuille.id, position: feuille.colonnes.length, ids });
      feuille.colonnes.push(...ids);
    }
  }

  /** Insertion ou suppression de lignes et de colonnes vue par les accroches de l'éditeur. */
  structure(evenement: Structure, ops: Operation[]): void {
    const feuille = this.parWs(evenement.ws);
    if (!feuille) return;
    const axe = evenement.type.startsWith('lignes') ? 'lignes' : 'colonnes';
    const liste = feuille[axe];
    if (evenement.type === 'lignes+' || evenement.type === 'colonnes+') {
      if (evenement.position > liste.length) return;
      const ids = Array.from({ length: evenement.nombre }, nouvelId);
      liste.splice(evenement.position, 0, ...ids);
      ops.push({ op: `${axe}.inserer`, feuille: feuille.id, position: evenement.position, ids });
      return;
    }
    const ids = liste.slice(evenement.debut, evenement.fin + 1);
    if (!ids.length) return;
    liste.splice(evenement.debut, ids.length);
    const retires = new Set(ids);
    for (const id of feuille.cellules.keys()) {
      const [l, c] = id.split('|');
      if (retires.has(axe === 'lignes' ? l : c)) feuille.cellules.delete(id);
    }
    // Grolot retire la fusion, et la liste de validation, dont une borne est supprimée.
    const garde = (f: FusionDb) => ![f.l1, f.c1, f.l2, f.c2].some((id) => retires.has(id));
    feuille.fusions = feuille.fusions.filter(garde);
    feuille.validations = feuille.validations.filter(garde);
    for (const id of ids) {
      feuille.niveauxLignes.delete(id);
      feuille.niveauxColonnes.delete(id);
      feuille.liees.delete(id);
    }
    ops.push({ op: `${axe}.supprimer`, feuille: feuille.id, ids });
  }

  /** Opérations qui amènent la copie à ce que montre l'éditeur pour cette feuille. */
  ecarts(feuille: FeuilleOmbre, lue: FeuilleLue): Operation[] {
    const ops: Operation[] = [];
    this.etendre(feuille, lue, ops);
    const modif: Operation = { op: 'feuille.modifier', feuille: feuille.id };
    if (lue.nom !== feuille.nom) modif.nom = feuille.nom = lue.nom;
    if (lue.masquee !== feuille.masquee) modif.masquee = feuille.masquee = lue.masquee;
    const fusions = this.fusionsDb(feuille, lue);
    if (!memesFusions(fusions, feuille.fusions)) modif.fusions = feuille.fusions = fusions;
    const volets = voletsDb(lue.volets);
    if (!memesVolets(volets, feuille.volets)) modif.volets = feuille.volets = volets;
    const validations = this.validationsDb(feuille, lue.validations);
    if (!memesValidations(validations, feuille.validations)) modif.validations = feuille.validations = validations;
    if (Object.keys(modif).length > 2) ops.push(modif);

    const ecritures: CelluleDb[] = [];
    const vues = new Set<string>();
    for (const [position, cellule] of lue.cellules) {
      const [r, c] = position.split(':').map(Number);
      const id = ident(feuille.lignes[r], feuille.colonnes[c]);
      vues.add(id);
      const precedente = feuille.cellules.get(id);
      if (!celluleEgale(precedente, cellule)) {
        feuille.cellules.set(id, cellule);
        ecritures.push(versDb(feuille.lignes[r], feuille.colonnes[c], cellule, precedente));
      }
    }
    for (const [id, precedente] of feuille.cellules) {
      if (vues.has(id)) continue;
      const [l, c] = id.split('|');
      feuille.cellules.delete(id);
      ecritures.push(versDb(l, c, null, precedente));
    }
    if (ecritures.length) ops.push({ op: 'cellules.ecrire', feuille: feuille.id, cellules: ecritures });

    feuille.lignes.forEach((id, r) => {
      const h = lue.hauteurs.get(r);
      const m = lue.lignesMasquees.has(r);
      const op: Operation = { op: 'ligne.modifier', ligne: id };
      if (h !== feuille.hauteurs.get(id)) {
        op.hauteur = h ?? null;
        if (h === undefined) feuille.hauteurs.delete(id);
        else feuille.hauteurs.set(id, h);
      }
      if (m !== feuille.lignesMasquees.has(id)) {
        op.masquee = m;
        if (m) feuille.lignesMasquees.add(id);
        else feuille.lignesMasquees.delete(id);
      }
      const o = lue.niveauxLignes.get(r) ?? 0;
      if (o !== (feuille.niveauxLignes.get(id) ?? 0)) {
        op.o = o;
        if (o) feuille.niveauxLignes.set(id, o);
        else feuille.niveauxLignes.delete(id);
      }
      if (Object.keys(op).length > 2) ops.push(op);
    });
    feuille.colonnes.forEach((id, c) => {
      const w = lue.largeurs.get(c);
      const m = lue.colonnesMasquees.has(c);
      const op: Operation = { op: 'colonne.modifier', colonne: id };
      if (w !== feuille.largeurs.get(id)) {
        op.largeur = w ?? null;
        if (w === undefined) feuille.largeurs.delete(id);
        else feuille.largeurs.set(id, w);
      }
      if (m !== feuille.colonnesMasquees.has(id)) {
        op.masquee = m;
        if (m) feuille.colonnesMasquees.add(id);
        else feuille.colonnesMasquees.delete(id);
      }
      const o = lue.niveauxColonnes.get(c) ?? 0;
      if (o !== (feuille.niveauxColonnes.get(id) ?? 0)) {
        op.o = o;
        if (o) feuille.niveauxColonnes.set(id, o);
        else feuille.niveauxColonnes.delete(id);
      }
      if (Object.keys(op).length > 2) ops.push(op);
    });
    return ops;
  }

  /** Feuille vue pour la première fois : création avec tout son contenu. */
  creer(lue: FeuilleLue, position: number): { feuille: FeuilleOmbre; ops: Operation[] } {
    const feuille = feuilleVide(nouvelId(), lue.id, lue.nom);
    feuille.masquee = lue.masquee;
    this.feuilles.splice(position, 0, feuille);
    const ops: Operation[] = [{ op: 'feuille.creer', id: feuille.id, nom: lue.nom, position, masquee: lue.masquee }];
    ops.push(...this.ecarts(feuille, lue));
    return { feuille, ops };
  }

  /** Contenu complet d'une feuille au format de création de Grolot. */
  exporter(feuille: FeuilleOmbre): Record<string, any> {
    return {
      id: feuille.id,
      nom: feuille.nom,
      masquee: feuille.masquee,
      fusions: feuille.fusions,
      volets: feuille.volets,
      validations: feuille.validations,
      lignes: feuille.lignes.map((id) => ({
        id,
        h: feuille.hauteurs.get(id) ?? null,
        m: feuille.lignesMasquees.has(id),
        ...(feuille.niveauxLignes.get(id) ? { o: feuille.niveauxLignes.get(id) } : {}),
      })),
      colonnes: feuille.colonnes.map((id) => ({
        id,
        w: feuille.largeurs.get(id) ?? null,
        m: feuille.colonnesMasquees.has(id),
        ...(feuille.niveauxColonnes.get(id) ? { o: feuille.niveauxColonnes.get(id) } : {}),
      })),
      cellules: [...feuille.cellules].map(([id, cellule]) => {
        const [l, c] = id.split('|');
        return versDb(l, c, cellule);
      }),
    };
  }

  /** Position, ligne puis colonne, d'une case désignée par sa clé ; -1 pour ce que la feuille n'a plus. */
  position(feuille: FeuilleOmbre, id: string): [number, number] {
    const [l, c] = id.split('|');
    return [feuille.lignes.indexOf(l), feuille.colonnes.indexOf(c)];
  }
}
