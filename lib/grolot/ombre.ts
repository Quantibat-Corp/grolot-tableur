// Copie fantôme du classeur tel qu'enregistré par Grolot : identifiants des feuilles, lignes et colonnes, et
// dernier contenu connu de chaque cellule. Les écarts entre l'éditeur et cette copie deviennent les opérations
// envoyées à Grolot.

import { cle, type CelluleLue, type FeuilleLue, type Style } from './editeur';

export type Operation = Record<string, any> & { op: string };

export type CelluleDb = { l: string; c: string; t: string; v: string; f?: string; s?: Style };

export type FeuilleOmbre = {
  id: string;
  wsId: string;
  nom: string;
  masquee: boolean;
  lignes: string[];
  colonnes: string[];
  cellules: Map<string, CelluleLue>; // clé `${ligneId}|${colonneId}`
  hauteurs: Map<string, number>;
  largeurs: Map<string, number>;
  lignesMasquees: Set<string>;
  colonnesMasquees: Set<string>;
};

export type Structure =
  | { type: 'lignes+'; ws: string; position: number; nombre: number }
  | { type: 'lignes-'; ws: string; debut: number; fin: number }
  | { type: 'colonnes+'; ws: string; position: number; nombre: number }
  | { type: 'colonnes-'; ws: string; debut: number; fin: number };

export const nouvelId = (): string => crypto.randomUUID();

const ident = (ligne: string, colonne: string) => `${ligne}|${colonne}`;

function styleEgal(a?: Style, b?: Style): boolean {
  const ka = Object.keys(a || {}).sort();
  const kb = Object.keys(b || {}).sort();
  if (ka.join() !== kb.join()) return false;
  return ka.every((k) => (a as any)[k] === (b as any)[k]);
}

export function celluleEgale(a: CelluleLue | undefined, b: CelluleLue | undefined): boolean {
  if (!a || !b) return !a && !b;
  if (!styleEgal(a.s, b.s)) return false;
  if (a.f || b.f) return (a.f || '').toUpperCase() === (b.f || '').toUpperCase();
  if (a.t === 'n' && b.t === 'n') return Number(a.v) === Number(b.v);
  return a.t === b.t && a.v === b.v;
}

function versDb(ligne: string, colonne: string, cellule: CelluleLue | null): CelluleDb {
  if (!cellule) return { l: ligne, c: colonne, t: 's', v: '' };
  const db: CelluleDb = { l: ligne, c: colonne, t: cellule.t, v: cellule.v };
  if (cellule.f) db.f = cellule.f;
  if (cellule.s) db.s = cellule.s;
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
    ops.push({ op: `${axe}.supprimer`, feuille: feuille.id, ids });
  }

  /** Opérations qui amènent la copie à ce que montre l'éditeur pour cette feuille. */
  ecarts(feuille: FeuilleOmbre, lue: FeuilleLue): Operation[] {
    const ops: Operation[] = [];
    this.etendre(feuille, lue, ops);
    const modif: Operation = { op: 'feuille.modifier', feuille: feuille.id };
    if (lue.nom !== feuille.nom) modif.nom = feuille.nom = lue.nom;
    if (lue.masquee !== feuille.masquee) modif.masquee = feuille.masquee = lue.masquee;
    if (Object.keys(modif).length > 2) ops.push(modif);

    const ecritures: CelluleDb[] = [];
    const vues = new Set<string>();
    for (const [position, cellule] of lue.cellules) {
      const [r, c] = position.split(':').map(Number);
      const id = ident(feuille.lignes[r], feuille.colonnes[c]);
      vues.add(id);
      if (!celluleEgale(feuille.cellules.get(id), cellule)) {
        feuille.cellules.set(id, cellule);
        ecritures.push(versDb(feuille.lignes[r], feuille.colonnes[c], cellule));
      }
    }
    for (const id of feuille.cellules.keys()) {
      if (vues.has(id)) continue;
      const [l, c] = id.split('|');
      feuille.cellules.delete(id);
      ecritures.push(versDb(l, c, null));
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
      if (Object.keys(op).length > 2) ops.push(op);
    });
    return ops;
  }

  /** Feuille vue pour la première fois : création avec tout son contenu. */
  creer(lue: FeuilleLue, position: number): { feuille: FeuilleOmbre; ops: Operation[] } {
    const feuille: FeuilleOmbre = {
      id: nouvelId(),
      wsId: lue.id,
      nom: lue.nom,
      masquee: lue.masquee,
      lignes: [],
      colonnes: [],
      cellules: new Map(),
      hauteurs: new Map(),
      largeurs: new Map(),
      lignesMasquees: new Set(),
      colonnesMasquees: new Set(),
    };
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
      lignes: feuille.lignes.map((id) => ({
        id,
        h: feuille.hauteurs.get(id) ?? null,
        m: feuille.lignesMasquees.has(id),
      })),
      colonnes: feuille.colonnes.map((id) => ({
        id,
        w: feuille.largeurs.get(id) ?? null,
        m: feuille.colonnesMasquees.has(id),
      })),
      cellules: [...feuille.cellules].map(([id, cellule]) => {
        const [l, c] = id.split('|');
        return versDb(l, c, cellule);
      }),
    };
  }

  positionCellule(feuille: FeuilleOmbre, ligne: string, colonne: string): string | null {
    const r = feuille.lignes.indexOf(ligne);
    const c = feuille.colonnes.indexOf(colonne);
    return r < 0 || c < 0 ? null : cle(r, c);
  }
}
