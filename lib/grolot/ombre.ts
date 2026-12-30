// Copie fantôme du classeur tel qu'enregistré par Grolot : identifiants des feuilles, lignes et colonnes, et
// dernier contenu connu de chaque cellule. Les écarts entre l'éditeur et cette copie deviennent les opérations
// envoyées à Grolot.

import {
  A_RENDRE,
  type Agrandie,
  casesGagnees,
  casesReprises,
  deborde,
  debordements,
  matricesDe,
  premieresDe,
  type Tete,
} from './debordements';
import { memesVolets, type Plage, type Volets } from './disposition';
import { logique, type CelluleLue, type FeuilleLue, type Style, type TypeCellule } from './editeur';
import { cleDeFormule, memeFormule } from './formules';
import { casesRemplies, plageDe } from './matrices';
import { styleEgal } from './mise-en-forme';
import { placeDe } from './ordre-feuilles';
import { aPerduSesCases, erreursDues, REFERENCE_PERDUE, type Reecriture } from './references';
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
  /** Étendue d'une formule dont la mise en forme n'est pas dite. */
  m?: string;
  /** Part de la case que l'utilisateur n'a pas touchée. */
  r?: 'contenu' | 'forme';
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
  /** Résultats que Grolot garde pour les formules que ce poste ne sait pas calculer (mêmes clés). */
  tenus: Map<string, CelluleLue>;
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
    tenus: new Map(),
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

/** Écart relatif sous lequel deux résultats se valent. */
const PRECISION = 1e-9;

/** Cellules par opération : Grolot en refuse plus de 200 000. */
const MAX_CELLULES = 100_000;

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

/** Même part de deux cases ; le résultat d'une formule n'est pas son contenu. */
export const PARTS_EGALES = {
  contenu: (a: CelluleLue, b: CelluleLue) => {
    if (a.f || b.f) return memeFormule(a.f || '', b.f || '') && a.m === b.m;
    if (a.t === 'n' && b.t === 'n' && a.v && b.v) return Number(a.v) === Number(b.v);
    return a.t === b.t && a.v === b.v;
  },
  forme: (a: CelluleLue, b: CelluleLue) => styleEgal(a.s, b.s),
  note: (a: CelluleLue, b: CelluleLue) => (a.n || '') === (b.n || ''),
  lien: (a: CelluleLue, b: CelluleLue) => (a.h || '') === (b.h || ''),
};

export function celluleEgale(a: CelluleLue | undefined, b: CelluleLue | undefined): boolean {
  if (!a || !b) return !a && !b;
  return Object.values(PARTS_EGALES).every((egale) => egale(a, b));
}

/** Même résultat d'une formule, à la précision du calcul près. Pas encore calculée (valeur vide), elle ne vaut pas 0. */
export function memeResultat(a: CelluleLue, b: CelluleLue): boolean {
  if (a.t !== b.t) return false;
  if (a.t !== 'n' || !a.v || !b.v) return a.v === b.v;
  const [x, y] = [Number(a.v), Number(b.v)];
  return Math.abs(x - y) <= PRECISION * Math.max(1, Math.abs(x), Math.abs(y));
}

/** Contenu d'une cellule, sans sa mise en forme. */
const contenu = ({ t, v, f, m }: CelluleLue): CelluleLue => ({ t, v, ...(f ? { f } : {}), ...(m ? { m } : {}) });

/** Case dont la formule, à elle dans la copie, est à l'écran celle d'une autre case qui la remplit. */
const liberee = (precedente: CelluleLue | undefined, cellule: CelluleLue) =>
  Boolean(precedente?.m && precedente.m !== A_RENDRE && !cellule.m);

/** Mise en forme, note et lien d'une cellule, sans son contenu ; rien si elle n'en a pas. */
function sansContenu({ s, n, h }: CelluleLue): CelluleLue | undefined {
  return s || n || h ? { t: 's', v: '', ...(s ? { s } : {}), ...(n ? { n } : {}), ...(h ? { h } : {}) } : undefined;
}

const VIDE: CelluleLue = { t: 's', v: '' };

const NOM_INCONNU = '#NAME?';

/** Cellule de Grolot au format du tableur : une clé absente le reste, `{}` ou `''` demandent un retrait. */
export function depuisDb({ t, v, f, s, n, h, m }: CelluleDb): CelluleLue {
  const cellule: CelluleLue = { t: (t as TypeCellule) || 's', v: t === 'b' && v ? logique(v) : v || '' };
  const { mat = m, ...style } = s ?? {};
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
function versDb(ligne: string, colonne: string, cellule: CelluleLue, precedente?: CelluleLue): CelluleDb {
  const db: CelluleDb = { l: ligne, c: colonne, t: cellule.t, v: cellule.v };
  if (cellule.f) db.f = cellule.f;
  if (cellule.s || cellule.m) db.s = { ...cellule.s, ...(cellule.m ? { mat: cellule.m } : {}) };
  else if (precedente?.s || precedente?.m) db.s = {};
  if (cellule.n) db.n = cellule.n;
  else if (precedente?.n) db.n = '';
  if (cellule.h) db.h = cellule.h;
  else if (precedente?.h) db.h = '';
  return db;
}

/** Résultat d'une formule recalculée, avec son contenu et son étendue quand elle a changé de taille. */
type ResultatDb = Pick<CelluleDb, 'l' | 'c' | 't' | 'v' | 'f'> & { m?: string };

const resultatDb = (l: string, c: string, { t, v, f = '', m = '' }: CelluleLue): ResultatDb => ({ l, c, t, v, f, m });

export class Ombre {
  feuilles: FeuilleOmbre[] = [];
  /** Feuilles (identifiants de l'éditeur) dont une formule a pu changer de résultat depuis le dernier envoi. */
  recalculees = new Set<string>();
  /** Classeur ouvert sans le fichier dont il vient : ce que Grolot n'en décrit pas (tableau croisé, lien) manque ici. */
  sansFichier = false;
  /** De quoi reconnaître les formules que l'éditeur a réécrites depuis le dernier envoi ; null s'il n'en a pas eu à suivre. */
  reecriture: Reecriture | null = null;

  parWs(wsId: string): FeuilleOmbre | undefined {
    return this.feuilles.find((f) => f.wsId === wsId);
  }

  parId(id: string): FeuilleOmbre | undefined {
    return this.feuilles.find((f) => f.id === id);
  }

  /**
   * Amène la copie d'une feuille à ce que l'éditeur affiche, sans rien émettre. Une formule garde pourtant le résultat
   * que Grolot en connaît : celui qu'il vient d'écrire (`ecrites`, par identifiants), sinon celui de la copie. L'écart
   * avec l'écran part au prochain envoi, sauf celui d'une formule que ce poste ne sait pas calculer (`incalculable`).
   * `deplacee` : des lignes ou des colonnes ont bougé, les formules sur plusieurs cases sont toutes à rendre. Sinon, seule
   * l'est une case que l'une d'elles remplit et où Grolot en a une autre. Ce que l'éditeur montre au-delà des lignes et des
   * colonnes de Grolot attend la prochaine saisie de la feuille, qui les lui annonce.
   */
  absorber(
    feuille: FeuilleOmbre,
    lue: FeuilleLue,
    ecrites: ReadonlyMap<string, CelluleLue> = new Map(),
    deplacee = false,
  ): void {
    const { cellules: avant, tenus } = feuille;
    const connue = (id: string) => {
      const [gardee, tenu] = [avant.get(id), tenus.get(id)];
      return ecrites.get(id) ?? (gardee && tenu ? { ...gardee, ...tenu } : gardee);
    };
    let occupee: ReturnType<typeof matricesDe> | undefined;
    const aRendre = (r: number, c: number, cellule: CelluleLue, grolot: string) => {
      const autre = !cellule.m && grolot !== cellule.f && !memeFormule(grolot, cellule.f ?? '');
      if (!deplacee && !autre) return false;
      occupee ??= matricesDe(lue.cellules);
      return occupee(r, c);
    };
    const montrees = new Set<string>();
    const formules = new Set<string>();
    let due = false;
    feuille.nom = lue.nom;
    feuille.masquee = lue.masquee;
    feuille.cellules = new Map();
    feuille.tenus = new Map();
    for (const [position, cellule] of lue.cellules) {
      const [r, c] = position.split(':').map(Number);
      const [ligne, colonne] = [feuille.lignes[r], feuille.colonnes[c]];
      if (!ligne || !colonne) continue;
      const id = ident(ligne, colonne);
      if (cellule.f || cellule.v) montrees.add(id);
      if (!cellule.f) {
        feuille.cellules.set(id, cellule);
        continue;
      }
      const grolot = connue(id);
      if (grolot && this.incalculable(grolot, cellule)) {
        feuille.cellules.set(id, cellule);
        feuille.tenus.set(id, { t: grolot.t, v: grolot.v, m: grolot.m });
        continue;
      }
      formules.add(id);
      if (!grolot?.f || aRendre(r, c, cellule, grolot.f)) {
        due = true;
        const reste = sansContenu(cellule);
        if (grolot?.f) feuille.cellules.set(id, { ...VIDE, ...reste, f: cellule.f, m: A_RENDRE });
        else if (reste) feuille.cellules.set(id, reste);
        continue;
      }
      const { t, v, m } = grolot;
      const { m: _, ...reste } = cellule;
      const gardee: CelluleLue = { ...reste, t, v, ...(m ? { m } : {}) };
      due ||= !celluleEgale(gardee, cellule) || !memeResultat(gardee, cellule);
      feuille.cellules.set(id, gardee);
    }
    // Formule encore à l'écran, ou que Grolot vient de remplacer : les cases qu'elle ne remplit plus sont à vider.
    const ids = new Set([...avant.keys(), ...ecrites.keys()]);
    const tetes = [...ids].flatMap((id) => {
      const [ancienne, grolot] = [avant.get(id), connue(id)];
      const remplacee = deborde(ancienne) && !memeFormule(ancienne.f, grolot?.f ?? '');
      return [...(formules.has(id) && deborde(grolot) ? [grolot.f] : []), ...(remplacee ? [ancienne.f] : [])];
    });
    for (const [id, cellule] of this.casesPerdues(feuille, ids, connue, tetes)) {
      if (montrees.has(id)) continue;
      feuille.cellules.set(id, { ...feuille.cellules.get(id), ...contenu(cellule) });
      due = true;
    }
    if (due) this.recalculees.add(feuille.wsId);
    else this.recalculees.delete(feuille.wsId);
    const places = <T>(liste: string[], valeurs: Map<number, T>) =>
      new Map([...valeurs].flatMap(([rang, valeur]) => (liste[rang] ? [[liste[rang], valeur] as const] : [])));
    const presentes = (liste: string[], rangs: Set<number>) => new Set([...rangs].flatMap((r) => liste[r] ?? []));
    feuille.hauteurs = places(feuille.lignes, lue.hauteurs);
    feuille.largeurs = places(feuille.colonnes, lue.largeurs);
    feuille.lignesMasquees = presentes(feuille.lignes, lue.lignesMasquees);
    feuille.colonnesMasquees = presentes(feuille.colonnes, lue.colonnesMasquees);
    feuille.niveauxLignes = places(feuille.lignes, lue.niveauxLignes);
    feuille.niveauxColonnes = places(feuille.colonnes, lue.niveauxColonnes);
    feuille.fusions = this.fusionsDb(feuille, lue);
    feuille.volets = voletsDb(lue.volets);
    feuille.validations = this.validationsDb(feuille, lue.validations);
  }

  /**
   * Formule que Grolot sait calculée et que l'éditeur ne sait pas lire ici : un nom ou une fonction inconnus, ou une
   * référence à ce que seul le fichier absent contient. L'erreur ne remplace pas le résultat enregistré.
   */
  private incalculable(grolot: CelluleLue, montree: CelluleLue): boolean {
    if (montree.t !== 'e' || !grolot.f || grolot.t === 'e' || !grolot.v) return false;
    return montree.v === NOM_INCONNU || (this.sansFichier && montree.v === REFERENCE_PERDUE);
  }

  /**
   * Une fois la copie à l'écran : les résultats gardés malgré une erreur dont Grolot connaît la cause. La formule, ou une
   * de celles qu'elle lit, a perdu ses cases, ou en lit une que Grolot aussi garde en `#NAME?` : l'erreur lui est due.
   */
  rendreLesErreursDues(): void {
    if (!this.feuilles.some(({ tenus }) => tenus.size)) return;
    const nommee = erreursDues(this.feuilles, NOM_INCONNU, ({ tenus }, id) => !tenus.has(id));
    const perdue = erreursDues(this.feuilles, REFERENCE_PERDUE, (_, __, formule) => aPerduSesCases(formule));
    for (const feuille of this.feuilles) {
      for (const id of [...feuille.tenus.keys()]) {
        if (!nommee(feuille, id) && !perdue(feuille, id)) continue;
        this.rendre(feuille, id);
        this.recalculees.add(feuille.wsId);
      }
    }
  }

  /** Une formule que Grolot gardait calculée reprend dans la copie ce qu'il en a, cases remplies comprises : l'écran fait foi. */
  private rendre(feuille: FeuilleOmbre, id: string): void {
    const [cellule, tenu] = [feuille.cellules.get(id), feuille.tenus.get(id)];
    feuille.tenus.delete(id);
    if (!cellule || !tenu) return;
    feuille.cellules.set(id, { ...cellule, ...tenu });
    const [ligne, colonne] = this.position(feuille, id);
    if (!deborde({ ...cellule, ...tenu }) || ligne < 0 || colonne < 0) return;
    const { r2, c2 } = plageDe(tenu.m, ligne, colonne);
    for (const l of feuille.lignes.slice(ligne, r2 + 1))
      for (const c of feuille.colonnes.slice(colonne, c2 + 1)) {
        const remplie = feuille.cellules.get(ident(l, c));
        if (!remplie?.f && !remplie?.v) feuille.cellules.set(ident(l, c), { ...VIDE, ...remplie, f: cellule.f });
      }
  }

  /**
   * Résultats gardés dont la formule est encore à l'écran, toujours incalculable : une mise en forme, ou une ligne insérée
   * plus haut, ne remplace pas par une erreur ce que ce poste ne sait pas calculer. Les autres laissent la place à l'écran.
   */
  private rendreLesAutres(feuille: FeuilleOmbre, lue: FeuilleLue): void {
    for (const [id, tenu] of feuille.tenus) {
      const montree = lue.cellules.get(this.position(feuille, id).join(':'));
      const formule = feuille.cellules.get(id)?.f ?? '';
      const tenue =
        montree?.f &&
        this.memeFormuleSuivie(feuille, formule, montree.f) &&
        this.incalculable({ ...montree, ...tenu }, montree);
      if (!tenue) this.rendre(feuille, id);
    }
  }

  /**
   * Case saisie, avec la part que l'utilisateur n'a pas touchée (`r`) : le contenu sous une mise en forme ou dans une
   * formule que l'éditeur a récrite, la mise en forme sous une saisie. Cette part cède, chez Grolot, à ce qu'un autre a
   * écrit dans la case entre-temps. L'étendue d'une formule part toujours avec elle : Grolot l'oublierait dès que l'éditeur
   * récrit la formule (ligne ajoutée au-dessus des cases qu'elle lit).
   */
  private ecriture(
    feuille: FeuilleOmbre,
    ligne: string,
    colonne: string,
    cellule: CelluleLue,
    precedente: CelluleLue = VIDE,
  ): CelluleDb {
    const db = versDb(ligne, colonne, cellule, precedente);
    if (!this.memeContenu(feuille, precedente, cellule)) {
      const habillee = 's' in db || 'n' in db || 'h' in db;
      return habillee && celluleEgale(sansContenu(precedente), sansContenu(cellule)) ? { ...db, r: 'forme' } : db;
    }
    // Ce qui n'a pas changé n'est pas redit : la note posée ici laisse le fond qu'un autre vient de donner à la case.
    if ((cellule.m || !precedente.m) && styleEgal(precedente.s, cellule.s)) {
      delete db.s;
      if (cellule.m) db.m = cellule.m;
    }
    for (const cle of ['n', 'h'] as const) if ((precedente[cle] || '') === (cellule[cle] || '')) delete db[cle];
    return { ...db, r: 'contenu' };
  }

  private memeContenu(feuille: FeuilleOmbre, avant: CelluleLue, apres: CelluleLue): boolean {
    if (!avant.f && !apres.f) return (!avant.v && !apres.v) || celluleEgale(contenu(avant), contenu(apres));
    return Boolean(avant.f && apres.f) && this.memeFormuleSuivie(feuille, avant.f!, apres.f!);
  }

  /** Même formule, telle quelle ou récrite par l'éditeur pour suivre les cases qu'elle lit. */
  private memeFormuleSuivie(feuille: FeuilleOmbre, avant: string, apres: string): boolean {
    return this.reecriture?.suit(avant, apres, feuille.id) ?? memeFormule(avant, apres);
  }

  /** Cases que Grolot enregistre comme remplies par une de ces formules. */
  private *casesPerdues(
    feuille: FeuilleOmbre,
    ids: Set<string>,
    connue: (id: string) => CelluleLue | undefined,
    tetes: string[],
  ): Generator<[string, CelluleLue]> {
    if (!tetes.length) return;
    const formules = new Set(tetes.map(cleDeFormule));
    const presentes = [new Set(feuille.lignes), new Set(feuille.colonnes)];
    for (const id of ids) {
      const cellule = connue(id);
      if (!cellule?.f || cellule.m || !formules.has(cleDeFormule(cellule.f))) continue;
      if (id.split('|').every((rang, axe) => presentes[axe].has(rang))) yield [id, cellule];
    }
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

  /**
   * Opérations qui amènent la copie à ce que montre l'éditeur pour cette feuille. Sans `saisie`, seulement ce que ses
   * formules ont recalculé.
   */
  ecarts(feuille: FeuilleOmbre, lue: FeuilleLue, saisie = true): Operation[] {
    const ops: Operation[] = [];
    if (saisie) this.ecartsDeFeuille(feuille, lue, ops);
    this.ecartsDeCellules(feuille, lue, saisie, ops);
    if (saisie) this.ecartsDeTailles(feuille, lue, ops);
    return ops;
  }

  /** Lignes et colonnes en bout de feuille, fusions, volets et listes. */
  private ecartsDeFeuille(feuille: FeuilleOmbre, lue: FeuilleLue, ops: Operation[]): void {
    this.etendre(feuille, lue, ops);
    const modif: Operation = { op: 'feuille.modifier', feuille: feuille.id };
    if (lue.masquee !== feuille.masquee) modif.masquee = feuille.masquee = lue.masquee;
    const fusions = this.fusionsDb(feuille, lue);
    if (!memesFusions(fusions, feuille.fusions)) modif.fusions = feuille.fusions = fusions;
    const volets = voletsDb(lue.volets);
    if (!memesVolets(volets, feuille.volets)) modif.volets = feuille.volets = volets;
    const validations = this.validationsDb(feuille, lue.validations);
    if (!memesValidations(validations, feuille.validations)) modif.validations = feuille.validations = validations;
    if (Object.keys(modif).length > 2) ops.push(modif);
  }

  /**
   * Cellules saisies, puis cellules recalculées (`cellules.resultats`) : le nouveau résultat d'une formule que personne
   * n'a touchée, son étendue et ses cases quand elle change de taille et, sans `saisie`, tout ce qu'une formule remplit.
   */
  private ecartsDeCellules(feuille: FeuilleOmbre, lue: FeuilleLue, saisie: boolean, ops: Operation[]): void {
    this.rendreLesAutres(feuille, lue);
    const ecritures: CelluleDb[] = [];
    const resultats: ResultatDb[] = [];
    const vues = new Set<string>();
    const [agrandies, premieres]: [Agrandie[], Tete[]] = [[], []];
    const tetes = saisie ? this.formules(feuille) : [];
    const { gagnee, perdue } = saisie ? debordements(tetes, lue.cellules) : { gagnee: () => true, perdue: () => true };
    const remplie = casesRemplies(tetes);
    // Vidée avec la formule qui la remplissait depuis une autre case, elle n'a pas été touchée par l'utilisateur.
    const suitSaPremiere = (r: number, c: number, avant: CelluleLue | undefined, { f, v }: CelluleLue) =>
      Boolean(avant?.f) && !f && !v && remplie(r, c) ? ({ r: 'contenu' } as const) : {};
    for (const [position, cellule] of lue.cellules) {
      const [r, c] = position.split(':').map(Number);
      const [ligne, colonne] = [feuille.lignes[r], feuille.colonnes[c]];
      if (!ligne || !colonne) continue;
      const id = ident(ligne, colonne);
      vues.add(id);
      let precedente = feuille.cellules.get(id);
      if (deborde(cellule)) {
        premieres.push({ ligne: r, colonne: c, cellule });
        if (cellule.m !== precedente?.m) agrandies.push({ ligne: r, colonne: c, cellule, avant: precedente });
      }
      if (celluleEgale(precedente, cellule)) {
        if (!cellule.f || memeResultat(precedente!, cellule)) continue;
        feuille.cellules.set(id, cellule);
        resultats.push({ l: ligne, c: colonne, t: cellule.t, v: cellule.v });
        continue;
      }
      // Vidée de la même formule, qui était à elle, puis remplie par celle d'une autre : les autres postes n'ont qu'à la
      // vider, la voisine s'y étend d'elle-même.
      if (saisie && gagnee(r, c) && liberee(precedente, cellule)) {
        const videe = { ...VIDE, ...sansContenu(cellule) };
        ecritures.push(this.ecriture(feuille, ligne, colonne, videe, precedente));
        precedente = videe;
      }
      // Case qu'une formule vient de remplir, vide jusque-là ou déjà à elle, ou qu'elle a quittée.
      const recalculee = cellule.f
        ? gagnee(r, c) && (precedente?.f ? memeFormule(precedente.f, cellule.f) : !precedente?.v)
        : Boolean(precedente?.f) && !cellule.v && perdue(r, c, precedente);
      if (saisie && !recalculee) {
        feuille.cellules.set(id, cellule);
        const tenue = { ...cellule, ...feuille.tenus.get(id) };
        ecritures.push({
          ...this.ecriture(feuille, ligne, colonne, tenue, precedente),
          ...suitSaPremiere(r, c, precedente, tenue),
        });
        continue;
      }
      if (!cellule.f && !precedente?.f) continue;
      const suivie = { ...sansContenu(precedente ?? VIDE), ...contenu(cellule) };
      feuille.cellules.set(id, suivie);
      if (!celluleEgale(precedente, suivie) || !memeResultat(precedente!, suivie))
        resultats.push(resultatDb(ligne, colonne, cellule));
      if (!saisie || celluleEgale(suivie, cellule)) continue;
      // Mise en forme changée en même temps : seule, elle part comme une saisie.
      feuille.cellules.set(id, cellule);
      const connu = precedente?.m === A_RENDRE ? cellule : (precedente ?? VIDE);
      const enForme = { ...sansContenu(cellule), ...contenu(connu), ...feuille.tenus.get(id) };
      ecritures.push(this.ecriture(feuille, ligne, colonne, enForme, precedente));
    }
    const rangs = [feuille.lignes, feuille.colonnes].map((liste) => new Map(liste.map((id, rang) => [id, rang])));
    for (const [id, precedente] of feuille.cellules) {
      if (vues.has(id) || !(saisie || precedente.f)) continue;
      const [l, c] = id.split('|');
      const [rl, rc] = [rangs[0].get(l) ?? -1, rangs[1].get(c) ?? -1];
      feuille.cellules.delete(id);
      const recalculee = precedente.f && !sansContenu(precedente) && perdue(rl, rc, precedente);
      if (saisie && !recalculee)
        ecritures.push({
          ...this.ecriture(feuille, l, c, VIDE, precedente),
          ...suitSaPremiere(rl, rc, precedente, VIDE),
        });
      else resultats.push(resultatDb(l, c, VIDE));
    }
    const dejaDites = new Set<string>();
    const ecrites = new Set(ecritures.map(({ l, c }) => ident(l, c)));
    for (const [l, c, cellule] of casesReprises(feuille, tetes, agrandies, ecrites)) {
      ecritures.push(this.ecriture(feuille, l, c, cellule, { ...VIDE, ...sansContenu(cellule) }));
      dejaDites.add(ident(l, c));
    }
    for (const { ligne, colonne, cellule } of premieresDe(feuille, premieres, ecritures)) {
      const [l, c] = [feuille.lignes[ligne], feuille.colonnes[colonne]];
      const tenue = { ...cellule, ...feuille.tenus.get(ident(l, c)) };
      ecritures.push(this.ecriture(feuille, l, c, tenue, tenue));
    }
    const reprises = ecritures.length ? this.reprises(feuille, tetes, ecritures) : new Map<string, ResultatDb>();
    for (const id of reprises.keys()) dejaDites.add(id);
    const recalcules = [...resultats.filter(({ l, c }) => !dejaDites.has(ident(l, c))), ...reprises.values()];
    const dites = new Set([...ecritures, ...recalcules].map(({ l, c }) => ident(l, c)));
    for (const [l, c, cellule] of casesGagnees(feuille, agrandies, dites)) recalcules.push(resultatDb(l, c, cellule));
    ops.push(...this.parLots('cellules.ecrire', feuille, ecritures));
    ops.push(...this.parLots('cellules.resultats', feuille, recalcules));
  }

  /**
   * Cases d'une formule récrite que la même formule remplit maintenant depuis une autre case. Grolot les vide avec la
   * première : leur seule valeur, ou rien quand elle n'a pas changé, les y laisserait vides.
   */
  private reprises(feuille: FeuilleOmbre, tetes: Tete[], ecritures: CelluleDb[]): Map<string, ResultatDb> {
    const ecrites = new Set(ecritures.map(({ l, c }) => ident(l, c)));
    const reprises = new Map<string, ResultatDb>();
    for (const { ligne, colonne, cellule } of tetes) {
      const id = ident(feuille.lignes[ligne], feuille.colonnes[colonne]);
      const ecrite = feuille.cellules.get(id);
      if (!deborde(cellule) || !ecrites.has(id) || (ecrite?.m && memeFormule(ecrite.f ?? '', cellule.f))) continue;
      const { r1, c1, r2, c2 } = plageDe(cellule.m, ligne, colonne);
      for (const l of feuille.lignes.slice(r1, r2 + 1))
        for (const c of feuille.colonnes.slice(c1, c2 + 1)) {
          const remplie = feuille.cellules.get(ident(l, c));
          if (remplie?.f && !ecrites.has(ident(l, c))) reprises.set(ident(l, c), resultatDb(l, c, remplie));
        }
    }
    return reprises;
  }

  /**
   * Formules que ces opérations ne redisent pas, faute d'avoir changé ici, et que les autres postes n'auraient plus une fois
   * les lignes, les colonnes et les feuilles de l'envoi retirées et ajoutées.
   */
  formulesPerduesAilleurs(ops: Operation[]): Operation[] {
    const { reecriture } = this;
    if (!reecriture) return [];
    const dites = new Set(
      ops.flatMap(({ op, feuille, cellules }) =>
        op === 'cellules.ecrire' ? cellules.map(({ l, c }: CelluleDb) => `${feuille}|${ident(l, c)}`) : [],
      ),
    );
    return this.feuilles.flatMap((feuille) => {
      const remplie = casesRemplies(this.formules(feuille));
      const cellules: CelluleDb[] = [];
      for (const [id, cellule] of feuille.cellules) {
        if (!cellule.f || dites.has(`${feuille.id}|${id}`) || !reecriture.differeAilleurs(cellule.f, feuille.id))
          continue;
        const [ligne, colonne] = this.position(feuille, id);
        if (!cellule.m && remplie(ligne, colonne)) continue;
        const [l, c] = id.split('|');
        const tenue = { ...cellule, ...feuille.tenus.get(id) };
        cellules.push(this.ecriture(feuille, l, c, tenue, tenue));
      }
      return this.parLots('cellules.ecrire', feuille, cellules);
    });
  }

  private parLots(op: string, feuille: FeuilleOmbre, cellules: { l: string; c: string }[]): Operation[] {
    return Array.from({ length: Math.ceil(cellules.length / MAX_CELLULES) }, (_, lot) => ({
      op,
      feuille: feuille.id,
      cellules: cellules.slice(lot * MAX_CELLULES, (lot + 1) * MAX_CELLULES),
    }));
  }

  /** Formules de la copie qui ont une étendue, à leur place. */
  private formules(feuille: FeuilleOmbre): Tete[] {
    return [...feuille.cellules].flatMap(([id, cellule]) => {
      if (!cellule.f || !cellule.m) return [];
      const [ligne, colonne] = this.position(feuille, id);
      return ligne < 0 || colonne < 0 ? [] : [{ ligne, colonne, cellule }];
    });
  }

  /** Tailles, masquages et niveaux de plan des lignes et des colonnes. */
  private ecartsDeTailles(feuille: FeuilleOmbre, lue: FeuilleLue, ops: Operation[]): void {
    feuille.lignes.forEach((id, r) => {
      const h = lue.hauteurs.get(r);
      // Un filtre ne vaut que sur cet écran : la ligne qu'il cache reste comme Grolot la connaît.
      const m = lue.lignesFiltrees.has(r) ? feuille.lignesMasquees.has(id) : lue.lignesMasquees.has(r);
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
  }

  /** Feuille vue pour la première fois : création avec tout son contenu, à sa place parmi celles que l'écran montre. */
  creer(lue: FeuilleLue, montrees: string[] = [lue.id]): { feuille: FeuilleOmbre; ops: Operation[] } {
    const feuille = feuilleVide(nouvelId(), lue.id, lue.nom);
    feuille.masquee = lue.masquee;
    const place = placeDe(this.feuilles, montrees, lue.id);
    this.feuilles.splice(place.position, 0, feuille);
    const ops: Operation[] = [{ op: 'feuille.creer', id: feuille.id, nom: lue.nom, ...place, masquee: lue.masquee }];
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
