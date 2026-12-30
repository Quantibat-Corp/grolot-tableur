// Accès au tableur OnlyOffice chargé dans le cadre « frameEditor » : lecture d'une feuille, écriture
// par l'API de construction (une écriture = un point d'historique, affiché tout de suite).

import { writeDespiteReadonly } from '../onlyoffice/readonly';
import { lireLiens, lireNotes, poserLien, poserNote } from './annotations';
import { poserFormule, recalculer } from './formules';
import { sansNoms } from './noms-definis';
import {
  casesDejaRemplies,
  cederLaPlace,
  deloger,
  lireEtendue,
  matricielles,
  rempliesParLeurFormule,
  reserver,
  viderRemplacees,
  type Etendue,
} from './matrices';
import {
  hauteurLigne,
  largeurColonne,
  lignesFiltrees,
  lireFusions,
  lireVolets,
  niveauColonne,
  niveauLigne,
  type Plage,
  type Volets,
} from './disposition';
import { lireStyle, poserStyle, POLICE_DEFAUT, type PoliceDefaut, type Style } from './mise-en-forme';
import {
  bornerValidations,
  canoniques,
  etendueValidations,
  limites,
  lireValidations,
  sourcesValidations,
  type ValidationLue,
} from './validations';

export type { Style } from './mise-en-forme';

export type TypeCellule = 'n' | 's' | 'b' | 'e';

/**
 * Contenu d'une cellule tel que l'éditeur le montre : `n` sa note, `h` son lien, `m` l'étendue de la formule matricielle
 * dont elle est la première case.
 */
export type CelluleLue = { t: TypeCellule; v: string; f?: string; m?: Etendue; s?: Style; n?: string; h?: string };

/**
 * Cellule à écrire : le contenu est toujours posé ; `s`, `n` et `h` absents laissent la mise en forme, la note
 * et le lien en place, `{}` ou une chaîne vide les retirent.
 */
export type CelluleEcrite = CelluleLue;

export type FeuilleLue = {
  id: string;
  nom: string;
  masquee: boolean;
  lignes: number;
  colonnes: number;
  hauteurs: Map<number, number>;
  largeurs: Map<number, number>;
  lignesMasquees: Set<number>;
  /** Lignes que cache un filtre, sur cet écran seulement. */
  lignesFiltrees: Set<number>;
  colonnesMasquees: Set<number>;
  cellules: Map<string, CelluleLue>;
  /** Niveaux du plan (regroupement) non nuls. */
  niveauxLignes: Map<number, number>;
  niveauxColonnes: Map<number, number>;
  fusions: Plage[];
  volets: Volets;
  /** Listes de validation, bornées à l'étendue de la feuille, en forme canonique. */
  validations: ValidationLue[];
  /** Les mêmes listes telles qu'elles sont posées, sans les valeurs que leur source calcule. */
  sourcesValidations: string[];
};

const TYPES: Record<number, TypeCellule> = { 0: 'n', 1: 's', 2: 'b', 3: 'e' };

export const cle = (ligne: number, colonne: number): string => `${ligne}:${colonne}`;

export function cadre(): any | null {
  const frame = document.querySelector<HTMLIFrameElement>('iframe[name=frameEditor]');
  const win = frame?.contentWindow as any;
  return win?.Asc?.editor?.wbModel ? win : null;
}

/** Police par défaut du classeur de la feuille. */
function policeDefaut(ws: any): PoliceDefaut {
  const fn = ws?.workbook?.getDefaultFont?.();
  const fs = ws?.workbook?.getDefaultSize?.();
  return { fn: fn || POLICE_DEFAUT.fn, fs: fs || POLICE_DEFAUT.fs };
}

/** Valeur logique telle que Grolot la garde, quelle que soit la langue de l'éditeur qui la lit ou l'a écrite. */
export const logique = (valeur: string): string => (/^(VRAI|TRUE|1)$/i.test(valeur) ? 'VRAI' : 'FAUX');

const placeDe = ({ nRow, nCol }: any) => ({ r1: nRow, c1: nCol, r2: nRow, c2: nCol });

export function lireCellule(cell: any, defaut: PoliceDefaut = POLICE_DEFAUT): CelluleLue | null {
  const formule = cell.getFormula?.() || '';
  const valeur = cell.getValueWithoutFormat?.() ?? '';
  const s = cell.xfs ? lireStyle(cell.xfs, cell.getNumFormatStr?.(), defaut) : undefined;
  if (!formule && valeur === '' && !s) return null;
  const t = TYPES[cell.getType?.()] ?? 's';
  const lue: CelluleLue = { t, v: t === 'b' ? logique(cell.getValueWithoutFormat()) : String(valeur) };
  if (formule) {
    lue.f = `=${sansNoms(cell.getFormulaParsed?.(), placeDe(cell)) ?? formule}`;
    const etendue = lireEtendue(cell);
    if (etendue) lue.m = etendue;
  }
  if (s) lue.s = s;
  return lue;
}

export function feuilles(win: any): any[] {
  return [...win.Asc.editor.wbModel.aWorksheets];
}

/** Cases, et lignes, qu'un classeur garde au plus dans Grolot. */
const MAX_CELLULES = 200_000;

/**
 * Lignes et colonnes utiles d'un fichier : toutes, sauf si ses cases dépassent ce que Grolot garde. Un fichier en met
 * parfois en forme sur ses 16 384 colonnes, ou sur des milliers de lignes : ce qui déborde le plus du contenu s'arrête
 * alors à lui, et l'autre sens aussi s'il le faut encore. Quelques cases vides tout en bas (dernière ligne possible)
 * sont laissées de côté.
 */
function etendueUtile(ws: any): { lignes: number; colonnes: number } {
  const utile = { lignes: ws.getRowsCount() as number, colonnes: ws.getColsCount() as number };
  if (utile.lignes * utile.colonnes <= MAX_CELLULES) return utile;
  const comptes = { lignes: [] as number[], colonnes: [] as number[] };
  const contenu = { lignes: 0, colonnes: 0 };
  ws.getRange3(0, 0, utile.lignes - 1, utile.colonnes - 1)._foreachNoEmpty((cell: any) => {
    comptes.lignes[cell.nRow] = (comptes.lignes[cell.nRow] ?? 0) + 1;
    comptes.colonnes[cell.nCol] = (comptes.colonnes[cell.nCol] ?? 0) + 1;
    if (cell.isEmptyTextString() && !cell.isFormula()) return;
    contenu.lignes = Math.max(contenu.lignes, cell.nRow + 1);
    contenu.colonnes = Math.max(contenu.colonnes, cell.nCol + 1);
  });
  const cases = (axe: 'lignes' | 'colonnes', fin: number) =>
    comptes[axe].slice(0, fin).reduce((total, nombre) => total + nombre, 0);
  if (cases('lignes', utile.lignes) > MAX_CELLULES) {
    const enColonnes = utile.colonnes * contenu.lignes >= utile.lignes * contenu.colonnes;
    const [premier, second] = enColonnes ? (['colonnes', 'lignes'] as const) : (['lignes', 'colonnes'] as const);
    utile[premier] = contenu[premier];
    if (cases(premier, contenu[premier]) > MAX_CELLULES) utile[second] = contenu[second];
  }
  if (utile.lignes > MAX_CELLULES) {
    const derniere = comptes.lignes.slice(0, MAX_CELLULES).reduce((_, _nombre, ligne) => ligne + 1, 0);
    utile.lignes = Math.max(contenu.lignes, derniere);
  }
  return utile;
}

/**
 * Lignes et colonnes vides d'un fichier démesuré retirées du modèle, à l'ouverture seulement : l'éditeur passait
 * plusieurs secondes à les reparcourir à chaque changement. Ensuite toute la feuille se lit, quoi que l'utilisateur y
 * ajoute.
 */
export function ecarterCasesVides(win: any): void {
  for (const ws of feuilles(win)) {
    const { lignes, colonnes } = etendueUtile(ws);
    if (colonnes < ws.getColsCount()) {
      ws.cellsByCol.splice(colonnes);
      ws.setColsCount(colonnes);
    }
    const surplus = ws.getRowsCount() - lignes;
    if (surplus <= 0) continue;
    for (const memoire of [ws.rowsData, ...ws.cellsByCol]) memoire?.deleteRange(lignes, surplus);
    ws.cellsByColRowsCount = Math.min(ws.cellsByColRowsCount, lignes);
    ws.setRowsCount(lignes);
  }
}

/** Notes et liens ajoutés à leurs cellules. Une note ou un lien garde la sienne, même vide. */
function annoter(ws: any, cellules: Map<string, CelluleLue>, seules?: Set<string>): void {
  for (const [champ, annotations] of [['n', lireNotes(ws)] as const, ['h', lireLiens(ws)] as const])
    for (const [position, texte] of annotations) {
      if (seules && !seules.has(position)) continue;
      cellules.set(position, { ...(cellules.get(position) ?? { t: 's', v: '' }), [champ]: texte });
    }
}

/** Ces seules cases, telles que l'éditeur les montre. */
export function lireCases(ws: any, positions: Iterable<string>): Map<string, CelluleLue> {
  const cellules = new Map<string, CelluleLue>();
  const defaut = policeDefaut(ws);
  const seules = new Set(positions);
  for (const position of seules) {
    const [ligne, colonne] = position.split(':').map(Number);
    ws._getCellNoEmpty(ligne, colonne, (cell: any) => {
      const cellule = cell && lireCellule(cell, defaut);
      if (cellule) cellules.set(position, cellule);
    });
  }
  annoter(ws, cellules, seules);
  return cellules;
}

/** Feuille telle que l'éditeur la montre ; `win`, la fenêtre de l'éditeur, donne les limites de la grille. */
export function lireFeuille(ws: any, win: any = null): FeuilleLue {
  const lignes: number = ws.getRowsCount();
  const colonnes: number = ws.getColsCount();
  const lue: FeuilleLue = {
    id: String(ws.getId()),
    nom: ws.getName(),
    masquee: Boolean(ws.getHidden()),
    lignes,
    colonnes,
    hauteurs: new Map(),
    largeurs: new Map(),
    lignesMasquees: new Set(),
    lignesFiltrees: new Set(),
    colonnesMasquees: new Set(),
    cellules: new Map(),
    niveauxLignes: new Map(),
    niveauxColonnes: new Map(),
    fusions: lireFusions(ws),
    volets: lireVolets(ws),
    validations: [],
    sourcesValidations: sourcesValidations(win, ws),
  };
  const defaut = policeDefaut(ws);
  if (lignes && colonnes) {
    ws.getRange3(0, 0, lignes - 1, colonnes - 1)._foreachNoEmpty((cell: any) => {
      const cellule = lireCellule(cell, defaut);
      if (cellule) lue.cellules.set(cle(cell.nRow, cell.nCol), cellule);
    });
  }
  annoter(ws, lue.cellules);
  const filtree = lignesFiltrees(ws);
  for (let r = 0; r < lignes; r++) {
    const h = hauteurLigne(ws, r);
    if (h) lue.hauteurs.set(r, h);
    if (ws.getRowHidden(r)) (filtree(r) ? lue.lignesFiltrees : lue.lignesMasquees).add(r);
    const niveau = niveauLigne(ws, r);
    if (niveau) lue.niveauxLignes.set(r, niveau);
  }
  for (let c = 0; c < colonnes; c++) {
    const w = largeurColonne(ws, c);
    if (w) lue.largeurs.set(c, w);
    if (ws.getColHidden(c)) lue.colonnesMasquees.add(c);
    const niveau = niveauColonne(ws, c);
    if (niveau) lue.niveauxColonnes.set(c, niveau);
  }
  // Le moteur garde parfois une étendue plus grande que le contenu (colonne supprimée, mise en forme
  // retirée) : l'étendue retenue est celle du contenu, des tailles et des masquages.
  let derniereLigne = -1;
  let derniereColonne = -1;
  for (const position of lue.cellules.keys()) {
    const [r, c] = position.split(':').map(Number);
    derniereLigne = Math.max(derniereLigne, r);
    derniereColonne = Math.max(derniereColonne, c);
  }
  for (const r of [...lue.hauteurs.keys(), ...lue.lignesMasquees, ...lue.niveauxLignes.keys()])
    derniereLigne = Math.max(derniereLigne, r);
  for (const c of [...lue.largeurs.keys(), ...lue.colonnesMasquees, ...lue.niveauxColonnes.keys()])
    derniereColonne = Math.max(derniereColonne, c);
  // Une fusion désigne ses bornes par identifiants : ses lignes et colonnes font partie de la feuille.
  for (const p of lue.fusions) {
    derniereLigne = Math.max(derniereLigne, p.r2);
    derniereColonne = Math.max(derniereColonne, p.c2);
  }
  // Une liste de validation aussi, sauf posée jusqu'au bout de la feuille : elle s'arrête alors à son étendue.
  const max = limites(win);
  const validations = lireValidations(win, ws);
  const etendue = etendueValidations(validations, max);
  derniereLigne = Math.max(derniereLigne, etendue.ligne);
  derniereColonne = Math.max(derniereColonne, etendue.colonne);
  lue.lignes = derniereLigne + 1;
  lue.colonnes = derniereColonne + 1;
  lue.validations = canoniques(bornerValidations(validations, lue.lignes, lue.colonnes, max));
  return lue;
}

/** L'éditeur termine une action : rien n'a été écrit. */
export const EDITEUR_OCCUPE = 'editeur-occupe';

/** Exécute des écritures par l'API de construction et attend que l'affichage soit à jour. */
export function executer(win: any, fn: (api: any) => void): Promise<void> {
  const api = win.Asc.editor;
  const builder = win.AscBuilder.Cell.Api;
  return new Promise((resolve, reject) => {
    if (api.isLongAction?.() || api.canRunBuilderScript?.() === false) {
      reject(new Error(EDITEUR_OCCUPE));
      return;
    }
    api._beforeEvalCommand();
    try {
      fn(builder);
    } catch (error) {
      // L'action ouverte dans l'historique se referme aussi : sinon les suivantes s'y ajouteraient sans fin.
      api.evalCommand = false;
      api.onEndBuilderScript(() => reject(error));
      return;
    }
    const fin = () => {
      api.evalCommand = false;
      api.onEndBuilderScript(() => resolve());
    };
    if (win.AscCommon.History.Is_LastPointEmpty()) fin();
    else api._afterEvalCommand(fin);
  });
}

/**
 * Écritures venues de Grolot. La lecture seule et les protections du fichier (DPGF verrouillée par l'acheteur) visent
 * l'utilisateur, pas elles : l'éditeur les refuserait sans erreur.
 */
export function executerPourGrolot(win: any, fn: (api: any) => void): Promise<void> {
  return writeDespiteReadonly(() => executer(win, (builder) => sansProtections(win, () => fn(builder))));
}

/** Écrit aussitôt dans l'éditeur, sans rien ajouter à ce que Ctrl+Z défait ; `fn` recalcule ce qu'elle change. */
export function executerSansTrace(win: any, fn: (api: any) => void): void {
  const { History: historique } = win.AscCommon;
  historique.TurnOff();
  try {
    sansProtections(win, () => fn(win.AscBuilder.Cell.Api));
    recalculer(win);
  } finally {
    historique.TurnOn();
  }
  win.Asc.editor.wb.drawWS();
}

/** `fn` sans les protections des feuilles et du classeur, remises telles quelles ensuite. */
function sansProtections(win: any, fn: () => void): void {
  const classeur = win.Asc.editor.wbModel;
  const protections = feuilles(win).map((ws) => [ws, ws.sheetProtection] as const);
  const structure = classeur.workbookProtection;
  for (const [ws] of protections) ws.sheetProtection = null;
  classeur.workbookProtection = null;
  try {
    fn();
  } finally {
    for (const [ws, protection] of protections) ws.sheetProtection = protection;
    classeur.workbookProtection = structure;
  }
}

/** Types de contenu du moteur (`CellValueType`). */
const NOMBRE = 0;
const TEXTE = 1;
const LOGIQUE = 2;
const ERREUR = 3;

/**
 * Valeur écrite selon son type, jamais comme une saisie : saisi, le numéro « 1-2 » deviendrait une date, « 01 » le
 * nombre 1, et « 17.5 », « TRUE » ou « #VALUE! » du texte en français.
 */
function poserValeur(win: any, range: any, { t, v }: CelluleEcrite): void {
  const { CCellValue, UndoRedoData_CellValueData: Contenu } = win.AscCommonExcel;
  const poser = (contenu: object) => range.setValueData(new Contenu(null, new CCellValue(contenu)));
  if (t === 'n' && Number.isFinite(Number(v))) poser({ type: NOMBRE, number: Number(v) });
  else if (t === 'b') poser({ type: LOGIQUE, number: logique(v) === 'VRAI' ? 1 : 0 });
  else if (t === 'e') poser({ type: ERREUR, text: v });
  else if (t === 'n') range.setValue(v);
  else {
    poser({ type: TEXTE, text: v });
    // L'apostrophe de tête : sans elle, ce texte devient une formule dès que l'utilisateur le retouche.
    if (v.startsWith('=')) range._foreach((cell: any) => cell.setQuotePrefix(true));
  }
}

/**
 * Contenu d'une case, écrit dans le modèle : l'API de construction refuserait une case verrouillée, et écrirait dans la
 * case visible à la place d'une case couverte par une fusion. Une formule que l'éditeur ne sait pas lire laisse la
 * valeur enregistrée.
 */
function poserContenu(win: any, range: any, cellule: CelluleEcrite | null): void {
  if (cellule?.f && poserFormule(win, range, { f: cellule.f, v: cellule.v })) return;
  if (cellule && cellule.v !== '') poserValeur(win, range, cellule);
  else range.cleanText();
}

/** Texte affiché d'une case, gardé par l'éditeur, à relire après une écriture dans le modèle. */
function rafraichir(range: any): void {
  const ws = range.worksheet;
  ws.workbook.handlers?.trigger('cleanCellCache', ws.getId(), [range.bbox], true);
}

/**
 * Écrit une cellule : son contenu (valeur ou formule), puis sa mise en forme, sa note et son lien quand la
 * cellule les décrit ; ``null`` vide le contenu et garde le reste. Le contenu est vidé sans effacer le format :
 * une bordure ou une police que Grolot ne décrit pas reste en place. Une formule, enregistrée en anglais par Grolot,
 * est posée sans dépendre de la langue de l'éditeur (``win``). ``differee`` : son contenu viendra d'une formule
 * matricielle.
 */
export function ecrireCellule(
  win: any,
  sheet: any,
  ligne: number,
  colonne: number,
  cellule: CelluleEcrite | null,
  differee = false,
) {
  const range = sheet.GetRangeByNumber(ligne, colonne);
  if (differee && cellule?.f) reserver(range.range, cellule.f);
  else poserContenu(win, range.range, cellule);
  rafraichir(range.range);
  if (!cellule) return;
  if (cellule.s !== undefined) poserStyle(win, range, cellule.s);
  const ws = range.range.worksheet;
  if (cellule.n !== undefined) poserNote(win, ws, ligne, colonne, cellule.n);
  if (cellule.h !== undefined) poserLien(win, ws, ligne, colonne, cellule.h);
}

export type Ecriture = { ligne: number; colonne: number; cellule: CelluleEcrite };

/**
 * Écrit des cellules d'une feuille ; rend les formules matricielles, à poser une fois toutes les valeurs écrites.
 * `enAttente` : celles d'écritures précédentes, pas encore posées.
 */
export function ecrireCellules(
  win: any,
  ws: any,
  sheet: any,
  ecritures: Ecriture[],
  enAttente: Ecriture[] = [],
): Ecriture[] {
  viderRemplacees(ws, ecritures);
  const differees = casesDejaRemplies(win, ws, ecritures, enAttente);
  const aPoser = matricielles(win, ws, ecritures, differees);
  for (const { ligne, colonne } of aPoser) differees.add(cle(ligne, colonne));
  const remplie = rempliesParLeurFormule(aPoser);
  const ecrites = new Set([...ecritures, ...enAttente].map(({ ligne, colonne }) => cle(ligne, colonne)));
  const reservee = (ecriture: Ecriture) => differees.has(cle(ecriture.ligne, ecriture.colonne)) || remplie(ecriture);
  const delogees = deloger(ws, ecritures.filter(reservee), aPoser);
  for (const ecriture of ecritures) {
    const { ligne, colonne, cellule } = ecriture;
    ecrireCellule(win, sheet, ligne, colonne, cellule, reservee(ecriture));
  }
  const aReposer = delogees.filter(({ ligne, colonne }) => !ecrites.has(cle(ligne, colonne)));
  return [
    ...cederLaPlace(aPoser, ecritures),
    ...aReposer.map((e) => ({ ...e, cellule: { t: 'n', v: '', ...e.cellule } as const })),
  ];
}
