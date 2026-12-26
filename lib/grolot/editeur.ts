// Accès au tableur OnlyOffice chargé dans le cadre « frameEditor » : lecture d'une feuille, écriture
// par l'API de construction (une écriture = un point d'historique, affiché tout de suite).

import { lireLiens, lireNotes, poserLien, poserNote } from './annotations';
import { writeDespiteReadonly } from '../onlyoffice/readonly';
import { lireFusions, lireVolets, niveauColonne, niveauLigne, type Plage, type Volets } from './disposition';
import { lireStyle, poserStyle, POLICE_DEFAUT, type PoliceDefaut, type Style } from './mise-en-forme';
import {
  bornerValidations,
  canoniques,
  etendueValidations,
  limites,
  lireValidations,
  type ValidationLue,
} from './validations';

export type { Style } from './mise-en-forme';

export type TypeCellule = 'n' | 's' | 'b' | 'e';

/** Contenu d'une cellule tel que l'éditeur le montre : `n` sa note, `h` son lien. */
export type CelluleLue = { t: TypeCellule; v: string; f?: string; s?: Style; n?: string; h?: string };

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
  colonnesMasquees: Set<number>;
  cellules: Map<string, CelluleLue>;
  /** Niveaux du plan (regroupement) non nuls. */
  niveauxLignes: Map<number, number>;
  niveauxColonnes: Map<number, number>;
  fusions: Plage[];
  volets: Volets;
  /** Listes de validation, bornées à l'étendue de la feuille, en forme canonique. */
  validations: ValidationLue[];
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

export function lireCellule(cell: any, defaut: PoliceDefaut = POLICE_DEFAUT): CelluleLue | null {
  const formule = cell.getFormula?.() || '';
  const valeur = cell.getValueWithoutFormat?.() ?? '';
  const s = cell.xfs ? lireStyle(cell.xfs, cell.getNumFormatStr?.(), defaut) : undefined;
  if (!formule && valeur === '' && !s) return null;
  const lue: CelluleLue = { t: TYPES[cell.getType?.()] ?? 's', v: String(valeur) };
  if (formule) lue.f = `=${formule}`;
  if (s) lue.s = s;
  return lue;
}

export function feuilles(win: any): any[] {
  return [...win.Asc.editor.wbModel.aWorksheets];
}

/** Feuille telle que l'éditeur la montre ; `win`, la fenêtre de l'éditeur, donne les limites de la grille. */
export function lireFeuille(ws: any, win: any = null): FeuilleLue {
  const lignes = ws.getRowsCount();
  const colonnes = ws.getColsCount();
  const lue: FeuilleLue = {
    id: String(ws.getId()),
    nom: ws.getName(),
    masquee: Boolean(ws.getHidden()),
    lignes,
    colonnes,
    hauteurs: new Map(),
    largeurs: new Map(),
    lignesMasquees: new Set(),
    colonnesMasquees: new Set(),
    cellules: new Map(),
    niveauxLignes: new Map(),
    niveauxColonnes: new Map(),
    fusions: lireFusions(ws),
    volets: lireVolets(ws),
    validations: [],
  };
  const defaut = policeDefaut(ws);
  if (lignes && colonnes) {
    ws.getRange3(0, 0, lignes - 1, colonnes - 1)._foreachNoEmpty((cell: any) => {
      const cellule = lireCellule(cell, defaut);
      if (cellule) lue.cellules.set(cle(cell.nRow, cell.nCol), cellule);
    });
  }
  // Une note ou un lien garde sa cellule, même vide.
  const annoter = (annotations: Map<string, string>, champ: 'n' | 'h') => {
    for (const [position, texte] of annotations) {
      const cellule = lue.cellules.get(position) ?? { t: 's' as const, v: '' };
      cellule[champ] = texte;
      lue.cellules.set(position, cellule);
    }
  };
  annoter(lireNotes(ws), 'n');
  annoter(lireLiens(ws), 'h');
  const hauteurDefaut = ws.getDefaultHeight?.();
  for (let r = 0; r < lignes; r++) {
    const h = ws.getRowHeight(r);
    if (hauteurDefaut && h > 0 && Math.abs(h - hauteurDefaut) > 0.01) lue.hauteurs.set(r, h);
    if (ws.getRowHidden(r)) lue.lignesMasquees.add(r);
    const niveau = niveauLigne(ws, r);
    if (niveau) lue.niveauxLignes.set(r, niveau);
  }
  for (let c = 0; c < colonnes; c++) {
    const w = ws.getColWidth(c);
    if (w > 0) lue.largeurs.set(c, w);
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

/** Séparateur décimal de la langue de l'éditeur, avec lequel il lit une saisie. */
export function separateurDecimal(win: any): string {
  return win?.AscCommon?.g_oDefaultCultureInfo?.NumberDecimalSeparator || '.';
}

/** Culture anglaise (1033) : point décimal, virgule entre les arguments d'une formule. */
const ANGLAIS = 1033;

/**
 * Exécute ``action`` avec l'éditeur réglé pour lire une formule anglaise (noms anglais, point décimal, virgule
 * entre arguments), quelle que soit sa langue, puis rend toujours les réglages de l'utilisateur, même sur une
 * exception. Même entourage que ``ApiRange.SetValue`` dans sdkjs c3931afb6, absent des versions publiées.
 */
export function enAnglais<T>(win: any, action: () => T): T {
  const culture = win?.AscCommon?.g_oDefaultCultureInfo;
  const anglais = win?.AscCommon?.g_aCultureInfos?.[ANGLAIS];
  const formules = win?.AscCommonExcel?.oFormulaLocaleInfo;
  if (!culture || !anglais || !formules) return action();
  const decimal = culture.NumberDecimalSeparator;
  const groupe = culture.NumberGroupSeparator;
  const { Parse: parse, DigitSep: digitSep } = formules;
  culture.NumberDecimalSeparator = anglais.NumberDecimalSeparator;
  culture.NumberGroupSeparator = anglais.NumberGroupSeparator;
  formules.Parse = false;
  formules.DigitSep = false;
  try {
    return action();
  } finally {
    culture.NumberDecimalSeparator = decimal;
    culture.NumberGroupSeparator = groupe;
    formules.Parse = parse;
    formules.DigitSep = digitSep;
  }
}

/**
 * Écrit une cellule : son contenu (valeur ou formule), puis sa mise en forme, sa note et son lien quand la
 * cellule les décrit ; ``null`` vide le contenu et garde le reste. Le contenu est vidé sans effacer le format :
 * une bordure ou une police que Grolot ne décrit pas reste en place. Un nombre est écrit comme on le saisirait
 * (17,5 en français) : sinon l'éditeur garde « 17.5 » comme du texte, ignoré par les formules. Une formule,
 * enregistrée en anglais par Grolot, est posée sans dépendre de la langue de l'éditeur (``win``).
 */
export function ecrireCellule(
  _builder: any,
  sheet: any,
  ligne: number,
  colonne: number,
  cellule: CelluleEcrite | null,
  separateur = '.',
  win: any = null,
) {
  const range = sheet.GetRangeByNumber(ligne, colonne);
  // Case couverte par une fusion : l'API de construction écrirait dans la case visible, à la place de son contenu.
  const fusion = range.range.hasMerged?.();
  const couverte = fusion && (fusion.r1 !== ligne || fusion.c1 !== colonne);
  const poser = (texte: string) => (couverte ? range.range.setValue(texte) : range.SetValue(texte));
  if (cellule?.f) enAnglais(win, () => poser(cellule.f!));
  else if (cellule && cellule.v !== '')
    poser(cellule.t === 'n' && separateur !== '.' ? cellule.v.replace('.', separateur) : cellule.v);
  else range.range.cleanText();
  if (!cellule) return;
  if (cellule.s !== undefined) poserStyle(win, range, cellule.s);
  const ws = range.range.worksheet;
  if (cellule.n !== undefined) poserNote(win, ws, ligne, colonne, cellule.n);
  if (cellule.h !== undefined) poserLien(win, ws, ligne, colonne, cellule.h);
}

export function feuilleBuilder(builder: any, nom: string): any {
  return builder.GetSheet(nom);
}
