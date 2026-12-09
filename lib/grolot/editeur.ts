// Accès au tableur OnlyOffice chargé dans le cadre « frameEditor » : lecture d'une feuille, écriture
// par l'API de construction (une écriture = un point d'historique, affiché tout de suite).

export type TypeCellule = 'n' | 's' | 'b' | 'e';

export type Style = {
  b?: boolean;
  i?: boolean;
  color?: string;
  fill?: string;
  nf?: string;
  ha?: 'left' | 'center' | 'right' | 'justify';
  wrap?: boolean;
  indent?: number;
};

export type CelluleLue = { t: TypeCellule; v: string; f?: string; s?: Style };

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
};

const TYPES: Record<number, TypeCellule> = { 0: 'n', 1: 's', 2: 'b', 3: 'e' };
// Valeurs de AscCommon.align_* (Right 0, Left 1, Center 2, Justify 3).
const ALIGNEMENTS: Record<number, Style['ha']> = { 0: 'right', 1: 'left', 2: 'center', 3: 'justify' };

export const cle = (ligne: number, colonne: number): string => `${ligne}:${colonne}`;

export function cadre(): any | null {
  const frame = document.querySelector<HTMLIFrameElement>('iframe[name=frameEditor]');
  const win = frame?.contentWindow as any;
  return win?.Asc?.editor?.wbModel ? win : null;
}

function hex(rgb: number | null | undefined): string | undefined {
  if (rgb === null || rgb === undefined) return undefined;
  return rgb.toString(16).toUpperCase().padStart(6, '0');
}

function style(cell: any): Style | undefined {
  const xf = cell.xfs;
  if (!xf) return undefined;
  const s: Style = {};
  const font = xf.font;
  if (font?.b) s.b = true;
  if (font?.i) s.i = true;
  const couleur = font?.c?.getRgb?.();
  if (couleur) s.color = hex(couleur);
  const fond = xf.fill?.bg?.()?.getRgb?.();
  if (fond !== undefined && fond !== null && xf.fill?.hasFill?.() !== false && fond !== 0xffffff) s.fill = hex(fond);
  const nf = cell.getNumFormatStr?.();
  if (nf && nf !== 'General') s.nf = nf;
  const ha = ALIGNEMENTS[xf.align?.hor as number];
  if (ha && xf.align?.hor !== null && xf.align?.hor !== undefined) s.ha = ha;
  if (xf.align?.wrap) s.wrap = true;
  if (xf.align?.indent) s.indent = xf.align.indent;
  return Object.keys(s).length ? s : undefined;
}

export function lireCellule(cell: any): CelluleLue | null {
  const formule = cell.getFormula?.() || '';
  const valeur = cell.getValueWithoutFormat?.() ?? '';
  const s = style(cell);
  if (!formule && valeur === '' && !s) return null;
  const lue: CelluleLue = { t: TYPES[cell.getType?.()] ?? 's', v: String(valeur) };
  if (formule) lue.f = `=${formule}`;
  if (s) lue.s = s;
  return lue;
}

export function feuilles(win: any): any[] {
  return [...win.Asc.editor.wbModel.aWorksheets];
}

export function lireFeuille(ws: any): FeuilleLue {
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
  };
  if (lignes && colonnes) {
    ws.getRange3(0, 0, lignes - 1, colonnes - 1)._foreachNoEmpty((cell: any) => {
      const cellule = lireCellule(cell);
      if (cellule) lue.cellules.set(cle(cell.nRow, cell.nCol), cellule);
    });
  }
  const defaut = ws.getDefaultHeight?.();
  for (let r = 0; r < lignes; r++) {
    const h = ws.getRowHeight(r);
    if (defaut && h > 0 && Math.abs(h - defaut) > 0.01) lue.hauteurs.set(r, h);
    if (ws.getRowHidden(r)) lue.lignesMasquees.add(r);
  }
  for (let c = 0; c < colonnes; c++) {
    const w = ws.getColWidth(c);
    if (w > 0) lue.largeurs.set(c, w);
    if (ws.getColHidden(c)) lue.colonnesMasquees.add(c);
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
  for (const r of [...lue.hauteurs.keys(), ...lue.lignesMasquees]) derniereLigne = Math.max(derniereLigne, r);
  for (const c of [...lue.largeurs.keys(), ...lue.colonnesMasquees]) derniereColonne = Math.max(derniereColonne, c);
  lue.lignes = derniereLigne + 1;
  lue.colonnes = derniereColonne + 1;
  return lue;
}

/** Exécute des écritures par l'API de construction et attend que l'affichage soit à jour. */
export function executer(win: any, fn: (api: any) => void): Promise<void> {
  const api = win.Asc.editor;
  const builder = win.AscBuilder.Cell.Api;
  return new Promise((resolve, reject) => {
    if (api.isLongAction?.() || api.canRunBuilderScript?.() === false) {
      reject(new Error('editeur-occupe'));
      return;
    }
    api._beforeEvalCommand();
    try {
      fn(builder);
    } catch (error) {
      api.evalCommand = false;
      reject(error);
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

function rgb(builder: any, valeur: string): any {
  const n = parseInt(valeur, 16);
  return builder.CreateColorFromRGB((n >> 16) & 255, (n >> 8) & 255, n & 255);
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
 * Écrit une cellule (valeur ou formule, puis style complet) ; ``null`` la vide. Un nombre est écrit comme on
 * le saisirait (17,5 en français) : sinon l'éditeur garde « 17.5 » comme du texte, ignoré par les formules.
 * Une formule, enregistrée en anglais par Grolot, est posée sans dépendre de la langue de l'éditeur (``win``).
 */
export function ecrireCellule(
  builder: any,
  sheet: any,
  ligne: number,
  colonne: number,
  cellule: CelluleLue | null,
  separateur = '.',
  win: any = null,
) {
  const range = sheet.GetRangeByNumber(ligne, colonne);
  range.Clear();
  if (!cellule) return;
  if (cellule.f) enAnglais(win, () => range.SetValue(cellule.f));
  else if (cellule.v !== '')
    range.SetValue(cellule.t === 'n' && separateur !== '.' ? cellule.v.replace('.', separateur) : cellule.v);
  const s = cellule.s || {};
  if (s.nf) range.SetNumberFormat(s.nf);
  if (s.b) range.SetBold(true);
  if (s.i) range.SetItalic(true);
  if (s.color) range.SetFontColor(rgb(builder, s.color));
  if (s.fill) range.SetFillColor(rgb(builder, s.fill));
  if (s.ha) range.SetAlignHorizontal(s.ha);
  if (s.wrap) range.SetWrap(true);
}

export function feuilleBuilder(builder: any, nom: string): any {
  return builder.GetSheet(nom);
}
