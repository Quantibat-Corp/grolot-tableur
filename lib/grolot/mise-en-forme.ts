// Mise en forme d'une cellule telle que Grolot l'enregistre (style `s`) : lecture dans le modèle de l'éditeur,
// comparaison et écriture complète. Une clé n'est écrite que si elle diffère du défaut de l'éditeur.
//
// Clés : b (gras), i (italique), u (souligné : true pour simple, 'double'), st (barré), color et fill (RVB hexa),
// fs (taille en points) et fn (police) quand elles diffèrent de la police par défaut du classeur, nf (format de
// nombre), ha (left, center, right, justify), va (top, center ; bottom est le défaut), wrap, indent, bd (bordures
// { t, b, l, r }, chaque côté [trait, couleur RVB], le trait au nom OOXML : thin, medium, thick, dashed, dotted,
// double, hair, mediumDashed, dashDot, mediumDashDot, dashDotDot, mediumDashDotDot, slantDashDot).

export type Trait =
  | 'thin'
  | 'medium'
  | 'thick'
  | 'dashed'
  | 'dotted'
  | 'double'
  | 'hair'
  | 'mediumDashed'
  | 'dashDot'
  | 'mediumDashDot'
  | 'dashDotDot'
  | 'mediumDashDotDot'
  | 'slantDashDot';
export type Cote = [Trait, string];
export type Bordures = { t?: Cote; b?: Cote; l?: Cote; r?: Cote };

export type Style = {
  b?: boolean;
  i?: boolean;
  u?: true | 'double';
  st?: boolean;
  color?: string;
  fill?: string;
  fs?: number;
  fn?: string;
  nf?: string;
  ha?: 'left' | 'center' | 'right' | 'justify';
  va?: 'top' | 'center' | 'bottom';
  wrap?: boolean;
  indent?: number;
  bd?: Bordures;
};

/** Police par défaut du classeur : une police égale n'est pas écrite. */
export type PoliceDefaut = { fn: string; fs: number };
export const POLICE_DEFAUT: PoliceDefaut = { fn: 'Calibri', fs: 11 };

/**
 * Clés que la première version du poste ne lisait pas : une feuille enregistrée sans aucune d'elles (ni note, ni
 * lien) a pu perdre bordures, polices et alignements verticaux, qui restent alors ceux du fichier.
 */
export const CLES_RECENTES = ['u', 'st', 'fs', 'fn', 'va', 'bd'] as const;

// Asc.c_oAscBorderStyles.
const TRAITS: Record<number, Trait> = {
  1: 'double',
  2: 'hair',
  3: 'dashDotDot',
  4: 'dashDot',
  5: 'dotted',
  6: 'dashed',
  7: 'thin',
  8: 'mediumDashDotDot',
  9: 'slantDashDot',
  10: 'mediumDashDot',
  11: 'mediumDashed',
  12: 'medium',
  13: 'thick',
};
const NUMEROS_TRAITS = Object.fromEntries(Object.entries(TRAITS).map(([n, t]) => [t, Number(n)])) as Record<
  Trait,
  number
>;
// AscCommon.align_* : Right 0, Left 1, Center 2, Justify 3.
const ALIGNEMENTS: Record<number, NonNullable<Style['ha']>> = { 0: 'right', 1: 'left', 2: 'center', 3: 'justify' };
// Asc.c_oAscVAlign : Bottom 0, Center 1, Top 4.
const VERTICAUX: Record<number, NonNullable<Style['va']>> = { 0: 'bottom', 1: 'center', 4: 'top' };
const NUMEROS_VERTICAUX: Record<NonNullable<Style['va']>, number> = { bottom: 0, center: 1, top: 4 };
// Asc.EUnderline : double 0, doubleAccounting 1, none 2, single 3, singleAccounting 4.
const SOULIGNES: Record<number, NonNullable<Style['u']>> = { 0: 'double', 1: 'double', 3: true, 4: true };
const COTES = ['t', 'b', 'l', 'r'] as const;

export function hex(rgb: number | null | undefined): string | undefined {
  if (rgb === null || rgb === undefined) return undefined;
  return rgb.toString(16).toUpperCase().padStart(6, '0');
}

function bordures(border: any): Bordures | undefined {
  if (!border) return undefined;
  const bd: Bordures = {};
  for (const cote of COTES) {
    const prop = border[cote];
    const trait = prop ? TRAITS[prop.s as number] : undefined;
    if (!trait) continue;
    bd[cote] = [trait, hex(prop.c?.getRgb?.()) ?? '000000'];
  }
  return Object.keys(bd).length ? bd : undefined;
}

/** Style d'un format de cellule du moteur (`cell.xfs`) ; `nf` est le format de nombre affiché. */
export function lireStyle(xf: any, nf: string | undefined, defaut: PoliceDefaut = POLICE_DEFAUT): Style | undefined {
  if (!xf) return undefined;
  const s: Style = {};
  const font = xf.font;
  if (font?.b) s.b = true;
  if (font?.i) s.i = true;
  const souligne = SOULIGNES[font?.u as number];
  if (souligne) s.u = souligne;
  if (font?.s) s.st = true;
  const couleur = font?.c?.getRgb?.();
  if (couleur) s.color = hex(couleur);
  if (font?.fs && Math.abs(font.fs - defaut.fs) > 0.01) s.fs = font.fs;
  if (font?.fn && font.fn !== defaut.fn) s.fn = font.fn;
  const fond = xf.fill?.bg?.()?.getRgb?.();
  if (fond !== undefined && fond !== null && xf.fill?.hasFill?.() !== false && fond !== 0xffffff) s.fill = hex(fond);
  if (nf && nf !== 'General') s.nf = nf;
  const ha = ALIGNEMENTS[xf.align?.hor as number];
  if (ha && xf.align?.hor !== null && xf.align?.hor !== undefined) s.ha = ha;
  const va = VERTICAUX[xf.align?.ver as number];
  if (va && va !== 'bottom') s.va = va;
  if (xf.align?.wrap) s.wrap = true;
  if (xf.align?.indent) s.indent = xf.align.indent;
  const bd = bordures(xf.border);
  if (bd) s.bd = bd;
  return Object.keys(s).length ? s : undefined;
}

export function styleEgal(a?: Style, b?: Style): boolean {
  const ka = Object.keys(a || {}).sort();
  const kb = Object.keys(b || {}).sort();
  if (ka.join() !== kb.join()) return false;
  return ka.every((k) => {
    const x = (a as any)[k];
    const y = (b as any)[k];
    if (k !== 'bd') return x === y;
    return COTES.every((cote) => JSON.stringify(x?.[cote] ?? null) === JSON.stringify(y?.[cote] ?? null));
  });
}

/** Une feuille enregistrée décrit-elle déjà la mise en forme fine (clés récentes, notes, liens) ? */
export function decritMiseEnForme(cellules: { s?: Style | null; n?: string | null; h?: string | null }[]): boolean {
  return cellules.some((c) => c.n || c.h || (c.s && CLES_RECENTES.some((k) => k in (c.s as Style))));
}

/**
 * Style voulu pour une cellule d'un fichier ouvert : celui de Grolot ; si la feuille enregistrée ne décrit pas
 * encore la mise en forme fine, les clés récentes du fichier sont gardées.
 */
export function styleVoulu(
  actuel: Style | undefined,
  enregistre: Style | undefined,
  decrite: boolean,
): Style | undefined {
  if (decrite) return enregistre && Object.keys(enregistre).length ? enregistre : undefined;
  const garde: Style = {};
  for (const k of CLES_RECENTES) if (actuel && k in actuel) (garde as any)[k] = (actuel as any)[k];
  const voulu = { ...garde, ...enregistre };
  return Object.keys(voulu).length ? voulu : undefined;
}

function couleur(win: any, valeur: string): any {
  const n = parseInt(valeur, 16);
  return win.AscCommonExcel.createRgbColor((n >> 16) & 255, (n >> 8) & 255, n & 255);
}

/**
 * Remplace la mise en forme d'une cellule par `s` : le format est remis au défaut (sans défusionner, sans toucher
 * aux voisines), puis chaque clé est posée par les accesseurs du moteur, qui tiennent l'historique.
 * `range` est l'ApiRange d'une cellule (`range.range` : sa plage du modèle).
 */
export function poserStyle(win: any, range: any, s: Style): void {
  const modele = range.range;
  const ws = modele.worksheet;
  const { r1, c1 } = modele.bbox;
  ws._getCell(r1, c1, (cell: any) => cell.setStyle(null));
  if (s.fn) modele.setFontname(s.fn);
  if (s.fs) modele.setFontsize(s.fs);
  if (s.b) modele.setBold(true);
  if (s.i) modele.setItalic(true);
  if (s.u) {
    const souligne = win.Asc.EUnderline;
    modele.setUnderline(s.u === 'double' ? souligne.underlineDouble : souligne.underlineSingle);
  }
  if (s.st) modele.setStrikeout(true);
  if (s.color) modele.setFontcolor(couleur(win, s.color));
  if (s.fill) modele.setFillColor(couleur(win, s.fill));
  if (s.nf) range.SetNumberFormat(s.nf);
  if (s.ha) range.SetAlignHorizontal(s.ha);
  if (s.va && s.va !== 'bottom') modele.setAlignVertical(NUMEROS_VERTICAUX[s.va]);
  if (s.wrap) modele.setWrap(true);
  if (s.indent) modele.setIndent(s.indent);
  if (s.bd && Object.keys(s.bd).length) {
    const border = new win.AscCommonExcel.Border();
    border.initDefault();
    for (const cote of COTES) {
      const valeur = s.bd[cote];
      if (!valeur || !NUMEROS_TRAITS[valeur[0]]) continue;
      const prop = new win.AscCommonExcel.BorderProp();
      prop.setStyle(NUMEROS_TRAITS[valeur[0]]);
      prop.c = couleur(win, valeur[1] || '000000');
      border[cote] = prop;
    }
    // Sur la cellule seule : la pose par plage effacerait le côté opposé des voisines.
    ws._getCell(r1, c1, (cell: any) => cell.setBorder(border));
  }
}
