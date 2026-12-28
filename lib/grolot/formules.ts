// Formules écrites par Grolot : enregistrées en anglais, comparées et posées sans dépendre de la langue de l'éditeur.

/** Culture anglaise (1033) : point décimal, virgule entre les arguments d'une formule. */
const ANGLAIS = 1033;

/** Textes entre guillemets, noms de feuille entre apostrophes, puis tout le reste. */
const MORCEAUX = /"[^"]*"|'(?:[^']|'')*'|[^"']+|["']/g;

/** Ce que le format Excel met devant une fonction récente : `_xlfn.SEQUENCE(`. */
const PREFIXES = /_XLFN\.(?:_XLWS\.)?/g;

/** Même clé que Grolot (`cle_de_formule`), une fonction récente avec ou sans son préfixe : un agent l'écrit sans. */
export const cleDeFormule = (formule: string) =>
  formule.replace(MORCEAUX, (morceau) => {
    if (morceau.startsWith('"')) return morceau;
    const nom = morceau.length > 1 && morceau.startsWith("'");
    return nom ? morceau.slice(1, -1).replace(/''/g, "'").toUpperCase() : morceau.toUpperCase().replace(PREFIXES, '');
  });

/**
 * Même formule : la casse ne compte que dans ses textes entre guillemets, et l'éditeur retire les apostrophes d'un nom
 * de feuille qui s'en passe (`='Métré'!D8` relue `=Métré!D8`).
 */
export function memeFormule(a: string, b: string): boolean {
  return cleDeFormule(a) === cleDeFormule(b);
}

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

/** Formule enregistrée par Grolot, avec la valeur qu'elle donnait. */
export type FormuleEnregistree = { f: string; v?: string };

const NOM_INCONNU = '#NAME?';

/** Lit un tableau croisé (LIREDONNEESTABCROISDYNAMIQUE) dans un classeur qui n'en a aucun. */
function sansTableauCroise(ws: any, elements: any[]): boolean {
  if (!elements.some((element) => element?.name === 'GETPIVOTDATA')) return false;
  return !ws.workbook?.aWorksheets?.some((feuille: any) => feuille.pivotTables?.length);
}

/**
 * L'éditeur sait-il lire cette formule ? Sinon il l'ignore, et ouvre une fenêtre d'erreur devant l'utilisateur. Un nom
 * défini ou un tableau croisé du fichier d'origine manque quand le classeur s'ouvre sans lui : la formule rendrait une
 * erreur, ou un nombre faux, à la place de la valeur enregistrée.
 */
export function formuleLisible(win: any, ws: any, { f, v }: FormuleEnregistree): boolean {
  const { parserFormula: Formule, ParseResult, cElementType } = win.AscCommonExcel;
  const { FrmlWrongFunctionName, FrmlParenthesesCorrectCount } = win.Asc.c_oAscError.ID;
  return enAnglais(win, () => {
    const lecture = new ParseResult();
    const formule = new Formule(f.slice(1), null, ws);
    if (formule.parse(false, false, lecture)) {
      const noms = [cElementType.name, cElementType.name3D];
      if (v === NOM_INCONNU) return true;
      return (
        !formule.outStack.some((e: any) => noms.includes(e?.type) && !e.getDefName()) &&
        !sansTableauCroise(ws, formule.outStack)
      );
    }
    // Fonction inconnue (#NOM?) ou parenthèse manquante : il la garde.
    return [FrmlWrongFunctionName, FrmlParenthesesCorrectCount].includes(lecture.error);
  });
}

/**
 * Pose une formule en anglais, quelle que soit la langue de l'éditeur, et même au format Texte, où une saisie resterait du
 * texte. `cible` : une case ou une plage ; `etendue`, celle d'une formule sur plusieurs cases, avec `options` du moteur.
 */
export function poserEnAnglais(
  win: any,
  cible: any,
  formule: string,
  etendue: unknown = null,
  options?: unknown,
): void {
  enAnglais(win, () => cible.setValue(formule, undefined, true, etendue ?? undefined, null, options));
}

/**
 * Exécute une action du moteur qui repose elle-même des formules : il les garde en anglais, mais les relit comme une saisie,
 * dans la langue de l'éditeur, et les laisse en texte dans une case au format Texte.
 */
export function enReposant<T>(win: any, action: () => T): T {
  const cellule = win.AscCommonExcel?.Cell?.prototype;
  const poser = cellule?.setValue;
  if (!poser) return action();
  cellule.setValue = function (this: any, texte: unknown, suite: unknown, colle: unknown, ...reste: unknown[]) {
    if (!String(texte ?? '').startsWith('=')) return poser.call(this, texte, suite, colle, ...reste);
    return enAnglais(win, () => poser.call(this, texte, suite, true, ...reste));
  };
  try {
    return action();
  } finally {
    cellule.setValue = poser;
  }
}

/** Pose une formule que l'éditeur sait lire ; rend `false` sinon. */
export function poserFormule(win: any, range: any, formule: FormuleEnregistree): boolean {
  // Déjà là : un lien vers un autre classeur se garde, mais ne se relit pas.
  if (memeFormule(`=${range.getFormula()}`, formule.f)) return true;
  if (!formuleLisible(win, range.worksheet, formule)) return false;
  poserEnAnglais(win, range, formule.f);
  return true;
}

/**
 * Formules recalculées sur tout le classeur : une écriture n'évalue pas celles qui dépendent des cases écrites. Pendant
 * une action, l'éditeur remet tout recalcul à plus tard sans le dire : son verrou est levé le temps de celui-ci.
 */
export function recalculer(win: any): void {
  const classeur = win.Asc.editor.wbModel;
  const calcul = classeur.dependencyFormulas;
  const verrous = calcul.lockCounter;
  calcul.lockCounter = 0;
  try {
    classeur.calculate(win.Asc.c_oAscCalculateType.All);
  } finally {
    calcul.lockCounter = verrous;
  }
}
