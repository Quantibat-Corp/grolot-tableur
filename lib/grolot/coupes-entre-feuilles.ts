// Cases coupées d'une feuille et collées dans une autre : les formules qui les lisent les suivent, comme dans Excel.
//
// - Une formule qui nomme leur feuille (`='Lot 2'!A1*2`) lisait leur nouvelle place, mais toujours dans l'ancienne feuille :
//   juste à l'écran, puis fausse à la saisie suivante, à la réouverture et sur les autres postes.
// - Une formule coupée avec elles aussi, dès qu'elles étaient collées à une autre place que dans leur première feuille.
// - Coupée sans elles puis annulée, une formule sur plusieurs cases gardait le nom de sa propre feuille devant ses cases.
// - Son texte d'avant, que Ctrl+Z remet d'abord dans la feuille d'arrivée, ne nommait pas la sienne : il y lisait les cases
//   du bloc collées à cette adresse, et ne suivait ni une ligne ajoutée ni une case coupée dans la première feuille.

const MARQUE = Symbol.for('grolot.coupes-entre-feuilles');
/** Rangs des références qui ne nommaient pas leur feuille : sur la formule qui la nomme, et sur son texte gardé pour Ctrl+Z. */
const SANS_FEUILLE = Symbol('grolot.sans-feuille');

/** Fait suivre la feuille aux formules du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerCoupesEntreFeuilles(win: any): boolean {
  const formules = win?.AscCommonExcel?.parserFormula?.prototype;
  const feuilles = win?.Asc?.editor?.wbModel?.aWorksheets?.[0]?.constructor?.prototype;
  const cellules = win?.AscCommonExcel?.Cell?.prototype;
  if (!formules?.shiftCells || !formules.convertTo3DRefs || !feuilles?._moveCellsFormula || !cellules?.setValueData)
    return false;
  if (formules[MARQUE]) return true;
  formules[MARQUE] = true;
  const { cell3D, cellsRange3D } = win.AscCommonExcel.cElementType;
  /** Le moteur ne récrit au renommage d'une feuille que les formules qu'il a lues en nommer une : celle-ci en nomme une depuis. */
  const suivreLesNoms = (formule: any) => {
    if (formule.outStack.some(({ type }: any) => type === cell3D || type === cellsRange3D)) formule.is3D = true;
  };
  suivreLesFeuillesNommees(win, formules, suivreLesNoms);
  garderLesReferencesDuBloc(win, formules, feuilles, suivreLesNoms);
  const { setValueData: poser } = cellules;
  cellules.setValueData = function (this: any, contenu: any) {
    poser.call(this, contenu);
    if (contenu?.[SANS_FEUILLE] && this.formulaParsed) this.formulaParsed[SANS_FEUILLE] = contenu[SANS_FEUILLE];
  };
  return true;
}

function suivreLesFeuillesNommees(win: any, formules: any, suivreLesNoms: (formule: any) => void): void {
  const { cell3D, cellsRange3D } = win.AscCommonExcel.cElementType;
  const { shiftCells: deplacer } = formules;
  formules.shiftCells = function (this: any, type: any, de: any, plage: any, pas: any, vers: any, ...suite: any[]) {
    const change = type === win.AscCommon.c_oNotifyType.Move && vers && vers !== de;
    const parties = change
      ? this.outStack.filter((lue: any) => {
          if (lue.type !== cell3D && (lue.type !== cellsRange3D || !lue.isSingleSheet())) return false;
          if (lue.externalLink || !lue.isValid() || (lue.wsFrom ?? lue.ws).getId() !== de) return false;
          const cases = lue.getBBox0();
          return Boolean(cases) && plage.containsRange(cases);
        })
      : [];
    const fait = deplacer.call(this, type, de, plage, pas, vers, ...suite);
    if (parties.length) {
      const [depart, arrivee] = [de, vers].map((id) => this.ws.workbook.getWorksheetById(id));
      for (const lue of parties) if (this.outStack.includes(lue)) lue.changeSheet(depart, arrivee);
    }
    if (change) suivreLesNoms(this);
    return fait;
  };
}

/** Le moteur nomme l'ancienne feuille partout où une formule coupée ne lit pas le bloc, qu'il cherche à son ancienne place. */
function garderLesReferencesDuBloc(
  win: any,
  formules: any,
  feuilles: any,
  suivreLesNoms: (formule: any) => void,
): void {
  const { cell, cellsRange } = win.AscCommonExcel.cElementType;
  const { convertTo3DRefs: nommer } = formules;
  const { _moveCellsFormula: deplacer } = feuilles;
  let duBloc: number[] = [];
  feuilles._moveCellsFormula = function (this: any, cellule: any, formule: any, ...suite: any[]) {
    const { bUndoChanges: annule } = this.workbook;
    const [, copie, , vers] = suite;
    // Déjà déplacées avec le bloc, elles ont leurs cases dans l'autre feuille avant d'y passer elles-mêmes.
    duBloc = formule.outStack.flatMap((lue: any, rang: number) =>
      (lue.type === cell || lue.type === cellsRange) && lue.range && lue.range.worksheet !== lue.ws ? [rang] : [],
    );
    let rendue: any;
    try {
      if (!annule && !copie && vers !== this) garderSonTexte(win, formule, duBloc);
      rendue = deplacer.call(this, cellule, formule, ...suite);
      if (!annule && !copie && vers !== this) direSansFeuille(win, formule);
    } finally {
      duBloc = [];
    }
    if (annule && retirerLeNom(win, rendue)) rendue.setFormulaString(rendue.assemble(true));
    return rendue;
  };
  formules.convertTo3DRefs = function (this: any, ...plage: any[]) {
    const avant = [...this.outStack];
    nommer.apply(this, plage);
    for (const rang of duBloc) this.outStack[rang] = avant[rang];
    this[SANS_FEUILLE] = avant.flatMap((lue, rang) => (lue === this.outStack[rang] ? [] : [rang]));
    suivreLesNoms(this);
  };
}

/** Le texte que le moteur va garder pour Ctrl+Z nomme la feuille quittée, sauf devant les cases parties avec la formule. */
function garderSonTexte(win: any, formule: any, duBloc: readonly number[]): void {
  const { cell, cellsRange } = win.AscCommonExcel.cElementType;
  const { outStack: lues } = formule;
  const nommees: number[] = lues.flatMap(({ type }: any, rang: number) =>
    (type === cell || type === cellsRange) && !duBloc.includes(rang) ? [rang] : [],
  );
  if (!nommees.length) return;
  formule.outStack = lues.map((lue: any, rang: number) => (nommees.includes(rang) ? lue.to3D() : lue));
  formule.setFormulaString(formule.assemble(true));
  formule.outStack = lues;
  formule[SANS_FEUILLE] = nommees;
}

/** Ce texte, gardé dans le geste, dit quelles références ne nommaient pas leur feuille. */
function direSansFeuille(win: any, formule: any): void {
  const { Points: gestes, Index: rang } = win.AscCommon.History;
  const garde = gestes[rang]?.Items.at(-1)?.Data?.oOldVal;
  if (formule[SANS_FEUILLE] && garde?.formula === formule.getFormulaRaw()) garde[SANS_FEUILLE] = formule[SANS_FEUILLE];
}

/** De retour dans sa feuille, la formule n'a plus à la nommer ; vrai si elle la nommait. */
function retirerLeNom(win: any, formule: any): boolean {
  const { cElementType: types, cRef: Case, cArea: Plage } = win.AscCommonExcel;
  let nommait = false;
  for (const rang of formule[SANS_FEUILLE] ?? []) {
    const lue = formule.outStack[rang];
    const seule = lue?.type === types.cell3D;
    if (!seule && (lue?.type !== types.cellsRange3D || !lue.isSingleSheet())) continue;
    if ((lue.wsFrom ?? lue.ws) !== formule.ws || !lue.isValid()) continue;
    formule.outStack[rang] = new (seule ? Case : Plage)(lue.value, formule.ws);
    nommait = true;
  }
  return nommait;
}
