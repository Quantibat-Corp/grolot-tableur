// Cases coupées d'une feuille et collées dans une autre : les formules qui les lisent les suivent, comme dans Excel.
//
// - Une formule qui nomme leur feuille (`='Lot 2'!A1*2`) lisait leur nouvelle place, mais toujours dans l'ancienne feuille :
//   juste à l'écran, puis fausse à la saisie suivante, à la réouverture et sur les autres postes.
// - Une formule coupée avec elles aussi, dès qu'elles étaient collées à une autre place que dans leur première feuille.
// - Coupée sans elles puis annulée, une formule sur plusieurs cases gardait le nom de sa propre feuille devant ses cases.

const MARQUE = Symbol.for('grolot.coupes-entre-feuilles');
/** Sur une référence que le moteur a fait nommer sa feuille : la même, telle qu'elle était. */
const SANS_FEUILLE = Symbol('grolot.sans-feuille');

/** Fait suivre la feuille aux formules du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerCoupesEntreFeuilles(win: any): boolean {
  const formules = win?.AscCommonExcel?.parserFormula?.prototype;
  const feuilles = win?.Asc?.editor?.wbModel?.aWorksheets?.[0]?.constructor?.prototype;
  if (!formules?.shiftCells || !formules.convertTo3DRefs || !feuilles?._moveCellsFormula) return false;
  if (formules[MARQUE]) return true;
  formules[MARQUE] = true;
  suivreLesFeuillesNommees(win, formules);
  garderLesReferencesDuBloc(win, formules, feuilles);
  return true;
}

function suivreLesFeuillesNommees(win: any, formules: any): void {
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
    return fait;
  };
}

/** Le moteur nomme l'ancienne feuille partout où une formule coupée ne lit pas le bloc, qu'il cherche à son ancienne place. */
function garderLesReferencesDuBloc(win: any, formules: any, feuilles: any): void {
  const { cell, cellsRange } = win.AscCommonExcel.cElementType;
  const { convertTo3DRefs: nommer } = formules;
  const { _moveCellsFormula: deplacer } = feuilles;
  let duBloc: number[] = [];
  feuilles._moveCellsFormula = function (this: any, cellule: any, formule: any, ...suite: any[]) {
    // Déjà déplacées avec le bloc, elles ont leurs cases dans l'autre feuille avant d'y passer elles-mêmes.
    duBloc = formule.outStack.flatMap((lue: any, rang: number) =>
      (lue.type === cell || lue.type === cellsRange) && lue.range && lue.range.worksheet !== lue.ws ? [rang] : [],
    );
    let rendue: any;
    try {
      rendue = deplacer.call(this, cellule, formule, ...suite);
    } finally {
      duBloc = [];
    }
    if (this.workbook.bUndoChanges && retirerLeNom(rendue)) rendue.setFormulaString(rendue.assemble(true));
    return rendue;
  };
  formules.convertTo3DRefs = function (this: any, ...plage: any[]) {
    const avant = [...this.outStack];
    nommer.apply(this, plage);
    for (const rang of duBloc) this.outStack[rang] = avant[rang];
    this.outStack.forEach((lue: any, rang: number) => {
      if (lue !== avant[rang]) lue[SANS_FEUILLE] = avant[rang];
    });
  };
}

/** De retour dans sa feuille, la formule n'a plus à la nommer ; vrai si elle la nommait. */
function retirerLeNom(formule: any): boolean {
  let nommait = false;
  formule.outStack.forEach((lue: any, rang: number) => {
    const avant = lue[SANS_FEUILLE];
    if (avant?.ws !== formule.ws || avant.value !== lue.value) return;
    formule.outStack[rang] = avant;
    nommait = true;
  });
  return nommait;
}
