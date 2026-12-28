// Cases d'une formule étendue autres que la première. Le moteur ne range la formule et son calcul que dans la première, et
// oublie ce qui les relie :
//
// - lue avant elle, une case suivante rendait l'ancien résultat, enregistré tel quel : une somme posée sur une partie de
//   l'étendue (`=SOMME(E2:E3)` sous une formule en E1) avait toujours une saisie de retard ;
// - vidée seule (étendue gênée ou réduite), elle emportait l'écoute de toute la formule, qui ne suivait plus les lignes
//   ajoutées dans ses références ni ses sources. Reposée telle quelle dans sa première case, une formule gênée la perdait
//   aussi ;
// - vidée avec elle, elle ne le disait à personne : un total posé sur une partie d'une étendue effacée ou remplacée gardait
//   son ancien montant, enregistré tel quel.

const MARQUE = Symbol.for('grolot.cases-suivantes');

/** Formule étendue dont cette case n'est pas la première. */
function suivie({ nRow, nCol, formulaParsed }: any): any {
  const etendue = formulaParsed?.getArrayFormulaRef();
  return etendue && (etendue.r1 !== nRow || etendue.c1 !== nCol) ? formulaParsed : null;
}

/** Corrige les cases du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerCasesSuivantes(win: any): boolean {
  const cases = win?.AscCommonExcel?.Cell?.prototype;
  if (!cases?._checkDirty || !cases.setFormulaInternal) return false;
  if (cases[MARQUE]) return true;
  const { _checkDirty: calculer, setFormulaInternal: poser } = cases;
  cases._checkDirty = function (this: any) {
    const formule = this.getIsDirty() && suivie(this);
    if (formule) {
      const { r1, c1 } = formule.getArrayFormulaRef();
      this.ws._getCellNoEmpty(r1, c1, (premiere: any) => {
        if (premiere?.formulaParsed === formule && premiere.getIsDirty() && !premiere.getIsCalc())
          premiere._checkDirty();
      });
    }
    return calculer.call(this);
  };
  cases.setFormulaInternal = function (this: any, nouvelle: any, ...reste: unknown[]) {
    const { formulaParsed: formule } = this;
    if (formule && formule !== nouvelle && suivie(this)) this.ws.workbook.dependencyFormulas.addToChangedCell(this);
    // Une annulation rend à chaque case sa copie de la formule : celle-là part avec sa case.
    if (!formule || (formule !== nouvelle && !suivie(this)?.checkFirstCellArray()))
      return poser.call(this, nouvelle, ...reste);
    formule.removeDependencies = () => undefined;
    try {
      return poser.call(this, nouvelle, ...reste);
    } finally {
      delete formule.removeDependencies;
    }
  };
  cases[MARQUE] = true;
  return true;
}
