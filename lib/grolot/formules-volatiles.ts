// Formules que le moteur recalcule à chaque saisie : volatiles (ALEA.TAB, INDIRECT, AUJOURDHUI), ou gênées par une case
// occupée. Il les marque (`ca`) et les écoute à part, mais retire lui-même la marque d'une formule dynamique à chacun de ses
// calculs, et ne cesse d'écouter que celles qui la portent encore : une formule effacée ou remplacée continuait de se
// calculer, et les formules qui prenaient sa place gardaient un ancien résultat, enregistré tel quel.

const MARQUE = Symbol.for('grolot.formules-volatiles');

/** La formule appelle-t-elle une fonction volatile, quoi que dise sa marque ? */
const appelleVolatile = (formule: any): boolean => Boolean(formule.outStack?.some((element: any) => element?.ca));

/** N'écoute plus à chaque saisie une formule qui n'est volatile que d'avoir été gênée. */
export function nePlusEcouter(calcul: any, formule: any): void {
  if (!appelleVolatile(formule)) calcul.endListeningVolatile(formule);
}

/** Corrige l'écoute du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerFormulesVolatiles(win: any): boolean {
  const formules = win?.AscCommonExcel?.parserFormula?.prototype;
  if (!formules?.buildDependencies || !formules.removeDependencies) return false;
  if (formules[MARQUE]) return true;
  const { buildDependencies: ecouter, removeDependencies: oublier } = formules;
  formules.buildDependencies = function (this: any, ...args: unknown[]) {
    const deja = this.isInDependencies;
    const fait = ecouter.apply(this, args);
    if (!deja && !this.ca && appelleVolatile(this)) this.wb.dependencyFormulas.startListeningVolatile(this);
    return fait;
  };
  formules.removeDependencies = function (this: any, ...args: unknown[]) {
    if (this.isInDependencies) this.wb.dependencyFormulas.endListeningVolatile(this);
    return oublier.apply(this, args);
  };
  formules[MARQUE] = true;
  return true;
}
