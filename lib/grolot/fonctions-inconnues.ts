// Fonction que l'éditeur ne connaît pas (`=TOTO(A1:A3)`, une faute de frappe). Le moteur la range avec les fonctions
// ajoutées par une extension, qu'il ne calcule pas pendant une annulation : remise par Ctrl+Z, une formule sur plusieurs
// cases restait vide au lieu de `#NOM?`, et l'erreur ne se voyait plus qu'à la réouverture.

const MARQUE = Symbol.for('grolot.fonctions-inconnues');

/** Corrige le calcul du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerFonctionsInconnues(win: any): boolean {
  const excel = win?.AscCommonExcel;
  const formules = excel?.parserFormula?.prototype;
  if (!formules?.calculate) return false;
  if (formules[MARQUE]) return true;
  const { calculate: calculer } = formules;
  const ajoutee = (nom: string) => Boolean(win.Asc?.editor?.wb?.customFunctionEngine?.getFunc(nom));
  formules.calculate = function (this: any, ...args: unknown[]) {
    const { unknownOrCustomFunction: nom } = this;
    if (!nom || !excel.g_LockCustomFunctionRecalculate || ajoutee(nom)) return calculer.apply(this, args);
    excel.g_LockCustomFunctionRecalculate = false;
    try {
      return calculer.apply(this, args);
    } finally {
      excel.g_LockCustomFunctionRecalculate = true;
    }
  };
  formules[MARQUE] = true;
  return true;
}
