// Contrôle des boucles d'une formule conditionnelle (« une condition qui lit sa propre case »), fait par le moteur à la
// lecture de chaque formule. Sur une fonction qui en imbrique une autre, comme
// `=(ROUND(IF(A1>0,A1,(A1+2)),A1))`, il s'arrêtait sur une exception : la formule ne pouvait plus être saisie, et un
// classeur de Grolot qui la contenait ne s'ouvrait pas. Un contrôle qui n'aboutit pas ne trouve pas de boucle : le
// calcul garde le sien, qui rend une référence circulaire.

const MARQUE = Symbol.for('grolot.controle-boucle');

/** Corrige le contrôle du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerControleBoucle(win: any): boolean {
  const formule = win?.AscCommonExcel?.parserFormula?.prototype;
  if (!formule?.isRecursiveCondFormula) return false;
  if (formule[MARQUE]) return true;
  const controler = formule.isRecursiveCondFormula;
  formule.isRecursiveCondFormula = function (this: any, ...args: unknown[]) {
    try {
      return controler.apply(this, args);
    } catch {
      return false;
    }
  };
  formule[MARQUE] = true;
  return true;
}
