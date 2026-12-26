// Formules dynamiques (FILTRE, SEQUENCE, `=A2:A4*2`) dont le résultat change de taille : le moteur laissait des montants
// faux à l'écran.
//
// - Pendant un calcul, il note les formules qui lisent les cases gagnées ou perdues, puis oublie cette note à la fin du
//   même calcul : une somme posée dessus gardait son ancien total. Le calcul reprend tant qu'une étendue a changé.
// - Une formule réduite à une case y restait, même quand son résultat en demandait plusieurs : elle s'étend de nouveau,
//   si les cases sont libres.
// - Annuler ou rétablir rendait des cases d'une autre étendue, ou une formule gênée qui ne l'était plus.

import type { Plage } from './disposition';

const MARQUE = Symbol.for('grolot.recalcul-etendues');
/** Formules dynamiques qui se lisent l'une l'autre : chaque reprise en règle un rang. */
const REPRISES = 32;

const uneCase = (p: Plage) => p.r1 === p.r2 && p.c1 === p.c2;

/** Corrige le calcul du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerRecalculEtendues(win: any): boolean {
  const formule = win?.AscCommonExcel?.parserFormula?.prototype;
  const graphe = win?.AscCommonExcel?.DependencyGraph?.prototype;
  if (!formule?._resizeDynamicArray || !formule._checkAndHandleDynamicArraySizeChange || !graphe?.calcTree)
    return false;
  if (graphe.calcTree[MARQUE]) return true;
  let changees: { feuille: string; plage: Plage }[] = [];
  const signaler = ({ ws }: any, plage?: Plage | null) => plage && ws && changees.push({ feuille: ws.getId(), plage });

  const poser = formule._resizeDynamicArray;
  formule._resizeDynamicArray = function (this: any, nouvelle: Plage, ancienne: Plage | null) {
    if (ancienne && this.ws && this.parent) vider(this.ws, ancienne);
    poser.call(this, nouvelle, ancienne);
    signaler(this, nouvelle);
    signaler(this, ancienne);
  };

  const verifier = formule._checkAndHandleDynamicArraySizeChange;
  formule._checkAndHandleDynamicArraySizeChange = function (this: any, etendue: Plage | null, ...reste: unknown[]) {
    if (etendue && uneCase(etendue) && !(this.aca && this.ca)) {
      const voulue = etendueDe(win, this);
      if (voulue && !uneCase(voulue) && this.ws.dynamicArrayManager.isAutoExpandBBox(voulue)) {
        this._resizeDynamicArray(voulue, etendue);
        return undefined;
      }
    }
    return verifier.call(this, etendue, ...reste);
  };

  // Formules marquées « gênées » par une case occupée. Le moteur les garde à part et les repose à la saisie suivante,
  // même remplacées ou libres depuis une annulation : la première case restait seule, ou une ancienne revenait.
  const genees = new Set<any>();
  const marquer = formule.setVm;
  formule.setVm = function (this: any, marque: number | null) {
    if (marque != null) {
      genees.add(this);
      signaler(this, this.ref);
    }
    return marquer.call(this, marque);
  };

  const calculer = graphe.calcTree;
  let enCours = false;
  graphe.calcTree = function (this: any, ...args: unknown[]) {
    if (enCours || this.isLockRecal()) return calculer.apply(this, args);
    enCours = true;
    changees = [];
    try {
      const resultat = calculer.apply(this, args);
      for (const genee of genees) {
        const posee = estPosee(genee);
        if (posee && genee.aca && genee.ca) continue;
        genees.delete(genee);
        this.endListeningVolatileArray(genee.getListenerId());
        if (posee && genee.vm != null) {
          genee.setVm(null);
          signaler(genee, genee.ref);
        }
      }
      for (let reprise = 0; changees.length && reprise < REPRISES; reprise += 1) {
        const plages = changees;
        changees = [];
        for (const { feuille, plage } of plages) this.addToChangedRange(feuille, plage);
        calculer.call(this);
      }
      return resultat;
    } finally {
      enCours = false;
    }
  };
  graphe.calcTree[MARQUE] = true;
  return true;
}

/**
 * Vide les cases que la formule remplissait, tant qu'elle porte encore leur étendue : le moteur le fait après l'avoir
 * changée, et une annulation rendait alors à chaque case une formule à elle, en erreur.
 */
function vider(ws: any, { r1, r2, c1, c2 }: Plage): void {
  for (let r = r1; r <= r2; r += 1)
    for (let c = c1; c <= c2; c += 1) ws._getCell(r, c, (cellule: any) => cellule?.setValue(''));
}

/** La formule est-elle encore celle de sa case ? Annuler ou rétablir en pose une neuve. Sa case est alors à recalculer. */
function estPosee(formule: any): boolean {
  const { ws, parent } = formule;
  let posee = false;
  if (ws && parent)
    ws._getCellNoEmpty(parent.nRow, parent.nCol, (cellule: any) => {
      posee = cellule?.getFormulaParsed() === formule;
      if (posee && !(formule.aca && formule.ca)) cellule.setIsDirty(true);
    });
  return posee;
}

/** Étendue que demande le résultat d'une formule, à partir de sa case. */
function etendueDe(win: any, { value, parent }: any): Plage | null {
  const { cElementType: Type } = win.AscCommonExcel;
  const taille =
    value?.type === Type.array
      ? value.getDimensions(true)
      : value?.type === Type.cellsRange || value?.type === Type.cellsRange3D
        ? value.getDimensions()
        : null;
  if (!taille || !parent) return null;
  const { gc_nMaxRow0: derniereLigne, gc_nMaxCol0: derniereColonne } = win.AscCommon;
  return new win.Asc.Range(
    parent.nCol,
    parent.nRow,
    Math.min(parent.nCol + taille.col - 1, derniereColonne),
    Math.min(parent.nRow + taille.row - 1, derniereLigne),
  );
}
