// Formules dynamiques (FILTRE, SEQUENCE, `=A2:A4*2`) dont le résultat change de taille : le moteur laissait des montants
// faux à l'écran.
//
// - Pendant un calcul, il note les formules qui lisent les cases gagnées ou perdues, puis oublie cette note à la fin du
//   même calcul : une somme posée dessus gardait son ancien total. Le calcul reprend tant qu'une étendue a changé.
// - Une formule réduite à une case y restait, même quand son résultat en demandait plusieurs : elle s'étend de nouveau,
//   si les cases sont libres. Saisie quand son résultat n'en demandait qu'une (`=FILTRE(…)` sans aucune ligne trouvée),
//   elle n'était même pas gardée comme dynamique.
// - Annuler ou rétablir rendait des cases d'une autre étendue, ou une formule gênée qui ne l'était plus ; à plusieurs,
//   ces formules redevenaient des formules simples.
// - Une formule gênée, reposée à la saisie suivante, s'écrivait dans la feuille de cette saisie : sur les prix d'une
//   autre feuille que la sienne.

import type { Plage } from './disposition';
import { luDynamique } from './matrices';

const MARQUE = Symbol.for('grolot.recalcul-etendues');
/** Formules dynamiques qui se lisent l'une l'autre : chaque reprise en règle un rang. */
const REPRISES = 32;

const uneCase = (p: Plage) => p.r1 === p.r2 && p.c1 === p.c2;
const estGenee = (formule: any) => Boolean(formule.aca && formule.ca);

/** Corrige le calcul du moteur chargé dans `win` ; sans effet si c'est déjà fait. */
export function installerRecalculEtendues(win: any): boolean {
  const formule = win?.AscCommonExcel?.parserFormula?.prototype;
  const graphe = win?.AscCommonExcel?.DependencyGraph?.prototype;
  const gestion = win?.Asc?.editor?.wbModel?.aWorksheets?.[0]?.dynamicArrayManager?.constructor?.prototype;
  if (!formule?._resizeDynamicArray || !formule._checkAndHandleDynamicArraySizeChange) return false;
  if (!graphe?.calcTree || !gestion?.recalculateVolatileArrays) return false;
  if (graphe[MARQUE]) return true;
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
    if (etendue && uneCase(etendue) && !estGenee(this)) {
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

  const etendueSaisie = gestion.getDynamicRangeByFormula;
  gestion.getDynamicRangeByFormula = function (this: any, saisie: any, ...reste: unknown[]) {
    const etendue = etendueSaisie.call(this, saisie, ...reste);
    if (etendue || !saisie.parent || !saisie.isParsed || !luDynamique(saisie)) return etendue;
    return new win.Asc.Range(saisie.parent.nCol, saisie.parent.nRow, saisie.parent.nCol, saisie.parent.nRow);
  };

  // Il parcourt celles de tout le classeur en n'écrivant que dans une feuille : à chaque feuille, les siennes.
  const reposer = gestion.recalculateVolatileArrays;
  gestion.recalculateVolatileArrays = function (this: any) {
    const calcul = this.ws?.workbook?.dependencyFormulas;
    for (const [ws, siennes] of geneesParFeuille(calcul)) {
      calcul.getVolatileArrays = () => siennes;
      try {
        reposer.call(ws.dynamicArrayManager);
      } finally {
        delete calcul.getVolatileArrays;
      }
    }
  };

  // Les formules dynamiques partagent une description dans le classeur, retirée quand le moteur n'en compte plus aucune.
  // Il se trompe dans ce compte pendant une annulation. Gardée sans formule, elle ne change rien ; la suivante la reprend.
  win.AscCommonExcel.Workbook.prototype.checkRemoveMetadataByCmIndex = () => null;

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
        if (posee && !estGenee(genee)) aRecalculer(genee);
        if (posee && estGenee(genee)) continue;
        genees.delete(genee);
        this.endListeningVolatileArray(genee.getListenerId());
        if (posee && genee.vm != null) {
          genee.setVm(null);
          signaler(genee, genee.ref);
        }
      }
      if (genees.size && !this.wb.bUndoChanges && !this.wb.bRedoChanges) liberer(this);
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
  graphe[MARQUE] = true;

  /** Une valeur lue ailleurs vient de changer : la formule qui tient maintenant dans ses cases libres s'étend aussitôt. */
  const liberer = (calcul: any) => {
    const encore = [...genees];
    for (const genee of encore) calcul.addToVolatileArrays(genee);
    encore[0].ws.dynamicArrayManager.recalculateVolatileArrays();
    for (const genee of encore) if (!estGenee(genee)) signaler(genee, genee.getDynamicRef());
  };
  return true;
}

/** Formules gênées du classeur, par feuille ; celles qui n'ont plus leur case sont oubliées. */
function geneesParFeuille(calcul: any): Map<any, Record<string, any>> {
  const feuilles = new Map<any, Record<string, any>>();
  for (const [id, formule] of Object.entries<any>(calcul?.getVolatileArrays?.() ?? {})) {
    if (estPosee(formule)) feuilles.set(formule.ws, { ...feuilles.get(formule.ws), [id]: formule });
    else calcul.endListeningVolatileArray(id);
  }
  return feuilles;
}

/**
 * Vide les cases que la formule remplissait, tant qu'elle porte encore leur étendue : le moteur le fait après l'avoir
 * changée, et une annulation rendait alors à chaque case une formule à elle, en erreur.
 */
function vider(ws: any, { r1, r2, c1, c2 }: Plage): void {
  for (let r = r1; r <= r2; r += 1)
    for (let c = c1; c <= c2; c += 1) ws._getCell(r, c, (cellule: any) => cellule?.setValue(''));
}

/** La formule est-elle encore celle de sa case, dans une feuille du classeur ? Annuler ou rétablir en pose une neuve. */
function estPosee(formule: any): boolean {
  const { ws, parent } = formule;
  if (!ws || !parent || ws.workbook.getWorksheetById(ws.getId()) !== ws) return false;
  let posee = false;
  ws._getCellNoEmpty(parent.nRow, parent.nCol, (cellule: any) => {
    posee = cellule?.getFormulaParsed() === formule;
  });
  return posee;
}

function aRecalculer({ ws, parent }: any): void {
  ws._getCellNoEmpty(parent.nRow, parent.nCol, (cellule: any) => cellule?.setIsDirty(true));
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
