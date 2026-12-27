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
// - Une formule dont la place vient d'être prise vidait toutes ses anciennes cases, y compris celle qu'on venait de coller
//   dedans : la saisie était perdue. Elle ne vide plus que celles qui la portent encore.
// - Une étendue agrandie par une source changée ailleurs laissait ses nouvelles cases à l'écran quand on annulait sa saisie :
//   l'annulation ne rend que celles d'alors.
// - Une formule gênée, reposée à la saisie suivante, s'écrivait dans la feuille de cette saisie : sur les prix d'une
//   autre feuille que la sienne.

import type { Plage } from './disposition';
import { aRecalculer, estPosee, premiereCase, vider } from './etendues';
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
  if (!formule._collapseDynamicArray) return false;
  if (!graphe?.calcTree || !gestion?.recalculateVolatileArrays || !gestion.checkVm) return false;
  if (graphe[MARQUE]) return true;
  let changees: { feuille: string; plage: Plage }[] = [];
  const signaler = ({ ws }: any, plage?: Plage | null) => plage && ws && changees.push({ feuille: ws.getId(), plage });
  /** Feuilles où une étendue a changé de taille : une annulation peut y laisser des cases d'une ancienne. */
  const retaillees = new Set<string>();

  const poser = formule._resizeDynamicArray;
  formule._resizeDynamicArray = function (this: any, nouvelle: Plage, ancienne: Plage | null) {
    if (ancienne && this.ws && this.parent) vider(this, ancienne);
    if (this.ws) retaillees.add(this.ws.getId());
    poser.call(this, nouvelle, ancienne && premiereCase(win, this));
    signaler(this, nouvelle);
    signaler(this, ancienne);
  };

  const refermer = formule._collapseDynamicArray;
  formule._collapseDynamicArray = function (this: any, ancienne: Plage | null) {
    if (ancienne && this.ws && this.parent) vider(this, ancienne, true);
    refermer.call(this, null);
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

  // Marquée, elle vide ses anciennes cases sans regarder ce qu'elles portent : on ne lui laisse que la première.
  const constater = gestion.checkVm;
  gestion.checkVm = function (this: any, saisie: any, voulue: Plage | null) {
    const ancienne = saisie?.getDynamicRef();
    if (!ancienne || !voulue || saisie.getVm() != null) return constater.call(this, saisie, voulue);
    vider(saisie, ancienne, true);
    saisie.getDynamicRef = () => premiereCase(win, saisie);
    try {
      return constater.call(this, saisie, voulue);
    } finally {
      delete saisie.getDynamicRef;
    }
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

  // Dans une feuille où aucune n'a été saisie, une formule arrivée d'une autre feuille n'est pas comptée : la retirer
  // échouait, et le geste avec elle.
  const decompter = gestion.deleteDynamicFormula;
  gestion.deleteDynamicFormula = function (this: any, ...args: unknown[]) {
    this.allFormulasCountMap ??= {};
    return decompter.apply(this, args);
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
    if (this.wb.bUndoChanges || this.wb.bRedoChanges)
      for (const id of retaillees) {
        const ws = this.wb.getWorksheetById(id);
        for (const plage of ws ? viderOrphelines(ws, win.AscCommon) : []) this.addToChangedRange(id, plage);
      }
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

/** Vide les cases qui portent une étendue que sa première case n'a plus, ou plus jusqu'à elles ; rend leurs places. */
function viderOrphelines(ws: any, { gc_nMaxRow0, gc_nMaxCol0 }: any): any[] {
  const suites: { ligne: number; colonne: number; formule: any; ref: any }[] = [];
  ws.getRange3(0, 0, gc_nMaxRow0, gc_nMaxCol0)._foreachNoEmpty((cellule: any) => {
    const formule = cellule.getFormulaParsed?.();
    const ref = formule?.getArrayFormulaRef?.();
    const { nRow: ligne, nCol: colonne } = cellule;
    if (ref && (ref.r1 !== ligne || ref.c1 !== colonne)) suites.push({ ligne, colonne, formule, ref });
  });
  return suites.flatMap(({ ligne, colonne, formule, ref }) => {
    let tenue = false;
    ws._getCellNoEmpty(ref.r1, ref.c1, (premiere: any) => {
      const tete = premiere?.getFormulaParsed?.();
      const couvre = tete?.getArrayFormulaRef?.()?.contains(colonne, ligne);
      tenue = Boolean(couvre) && tete.getFormula() === formule.getFormula();
    });
    if (tenue) return [];
    ws._getCell(ligne, colonne, (cellule: any) => cellule.setValue(''));
    return [ws.getRange3(ligne, colonne, ligne, colonne).bbox];
  });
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
