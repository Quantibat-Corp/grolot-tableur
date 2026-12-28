// Formules dynamiques (FILTRE, SEQUENCE, `=A2:A4*2`) dont le résultat change de taille : le moteur laissait des montants
// faux à l'écran.
//
// - Pendant un calcul, il note les formules qui lisent les cases gagnées ou perdues, puis oublie cette note à la fin du
//   même calcul : une somme posée dessus gardait son ancien total. Le calcul reprend tant qu'une étendue a changé.
// - Une formule réduite à une case y restait, même quand son résultat en demandait plusieurs : elle s'étend de nouveau,
//   si les cases sont libres. Saisie quand son résultat n'en demandait qu'une (`=FILTRE(…)` sans aucune ligne trouvée),
//   elle n'était même pas gardée comme dynamique.
// - Annuler ou rétablir rendait des cases d'une autre étendue, ou une formule gênée qui ne l'était plus ; à plusieurs,
//   ces formules redevenaient des formules simples. Un texte rétabli au milieu d'une étendue venue d'ailleurs la laissait à
//   demi montrée.
// - Une formule dont la place vient d'être prise vidait toutes ses anciennes cases, y compris celle qu'on venait de coller
//   dedans : la saisie était perdue. Elle ne vide plus que celles qui la portent encore.
// - Une étendue agrandie par une source changée ailleurs laissait ses nouvelles cases à l'écran quand on annulait sa saisie :
//   l'annulation ne rend que celles d'alors.
// - Une formule gênée, reposée à la saisie suivante, s'écrivait dans la feuille de cette saisie : sur les prix d'une
//   autre feuille que la sienne.
// - Une étendue dont une case se vidait pour en recevoir une autre gardait sa taille sur des cases vides, et son premier
//   résultat sans dire qu'elle n'avait plus la place.
// - Une étendue vide ses cases avant de les récrire : le calcul que ce vide lançait y étendait une autre formule gênée, à
//   demi sous la première. Il attend qu'elle ait fini.
// - Deux formules gênées par la même case se la disputent quand elle se libère : la première dans la feuille la prend, et
//   non la première saisie, qui change d'un poste à l'autre.
// - Une étendue qui changeait de taille, ou que plus rien ne gênait, était relue comme une saisie dans la langue de
//   l'éditeur : en français, `=SEQUENCE(A1;2;0,5)` disparaissait dès que A1 changeait.

import type { Plage } from './disposition';
import { aRecalculer, calculerMaintenant, estEntiere, estPosee, premiereCase, vider } from './etendues';
import { enReposant } from './formules';
import { nePlusEcouter } from './formules-volatiles';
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
  /** Feuilles qui portent des formules dynamiques : leurs étendues sont à revoir après une annulation. */
  const dynamiques = new Set<string>();
  const decrire = formule.setCm;
  formule.setCm = function (this: any, description: number | null) {
    if (description != null && this.ws) dynamiques.add(this.ws.getId());
    return decrire.call(this, description);
  };

  const poser = formule._resizeDynamicArray;
  formule._resizeDynamicArray = function (this: any, nouvelle: Plage, ancienne: Plage | null) {
    if (!this.ws || !this.parent) return;
    sansCalcul(this.ws.workbook.dependencyFormulas, () => {
      if (ancienne) vider(this, ancienne);
      enReposant(win, () => poser.call(this, nouvelle, ancienne && premiereCase(win, this)));
    });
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

  // Marquée, elle vide ses anciennes cases sans regarder ce qu'elles portent : on ne lui laisse que la première. Le moteur ne
  // l'y ramène qu'à la saisie suivante : pendant une annulation, elle aurait gardé une étendue déjà vidée.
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
      const { bUndoChanges, bRedoChanges } = saisie.ws.workbook;
      if ((bUndoChanges || bRedoChanges) && saisie.getVm() != null) saisie.setDynamicRef(premiereCase(win, saisie));
    }
  };

  const etendueSaisie = gestion.getDynamicRangeByFormula;
  gestion.getDynamicRangeByFormula = function (this: any, saisie: any, ...reste: unknown[]) {
    const etendue = etendueSaisie.call(this, saisie, ...reste);
    if (etendue || !saisie.parent || !saisie.isParsed || !luDynamique(saisie)) return etendue;
    return new win.Asc.Range(saisie.parent.nCol, saisie.parent.nRow, saisie.parent.nCol, saisie.parent.nRow);
  };

  // Il parcourt celles de tout le classeur en n'écrivant que dans une feuille : une par une, chacune dans la sienne.
  const reposer = gestion.recalculateVolatileArrays;
  gestion.recalculateVolatileArrays = function (this: any) {
    const calcul = this.ws?.workbook?.dependencyFormulas;
    for (const [id, genee] of geneesPosees(calcul)) {
      calcul.getVolatileArrays = () => ({ [id]: genee });
      try {
        sansCalcul(calcul, () => enReposant(win, () => reposer.call(genee.ws.dynamicArrayManager)));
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
    const entamees: any[] = [];
    if (this.wb.bUndoChanges || this.wb.bRedoChanges)
      for (const id of dynamiques) {
        const ws = this.wb.getWorksheetById(id);
        if (!ws) continue;
        const accord = accorderEtendues(ws, win.AscCommon);
        for (const plage of accord.touchees) this.addToChangedRange(id, plage);
        entamees.push(...accord.entamees);
      }
    try {
      const resultat = calculer.apply(this, args);
      // Sans attendre qu'on lise leur case : l'annulation finie, une formule gênée garderait l'étendue qu'elle n'a plus.
      for (const formule of entamees) if (estPosee(formule)) calculerMaintenant(formule);
      for (const genee of [...genees].sort(ordreDeFeuille)) {
        const posee = estPosee(genee);
        if (posee && estGenee(genee)) continue;
        genees.delete(genee);
        this.endListeningVolatileArray(genee.getListenerId());
        nePlusEcouter(this, genee);
        if (!posee) continue;
        if (genee.vm != null) {
          genee.setVm(null);
          signaler(genee, genee.ref);
          const etendue = genee.getDynamicRef();
          if (etendue && !estEntiere(genee, etendue)) genee.setDynamicRef(premiereCase(win, genee));
        }
        calculerMaintenant(genee);
      }
      if (genees.size) liberer(this);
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

/** Exécute une action qui récrit plusieurs cases ; le calcul reprend une fois qu'elles y sont toutes. */
function sansCalcul(calcul: any, action: () => void): void {
  calcul.lockRecal();
  try {
    action();
  } finally {
    calcul.unlockRecal();
  }
}

/** Le même sur tous les postes et à la réouverture. */
const ordreDeFeuille = (a: any, b: any) => a.parent.nRow - b.parent.nRow || a.parent.nCol - b.parent.nCol;

/** Formules gênées du classeur, dans l'ordre de leur feuille ; celles qui n'ont plus leur case sont oubliées. */
function geneesPosees(calcul: any): [id: string, formule: any][] {
  const toutes = Object.entries<any>(calcul?.getVolatileArrays?.() ?? {});
  for (const [id, formule] of toutes) if (!estPosee(formule)) calcul.endListeningVolatileArray(id);
  return toutes.filter(([, formule]) => estPosee(formule)).sort(([, a], [, b]) => ordreDeFeuille(a, b));
}

/**
 * Une annulation rend des cases, pas des étendues. Vide celles d'une étendue que sa première case n'a plus, ou plus jusqu'à
 * elles, et celles d'une formule dynamique dont une case porte maintenant autre chose, à recalculer. Rend ces formules
 * (``entamees``) et les places touchées.
 */
function accorderEtendues(ws: any, { gc_nMaxRow0, gc_nMaxCol0 }: any): { touchees: any[]; entamees: any[] } {
  const suites: { ligne: number; colonne: number; formule: any; ref: any }[] = [];
  const manquent = new Map<any, number>();
  ws.getRange3(0, 0, gc_nMaxRow0, gc_nMaxCol0)._foreachNoEmpty((cellule: any) => {
    const formule = cellule.getFormulaParsed?.();
    const ref = formule?.getArrayFormulaRef?.();
    if (!ref) return;
    const { nRow: ligne, nCol: colonne } = cellule;
    if (ref.r1 !== ligne || ref.c1 !== colonne) suites.push({ ligne, colonne, formule, ref });
    else if (formule.getDynamicRef?.()) manquent.set(formule, (ref.r2 - ref.r1 + 1) * (ref.c2 - ref.c1 + 1) - 1);
  });
  const orphelines = suites.flatMap(({ ligne, colonne, formule, ref }) => {
    let tenue = false;
    ws._getCellNoEmpty(ref.r1, ref.c1, (premiere: any) => {
      const tete = premiere?.getFormulaParsed?.();
      const couvre = tete?.getArrayFormulaRef?.()?.contains(colonne, ligne);
      tenue = Boolean(couvre) && tete.getFormula() === formule.getFormula();
      if (tenue && manquent.has(tete)) manquent.set(tete, manquent.get(tete)! - 1);
    });
    if (tenue) return [];
    ws._getCell(ligne, colonne, (cellule: any) => cellule.setValue(''));
    return [ws.getRange3(ligne, colonne, ligne, colonne).bbox];
  });
  const entamees = [...manquent].flatMap(([formule, nombre]) => (nombre > 0 ? [formule] : []));
  const videes = entamees.map((formule) => {
    const etendue = formule.getDynamicRef();
    // Une case qui la porte encore ferait dire au moteur que toute la place est à elle.
    vider(formule, etendue, true);
    aRecalculer(formule);
    return etendue;
  });
  return { touchees: [...orphelines, ...videes], entamees };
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
