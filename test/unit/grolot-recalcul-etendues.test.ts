import { describe, expect, it } from 'vitest';
import { installerRecalculEtendues } from '../../lib/grolot/recalcul-etendues';

class Range {
  constructor(
    public c1: number,
    public r1: number,
    public c2: number,
    public r2: number,
  ) {}
  contains(c: number, r: number) {
    return this.c1 <= c && c <= this.c2 && this.r1 <= r && r <= this.r2;
  }
  containsRange(p: Range) {
    return this.contains(p.c1, p.r1) && this.contains(p.c2, p.r2);
  }
  isEqual(p: Range) {
    return this.containsRange(p) && p.containsRange(this);
  }
}

/** Case d'une feuille : sa formule, ou sa valeur. */
type Case = { formule?: any; valeur?: string };

/**
 * Moteur réduit, une formule en ligne 1, colonne 1 : `resultats` donne la hauteur qu'elle demande à chaque passage du
 * calcul ; `journal` garde les plages signalées aux formules qui les lisent, « calcul » à chaque passage ; `videes`, les
 * cases vidées avec l'étendue que la formule portait alors, celle que garde l'historique ; `oubliees`, les formules
 * retirées de la liste des gênées ; `reposees`, les feuilles où le moteur les repose, avec les siennes ; `verrouillees`,
 * si le calcul attendait à chaque case vidée et à chaque étendue posée.
 */
function moteur(resultats: number[], { libre = true } = {}) {
  const journal: string[] = [];
  const videes: string[] = [];
  const oubliees: string[] = [];
  const reposees: string[] = [];
  const verrouillees: boolean[] = [];
  const noterVerrou = () => verrouillees.push(ws.workbook.dependencyFormulas.isLockRecal());
  class Gestion {
    auPassage?: () => void;
    allFormulasCountMap: Record<string, number> | null = null;
    constructor(public ws: any) {}
    isAutoExpandBBox() {
      return libre;
    }
    checkVm() {}
    deleteDynamicFormula(description: string) {
      this.allFormulasCountMap![description] -= 1;
    }
    getDynamicRangeByFormula(saisie: any) {
      return saisie.resultat ?? null;
    }
    recalculateVolatileArrays() {
      const siennes = Object.keys(this.ws.workbook.dependencyFormulas.getVolatileArrays());
      reposees.push(`${this.ws.getId()} : ${siennes}`);
      this.auPassage?.();
    }
  }
  class Feuille {
    cases = new Map<string, Case>();
    workbook: any;
    dynamicArrayManager = new Gestion(this);
    constructor(private id: string) {}
    getId() {
      return this.id;
    }
    cellule(nRow: number, nCol: number): any {
      const cle = `${nRow}:${nCol}`;
      const { cases } = this;
      return {
        nRow,
        nCol,
        getFormulaParsed: () => cases.get(cle)?.formule ?? null,
        setFormulaParsed: (posee: any) => cases.set(cle, { formule: posee }),
        setIsDirty: () => journal.push('à recalculer'),
        _checkDirty: () => journal.push('calculée'),
        setValue: (valeur: string) => {
          noterVerrou();
          videes.push(`${nRow} sous ${formule.ref.r1}:${formule.ref.r2}`);
          cases.set(cle, { valeur });
        },
      };
    }
    _getCellNoEmpty(r: number, c: number, suite: (cellule: any) => void) {
      suite(this.cases.has(`${r}:${c}`) ? this.cellule(r, c) : null);
    }
    _getCell(r: number, c: number, suite: (cellule: any) => void) {
      suite(this.cellule(r, c));
    }
    getRange3(r1: number, c1: number, r2: number, c2: number) {
      const bbox = new Range(c1, r1, c2, r2);
      return {
        bbox,
        _foreachNoEmpty: (suite: (cellule: any) => void) => {
          for (const cle of Array.from(this.cases.keys())) {
            const [r, c] = cle.split(':').map(Number);
            if (bbox.contains(c, r)) suite(this.cellule(r, c));
          }
        },
      };
    }
  }
  const ws = new Feuille('f');
  class parserFormula {
    ws: any = ws;
    parent = { nCol: 1, nRow: 1 };
    ref = new Range(1, 1, 1, 1);
    value: any = null;
    _resizeDynamicArray(nouvelle: Range, _ancienne: Range | null) {
      noterVerrou();
      this.ref = nouvelle;
    }
    _collapseDynamicArray(_ancienne: Range | null) {
      this.ref = new Range(1, 1, 1, 1);
    }
    vm: number | null = null;
    aca = false;
    ca = false;
    setVm(marque: number | null) {
      this.vm = marque;
    }
    setCm(_description: number | null) {}
    setDynamicRef(ref: Range) {
      this.ref = ref;
    }
    getVm() {
      return this.vm;
    }
    getListenerId() {
      return 'g';
    }
    getFormula() {
      return 'SUITE()';
    }
    getDynamicRef() {
      return this.ref;
    }
    getArrayFormulaRef() {
      return this.ref;
    }
    setArrayFormulaRef(ref: Range) {
      this.ref = ref;
    }
    /** Comme le moteur : rien si la formule tient dans une case. */
    _checkAndHandleDynamicArraySizeChange(etendue: Range) {
      if (etendue.r1 === etendue.r2) return;
      const voulue = new Range(1, 1, 1, this.value.getDimensions().row);
      if (voulue.r2 !== etendue.r2) this._resizeDynamicArray(voulue, etendue);
    }
  }
  const formule = new parserFormula();
  /** Pose la formule sur ses cases, de la ligne 1 à celle-ci. */
  const etendre = (fin: number) => {
    formule.ref = new Range(1, 1, 1, fin);
    for (let r = 1; r <= fin; r += 1) ws.cases.set(`${r}:1`, { formule });
  };
  etendre(1);
  class DependencyGraph {
    verrous = 0;
    wb = { bUndoChanges: false, bRedoChanges: false, getWorksheetById: (id: string) => (id === 'f' ? ws : null) };
    genees: Record<string, any> = {};
    getVolatileArrays() {
      return this.genees;
    }
    addToVolatileArrays(formule: any) {
      this.genees[formule.getListenerId()] = formule;
    }
    isLockRecal() {
      return this.verrous > 0;
    }
    lockRecal() {
      this.verrous += 1;
    }
    unlockRecal() {
      this.verrous -= 1;
    }
    endListeningVolatileArray(id: string) {
      delete this.genees[id];
      oubliees.push(id);
    }
    endListeningVolatile() {}
    addToChangedRange(feuille: string, p: Range) {
      journal.push(`${feuille} ${p.r1}:${p.r2}`);
    }
    calcTree(fin?: () => void) {
      if (this.verrous) return;
      journal.push('calcul');
      const row = resultats.shift();
      if (row !== undefined) {
        formule.value = { type: 'array', getDimensions: () => ({ row, col: 1 }) };
        formule._checkAndHandleDynamicArraySizeChange(formule.ref);
      }
      fin?.();
    }
  }
  class Workbook {
    checkRemoveMetadataByCmIndex(): unknown {
      return 'retirée';
    }
  }
  const graphe = new DependencyGraph();
  ws.workbook = Object.assign(graphe.wb, { dependencyFormulas: graphe });
  const win = {
    Asc: { Range, editor: { wbModel: { aWorksheets: [ws] } } },
    AscCommon: { gc_nMaxRow0: 99, gc_nMaxCol0: 9 },
    AscCommonExcel: { parserFormula, DependencyGraph, Workbook, cElementType: { array: 'array' } },
  };
  const gestion = ws.dynamicArrayManager;
  return { win, graphe, formule, etendre, ws, gestion, journal, videes, oubliees, reposees, verrouillees };
}

describe('installerRecalculEtendues', () => {
  it('reprend le calcul quand une étendue change, une seule fois si elle ne bouge plus', () => {
    const { win, graphe, formule, journal } = moteur([3, 3, 3]);
    expect(installerRecalculEtendues(win)).toBe(true);
    let fins = 0;
    graphe.calcTree(() => (fins += 1));
    expect(formule.ref).toMatchObject({ r1: 1, r2: 3 });
    expect(journal).toEqual(['calcul', 'f 1:3', 'f 1:1', 'calcul']);
    expect(fins).toBe(1);
    journal.length = 0;
    graphe.calcTree();
    expect(journal).toEqual(['calcul']);
  });

  it('laisse à une case une formule gênée par une autre', () => {
    const { win, graphe, formule, journal } = moteur([3], { libre: false });
    installerRecalculEtendues(win);
    graphe.calcTree();
    expect(formule.ref).toMatchObject({ r1: 1, r2: 1 });
    expect(journal).toEqual(['calcul']);
  });

  it('vide les anciennes cases sous leur étendue, que l’annulation rendra', () => {
    const { win, graphe, formule, etendre, videes } = moteur([1]);
    installerRecalculEtendues(win);
    etendre(3);
    graphe.calcTree();
    expect(formule.ref).toMatchObject({ r1: 1, r2: 1 });
    expect(videes).toEqual(['1 sous 1:3', '2 sous 1:3', '3 sous 1:3']);
  });

  it('retire la marque d’une formule que plus rien ne gêne, et la fait recalculer', () => {
    const { win, graphe, formule, journal, oubliees } = moteur([]);
    installerRecalculEtendues(win);
    formule.setVm(1);
    Object.assign(formule, { aca: true, ca: true });
    graphe.calcTree();
    expect([formule.vm, oubliees]).toEqual([1, []]);
    Object.assign(formule, { aca: false, ca: false });
    journal.length = 0;
    graphe.calcTree();
    expect([formule.vm, oubliees]).toEqual([null, ['g']]);
    expect(journal).toEqual(['calcul', 'à recalculer', 'calculée', 'f 1:1', 'calcul']);
  });

  it.each([
    ['entière, elle garde son étendue', [], 3],
    ['une case vidée pour une autre formule, elle repart de sa première', [2], 1],
  ])('libérée : %s', (_cas, videes, fin) => {
    const { win, graphe, formule, ws, etendre } = moteur([]);
    installerRecalculEtendues(win);
    etendre(3);
    for (const ligne of videes) ws.cases.set(`${ligne}:1`, { valeur: '' });
    formule.setVm(2);
    graphe.addToVolatileArrays(formule);
    graphe.calcTree();
    expect([formule.vm, formule.ref]).toEqual([null, new Range(1, 1, 1, fin)]);
  });

  it('oublie une formule gênée que l’annulation a remplacée', () => {
    const { win, graphe, formule, ws, oubliees } = moteur([]);
    installerRecalculEtendues(win);
    formule.setVm(1);
    Object.assign(formule, { aca: true, ca: true });
    ws.cases.set('1:1', { formule: {} });
    graphe.calcTree();
    expect([formule.vm, oubliees]).toEqual([1, ['g']]);
  });

  it('repose chaque formule gênée dans sa feuille, jamais dans celle de la saisie', () => {
    const { win, graphe, formule, ws, gestion, reposees, oubliees } = moteur([]);
    installerRecalculEtendues(win);
    const autre = { getId: () => 'autre', workbook: ws.workbook };
    const saisie = Object.assign(Object.create(Object.getPrototypeOf(gestion)), { ws: autre });
    graphe.addToVolatileArrays(formule);
    const retiree = Object.assign(Object.create(formule), { ws: autre, getListenerId: () => 'r' });
    graphe.addToVolatileArrays(retiree);
    saisie.recalculateVolatileArrays();
    expect([reposees, oubliees]).toEqual([['f : g'], ['r']]);
    expect(Object.keys(graphe.getVolatileArrays())).toEqual(['g']);
  });

  it('étend une formule gênée dès que son résultat tient, y compris quand une annulation libère sa place', () => {
    const { win, graphe, formule, gestion, journal, reposees } = moteur([]);
    installerRecalculEtendues(win);
    formule.setVm(1);
    Object.assign(formule, { aca: true, ca: true });
    gestion.auPassage = () => Object.assign(formule, { aca: false, ca: false, ref: new Range(1, 1, 1, 2) });
    journal.length = 0;
    graphe.wb.bUndoChanges = true;
    graphe.calcTree();
    expect(reposees).toEqual(['f : g']);
    expect(journal.slice(-2)).toEqual(['f 1:2', 'calcul']);
  });

  it('le calcul attend qu’une étendue ait vidé puis récrit ses cases', () => {
    const { win, graphe, etendre, verrouillees } = moteur([1]);
    installerRecalculEtendues(win);
    etendre(3);
    graphe.calcTree();
    expect(verrouillees).toEqual([true, true, true, true]);
    expect(graphe.isLockRecal()).toBe(false);
  });

  it('repose les formules gênées dans l’ordre de la feuille, pas dans celui de leur saisie', () => {
    const { win, graphe, formule, ws, gestion, reposees } = moteur([]);
    installerRecalculEtendues(win);
    const genee = (id: string, nRow: number, nCol: number) => {
      const posee = Object.assign(Object.create(formule), { parent: { nRow, nCol }, getListenerId: () => id });
      ws.cases.set(`${nRow}:${nCol}`, { formule: posee });
      graphe.addToVolatileArrays(posee);
    };
    genee('ligne 5', 5, 1);
    genee('ligne 2, colonne 4', 2, 4);
    genee('ligne 2, colonne 3', 2, 3);
    gestion.recalculateVolatileArrays();
    expect(reposees).toEqual(['f : ligne 2, colonne 3', 'f : ligne 2, colonne 4', 'f : ligne 5']);
  });

  describe('après une annulation', () => {
    /** Formule dynamique de la feuille, étendue jusqu'à la ligne `fin`, que l'annulation vient de laisser ainsi. */
    const annuler = (fin: number, cases: [ligne: number, posee: Case | null][]) => {
      const m = moteur([]);
      installerRecalculEtendues(m.win);
      m.formule.setCm(1);
      m.etendre(fin);
      for (const [ligne, posee] of cases) {
        if (posee) m.ws.cases.set(`${ligne}:1`, posee);
        else m.ws.cases.delete(`${ligne}:1`);
      }
      m.graphe.wb.bUndoChanges = true;
      m.graphe.calcTree();
      return m;
    };

    it('laisse une étendue entière', () => {
      const { videes, journal } = annuler(3, []);
      expect([videes, journal]).toEqual([[], ['calcul']]);
    });

    it.each([
      ['un texte rétabli dans une étendue venue d’ailleurs', { valeur: 'texte' }],
      ['une case vidée', null],
    ])('%s : la formule reprend sa place ou dit qu’on la lui a prise', (_cas, posee) => {
      const { videes, journal, ws } = annuler(3, [[3, posee]]);
      // Sa première case reste, calculée pendant l'annulation ; le texte aussi.
      expect(videes).toEqual(['2 sous 1:3']);
      expect(journal).toEqual(['à recalculer', 'f 1:3', 'calcul', 'à recalculer', 'calculée']);
      expect(ws.cases.get('3:1')).toEqual(posee ?? undefined);
    });

    it('la formule qui ne tient plus ne garde que sa première case', () => {
      const { win, formule, etendre, gestion, graphe } = moteur([]);
      gestion.constructor.prototype.checkVm = (saisie: any) => saisie.setVm(1);
      installerRecalculEtendues(win);
      etendre(3);
      graphe.wb.bRedoChanges = true;
      (gestion as any).checkVm(formule, new Range(1, 1, 1, 3));
      expect(formule.ref).toEqual(new Range(1, 1, 1, 1));
    });
  });

  it('garde dynamique une formule saisie quand son résultat tient dans sa case', () => {
    const { win, gestion } = moteur([]);
    installerRecalculEtendues(win);
    const saisie = (noms: (string | null)[], extra = {}) =>
      (gestion as any).getDynamicRangeByFormula({
        parent: { nCol: 4, nRow: 2 },
        isParsed: true,
        outStack: noms.map((name) => name && { name }),
        ...extra,
      });
    expect(saisie(['FILTER', null, 'IFERROR'])).toEqual(new Range(4, 2, 4, 2));
    expect(saisie(['FILTER'], { resultat: 'la sienne' })).toBe('la sienne');
    expect([saisie(['SUM']), saisie([null]), saisie(['FILTER'], { isParsed: false })]).toEqual([null, null, null]);
  });

  it('une formule qui a pris la place d’une case occupée ne garde que sa première case', () => {
    const { win, formule, etendre, gestion, videes } = moteur([]);
    let vue: unknown;
    gestion.constructor.prototype.checkVm = (saisie: any) => (vue = saisie.getDynamicRef());
    installerRecalculEtendues(win);
    etendre(3);
    (gestion as any).checkVm(formule, new Range(1, 1, 1, 4));
    // Le moteur viderait toutes les cases qu'il croit à elle, celle qu'on vient de remplir comprise.
    expect(vue).toEqual(new Range(1, 1, 1, 1));
    expect(videes).toEqual(['2 sous 1:3', '3 sous 1:3']);
    expect(formule.getDynamicRef()).toMatchObject({ r2: 3 });
  });

  it('retirer une formule d’une feuille où aucune n’a été saisie ne s’arrête pas', () => {
    const { win, gestion } = moteur([]);
    installerRecalculEtendues(win);
    expect(() => gestion.deleteDynamicFormula('d')).not.toThrow();
  });

  it('garde la description partagée des formules dynamiques', () => {
    const { win } = moteur([]);
    installerRecalculEtendues(win);
    expect(new win.AscCommonExcel.Workbook().checkRemoveMetadataByCmIndex()).toBeNull();
  });

  it('s’arrête même si deux formules se répondent sans fin', () => {
    const { win, graphe, journal } = moteur(Array.from({ length: 500 }, (_, i) => 2 + (i % 2)));
    installerRecalculEtendues(win);
    graphe.calcTree();
    expect(journal.filter((ligne) => ligne === 'calcul').length).toBeLessThan(50);
  });

  it('respecte le verrou du moteur, ne s’installe qu’une fois, et pas sur un moteur inconnu', () => {
    const { win, graphe, journal } = moteur([3]);
    expect([installerRecalculEtendues(win), installerRecalculEtendues(win)]).toEqual([true, true]);
    graphe.lockRecal();
    graphe.calcTree();
    expect(journal).toEqual([]);
    expect(installerRecalculEtendues({ AscCommonExcel: {} })).toBe(false);
    expect(installerRecalculEtendues(null)).toBe(false);
  });
});
