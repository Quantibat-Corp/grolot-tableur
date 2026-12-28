import { describe, expect, it } from 'vitest';
import { installerCoupesEntreFeuilles } from '../../lib/grolot/coupes-entre-feuilles';

type Cases = [debut: number, fin: number];

/** Moteur réduit : ses références tiennent sur une colonne, et `shiftCells` déplace leurs cases sans changer leur feuille. */
function moteur() {
  const workbook = { bUndoChanges: false };
  class Worksheet {
    workbook = workbook;
    constructor(private id: string) {}
    getId() {
      return this.id;
    }
    /** Chaque référence du bloc coupé est cherchée à son ancienne place : déplacée, elle nomme l'ancienne feuille. */
    _moveCellsFormula(_cellule: object, formule: any, _parent: object, _copie: boolean, plage: object, vers: object) {
      if (workbook.bUndoChanges) {
        for (const lue of formule.outStack) if (lue.type === cElementType.cell) lue.changeSheet(this, vers);
        formule.ws = vers;
        return formule;
      }
      const copie = new parserFormula(formule.outStack.map((lue: any) => (lue.type === undefined ? lue : { ...lue })));
      copie.ws = vers;
      copie.convertTo3DRefs(plage as never);
      for (const lue of copie.outStack) if (lue.type === cElementType.cell) lue.changeSheet(this, vers);
      copie.setFormulaString(copie.assemble());
      const gardee = { formula: formule.getFormulaRaw() };
      if (History.Points.length) History.Points[History.Index].Items.push({ Data: { oOldVal: gardee } });
      return copie;
    }
  }
  const History = { Index: 0, Points: [] as { Items: any[] }[] };
  const [a, b, c] = ['a', 'b', 'c'].map((id) => new Worksheet(id));
  const cElementType = { cell: 0, cell3D: 1, cellsRange3D: 2, cellsRange: 3 };
  const lue = (type: number, ws: object, cases: Cases, reste: object = {}) => ({
    type,
    cases,
    ...(type === cElementType.cellsRange3D ? { wsFrom: ws, wsTo: ws } : { ws }),
    isSingleSheet(this: any) {
      return this.wsFrom === this.wsTo;
    },
    isValid: () => true,
    getBBox0(this: any) {
      return this.cases;
    },
    get value(): Cases {
      return cases;
    },
    changeSheet(this: any, avant: object, apres: object) {
      for (const cle of ['ws', 'wsFrom', 'wsTo']) if (this[cle] === avant) this[cle] = apres;
    },
    to3D(this: any) {
      return { ...this, type: cElementType.cell3D };
    },
    ...reste,
  });
  class parserFormula {
    ws: any = { workbook: { getWorksheetById: (id: string) => [a, b, c].find((ws) => ws.getId() === id) } };
    texte = '';
    is3D = false;
    constructor(public outStack: any[]) {}
    getFormulaRaw() {
      return this.texte;
    }
    setFormulaString(texte: string) {
      this.texte = texte;
    }
    assemble() {
      return this.outStack.map((l: any) => (typeof l === 'string' ? l : `${l.type}${l.ws.getId()}`)).join('');
    }
    shiftCells(
      _type: string,
      de: string,
      plage: { containsRange: (cases: Cases) => boolean },
      pas: number,
      _vers?: string,
    ) {
      const siennes = this.outStack.filter(
        (l) => (l.wsFrom ?? l.ws)?.getId() === de && l.cases && plage.containsRange(l.cases),
      );
      for (const { cases } of siennes) for (const i of [0, 1]) cases[i] += pas;
      return siennes.length > 0;
    }
    convertTo3DRefs(plage: { containsRange: (cases: Cases) => boolean }) {
      this.outStack = this.outStack.map((l) =>
        l.type === cElementType.cell && !plage.containsRange(l.cases) ? { ...l, type: cElementType.cell3D } : l,
      );
    }
  }
  /** Référence qui ne nomme pas sa feuille : `valeur`, son texte, dit ses cases. */
  const cRef = function (valeur: Cases, ws: object) {
    return lue(cElementType.cell, ws, [...valeur]);
  };
  class Cell {
    formulaParsed: any = null;
    /** `lues` : ce que le moteur lit du texte gardé. */
    setValueData(contenu: { lues: any[]; ws: object }) {
      this.formulaParsed = new parserFormula(contenu.lues);
      this.formulaParsed.ws = contenu.ws;
    }
  }
  const win = {
    Asc: { editor: { wbModel: { aWorksheets: [a, b, c] } } },
    AscCommon: { c_oNotifyType: { Move: 'move', Shift: 'shift' }, History },
    AscCommonExcel: { cElementType, parserFormula, Cell, cRef, cArea: cRef },
  };
  const plage = { containsRange: ([debut, fin]: Cases) => debut >= 1 && fin <= 3 };
  return { win, workbook, parserFormula, cElementType, lue, plage, feuilles: { a, b, c } };
}

const feuillesDe = (formule: any) => formule.outStack.map((l: any) => (l.wsFrom ?? l.ws)?.getId());

describe('installerCoupesEntreFeuilles', () => {
  it('une formule qui nomme la feuille suit ses cases dans l’autre, une case ou une plage', () => {
    const { win, parserFormula, cElementType, lue, plage, feuilles } = moteur();
    expect([installerCoupesEntreFeuilles(win), installerCoupesEntreFeuilles(win)]).toEqual([true, true]);
    const { cell3D, cellsRange3D } = cElementType;
    const formule = new parserFormula([
      lue(cell3D, feuilles.a, [1, 1]),
      '*',
      lue(cellsRange3D, feuilles.a, [1, 3]),
      lue(cell3D, feuilles.a, [5, 5]),
      lue(cell3D, feuilles.c, [1, 1]),
      lue(cellsRange3D, feuilles.a, [2, 4]),
    ]);
    expect(formule.shiftCells('move', 'a', plage, 7, 'b')).toBe(true);
    expect(feuillesDe(formule)).toEqual(['b', undefined, 'b', 'a', 'c', 'a']);
    expect([formule.outStack[0].cases, formule.outStack[2].cases]).toEqual([
      [8, 8],
      [8, 10],
    ]);
  });

  it('laisse la feuille d’un classeur externe, de plusieurs feuilles d’un coup, et de tout autre déplacement', () => {
    const { win, parserFormula, cElementType, lue, plage, feuilles } = moteur();
    installerCoupesEntreFeuilles(win);
    const { cell3D, cellsRange3D } = cElementType;
    const gardees = () =>
      new parserFormula([
        lue(cell3D, feuilles.a, [1, 1], { externalLink: '1' }),
        lue(cellsRange3D, feuilles.a, [1, 3], { wsTo: feuilles.c }),
      ]);
    const autre = gardees();
    autre.shiftCells('move', 'a', plage, 7, 'b');
    expect(feuillesDe(autre)).toEqual(['a', 'a']);
    const ici = new parserFormula([lue(cell3D, feuilles.a, [1, 1])]);
    ici.shiftCells('move', 'a', plage, 1);
    ici.shiftCells('move', 'a', plage, 1, 'a');
    ici.shiftCells('shift', 'a', plage, 1, 'b');
    expect(feuillesDe(ici)).toEqual(['a']);
  });

  it('une formule coupée avec les cases qu’elle lit les lit dans l’autre feuille, et nomme la première pour les autres', () => {
    const { win, parserFormula, cElementType, lue, plage, feuilles } = moteur();
    const { cell, cell3D } = cElementType;
    const { a, b } = feuilles;
    const couper = () => {
      const duBloc = lue(cell, a, [8, 8], { range: { worksheet: b } });
      const autre = lue(cell, a, [5, 5], { range: { worksheet: a } });
      const formule = new parserFormula([duBloc, '+', autre]);
      const { outStack } = a._moveCellsFormula({}, formule, {}, false, plage, b);
      return outStack.map((l: any) => (typeof l === 'string' ? l : [l.type, l.ws.getId()]));
    };
    expect(couper()).toEqual([[cell3D, 'a'], '+', [cell3D, 'a']]);
    installerCoupesEntreFeuilles(win);
    expect(couper()).toEqual([[cell, 'b'], '+', [cell3D, 'a']]);
    const seule = new parserFormula([lue(cell, a, [8, 8], { range: { worksheet: b } })]);
    seule.convertTo3DRefs(plage);
    expect(seule.outStack[0].type).toBe(cell3D);
  });

  it('suit le renommage d’une feuille dès qu’elle la nomme', () => {
    const { win, parserFormula, cElementType, lue, plage, feuilles } = moteur();
    installerCoupesEntreFeuilles(win);
    const { cell, cell3D } = cElementType;
    const { a, b } = feuilles;
    const coupee = a._moveCellsFormula({}, new parserFormula([lue(cell, a, [5, 5])]), {}, false, plage, b);
    expect([coupee.outStack[0].type, coupee.is3D]).toEqual([cell3D, true]);
    const seule = a._moveCellsFormula({}, new parserFormula(['2*3']), {}, false, plage, b);
    expect(seule.is3D).toBe(false);
    const lisait = new parserFormula([lue(cell3D, a, [1, 1])]);
    lisait.shiftCells('move', 'a', plage, 7, 'b');
    expect(lisait.is3D).toBe(true);
  });

  it('de retour dans sa feuille par Ctrl+Z, elle ne la nomme que si elle la nommait déjà', () => {
    const { win, workbook, parserFormula, cElementType, lue, plage, feuilles } = moteur();
    installerCoupesEntreFeuilles(win);
    const { cell, cell3D } = cElementType;
    const { a, b } = feuilles;
    const formule = new parserFormula([lue(cell, a, [5, 5]), '+', lue(cell3D, a, [6, 6])]);
    formule.ws = a;
    const partie = a._moveCellsFormula({}, formule, {}, false, plage, b);
    expect(partie.outStack.map((l: any) => l.type)).toEqual([cell3D, undefined, cell3D]);
    // Une ligne ajoutée au-dessus par un autre a déplacé ses cases entre-temps.
    partie.outStack[0].cases.splice(0, 2, 6, 6);
    workbook.bUndoChanges = true;
    const revenue = b._moveCellsFormula({}, partie, {}, false, plage, a);
    expect(revenue.outStack.map((l: any) => [l.type, l.cases])).toEqual([
      [cell, [6, 6]],
      [undefined, undefined],
      [cell3D, [6, 6]],
    ]);
    expect(revenue.texte).toBe(`${cell}a+${cell3D}a`);
  });

  it('le texte gardé pour Ctrl+Z nomme la feuille quittée, sauf devant les cases parties avec la formule', () => {
    const { win, workbook, parserFormula, cElementType, lue, plage, feuilles } = moteur();
    installerCoupesEntreFeuilles(win);
    const { History } = win.AscCommon;
    History.Points.push({ Items: [] });
    const { cell, cell3D } = cElementType;
    const { a, b } = feuilles;
    const duBloc = () => lue(cell, a, [8, 8], { range: { worksheet: b } });
    const autre = lue(cell, a, [5, 5], { range: { worksheet: a } });
    const formule = new parserFormula([duBloc(), '+', autre]);
    a._moveCellsFormula({}, formule, {}, false, plage, b);
    const { oOldVal: gardee } = History.Points[0].Items[0].Data;
    expect([gardee.formula, formule.outStack[2]]).toEqual([`${cell}a+${cell3D}a`, autre]);
    // Remis d'abord dans la feuille d'arrivée, il lit toujours l'autre case dans la première.
    const remise = new win.AscCommonExcel.Cell();
    remise.setValueData(Object.assign(gardee, { lues: [lue(cell, b, [1, 1]), '+', lue(cell3D, a, [5, 5])], ws: b }));
    workbook.bUndoChanges = true;
    const { outStack, texte } = b._moveCellsFormula({}, remise.formulaParsed, {}, false, plage, a);
    expect(outStack.map((l: any) => (typeof l === 'string' ? l : [l.type, l.ws.getId(), l.cases]))).toEqual([
      [cell, 'a', [1, 1]],
      '+',
      [cell, 'a', [5, 5]],
    ]);
    expect(texte).toBe(`${cell}a+${cell}a`);
    // Copiée ou déplacée dans sa feuille, elle garde son texte.
    workbook.bUndoChanges = false;
    const copiee = new parserFormula([lue(cell, a, [5, 5])]);
    a._moveCellsFormula({}, copiee, {}, true, plage, b);
    a._moveCellsFormula({}, copiee, {}, false, plage, a);
    expect(copiee.texte).toBe('');
  });

  it('ne fait rien sur un moteur inconnu', () => {
    expect([installerCoupesEntreFeuilles(null), installerCoupesEntreFeuilles({ AscCommonExcel: {} })]).toEqual([
      false,
      false,
    ]);
  });
});
