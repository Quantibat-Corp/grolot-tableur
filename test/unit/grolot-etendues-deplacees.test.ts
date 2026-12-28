import { beforeEach, describe, expect, it } from 'vitest';
import { installerEtenduesDeplacees } from '../../lib/grolot/etendues-deplacees';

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
  intersection(p: Range) {
    const [c1, r1] = [Math.max(this.c1, p.c1), Math.max(this.r1, p.r1)];
    const [c2, r2] = [Math.min(this.c2, p.c2), Math.min(this.r2, p.r2)];
    return c1 <= c2 && r1 <= r2 ? new Range(c1, r1, c2, r2) : null;
  }
}

type Contenu = { formule?: Formule; valeur?: string };
const cle = (r: number, c: number) => `${r}:${c}`;

/** Formule dynamique qui remplit trois cases vers le bas avec « un », « deux » et « trois ». */
class Formule {
  Formula = 'SUITE()';
  constructor(
    public ws: Feuille,
    public parent: { nRow: number; nCol: number },
    public ref: Range,
    private cm: number | null = 1,
  ) {}
  getFormula = () => this.Formula;
  getCm = () => this.cm;
  getArrayFormulaRef = () => this.ref;
  getDynamicRef = () => (this.cm === null ? null : this.ref);
}

/** Feuille réduite : le contenu de ses cases, et le calcul qui étend une formule là où la place est libre. */
class Feuille {
  cases = new Map<string, Contenu>();
  aRecalculer = new Set<string>();
  workbook: any = null;
  dynamicArrayManager = {
    isAutoExpandBBox: ({ r1, c1, r2 }: Range) => {
      for (let r = r1 + 1; r <= r2; r += 1) {
        const { formule, valeur } = this.cases.get(cle(r, c1)) ?? {};
        if (valeur || (formule && formule.ref.r1 !== r1)) return false;
      }
      return true;
    },
  };
  getId = () => this.nom;
  constructor(private nom: string) {}

  cellule(nRow: number, nCol: number) {
    const place = cle(nRow, nCol);
    return Object.assign(Object.create(Cell.prototype), { ws: this, nRow, nCol, place });
  }
  _getCell(r: number, c: number, suite: (cellule: any) => void) {
    suite(this.cellule(r, c));
  }
  _getCellNoEmpty(r: number, c: number, suite: (cellule: any) => void) {
    suite(this.cases.has(cle(r, c)) ? this.cellule(r, c) : null);
  }
  getRange3(r1: number, c1: number, r2: number, c2: number) {
    const bbox = new Range(c1, r1, c2, r2);
    return {
      bbox,
      _foreachNoEmpty: (suite: (cellule: any) => void) => {
        for (const place of Array.from(this.cases.keys())) {
          const [r, c] = place.split(':').map(Number);
          if (bbox.contains(c, r)) suite(this.cellule(r, c));
        }
      },
    };
  }

  /** Comme le moteur : les cases passent d'une place à l'autre, la première emmène sa formule, les autres sont laissées. */
  _moveRange(depart: Range, arrivee: Range, copie: boolean, autre?: Feuille) {
    const ou = autre ?? this;
    const [bas, droite] = [arrivee.r1 - depart.r1, arrivee.c1 - depart.c1];
    const partent: [r: number, c: number, contenu: Contenu | undefined][] = [];
    for (let r = depart.r1; r <= depart.r2; r += 1)
      for (let c = depart.c1; c <= depart.c2; c += 1) {
        partent.push([r, c, this.cases.get(cle(r, c))]);
        if (!copie) this.cases.delete(cle(r, c));
      }
    for (const [r, c, contenu] of partent) {
      const place = cle(r + bas, c + droite);
      if (!contenu) ou.cases.delete(place);
      else if (contenu.formule && estTete(contenu.formule, r, c)) {
        const { c1, r1, c2, r2 } = contenu.formule.ref;
        const ref = new Range(c1 + droite, r1 + bas, c2 + droite, r2 + bas);
        const parent = { nRow: r + bas, nCol: c + droite };
        // Dans sa feuille, elle garde ses autres cases ; ailleurs, le moteur en pose une neuve dans la seule première.
        const formule =
          copie || ou !== this ? new Formule(ou, parent, ref) : Object.assign(contenu.formule, { parent, ref });
        ou.cases.set(place, { formule });
        ou.aRecalculer.add(place);
      } else ou.cases.set(place, { ...contenu });
    }
    return 'déplacé';
  }

  /** Étend les formules à recalculer. */
  calculer() {
    for (const place of this.aRecalculer) {
      const formule = this.cases.get(place)?.formule;
      if (!formule) continue;
      const { nRow, nCol } = formule.parent;
      const voulue = new Range(nCol, nRow, nCol, nRow + 2);
      if (!this.dynamicArrayManager.isAutoExpandBBox(voulue)) continue;
      formule.ref = voulue;
      for (let r = nRow; r <= nRow + 2; r += 1) this.cases.set(cle(r, nCol), { formule });
    }
    this.aRecalculer.clear();
  }

  /** Contenu d'une colonne, ligne par ligne : la valeur montrée, entre crochets quand une formule la remplit. */
  colonne(c: number, lignes = 8) {
    return Array.from({ length: lignes }, (_, r) => {
      const { formule, valeur } = this.cases.get(cle(r, c)) ?? {};
      return formule ? `[${montree(formule, r)}]` : (valeur ?? '');
    }).join(' ');
  }
}

const estTete = ({ parent }: Formule, r: number, c: number) => parent.nRow === r && parent.nCol === c;
const montree = ({ parent }: Formule, r: number) => ['un', 'deux', 'trois'][r - parent.nRow] ?? '?';

class Cell {
  ws!: Feuille;
  nRow!: number;
  nCol!: number;
  place!: string;
  getFormulaParsed() {
    return this.ws.cases.get(this.place)?.formule ?? null;
  }
  setFormulaParsed(formule: Formule) {
    this.ws.cases.set(this.place, { formule });
  }
  /** Comme le moteur : l'étendue se pose depuis sa première case, sur les cases qui existent. */
  setFormula(_texte: string, _brut: unknown, ref: Range) {
    if (ref.r1 !== this.nRow || ref.c1 !== this.nCol) return;
    const formule = new Formule(this.ws, { nRow: this.nRow, nCol: this.nCol }, ref);
    this.setFormulaParsed(formule);
    this.ws.getRange3(ref.r1, ref.c1, ref.r2, ref.c2)._foreachNoEmpty((cellule) => cellule.setFormulaParsed(formule));
  }
  setFormulaInternal() {
    const { formule } = this.ws.cases.get(this.place)!;
    this.ws.cases.set(this.place, { valeur: montree(formule!, this.nRow) });
  }
  getValueData() {
    const { formule, valeur } = this.ws.cases.get(this.place)!;
    return { value: formule ? montree(formule, this.nRow) : valeur };
  }
  setValueData({ value }: { value: string }) {
    this.ws.cases.set(this.place, { valeur: value });
  }
  setValue(texte: string, ...reste: any[]) {
    if (texte.startsWith('=')) this.setFormula(texte.slice(1), null, reste[2]);
    else this.ws.cases.set(this.place, { valeur: texte });
  }
  setIsDirty() {
    this.ws.aRecalculer.add(this.place);
  }
}

/** Deux feuilles, une formule étendue sur les lignes 1 à 3 de la colonne 1 de la première. */
function classeur() {
  const [ws, voisine] = [new Feuille('f'), new Feuille('voisine')];
  const History = {
    Transaction: 0,
    Create_NewPoint() {},
    StartTransaction() {
      this.Transaction += 1;
    },
    EndTransaction() {
      this.Transaction -= 1;
    },
  };
  /** Plages dont les lecteurs sont à recalculer, par feuille. */
  const quittees: string[] = [];
  const dependencyFormulas = {
    addToChangedRange2: (feuille: string, p: Range) => quittees.push(`${feuille} ${p.r1}:${p.r2}`),
  };
  const wbModel = { bUndoChanges: false, bRedoChanges: false, aWorksheets: [ws, voisine], dependencyFormulas };
  const pasteProcessor = {
    activeRange: '',
    _readExcelBinary(texte: string, _classeur: unknown, _entiere: boolean) {
      return texte;
    },
  };
  const win = {
    Asc: { Range, editor: { wbModel } },
    AscCommon: { History },
    AscCommonExcel: {
      Cell,
      g_clipboardExcel: { pasteProcessor },
      executeInR1C1Mode: (_mode: boolean, faire: () => void) => faire(),
      g_oRangeCache: { getAscRange: (zone: string) => new Range(...(zone.split(',').map(Number) as [0, 0, 0, 0])) },
      UndoRedoData_CellValueData: class {
        constructor(
          public formula: null,
          public value: string,
        ) {}
      },
    },
  };
  for (const feuille of [ws, voisine])
    feuille.workbook = Object.assign(wbModel, {
      getWorksheetById: (id: string) => [ws, voisine].find((autre) => autre.getId() === id),
    });
  const formule = new Formule(ws, { nRow: 1, nCol: 1 }, new Range(1, 1, 1, 3));
  for (const r of [1, 2, 3]) ws.cases.set(cle(r, 1), { formule });
  return { win, ws, voisine, formule, wbModel, pasteProcessor, History, quittees };
}

const plage = (r1: number, r2: number, c = 1) => new Range(c, r1, c, r2);

describe('installerEtenduesDeplacees', () => {
  const originaux = { deplacer: Feuille.prototype._moveRange, poser: Cell.prototype.setFormula };
  beforeEach(() => {
    delete (Feuille.prototype as any)[Symbol.for('grolot.etendues-deplacees')];
    Feuille.prototype._moveRange = originaux.deplacer;
    Cell.prototype.setFormula = originaux.poser;
  });
  const deplacer = (
    depart: Range,
    arrivee: Range,
    {
      copie = false,
      ailleurs = false,
      avant,
    }: { copie?: boolean; ailleurs?: boolean; avant?: (ws: Feuille) => void } = {},
  ) => {
    const { win, ws, voisine, History } = classeur();
    installerEtenduesDeplacees(win);
    avant?.(ws);
    expect(ws._moveRange(depart, arrivee, copie, ailleurs ? voisine : undefined)).toBe('déplacé');
    expect(History.Transaction).toBe(0);
    ws.calculer();
    voisine.calculer();
    return [ws, voisine];
  };

  it.each([
    ['sa première case emmène toute l’étendue', plage(1, 1), plage(4, 4, 2), '       ', '    [un] [deux] [trois] '],
    ['ses deux premières aussi', plage(1, 2), plage(4, 5, 2), '       ', '    [un] [deux] [trois] '],
    ['toute l’étendue', plage(1, 3), plage(4, 6, 2), '       ', '    [un] [deux] [trois] '],
    ['une du milieu part avec sa valeur', plage(2, 2), plage(5, 5, 2), ' [un] [deux] [trois]    ', '     deux  '],
    ['les deux dernières aussi', plage(2, 3), plage(5, 6, 2), ' [un] [deux] [trois]    ', '     deux trois '],
    ['celle du milieu dans sa propre étendue la gêne', plage(2, 2), plage(3, 3), ' [un]  deux    ', '       '],
    ['des cases vides sur elle : elle les reprend', plage(6, 7), plage(2, 3), ' [un] [deux] [trois]    ', '       '],
  ])('coupée : %s', (_titre, depart, arrivee, premiere, seconde) => {
    const [ws] = deplacer(depart, arrivee);
    expect([ws.colonne(1), ws.colonne(2)]).toEqual([premiere, seconde]);
  });

  it('copiée du milieu, au-dessus d’un texte : elle ne pose que sa valeur, et la formule reste', () => {
    const avant = (ws: Feuille) => {
      ws.cases.set(cle(4, 2), { valeur: 'haut' });
      ws.cases.set(cle(6, 2), { valeur: 'bas' });
    };
    const [ws] = deplacer(plage(2, 2), plage(5, 5, 2), { copie: true, avant });
    expect([ws.colonne(1), ws.colonne(2)]).toEqual([' [un] [deux] [trois]    ', '    haut deux bas ']);
  });

  it('copiée avec sa première case : l’original et la copie s’étendent chacun', () => {
    for (const ailleurs of [false, true])
      for (const [depart, arrivee] of [
        [plage(1, 1), plage(5, 5, 2)],
        [plage(1, 2), plage(5, 6, 2)],
      ]) {
        const [ws, voisine] = deplacer(depart, arrivee, { copie: true, ailleurs });
        const copie = (ailleurs ? voisine : ws).colonne(2);
        expect([ws.colonne(1), copie]).toEqual([' [un] [deux] [trois]    ', '     [un] [deux] [trois]']);
      }
  });

  it('vers une autre feuille : la formule entière, ou la valeur seule', () => {
    const [une, autre] = deplacer(plage(1, 3), plage(4, 6), { ailleurs: true });
    expect([une.colonne(1), autre.colonne(1)]).toEqual(['       ', '    [un] [deux] [trois] ']);
    expect(autre.cases.get('5:1')?.formule).toBe(autre.cases.get('4:1')?.formule);
    const [garde, recoit] = deplacer(plage(3, 3), plage(4, 4), { ailleurs: true });
    expect([garde.colonne(1), recoit.colonne(1)]).toEqual([' [un] [deux] [trois]    ', '    trois   ']);
  });

  it('ce qui lit les cases qu’elle quitte est recalculé', () => {
    const { win, ws, quittees } = classeur();
    installerEtenduesDeplacees(win);
    ws._moveRange(plage(1, 1), plage(4, 4, 2), false);
    expect(quittees).toEqual(['f 1:3']);
  });

  it('un texte collé sur elle y reste', () => {
    const avant = (ws: Feuille) => ws.cases.set(cle(6, 1), { valeur: 'texte' });
    const [ws] = deplacer(plage(6, 6), plage(2, 2), { avant });
    expect(ws.cases.get('2:1')).toEqual({ valeur: 'texte' });
  });

  it('annuler ou rétablir laisse le moteur faire, et rend l’étendue à une case qui n’existait plus', () => {
    const { win, ws, wbModel } = classeur();
    installerEtenduesDeplacees(win);
    wbModel.bRedoChanges = true;
    ws._moveRange(plage(2, 2), plage(5, 5, 2), false);
    expect(ws.colonne(1)).toBe(' [un]  [trois]    ');
    ws._getCell(2, 1, (cellule) => cellule.setFormula('SUITE()', null, plage(1, 3)));
    expect(ws.colonne(1)).toBe(' [un] [deux] [trois]    ');
    wbModel.bRedoChanges = false;
    ws.cases.delete('3:1');
    ws._getCell(3, 1, (cellule) => cellule.setFormula('SUITE()', null, plage(1, 3)));
    expect(ws.cases.has('3:1')).toBe(false);
  });

  it('au collage, une case copiée sans la première de son étendue ne garde que sa valeur', () => {
    const coller = (zone: string, entiere = false) => {
      const { win, ws, pasteProcessor } = classeur();
      delete (Feuille.prototype as any)[Symbol.for('grolot.etendues-deplacees')];
      installerEtenduesDeplacees(win);
      pasteProcessor.activeRange = zone;
      expect(pasteProcessor._readExcelBinary('lu', { aWorksheets: [ws] }, entiere)).toBe('lu');
      return ws.colonne(1);
    };
    expect(coller('1,2,1,3')).toBe(' [un] deux trois    ');
    expect(coller('1,1,1,2')).toBe(' [un] [deux] [trois]    ');
    expect(coller('1,2,1,3', true)).toBe(' [un] [deux] [trois]    ');
  });

  it('sans les fonctions du moteur qu’il corrige, il ne change rien', () => {
    expect(installerEtenduesDeplacees({})).toBe(false);
    expect(Feuille.prototype._moveRange).toBe(originaux.deplacer);
  });
});
