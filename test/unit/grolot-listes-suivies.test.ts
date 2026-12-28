import { describe, expect, it } from 'vitest';
import { detacherLesListes, installerListesSuivies } from '../../lib/grolot/listes-suivies';

const GENRES = [
  'AddRows',
  'RemoveRows',
  'AddCols',
  'RemoveCols',
  'ShiftCellsRight',
  'ShiftCellsBottom',
  'ShiftCellsLeft',
  'ShiftCellsTop',
  'SetTopLeftCell',
  'DataValidationAdd',
  'DataValidationChange',
  'DataValidationDelete',
];
const types = Object.fromEntries(
  ['Unknown', ...GENRES.map((nom) => `Worksheet_${nom}`)].map((nom, rang) => [`historyitem_${nom}`, rang]),
);
const [LIGNES, COLONNES] = [4, 3];
const [DERNIERE_LIGNE, DERNIERE_COLONNE] = [99, 9];

class Range {
  constructor(
    public c1: number,
    public r1: number,
    public c2: number,
    public r2: number,
  ) {}
  clone() {
    return new Range(this.c1, this.r1, this.c2, this.r2);
  }
  containsRange({ c1, r1, c2, r2 }: Range) {
    return this.c1 <= c1 && c2 <= this.c2 && this.r1 <= r1 && r2 <= this.r2;
  }
}

let numero = 0;
class Liste {
  liee = false;
  formula1: { text: string };
  constructor(
    public ranges: Range[],
    texte = '"Oui,Non"',
    public Id = `liste ${(numero += 1)}`,
  ) {
    this.formula1 = { text: texte };
  }
  clone(memeId?: boolean) {
    return new Liste(
      this.ranges.map((plage) => plage.clone()),
      this.formula1.text,
      memeId ? this.Id : undefined,
    );
  }
  _init() {
    this.liee = true;
  }
}

/** Moteur réduit : les lignes seules y bougent, et le rejeu d'un geste passe par les vues sans toucher aux listes. */
function moteur() {
  const [feuille, cellule] = [{}, {}];
  const decalees: unknown[] = [];
  class CDataValidations {
    elems: Liste[] = [];
    add(_ws: unknown, liste: Liste) {
      this.elems.push(liste);
    }
    change(_ws: unknown, ancienne: Liste, suivante: Liste) {
      suivante.Id = ancienne.Id;
      this.elems = this.elems.map((liste) => (liste === ancienne ? suivante : liste));
    }
  }
  class Worksheet {
    dataValidations = new CDataValidations();
    constructor(private id: string) {}
    getId() {
      return this.id;
    }
    addDataValidation(liste: Liste) {
      this.dataValidations.add(this, liste);
    }
    clearDataValidation([{ r1, r2 }]: Range[]) {
      this.poser((plage) => [
        ...(plage.r1 < r1 ? [new Range(plage.c1, plage.r1, plage.c2, Math.min(plage.r2, r1 - 1))] : []),
        ...(plage.r2 > r2 ? [new Range(plage.c1, Math.max(plage.r1, r2 + 1), plage.c2, plage.r2)] : []),
      ]);
    }
    shiftDataValidation(ajout: boolean, genre: number, { r1, r2, c1, c2 }: Range, ...reste: unknown[]) {
      decalees.push([this.id, ajout, genre, { r1, r2, c1, c2 }, ...reste]);
      if (genre !== LIGNES) return;
      const nombre = r2 - r1 + 1;
      this.poser((plage) => {
        if (ajout) {
          const [haut, bas] = [plage.r1 >= r1 ? nombre : 0, plage.r2 >= r1 ? nombre : 0];
          return [new Range(plage.c1, plage.r1 + haut, plage.c2, plage.r2 + bas)];
        }
        const apres = (rang: number, bout: number) => (rang > r2 ? rang - nombre : rang < r1 ? rang : r1 + bout);
        const [haut, bas] = [apres(plage.r1, 0), apres(plage.r2, -1)];
        return haut > bas ? [] : [new Range(plage.c1, haut, plage.c2, bas)];
      });
    }
    private poser(suite: (plage: Range) => Range[]) {
      for (const liste of this.dataValidations.elems) liste.ranges = liste.ranges.flatMap(suite);
      this.dataValidations.elems = this.dataValidations.elems.filter(({ ranges }) => ranges.length);
    }
  }
  class WorksheetView {
    model;
    constructor(id: string) {
      this.model = new Worksheet(id);
    }
    shiftCellWatches(...args: unknown[]) {
      return args.length;
    }
  }
  const vues = new Map(['f', 'g'].map((id) => [id, new WorksheetView(id)]));
  const rejouer = (annuler: boolean) => (geste: any) => {
    for (const { Type, SheetId, Data } of annuler ? geste.Items.toReversed() : geste.Items) {
      const ajout = Type === types.historyitem_Worksheet_AddRows;
      if (!ajout && Type !== types.historyitem_Worksheet_RemoveRows) continue;
      const plage = new Range(0, Data.from, DERNIERE_COLONNE, Data.to);
      vues.get(SheetId)!.shiftCellWatches(annuler ? !ajout : ajout, LIGNES, plage);
    }
    if (geste.illisible) throw new Error('geste illisible');
    return 'rejoué';
  };
  const History = { private_UndoPoint: rejouer(true), RedoExecute: rejouer(false) };
  const win = {
    Asc: {
      Range,
      editor: { isDocumentLoadComplete: true },
      c_oAscInsertOptions: { InsertColumns: COLONNES, InsertRows: LIGNES },
      c_oAscDeleteOptions: { DeleteColumns: COLONNES, DeleteRows: LIGNES },
    },
    AscCH: types,
    AscCommon: { History, gc_nMaxRow0: DERNIERE_LIGNE, gc_nMaxCol0: DERNIERE_COLONNE },
    AscCommonExcel: {
      Worksheet,
      WorksheetView,
      CDataValidations,
      g_oUndoRedoWorksheet: feuille,
      g_oUndoRedoCell: cellule,
    },
  };
  const item = (nom: string, SheetId = 'f', Data: any = { from: 5, to: 5 }, Class = feuille) => ({
    Class,
    SheetId,
    Type: types[`historyitem_${nom}`],
    Data,
  });
  const ws = vues.get('f')!.model;
  const montrees = () =>
    ws.dataValidations.elems.map(({ Id, ranges }) => [Id, ...ranges.map(({ r1, r2 }) => `${r1}-${r2}`)]);
  return { win, History, item, cellule, decalees, vues, ws, montrees };
}

const F = new Set(['f']);
const liste = (r1: number, r2: number, texte?: string) => new Liste([new Range(2, r1, 2, r2)], texte);

describe('listes reçues pendant que des gestes attendent', () => {
  it('leurs gestes n’en gardent que le reste', () => {
    const { win, item, cellule } = moteur();
    const [ligne, texte] = [item('Worksheet_AddRows'), item('Worksheet_DataValidationAdd', 'f', {}, cellule)];
    const ajoutee = { Items: [ligne, item('Worksheet_DataValidationChange'), texte] };
    const autre = { Items: [item('Worksheet_DataValidationAdd', 'g')] };
    const retiree = { Items: [item('Unknown'), item('Worksheet_DataValidationDelete')] };
    const gestes = [...autre.Items];
    expect(detacherLesListes(win, [ajoutee, autre, retiree], F)).toEqual(new Set([retiree]));
    expect([ajoutee.Items, autre.Items]).toEqual([[ligne, texte], gestes]);
  });

  it('un geste qui n’a fait que défiler avec sa liste ne dit plus rien', () => {
    const { win, item } = moteur();
    const geste = { Items: [item('Worksheet_SetTopLeftCell'), item('Worksheet_DataValidationAdd')] };
    expect(detacherLesListes(win, [geste], F)).toEqual(new Set([geste]));
  });

  it('sans liste reçue, rien ne change', () => {
    const { win, item } = moteur();
    const geste = { Items: [item('Worksheet_DataValidationAdd')] };
    expect(detacherLesListes(win, [geste], new Set())).toEqual(new Set());
    expect(geste.Items).toHaveLength(1);
  });

  it('elles suivent les lignes que ces gestes déplacent, dans leur feuille seulement', () => {
    const { win, History, item, decalees } = moteur();
    expect([installerListesSuivies(win), installerListesSuivies(win)]).toEqual([true, true]);
    const avant = { Items: [item('Worksheet_AddRows'), item('Worksheet_AddRows', 'g')] };
    const apres = { Items: [item('Worksheet_AddRows')] };
    detacherLesListes(win, [avant], F);
    detacherLesListes(win, [avant], new Set(['h']));
    expect([History.private_UndoPoint(avant), History.RedoExecute(avant), History.private_UndoPoint(apres)]).toEqual([
      'rejoué',
      'rejoué',
      'rejoué',
    ]);
    const bande = { r1: 5, r2: 5, c1: 0, c2: 9 };
    expect(decalees).toEqual([
      ['f', false, LIGNES, bande, false],
      ['f', true, LIGNES, bande, false],
    ]);
  });

  it('une ligne ou une colonne retirée depuis une case décale les listes de toute la feuille', () => {
    const { win, decalees, vues } = moteur();
    installerListesSuivies(win);
    const { model } = vues.get('g')!;
    model.shiftDataValidation(false, LIGNES, new Range(2, 5, 2, 6), true);
    model.shiftDataValidation(false, COLONNES, new Range(2, 5, 3, 5), true);
    model.shiftDataValidation(false, 2, new Range(2, 5, 3, 5), true);
    expect(decalees).toEqual([
      ['g', false, LIGNES, { r1: 5, r2: 6, c1: 0, c2: 9 }, true],
      ['g', false, COLONNES, { r1: 0, r2: 99, c1: 2, c2: 3 }, true],
      ['g', false, 2, { r1: 5, r2: 5, c1: 2, c2: 3 }, true],
    ]);
  });

  it('un geste en échec ne laisse rien au suivant, ni un déplacement fait hors d’un geste', () => {
    const { win, History, item, decalees, vues } = moteur();
    installerListesSuivies(win);
    const illisible = { Items: [item('Worksheet_AddRows')], illisible: true };
    detacherLesListes(win, [illisible], F);
    expect(() => History.private_UndoPoint(illisible)).toThrow('geste illisible');
    expect(decalees).toHaveLength(1);
    expect(vues.get('f')!.shiftCellWatches(true, LIGNES, new Range(0, 2, 0, 2))).toBe(3);
    expect(decalees).toHaveLength(1);
  });

  it('un moteur qu’on ne connaît pas reste tel quel', () => {
    expect(installerListesSuivies({})).toBe(false);
    const { win } = moteur();
    expect(
      installerListesSuivies({ ...win, AscCommonExcel: { ...win.AscCommonExcel, CDataValidations: undefined } }),
    ).toBe(false);
  });
});

describe('listes des lignes qu’un geste a retirées', () => {
  /** Lignes 5 et 6 retirées : `avant`, les listes qu'avait la feuille ; `ws` montre celles d'après. */
  const retirer = (avant: Liste[]) => {
    const scene = moteur();
    installerListesSuivies(scene.win);
    const donnees = { from: 5, to: 6 };
    const changements = avant.map((une) =>
      scene.item('Worksheet_DataValidationChange', 'f', { from: une.clone(true) }),
    );
    const geste = { Items: [...changements, scene.item('Worksheet_RemoveRows', 'f', donnees)] };
    scene.ws.dataValidations.elems = avant;
    scene.ws.shiftDataValidation(false, LIGNES, new Range(0, 5, 9, 6));
    detacherLesListes(scene.win, [geste], new Set(), F);
    return { ...scene, geste, donnees };
  };

  it.each([
    ['au milieu', 2, 9],
    ['au début', 5, 9],
    ['à la fin', 2, 6],
    ['juste au-dessus d’elles', 2, 4],
    ['juste au-dessous d’elles', 7, 9],
  ])('la liste reprend ses bornes, %s', (_nom, r1, r2) => {
    const une = liste(r1, r2);
    const { History, geste, montrees } = retirer([une]);
    const apres = montrees();
    for (let fois = 0; fois < 2; fois += 1) {
      History.private_UndoPoint(geste);
      expect(montrees()).toEqual([[une.Id, `${r1}-${r2}`]]);
      History.RedoExecute(geste);
      expect(montrees()).toEqual(apres);
    }
  });

  it('une liste partie avec elles revient, sauf si elle lit des cases d’après sa place', () => {
    const { History, geste, ws } = retirer([liste(5, 6), liste(5, 6, '$A$1:$A$3'), liste(5, 6, 'A1:A3')]);
    expect(ws.dataValidations.elems).toEqual([]);
    History.private_UndoPoint(geste);
    expect(ws.dataValidations.elems.map(({ formula1 }) => formula1.text)).toEqual(['"Oui,Non"', '$A$1:$A$3']);
  });

  it('celles que Grolot a reposées entre-temps gardent la leur, et la rendue rejoint la même', () => {
    const { win, History, geste, ws, montrees } = retirer([liste(2, 9)]);
    const [reposee, autre] = [liste(2, 7), liste(1, 1, '"A,B"')];
    ws.dataValidations.elems = [reposee, autre];
    detacherLesListes(win, [geste], F);
    History.private_UndoPoint(geste);
    expect(montrees()).toEqual([
      [reposee.Id, '2-9'],
      [autre.Id, '1-1'],
    ]);
  });

  it('refait, il retient ce que les lignes portent alors', () => {
    const { History, geste, ws, montrees } = retirer([liste(2, 9)]);
    History.private_UndoPoint(geste);
    const posee = liste(5, 5, '"A,B"');
    ws.dataValidations.elems = [posee];
    History.RedoExecute(geste);
    expect(montrees()).toEqual([]);
    History.private_UndoPoint(geste);
    expect(montrees()).toEqual([[expect.any(String), '5-5']]);
    expect(ws.dataValidations.elems[0].formula1.text).toBe('"A,B"');
  });

  it('une liste de plusieurs plages quitte celles qui partent', () => {
    const { win, ws, montrees } = moteur();
    installerListesSuivies(win);
    const une = new Liste([new Range(2, 1, 2, 2), new Range(2, 5, 2, 6)]);
    ws.dataValidations.elems = [une];
    // Le moteur la gardait entière quand le reste ne bougeait pas.
    ws.shiftDataValidation(false, 2, new Range(0, 5, 9, 6));
    expect(montrees()).toEqual([[une.Id, '1-2']]);
  });
});

describe('liste qui lit des cases', () => {
  it('se lie à sa feuille dès qu’elle est posée ou changée, pas pendant l’ouverture', () => {
    const { win, ws } = moteur();
    installerListesSuivies(win);
    const [posee, suite, ouverte] = [liste(1, 2, '$A$1:$A$3'), liste(1, 4, '$A$1:$A$3'), liste(7, 8, '$A$1:$A$3')];
    ws.addDataValidation(posee);
    ws.dataValidations.change(ws, posee, suite);
    win.Asc.editor.isDocumentLoadComplete = false;
    ws.addDataValidation(ouverte);
    expect([posee.liee, suite.liee, ouverte.liee]).toEqual([true, true, false]);
  });
});
