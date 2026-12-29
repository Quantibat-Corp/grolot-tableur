import { describe, expect, it } from 'vitest';
import { suivreLesCoupes, type Recrite } from '../../lib/grolot/coupes-suivies';
import { referencesRecrites } from '../../lib/grolot/references';

class Range {
  constructor(
    public c1: number,
    public r1: number,
    public c2: number,
    public r2: number,
  ) {}
}

type Feuille = { getId: () => string; getName: () => string };

const nomDe = (r: number, c: number) => `${String.fromCharCode(65 + c)}${r + 1}`;

/** Référence d'une formule : une case ou une plage, d'une feuille nommée ou non. */
class Lue {
  constructor(
    public type: number,
    public ws: Feuille,
    public plage: Range,
  ) {}
  isValid = () => true;
  isSingleSheet = () => true;
  getBBox0 = () => this.plage;
  toString() {
    const { r1, r2, c1, c2 } = this.plage;
    const cases = r1 === r2 && c1 === c2 ? nomDe(r1, c1) : `${nomDe(r1, c1)}:${nomDe(r2, c2)}`;
    return this.type > 1 ? `${this.ws.getName()}!${cases}` : cases;
  }
}

/** Moteur réduit : une formule fait suivre ses cases et ses plages, sans guillemets ni `$`. */
function moteur() {
  const [cellule, feuille, classeur, etendue] = [{}, {}, {}, {}];
  const noms = new Map([
    ['a', 'A'],
    ['b', 'B'],
  ]);
  const feuilles: Feuille[] = [...noms.keys()].map((id) => ({ getId: () => id, getName: () => noms.get(id)! }));
  const parNom = (nom: string) => feuilles.find((f) => f.getName().toLowerCase() === nom.toLowerCase());
  const parId = (id: string) => feuilles.find((f) => f.getId() === id);
  const cElementType = { cell: 0, cellsRange: 1, cell3D: 2, cellsRange3D: 3 };
  class parserFormula {
    outStack: (Lue | string)[] = [];
    constructor(
      public texte: string,
      _parent: null,
      public ws: Feuille,
    ) {}
    parse() {
      if (this.texte.includes('ILLISIBLE')) return false;
      const [LETTRE, CHIFFRE] = ['([A-Z])', '(\\d+)'];
      const parts = this.texte.split(new RegExp(`((?:\\w+!)?\\b[A-Z]\\d+(?::[A-Z]\\d+)?\\b)`));
      this.outStack = parts.map((part, rang) => {
        if (rang % 2 === 0) return part;
        const [, nom, c1, l1, c2 = c1, l2 = l1] = part.match(
          new RegExp(`^(?:(\\w+)!)?${LETTRE}${CHIFFRE}(?::${LETTRE}${CHIFFRE})?$`),
        )!;
        const [colonne, ligne] = [(c: string) => c.charCodeAt(0) - 65, (l: string) => Number(l) - 1];
        const ws = nom ? parNom(nom) : this.ws;
        if (!ws) throw new Error(`feuille ${nom} inconnue`);
        const type = (nom ? 2 : 0) + (part.includes(':') ? 1 : 0);
        return new Lue(type, ws, new Range(colonne(c1), ligne(l1), colonne(c2), ligne(l2)));
      });
      return true;
    }
    shiftCells(_avis: string, de: string, plage: Range, pas: { row: number; col: number }, vers: string) {
      this.outStack = this.outStack.map((lue) => {
        if (typeof lue === 'string' || lue.ws.getId() !== de) return lue;
        const { r1, r2, c1, c2 } = lue.plage;
        if (r1 < plage.r1 || r2 > plage.r2 || c1 < plage.c1 || c2 > plage.c2) return lue;
        const type = vers === de || lue.type > 1 ? lue.type : lue.type + 2;
        return new Lue(type, parId(vers)!, new Range(c1 + pas.col, r1 + pas.row, c2 + pas.col, r2 + pas.row));
      });
    }
    assemble() {
      return this.outStack.join('');
    }
  }
  class CellBase {
    constructor(
      public row: number,
      public col: number,
    ) {}
  }
  const AscCH = {
    historyitem_Cell_ChangeValue: 16,
    historyitem_Cell_ChangeValueUndo: 23,
    historyitem_Worksheet_AddRows: 1,
    historyitem_Worksheet_RemoveRows: 2,
    historyitem_Worksheet_AddCols: 3,
    historyitem_Worksheet_RemoveCols: 4,
    historyitem_Worksheet_MoveRange: 13,
    historyitem_Worksheet_Rename: 18,
    historyitem_Worksheet_SetTopLeftCell: 7,
    historyitem_Workbook_SheetAdd: 1,
    historyitem_Workbook_SheetRemove: 2,
    historyitem_Workbook_DefinedNamesChange: 7,
    historyitem_Workbook_DefinedNamesChangeUndo: 8,
  };
  const win = {
    Asc: {
      Range,
      editor: { wbModel: { aWorksheets: feuilles, getWorksheetById: parId, getWorksheetByName: parNom } },
    },
    AscCH,
    AscCommon: { gc_nMaxRow0: 99, gc_nMaxCol0: 25, CellBase, c_oNotifyType: { Move: 'move' } },
    AscCommonExcel: {
      g_oUndoRedoCell: cellule,
      g_oUndoRedoWorksheet: feuille,
      g_oUndoRedoWorkbook: classeur,
      g_oUndoRedoArrayFormula: etendue,
      cElementType,
      parserFormula,
      ParseResult: class {},
    },
  };
  /** Ce que le moteur garde d'une saisie ; `Type` 23 : la formule qu'il récrit avant de déplacer ce qu'elle lit. */
  const ecrire = (place: string, avant: string | null, apres: string | null, SheetId = 'a', Type = 16) => ({
    Class: cellule,
    Type,
    SheetId,
    Data: {
      nCol: place.charCodeAt(0) - 65,
      nRow: Number(place.slice(1)) - 1,
      oOldVal: avant === null ? null : { formula: avant },
      oNewVal: apres === null ? null : { value: { formula: apres } },
    },
  });
  /** Un élément de geste sur la feuille A. */
  const deplacer = (nom: string, Data: object, SheetId = 'a') => ({
    Class: feuille,
    Type: AscCH[`historyitem_Worksheet_${nom}` as keyof typeof AscCH],
    SheetId,
    Data,
  });
  const ajouter = (debut: number, nombre = 1) => deplacer('AddRows', { from: debut - 1, to: debut + nombre - 2 });
  return { win, ecrire, deplacer, ajouter, noms, classeur, etendue };
}

const recrite = (place: string, avant: string, apres: string, ws = 'a'): Recrite => ({
  id: place,
  ws,
  ligne: Number(place.slice(1)) - 1,
  colonne: place.charCodeAt(0) - 65,
  avant,
  apres,
});

type Reglages = { ecrites?: string[]; faits?: number; gardees?: { texte: string; geste: number }[] };

const place = (ws: string, ligne: number, colonne: number) => `${ws === 'a' ? '' : `${ws}!`}${nomDe(ligne, colonne)}`;

/**
 * Fait suivre ces gestes, un par liste ; rend leurs formules, et les cases qui ne suivent pas (null : rien ne se défait).
 * `ecrites` : cases reçues ; `faits` : nombre de gestes faits, les autres défaits.
 */
const suivreLaPile = (
  gestes: (ouvrir: ReturnType<typeof moteur>) => any[][],
  recrites: Recrite[] | null,
  { ecrites = [], faits, gardees = [] }: Reglages = {},
) => {
  const ouvert = moteur();
  const pile = gestes(ouvert).map((Items) => ({ Items }));
  const textes = gardees.map(({ texte, geste }) => ({ ws: 'a', texte: { formula: texte }, geste: pile[geste] }));
  const perdues = suivreLesCoupes(ouvert.win, pile, (faits ?? pile.length) - 1, textes, recrites, (...cases) =>
    ecrites.includes(place(...cases)),
  );
  return {
    textes: pile
      .flatMap(({ Items }) => Items)
      .flatMap(({ Data }) => [Data?.formula, Data?.oOldVal?.formula, Data?.oNewVal?.value?.formula])
      .filter((texte) => texte !== undefined),
    perdues: perdues && perdues.map(({ ws, ligne, colonne }) => place(ws, ligne, colonne)),
    gardees: textes.map(({ texte }) => texte.formula),
  };
};

/** Un seul geste, fait. */
const suivre = (
  items: (ouvrir: ReturnType<typeof moteur>) => any[],
  recrites: Recrite[] | null,
  ecrites: string[] = [],
): [textes: string[], perdues: string[] | null] => {
  const { textes, perdues } = suivreLaPile((ouvert) => [items(ouvert)], recrites, { ecrites });
  return [textes, perdues];
};

describe('formules d’ici dont les cases ont été coupées ailleurs', () => {
  it('celles que gardent les gestes lisent la nouvelle place, dans toutes les cases', () => {
    const [textes, perdues] = suivre(
      ({ ecrire }) => [ecrire('E5', 'A5*4', 'A5*3+B1'), ecrire('F1', 'SUM(A5)', null), ecrire('G1', 'A!A5', null, 'b')],
      [recrite('E5', '=A5*3+B1', '=C8*3+B1')],
      ['A5', 'C8', 'E5'],
    );
    expect([textes, perdues]).toEqual([['C8*4', 'C8*3+B1', 'SUM(C8)', 'A!C8'], []]);
  });

  it('des cases descendues d’un rang gardent chacune la leur, et deux cases échangées aussi', () => {
    const [descendues] = suivre(
      ({ ecrire }) => [ecrire('E1', 'A5+A6', null)],
      [recrite('E1', '=A5+A6', '=A6+A7')],
      ['A5', 'A6', 'A7', 'E1'],
    );
    expect(descendues).toEqual(['A6+A7']);
    expect(suivre(({ ecrire }) => [ecrire('E5', 'A5-B5', null)], [recrite('E5', '=A5+B5', '=B5+A5')])).toEqual([
      ['B5-A5'],
      [],
    ]);
  });

  it('une plage coupée emporte les cases qu’elle contient, vers une autre feuille', () => {
    const [textes, perdues] = suivre(
      ({ ecrire }) => [ecrire('E1', 'A2*2', null)],
      [recrite('E1', '=SUM(A1:A3)', '=SUM(B!E1:E3)')],
      ['A1', 'A2', 'A3', 'b!E1', 'b!E2', 'b!E3', 'E1'],
    );
    expect([textes, perdues]).toEqual([['B!E2*2'], []]);
  });

  it('un bloc que d’autres formules lisent case par case suit comme une seule plage', () => {
    const lues = [1, 2, 3].map((rang) => recrite(`D${rang}`, `=A${rang}*2`, `=B!F${rang}*2`));
    const total = ({ ecrire }: ReturnType<typeof moteur>) => [ecrire('E6', 'SUM(A1:A3)', null)];
    expect(suivre(total, lues, ['A1', 'A2', 'A3'])).toEqual([['SUM(B!F1:F3)'], []]);
    // Une de ses cases partie ailleurs : le total garde ce qu'il montre.
    const eparses = [...lues.slice(0, 2), recrite('D3', '=A3*2', '=B!H9*2')];
    expect(suivre(total, eparses, ['A1', 'A2', 'A3'])).toEqual([['SUM(A1:A3)'], ['E6']]);
  });

  it('une case divisée par le total qui la contient suit sans lui', () => {
    const part = [recrite('E1', '=A5/SUM(A1:A6)', '=C8/SUM(A1:A6)')];
    const lire = ({ ecrire }: ReturnType<typeof moteur>) => [
      ecrire('E8', 'A5*3', null),
      ecrire('E9', 'SUM(A1:A6)', null),
    ];
    expect(suivre(lire, part, ['A5', 'C8'])).toEqual([['C8*3', 'SUM(A1:A6)'], []]);
  });

  it('une case lue et reçue sans qu’on sache où elle est partie : la sienne ne se défait pas', () => {
    const lire = (avant: string, ecrites: string[]) =>
      suivre(
        ({ ecrire }) => [ecrire('E5', avant, null), ecrire('F5', avant, null)],
        [recrite('E5', '=A5', '=C8')],
        ecrites,
      );
    expect(lire('A6+1', ['A5', 'A6', 'C8'])).toEqual([
      ['A6+1', 'A6+1'],
      ['E5', 'F5'],
    ]);
    expect(lire('A6+1', ['A5', 'C8'])[1]).toEqual([]);
    // Une plage dont une partie seulement a changé reste où elle est, comme pour l'éditeur.
    expect(lire('SUM(A5:A9)', ['A5', 'C8'])[1]).toEqual([]);
  });

  it('aucune ne suit quand les formules ne s’accordent pas, ou que leurs places ne se comparent pas', () => {
    const un = ({ ecrire }: ReturnType<typeof moteur>) => [ecrire('E5', 'A5', null)];
    const [vers, ailleurs] = [recrite('E5', '=A5', '=C8'), recrite('F5', '=A5', '=D9')];
    expect(suivre(un, [vers, ailleurs])).toEqual([['A5'], ['E5']]);
    // Coupées deux fois dans la même demande : la dernière place compte.
    expect(suivre(un, [vers, { ...vers, avant: '=C8', apres: '=D9' }])).toEqual([['D9'], []]);
    expect(suivre(un, [recrite('E5', '=SUM(A1:A3)', '=SUM(C1:C9)')])[1]).toEqual(['E5']);
    expect(suivre(un, null)[1]).toEqual(['E5']);
    expect(suivre(un, [recrite('E5', '=A5', '=A5')])[1]).toEqual([]);
  });

  it('une formule illisible reste, et sa case avec elle', () => {
    expect(suivre(({ ecrire }) => [ecrire('E5', 'ILLISIBLE(A5)', null)], [recrite('E5', '=A5', '=C8')])).toEqual([
      ['ILLISIBLE(A5)'],
      ['E5'],
    ]);
  });

  it('trois mille cases descendues de deux rangs suivent sans attente', () => {
    const rangs = Array.from({ length: 3000 }, (_, rang) => rang + 1);
    const debut = performance.now();
    const [textes, perdues] = suivre(
      ({ ecrire }) => rangs.map((rang) => ecrire(`E${rang}`, `A${rang * 2}`, null)),
      rangs.map((rang) => recrite(`E${rang}`, `=A${rang * 2}`, `=A${rang * 2 + 2}`)),
    );
    expect(performance.now() - debut).toBeLessThan(5_000);
    expect(perdues).toEqual([]);
    expect(textes).toEqual(rangs.map((rang) => `A${rang * 2 + 2}`));
  });
});

describe('formules d’ici d’avant un geste d’ici qui a déplacé leurs cases', () => {
  const vers = [recrite('E6', '=A6*3', '=C8*3')];

  it('avant une ligne ajoutée ici, elles lisent la place d’alors ; après, celle de l’écran', () => {
    const { textes, perdues, gardees } = suivreLaPile(
      ({ ecrire, ajouter }) => [
        [ecrire('E5', null, 'A5*3')],
        [ecrire('E5', 'A5*3', 'A6*3', 'a', 23), ajouter(2)],
        [ecrire('E6', 'A6*3', 'A6*4')],
      ],
      vers,
      {
        gardees: [
          { texte: 'A5+1', geste: 1 },
          { texte: 'A6+1', geste: 2 },
        ],
      },
    );
    expect(textes).toEqual(['C7*3', 'C7*3', 'C8*3', 'C8*3', 'C8*4'].filter(Boolean));
    expect([perdues, gardees]).toEqual([[], ['C7+1', 'C8+1']]);
  });

  it('un geste défait se lit à l’écran d’avant lui', () => {
    const pile = ({ ecrire, ajouter }: ReturnType<typeof moteur>) => [[ajouter(2)], [ecrire('E9', null, 'A6*2')]];
    expect(suivreLaPile(pile, vers, { faits: 1 }).textes).toEqual(['C8*2']);
    expect(suivreLaPile(pile, [recrite('E5', '=A5*3', '=C7*3')], { faits: 0 }).textes).toEqual(['C8*2']);
  });

  it('coupées ici puis ailleurs, elles suivent les deux, et un geste d’ici qui les emporte les laisse', () => {
    const couper = (vers: string) => ({ from: new Range(0, 4, 0, 4), to: new Range(5, 1, 5, 1), sheetIdTo: vers });
    const pile = (ailleurs: string) => (ouvert: ReturnType<typeof moteur>) => [
      [ouvert.ecrire('E1', null, 'A5*3')],
      [ouvert.deplacer('MoveRange', couper(ailleurs))],
    ];
    const coupee = (nom: string) => [recrite('E1', `=${nom}F2*3`, `=${nom}H9*3`)];
    // La coupe d'ici défaite, `H9` est déjà la place où l'autre l'a mise.
    expect(suivreLaPile(pile('a'), coupee('')).textes).toEqual(['H9*3']);
    expect(suivreLaPile(pile('b'), coupee('B!')).textes).toEqual(['B!H9*3']);
  });

  it('une feuille renommée ici depuis se reconnaît à son nom d’alors', () => {
    const pile = (formule: string) => (ouvert: ReturnType<typeof moteur>) => {
      ouvert.noms.set('b', 'Neuve');
      return [[ouvert.ecrire('E1', null, formule)], [ouvert.deplacer('Rename', { from: 'B', to: 'Neuve' }, 'b')]];
    };
    expect(suivreLaPile(pile('B!A1*2'), vers)).toMatchObject({ textes: ['B!A1*2'], perdues: [] });
    // Récrire celle-ci lui donnerait un nom que son moment ne connaît pas.
    const lue = [recrite('E2', '=Neuve!A1', '=Neuve!C8')];
    expect(suivreLaPile(pile('B!A1*2'), lue)).toMatchObject({ textes: ['B!A1*2'], perdues: ['E1'] });
  });

  it('la case perdue se dit à sa place de l’écran, et un geste qui l’a emportée n’en laisse aucune', () => {
    const pile = (nom: string, rang: number) => (ouvert: ReturnType<typeof moteur>) => [
      [ouvert.ecrire('E5', null, 'ILLISIBLE(A7)')],
      [ouvert.deplacer(nom, { from: rang, to: rang })],
    ];
    expect(suivreLaPile(pile('AddRows', 1), [recrite('F1', '=A8', '=C8')]).perdues).toEqual(['E6']);
    expect(suivreLaPile(pile('RemoveRows', 4), [recrite('F1', '=A6', '=C8')]).perdues).toBeNull();
  });

  it('le texte d’une formule sur plusieurs cases suit aussi, avec son `=`', () => {
    const { textes, perdues } = suivreLaPile(
      ({ etendue }) => [
        [{ Class: etendue, Type: 1, SheetId: 'a', Data: { range: new Range(4, 0, 4, 2), formula: '=A1:A3*2' } }],
      ],
      [recrite('D1', '=SUM(A1:A3)', '=SUM(B!F1:F3)')],
    );
    expect([textes, perdues]).toEqual([['=B!F1:F3*2'], []]);
  });

  it('une feuille retirée ici, un nom défini ou une formule gardée illisible : rien ne se défait', () => {
    const avec = (Type: number) =>
      suivreLaPile(
        ({ ecrire, classeur }) => [[ecrire('E1', null, 'A6')], [{ Class: classeur, Type, SheetId: null }]],
        vers,
      );
    expect([avec(1).perdues, avec(2).perdues, avec(7).perdues]).toEqual([[], null, null]);
    const illisible = { gardees: [{ texte: 'ILLISIBLE(A6)', geste: 0 }] };
    expect(suivreLaPile(({ ecrire }) => [[ecrire('E1', null, 'A6')]], vers, illisible).perdues).toBeNull();
  });

  it('un contenu que le même geste recouvre ne revient pas : seul compte celui d’avant lui', () => {
    // Le moteur récrit le total de la ligne 5 avant de la retirer, puis garde la ligne avec ce total récrit.
    const retiree = (total: string) => (ouvert: ReturnType<typeof moteur>) => [
      [
        ouvert.ecrire('E5', total, 'ILLISIBLE(A6)', 'a', 23),
        { ...ouvert.deplacer('SetTopLeftCell', {}), Type: 99, Data: ouvert.ecrire('E5', 'ILLISIBLE(A6)', null).Data },
        ouvert.deplacer('RemoveRows', { from: 4, to: 4 }),
      ],
    ];
    expect(suivreLaPile(retiree('A6*2'), [recrite('F1', '=A5', '=C8')])).toMatchObject({ perdues: [] });
    expect(suivreLaPile(retiree('ILLISIBLE(A6)'), [recrite('F1', '=A5', '=C8')]).perdues).toBeNull();
    // D'une ligne déplacée entre les deux, ce n'est plus la même case.
    const deplacee = ({ ecrire, ajouter }: ReturnType<typeof moteur>) => [
      [ecrire('E5', 'A9*2', 'A9*3'), ajouter(1), ecrire('E5', 'ILLISIBLE(A5)', null)],
    ];
    expect(suivreLaPile(deplacee, [recrite('F1', '=A5', '=C8')]).perdues).toEqual(['E5']);
  });

  it('le défilement noté avec une saisie ne déplace rien', () => {
    const defile = ({ ecrire, deplacer }: ReturnType<typeof moteur>) => [
      [deplacer('SetTopLeftCell', {}), ecrire('E1', null, 'A6')],
    ];
    expect(suivreLaPile(defile, vers)).toMatchObject({ textes: ['C8'], perdues: [] });
  });
});

describe('formule récrite', () => {
  it('seules les cases lues changent, et aucune n’est perdue', () => {
    expect(referencesRecrites('=A5*3', "='Lot 2'!C8*3")).toBe(true);
    expect(referencesRecrites('=A5*3', '=C8*4')).toBe(false);
    expect(referencesRecrites('=A5*3', '=#REF!*3')).toBe(false);
    expect(referencesRecrites('="A5"&A5', '="C8"&C8')).toBe(false);
  });
});
