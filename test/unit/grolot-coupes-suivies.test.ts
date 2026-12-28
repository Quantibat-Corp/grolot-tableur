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

/** Moteur réduit : une formule fait suivre ses cases seules, sans guillemets ni `$`. */
function moteur() {
  const [cellule, feuille] = [{}, {}];
  const noms = new Map([
    ['A', 'a'],
    ['B', 'b'],
  ]);
  const feuilles = [...noms].map(([nom, id]) => ({ getId: () => id, getName: () => nom }));
  class parserFormula {
    constructor(
      public texte: string,
      _parent: null,
      public ws: (typeof feuilles)[number],
    ) {}
    parse() {
      return !this.texte.includes('ILLISIBLE');
    }
    shiftCells(_avis: string, de: string, plage: Range, pas: { row: number; col: number }, vers: string) {
      this.texte = this.texte.replace(/(?:(\w)!)?\b([A-Z])(\d+)\b/g, (lue, nom, lettre, chiffre) => {
        const [ws, r, c] = [nom ? noms.get(nom) : this.ws.getId(), Number(chiffre) - 1, lettre.charCodeAt(0) - 65];
        if (ws !== de || r < plage.r1 || r > plage.r2 || c < plage.c1 || c > plage.c2) return lue;
        const ailleurs = vers === this.ws.getId() ? '' : `${feuilles.find((f) => f.getId() === vers)!.getName()}!`;
        return `${ailleurs}${String.fromCharCode(65 + c + pas.col)}${r + 1 + pas.row}`;
      });
    }
    assemble() {
      return this.texte;
    }
  }
  class CellBase {
    constructor(
      public row: number,
      public col: number,
    ) {}
  }
  const win = {
    Asc: {
      Range,
      editor: {
        wbModel: {
          getWorksheetById: (id: string) => feuilles.find((f) => f.getId() === id),
          getWorksheetByName: (nom: string) => feuilles.find((f) => f.getName() === nom),
        },
      },
    },
    AscCH: { historyitem_Worksheet_SetTopLeftCell: 7 },
    AscCommon: { gc_nMaxRow0: 99, gc_nMaxCol0: 25, CellBase, c_oNotifyType: { Move: 'move' } },
    AscCommonExcel: { g_oUndoRedoCell: cellule, g_oUndoRedoWorksheet: feuille, parserFormula, ParseResult: class {} },
  };
  const ecrire = (place: string, avant: string | null, apres: string | null, SheetId = 'a') => ({
    Class: cellule,
    SheetId,
    Data: {
      nCol: place.charCodeAt(0) - 65,
      nRow: Number(place.slice(1)) - 1,
      oOldVal: avant === null ? null : { formula: avant },
      oNewVal: apres === null ? null : { value: { formula: apres } },
    },
  });
  return { win, ecrire, feuille };
}

const recrite = (place: string, avant: string, apres: string, ws = 'a'): Recrite => ({
  id: place,
  ws,
  ligne: Number(place.slice(1)) - 1,
  colonne: place.charCodeAt(0) - 65,
  avant,
  apres,
});

/** Fait suivre un seul geste ; rend ses formules, et les cases qui ne suivent pas. `ecrites` : cases reçues. */
const suivre = (
  items: (ouvrir: ReturnType<typeof moteur>) => any[],
  recrites: Recrite[],
  ecrites: string[] = [],
): [textes: (string | undefined)[], perdues: string[]] => {
  const ouvert = moteur();
  const Items = items(ouvert);
  const perdues = suivreLesCoupes(ouvert.win, [{ Items }], [], recrites, (ws, ligne, colonne) =>
    ecrites.includes(`${ws === 'a' ? '' : `${ws}!`}${String.fromCharCode(65 + colonne)}${ligne + 1}`),
  );
  const textes = Items.flatMap(({ Data }) => [Data?.oOldVal?.formula, Data?.oNewVal?.value?.formula]);
  return [textes, [...perdues]];
};

describe('formules d’ici dont les cases ont été coupées ailleurs', () => {
  it('celles que gardent les gestes lisent la nouvelle place, dans toutes les cases', () => {
    const [textes, perdues] = suivre(
      ({ ecrire }) => [
        ecrire('E5', 'A5*4', 'A5*3+B1'),
        ecrire('F1', 'SUM(A5)', null, 'a'),
        ecrire('G1', 'A!A5', null, 'b'),
      ],
      [recrite('E5', '=A5*3+B1', '=C8*3+B1')],
      ['A5', 'C8', 'E5'],
    );
    expect(perdues).toEqual([]);
    expect(textes).toEqual(['C8*4', 'C8*3+B1', 'SUM(C8)', undefined, 'A!C8', undefined]);
  });

  it('des cases descendues d’un rang gardent chacune la leur', () => {
    const [textes] = suivre(
      ({ ecrire }) => [ecrire('E1', 'A5+A6', null)],
      [recrite('E1', '=A5+A6', '=A6+A7')],
      ['A5', 'A6', 'A7', 'E1'],
    );
    expect(textes[0]).toBe('A6+A7');
  });

  it('une plage coupée emporte les cases qu’elle contient, vers une autre feuille', () => {
    const [textes, perdues] = suivre(
      ({ ecrire }) => [ecrire('E1', 'A2*2', null)],
      [recrite('E1', '=SUM(A1:A3)', '=SUM(B!E1:E3)')],
      ['A1', 'A2', 'A3', 'b!E1', 'b!E2', 'b!E3', 'E1'],
    );
    expect([textes[0], perdues]).toEqual(['B!E2*2', []]);
  });

  it('une case lue et reçue sans qu’on sache où elle est partie : la sienne ne se défait pas', () => {
    const lire = (avant: string, ecrites: string[]) =>
      suivre(
        ({ ecrire }) => [ecrire('E5', avant, null), ecrire('F5', avant, null)],
        [recrite('E5', '=A5', '=C8')],
        ecrites,
      );
    expect(lire('A6+1', ['A5', 'A6', 'C8'])).toEqual([['A6+1', undefined, 'A6+1', undefined], ['E5']]);
    expect(lire('A6+1', ['A5', 'C8'])[1]).toEqual([]);
    // Une plage dont une partie seulement a changé reste où elle est, comme pour l'éditeur.
    expect(lire('SUM(A5:A9)', ['A5', 'C8'])[1]).toEqual([]);
  });

  it('rien ne suit quand les formules ne s’accordent pas, ou qu’un geste d’ici a déplacé des cases', () => {
    const un = ({ ecrire }: ReturnType<typeof moteur>) => [ecrire('E5', 'A5', null)];
    const [vers, ailleurs] = [recrite('E5', '=A5', '=C8'), recrite('F5', '=A5', '=D9')];
    expect(suivre(un, [vers, ailleurs])).toEqual([
      ['A5', undefined],
      ['E5', 'F5'],
    ]);
    expect(suivre(un, [vers, { ...vers, apres: '=D9' }])[1]).toEqual(['E5']);
    expect(suivre(un, [recrite('E5', '=SUM(A1:A3)', '=SUM(C1:C9)')])[1]).toEqual(['E5']);
    // Deux cases échangées : aucune ne part avant l'autre.
    expect(suivre(un, [recrite('E5', '=A5+B5', '=B5+A5')])[1]).toEqual(['E5']);
    const deplace = (ouvert: ReturnType<typeof moteur>) => [
      ...un(ouvert),
      { Class: ouvert.feuille, Type: 1, SheetId: 'a' },
    ];
    expect(suivre(deplace, [vers])).toEqual([['A5', undefined, undefined, undefined], ['E5']]);
    const defile = (ouvert: ReturnType<typeof moteur>) => [
      ...un(ouvert),
      { Class: ouvert.feuille, Type: 7, SheetId: 'a' },
    ];
    expect(suivre(defile, [vers])[1]).toEqual([]);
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
    expect(textes.filter((texte) => texte)).toEqual(rangs.map((rang) => `A${rang * 2 + 2}`));
  });

  it('une formule illisible reste, et sa case avec elle', () => {
    expect(suivre(({ ecrire }) => [ecrire('E5', 'ILLISIBLE(A5)', null)], [recrite('E5', '=A5', '=C8')])).toEqual([
      ['ILLISIBLE(A5)', undefined],
      ['E5'],
    ]);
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
